// @vitest-environment happy-dom
import { createAppI18n } from '@docxkit/app-shared/lib/i18n'
import { afterEach, describe, expect, it, vi } from 'vitest'
import { createApp, nextTick } from 'vue'
import PlaygroundApp from '../App.vue'
import { executePlaygroundCode } from '../utils/playgroundRunner'
import type { App } from 'vue'

const createEditor = vi.fn((container: HTMLElement) => ({
  dispose: vi.fn(),
  onDidChangeModelContent: vi.fn(),
  addCommand(_key: number, run: () => void) {
    const input = document.createElement('div')
    input.className = 'monaco-input'
    container.append(input)
    input.addEventListener('keydown', event => {
      if (event.key === 'Enter' && (event.ctrlKey || event.metaKey)) {
        event.preventDefault()
        run()
      }
    })
  },
}))

vi.mock('@docxkit/app-shared/components/DocumentPreview.vue', () => ({
  default: { render: () => null },
}))
vi.mock('../utils/playgroundRunner', () => ({
  executePlaygroundCode: vi.fn(async () => new Blob(['document'])),
}))
vi.mock('../utils/monacoTypes', () => ({
  DOCX_KIT_TYPE_LIBS: [],
}))
vi.mock('./monacoSetup', () => ({
  monaco: {
    KeyCode: { Enter: 3 },
    KeyMod: { CtrlCmd: 2048 },
    Uri: { parse: vi.fn() },
    editor: {
      create: createEditor,
      createModel() {
        return {
          dispose: vi.fn(),
        }
      },
    },
  },
  typescript: {
    ModuleKind: {},
    ModuleResolutionKind: {},
    ScriptTarget: {},
    typescriptDefaults: { setCompilerOptions: vi.fn() },
  },
}))

let app: App | undefined

afterEach(() => {
  app?.unmount()
  document.body.replaceChildren()
  delete document.documentElement.dataset.app
  vi.clearAllMocks()
})

function pressEnter(target: EventTarget, options: KeyboardEventInit) {
  const event = new KeyboardEvent('keydown', {
    bubbles: true,
    cancelable: true,
    key: 'Enter',
    ...options,
  })
  target.dispatchEvent(event)
  return event
}

describe('playground run shortcut', () => {
  it.each(['Monaco', 'fallback textarea', 'window'])(
    'runs once per press in %s and ignores composition and repeats',
    async source => {
      if (source === 'fallback textarea') {
        createEditor.mockImplementationOnce(() => {
          throw new Error('Monaco unavailable')
        })
      }
      const root = document.createElement('div')
      document.body.append(root)
      app = createApp(PlaygroundApp)
      app.use(createAppI18n()).mount(root)
      await vi.dynamicImportSettled()
      await nextTick()
      const selector = source === 'Monaco' ? '.monaco-input' : 'textarea'
      const target = source === 'window' ? window : root.querySelector(selector)
      if (!target) {
        throw new Error(`Missing ${source}`)
      }
      const execute = vi.mocked(executePlaygroundCode)
      expect(execute).toHaveBeenCalledTimes(1)
      execute.mockClear()

      expect(pressEnter(target, { repeat: true }).defaultPrevented).toBe(false)
      for (const modifier of [{ ctrlKey: true }, { metaKey: true }]) {
        const composing = pressEnter(target, { ...modifier, isComposing: true })
        expect(composing.defaultPrevented).toBe(false)
        expect(execute).not.toHaveBeenCalled()
        expect(pressEnter(target, modifier).defaultPrevented).toBe(true)
        expect(execute).toHaveBeenCalledTimes(1)
        await nextTick()
        pressEnter(target, { ...modifier, repeat: true })
        expect(execute).toHaveBeenCalledTimes(1)
        execute.mockClear()
      }
    },
  )
})
