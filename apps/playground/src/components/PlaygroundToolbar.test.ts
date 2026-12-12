// @vitest-environment happy-dom
import { TooltipProvider } from '@docxkit/app-shared/components/ui/tooltip'
import { createAppI18n } from '@docxkit/app-shared/lib/i18n'
import { classicPreset } from '@docxkit/preset-classic'
import { afterEach, describe, expect, it, vi } from 'vitest'
import { createApp, h, nextTick } from 'vue'
import PlaygroundToolbar from './PlaygroundToolbar.vue'
import type { DocxPreset } from 'docx-kit'
import type { App } from 'vue'

let app: App | undefined
afterEach(() => {
  app?.unmount()
  document.body.replaceChildren()
})

async function openMenu(
  label: string,
  activeStylePreset: DocxPreset | null = null,
) {
  const presets = [
    { code: 'basic', id: 'basic', label: 'Basic' },
    { code: 'checklist', id: 'checklist', label: 'Checklist' },
  ]
  app = createApp({
    render() {
      return h(TooltipProvider, null, {
        default() {
          return h(PlaygroundToolbar, {
            activePreset: presets[0],
            activeStylePreset,
            loading: false,
            presets,
            stylePresets: [classicPreset],
          })
        },
      })
    },
  })
  const container = document.createElement('div')
  document.body.append(container)
  app.use(createAppI18n()).mount(container)
  const trigger = container.querySelector(`button[aria-label="${label}"]`)
  trigger?.dispatchEvent(
    new KeyboardEvent('keydown', {
      bubbles: true,
      cancelable: true,
      key: 'Enter',
    }),
  )
  const menu = await vi.waitUntil(() => document.querySelector('[role="menu"]'))
  return {
    menu,
    trigger,
  }
}

describe('playground toolbar', () => {
  it.each([
    { label: 'Examples', option: 'example', style: null },
    { label: 'Style preset', option: 'default style', style: null },
    { label: 'Style preset', option: 'classic style', style: classicPreset },
  ])(
    'places one check after the selected $option',
    async ({ label, style }) => {
      const { menu, trigger } = await openMenu(label, style)
      const selected = menu.querySelector('[aria-current="true"]')
      expect(menu.querySelectorAll('.lucide-check')).toHaveLength(1)
      const check = selected?.querySelector('.lucide-check')
      expect(check?.previousSibling?.textContent).toContain(
        trigger?.textContent?.trim(),
      )
    },
  )

  it('keeps typing in the search field and lets Escape dismiss the menu', async () => {
    await openMenu('Examples')
    const search = document.querySelector<HTMLInputElement>(
      'input[aria-label="Search examples…"]',
    )
    if (!search) {
      throw new Error('Example search did not open')
    }
    search.focus()
    search.dispatchEvent(
      new KeyboardEvent('keydown', { bubbles: true, key: 'c' }),
    )
    expect(document.activeElement).toBe(search)
    search.value = 'checklist'
    search.dispatchEvent(new Event('input', { bubbles: true }))
    await nextTick()
    await vi.waitFor(() =>
      expect(document.querySelectorAll('[role="menuitem"]')).toHaveLength(1),
    )
    search.dispatchEvent(
      new KeyboardEvent('keydown', {
        bubbles: true,
        cancelable: true,
        key: 'ArrowDown',
      }),
    )
    await vi.waitFor(() =>
      expect(document.activeElement?.getAttribute('role')).toBe('menuitem'),
    )
    document.activeElement?.dispatchEvent(
      new KeyboardEvent('keydown', {
        bubbles: true,
        cancelable: true,
        key: 'Escape',
      }),
    )
    await vi.waitFor(() =>
      expect(document.querySelector('[role="menu"]')).toBeNull(),
    )
  })
})
