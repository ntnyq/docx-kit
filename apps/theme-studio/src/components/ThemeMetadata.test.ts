// @vitest-environment happy-dom
import { createAppI18n } from '@docxkit/app-shared/lib/i18n'
import { afterEach, expect, it, vi } from 'vitest'
import { createApp, h, nextTick, shallowRef } from 'vue'
import ThemeMetadata from './ThemeMetadata.vue'
import type { App } from 'vue'

let app: App | undefined
afterEach(() => {
  app?.unmount()
  document.body.replaceChildren()
})

it.each([
  ['en-US', 'Cancel'],
  ['zh-CN', '取消'],
  ['zh-TW', '取消'],
] as const)(
  'cancels and saves metadata explicitly in %s',
  async (locale, cancel) => {
    const open = shallowRef(true)
    const save = vi.fn()
    const i18n = createAppI18n()
    i18n.global.locale.value = locale
    app = createApp({
      render() {
        return h(ThemeMetadata, {
          description: 'Original description',
          name: 'Original',
          onSave: save,
          open: open.value,
          'onUpdate:open': (value: boolean) => {
            open.value = value
          },
        })
      },
    })
    const container = document.createElement('div')
    document.body.append(container)
    app.use(i18n).mount(container)
    const name = () => document.querySelector<HTMLInputElement>('#theme-name')!
    const edit = async (value: string) => {
      name().value = value
      name().dispatchEvent(new Event('input', { bubbles: true }))
      await nextTick()
    }
    await vi.waitFor(() => expect(name()?.value).toBe('Original'))
    await edit('Discarded')
    const button = document.querySelector<HTMLButtonElement>(
      'form button[type="button"]',
    )!
    expect(button.textContent?.trim()).toBe(cancel)
    button.click()
    await nextTick()
    expect(open.value).toBe(false)
    expect(save).not.toHaveBeenCalled()
    open.value = true
    await vi.waitFor(() => expect(name()?.value).toBe('Original'))
    await edit('  Updated  ')
    document
      .querySelector('form')!
      .dispatchEvent(new Event('submit', { cancelable: true }))
    expect(save).toHaveBeenCalledWith('Updated', 'Original description')
    expect(open.value).toBe(false)
  },
)
