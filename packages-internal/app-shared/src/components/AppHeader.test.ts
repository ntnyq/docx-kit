// @vitest-environment happy-dom
import { afterEach, describe, expect, it, vi } from 'vitest'
import { createApp, h } from 'vue'
import { createAppI18n } from '../lib/i18n'
import AppHeader from './AppHeader.vue'
import { TooltipProvider } from './ui/tooltip'
import type { App } from 'vue'

/**
 * Mounted Vue instance retained for cleanup after each test.
 */
let app: App | undefined
afterEach(() => {
  app?.unmount()
  document.body.replaceChildren()
})

describe('header preferences', () => {
  it.each([
    ['Language', 'English'],
    ['Appearance', 'System'],
  ])('marks the current %s option after its label', async (label, current) => {
    app = createApp({
      render() {
        return h(TooltipProvider, null, {
          default: () => h(AppHeader, { app: 'playground' }),
        })
      },
    })
    const container = document.createElement('div')
    document.body.append(container)
    app.use(createAppI18n()).mount(container)

    container.querySelector(`button[aria-label="${label}"]`)?.dispatchEvent(
      new KeyboardEvent('keydown', {
        bubbles: true,
        cancelable: true,
        key: 'Enter',
      }),
    )
    const menu = await vi.waitUntil(() =>
      document.querySelector('[role="menu"]'),
    )
    expect(menu.textContent).not.toContain(label)
    expect(menu.querySelectorAll('[aria-current="true"]')).toHaveLength(1)
    const selected = menu.querySelector('[aria-current="true"]')
    expect(selected?.textContent?.trim()).toBe(current)
    expect(menu.querySelectorAll('.lucide-check')).toHaveLength(1)
    const check = selected?.querySelector('.lucide-check')
    expect(check?.previousSibling?.textContent?.trim()).toBe(current)
  })
})
