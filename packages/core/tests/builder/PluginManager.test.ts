import { setImmediate } from 'node:timers/promises'
import { describe, expect, it, vi } from 'vitest'
import { PluginManager } from '../../src/builder/PluginManager'

describe('PluginManager setup lifecycle', () => {
  it('takes independent snapshots while setup is pending', async () => {
    const first = createDeferred<void>()
    const second = createDeferred<void>()
    const manager = new PluginManager()
    manager.register({
      name: 'first',
      render: () => [],
      setup: () => first.promise,
    })
    const before = manager.snapshot()
    manager.register({
      name: 'second',
      render: () => [],
      setup: () => second.promise,
    })
    const waiters = [manager.snapshot(), manager.snapshot()]
    first.resolve()
    expect([...(await before).keys()]).toEqual(['first'])
    const failure = new Error('Second setup failed')
    second.reject(failure)
    for (const waiting of waiters) {
      await expect(waiting).rejects.toBe(failure)
    }
    await expect(manager.snapshot()).rejects.toBe(failure)
  })

  it('associates a setup failure only with the registration that produced it', async () => {
    const warning = vi.spyOn(console, 'warn').mockImplementation(() => {})
    try {
      const first = createDeferred<void>()
      const manager = new PluginManager()
      manager.register({
        name: 'plugin',
        render: () => [],
        setup: () => first.promise,
      })
      const initial = manager.snapshot()
      const replacement = { name: 'plugin', render: () => [] }
      manager.register(replacement)
      expect((await manager.snapshot()).get('plugin')).toBe(replacement)
      first.reject(new Error('Replaced setup failed'))
      await expect(initial).rejects.toThrow('Replaced setup failed')
      expect(warning).toHaveBeenCalledOnce()
    } finally {
      warning.mockRestore()
    }
  })

  it('observes rejection immediately but reports it when setup is awaited', async () => {
    const failure = new Error('Setup failed')
    const manager = new PluginManager()
    manager.register({
      name: 'failing',
      render: () => [],
      async setup() {
        throw failure
      },
    })
    // Vitest reports unhandled rejections even if a later await catches them.
    await setImmediate()
    await expect(manager.snapshot()).rejects.toBe(failure)
    await expect(manager.snapshot()).rejects.toBe(failure)
  })
})

/**
 * Control when plugin setup fulfills or rejects during a snapshot.
 */
function createDeferred<T>() {
  let resolve: (value: T) => void = () => {}
  let reject: (reason: unknown) => void = () => {}
  const promise = new Promise<T>((resolvePromise, rejectPromise) => {
    resolve = resolvePromise
    reject = rejectPromise
  })
  return {
    promise,
    reject,
    resolve,
  }
}
