/**
 * Plugin manager — handles plugin registration, lifecycle, and node creation.
 *
 * Extracted from `DocxBuilder` to separate the plugin concern from
 * content DSL and output/export responsibilities.
 *
 * @module builder/PluginManager
 */

import type {
  DocxPlugin,
  DocxStyleRule,
  PluginNode,
  PluginRegistry,
} from '@docxkit/types'

/**
 * Manages plugin registration, setup lifecycle, and plugin node creation.
 *
 * Separated from `DocxBuilder` to keep the builder focused on content DSL
 * and output. Each registration pairs a plugin with its own setup task.
 *
 * @template TPlugins - Accumulated plugin registry (built via `.register()`)
 */
export class PluginManager<
  TPlugins extends PluginRegistry = Record<never, never>,
> {
  /**
   * Plugins keyed by runtime name, with pending setup results retained for snapshots.
   */
  private readonly registrations = new Map<
    string,
    {
      plugin: DocxPlugin
      setup?: Promise<[PromiseSettledResult<void>]>
    }
  >()

  /**
   * Create a plugin invocation node for the builder DSL.
   *
   * @template TName - The name of a plugin in the accumulated registry
   * @param name - Name of a registered plugin
   * @param options - Options accepted by the selected plugin
   * @param style - Optional inline style overrides for this invocation
   * @returns A plugin invocation node without executing the plugin
   *
   * @example
   *
   * ```typescript
   * const manager = new PluginManager().register({ name: 'spacer', render: () => [] })
   * const node = manager.createNode('spacer', {}) // Deferred plugin invocation
   * ```
   */
  createNode<TName extends string & keyof TPlugins>(
    name: TName,
    options: TPlugins[TName],
    style?: DocxStyleRule,
  ): PluginNode<TName, TPlugins[TName]> {
    const node: PluginNode<TName, TPlugins[TName]> = {
      name,
      options,
      style,
      type: 'plugin',
    }
    return node
  }

  /**
   * Register a plugin and queue its setup hook.
   *
   * Emits a warning if a plugin with the same name was already registered,
   * helping developers catch accidental overwrites.
   *
   * @param plugin - Plugin instance whose setup is tracked by subsequent snapshots.
   * @returns The manager with the new plugin type merged into `TPlugins`
   *
   * @example
   *
   * ```typescript
   * const manager = new PluginManager().register({ name: 'spacer', render: () => [] })
   * ```
   */
  register<TName extends string, TOptions>(
    plugin: DocxPlugin<TName, TOptions, unknown>,
  ): PluginManager<Record<TName, TOptions> & TPlugins> {
    if (this.registrations.has(plugin.name)) {
      console.warn(
        `[docx-kit] Plugin "${plugin.name}" is already registered and will be overwritten. `
          + `Ensure each plugin has a unique name.`,
      )
    }
    // Observe rejections immediately, even if no export starts until later.
    const setup = plugin.setup
      ? Promise.allSettled([plugin.setup()])
      : undefined
    this.registrations.set(plugin.name, { plugin: plugin as DocxPlugin, setup })
    return this as unknown as PluginManager<Record<TName, TOptions> & TPlugins>
  }

  /**
   * Capture current plugins and await only their setup tasks. Re-registering
   * a name cannot replace the plugin or the setup observed by an earlier export.
   *
   * @returns A map of the captured registrations once their setup tasks finish.
   *
   * @example
   *
   * ```typescript
   * const manager = new PluginManager().register({ name: 'spacer', render: () => [] })
   * console.log((await manager.snapshot()).has('spacer')) // true
   * ```
   */
  async snapshot(): Promise<Map<string, DocxPlugin>> {
    const plugins = new Map<string, DocxPlugin>()
    const setups = []
    for (const [name, entry] of this.registrations) {
      plugins.set(name, entry.plugin)
      if (entry.setup) {
        setups.push(entry.setup)
      }
    }
    for (const [result] of await Promise.all(setups)) {
      if (result.status === 'rejected') {
        throw result.reason
      }
    }
    return plugins
  }
}
