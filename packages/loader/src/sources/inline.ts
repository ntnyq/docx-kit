/**
 * Inline plugin source loader.
 *
 * Wraps an already-loaded `DocxPlugin` instance as a
 * `PluginLoadResult`. This is an identity operation —
 * no loading or validation occurs.
 *
 * @module loader/sources/inline
 */

import type { DocxPlugin } from '@docxkit/core'

/**
 * Load an inline (already-in-memory) plugin.
 *
 * @param plugin - The plugin instance
 * @returns A load result with the same plugin and `null` manifest
 *
 * @example
 *
 * ```typescript
 * import { loadInlinePlugin } from '@docxkit/loader'
 *
 * const plugin = { name: 'spacer', render: () => [] }
 * console.log(loadInlinePlugin(plugin).plugin === plugin) // true
 * ```
 */
export function loadInlinePlugin(plugin: DocxPlugin): {
  manifest: null
  plugin: DocxPlugin
} {
  return {
    manifest: null,
    plugin,
  }
}
