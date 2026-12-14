/**
 * Shared loader utilities.
 *
 * Utility functions used across multiple source loaders
 * (npm, url, local, inline).
 *
 * @module loader/utils
 */

import { createDocxKitError } from '@docxkit/core'
import type { DocxPlugin } from '@docxkit/core'

/**
 * Type guard: check if a value is a valid DocxPlugin.
 *
 * A valid plugin must be an object with a `name` string property
 * and a `render` function.
 *
 * @param value - Value to check
 * @returns `true` if the value has a `name` string and `render` function
 *
 * @example
 *
 * ```typescript
 * console.log(isDocxPlugin({ name: 'spacer', render: () => [] })) // true
 * ```
 */
export function isDocxPlugin(value: unknown): value is DocxPlugin {
  return (
    !!value
    && typeof value === 'object'
    && typeof (value as DocxPlugin).name === 'string'
    && typeof (value as DocxPlugin).render === 'function'
  )
}

/**
 * Resolve the shared module contract: a default instance/factory, a matching
 * named export, or a single unambiguous named instance/factory (legacy scaffold).
 *
 * @param module - Imported namespace, plugin instance or factory.
 * @param source - Module location used in failure messages.
 * @param name - Manifest name to check when no default export is present.
 * @returns The plugin instance after awaiting a factory when necessary.
 *
 * @example
 *
 * ```typescript
 * const module = { default: () => ({ name: 'spacer', render: () => [] }) }
 * const plugin = await resolvePluginExport(module, './spacer.js')
 * console.log(plugin.name) // 'spacer'
 * ```
 */
export async function resolvePluginExport(
  module: unknown,
  source: string,
  name?: string,
): Promise<DocxPlugin> {
  let candidate = module
  if (!isDocxPlugin(module) && typeof module === 'object' && module !== null) {
    const exports = module as Record<string, unknown>
    const named = Object.values(exports).filter(
      value => isDocxPlugin(value) || typeof value === 'function',
    )
    candidate =
      exports.default
      ?? (name && Object.hasOwn(exports, name) ? exports[name] : undefined)
      ?? (named.length === 1 ? named[0] : undefined)
  }
  try {
    const plugin: unknown =
      typeof candidate === 'function' ? await candidate() : candidate
    if (isDocxPlugin(plugin)) {
      return plugin
    }
  } catch (error) {
    throw createDocxKitError(
      'PLUGIN_LOAD_FAILED',
      { detail: `Plugin factory from "${source}" failed`, reason: 'factory' },
      { cause: error },
    )
  }
  throw createDocxKitError('PLUGIN_LOAD_FAILED', {
    detail: `Module loaded from "${source}" does not export a valid DocxPlugin; use a default plugin instance or factory`,
    reason: 'export',
  })
}
