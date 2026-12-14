/**
 * `@docxkit/loader` — Plugin loader with platform-specific sources.
 *
 * Re-exports the core `PluginLoader` and `createPluginLoader` from
 * `@docxkit/core`, plus source-specific standalone loader functions.
 *
 * For platform-specific source loaders (npm, url), use the subpath exports:
 * - `@docxkit/loader/browser` — includes `loadUrlPlugin`
 * - `@docxkit/loader/node` — includes `loadNpmPlugin`
 *
 * @packageDocumentation
 */

import { loadLocalPlugin as importLocalPlugin } from './sources/local'
import { resolveLocalUrl } from './sources/localUrl'

/**
 * Preserve Node.js paths and require same-origin imports in browsers and workers.
 *
 * @param path - Local module path or URL supported by the current runtime.
 * @param options - Optional manifest and authorization hook.
 * @returns The resolved plugin and its manifest, or null in the manifest field when absent.
 *
 * @example
 *
 * ```typescript
 * import { loadLocalPlugin } from '@docxkit/loader'
 *
 * const { plugin } = await loadLocalPlugin(new URL('./chart.js', import.meta.url).href)
 * console.log(plugin.name)
 * ```
 */
export const loadLocalPlugin: typeof importLocalPlugin = async (
  path,
  options,
) => {
  const inBrowser =
    globalThis.location !== undefined || typeof window !== 'undefined'
  return importLocalPlugin(
    inBrowser ? resolveLocalUrl(path).href : path,
    options,
  )
}

// Cross-platform source loaders
export { loadInlinePlugin } from './sources/inline'

// Re-export core loader primitives
export {
  createPluginLoader,
  PluginLoader,
  validateManifest,
} from '@docxkit/core'
export type {
  PluginLoaderOptions,
  PluginLoadResult,
  PluginManifest,
  PluginManifestAuthorizer,
  PluginSecurityPolicy,
  PluginSource,
} from '@docxkit/core'
