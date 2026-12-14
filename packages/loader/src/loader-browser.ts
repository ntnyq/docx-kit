/**
 * `@docxkit/loader/browser` — Browser platform plugin loader.
 *
 * @packageDocumentation
 */

import { createDocxKitError, PluginLoader } from '@docxkit/core'
import { loadLocalPlugin as importLocalPlugin } from './sources/local'
import { resolveLocalUrl } from './sources/localUrl'
import { loadUrlPlugin } from './sources/url'
import { DOCX_KIT_VERSION } from './version'
import type {
  PluginLoaderOptions,
  PluginManifestAuthorizer,
} from '@docxkit/core'

export * from './index'
export { loadUrlPlugin } from './sources/url'

/**
 * Import a local module only after checking the page origin.
 *
 * @param path - Local module path or URL supported by the current runtime.
 * @param options - Optional manifest and authorization hook.
 * @returns The resolved plugin and its manifest, or null in the manifest field when absent.
 *
 * @example
 *
 * ```typescript
 * import { loadLocalPlugin } from '@docxkit/loader/browser'
 *
 * const { plugin } = await loadLocalPlugin('/plugins/chart.js')
 * console.log(plugin.name)
 * ```
 */
export const loadLocalPlugin: typeof importLocalPlugin = async (
  path,
  options,
) => importLocalPlugin(resolveLocalUrl(path).href, options)

/**
 * Load browser plugins using a separately authorized package manifest.
 */
class BrowserPluginLoader extends PluginLoader {
  /**
   * Resolve the local path against the current origin before reading the manifest.
   */
  protected override async _loadLocal(
    path: string,
    authorizeManifest: PluginManifestAuthorizer,
  ) {
    const url = resolveLocalUrl(path)
    return this.loadBrowserSource(
      url.href,
      authorizeManifest,
      importLocalPlugin,
    )
  }

  /**
   * Load a URL through the shared browser manifest and entry checks.
   */
  protected override async _loadUrl(
    url: string,
    authorizeManifest: PluginManifestAuthorizer,
  ) {
    return this.loadBrowserSource(url, authorizeManifest, loadUrlPlugin)
  }

  /**
   * Fetch the manifest without redirects and check the entry belongs to its package before import.
   */
  private async loadBrowserSource(
    moduleUrl: string,
    authorizeManifest: PluginManifestAuthorizer,
    load: typeof loadUrlPlugin,
  ) {
    const sourceUrl = new URL(moduleUrl, globalThis.location?.href)
    const isManifest = sourceUrl.pathname.endsWith('/docx-kit.plugin.json')
    const manifestUrl = isManifest
      ? sourceUrl
      : new URL('docx-kit.plugin.json', sourceUrl)
    const response = await fetch(manifestUrl, { redirect: 'error' })
    if (response.redirected) {
      throw createDocxKitError('PLUGIN_LOAD_FAILED', {
        detail: 'Plugin manifest redirects are not allowed',
        reason: 'security',
      })
    }
    if (!response.ok) {
      throw createDocxKitError('MANIFEST_MISSING', {
        detail: `Plugin manifest could not be loaded from "${manifestUrl.href}": HTTP ${response.status}`,
      })
    }

    const manifest = await authorizeManifest(await response.json())
    const entryUrl =
      isManifest || sourceUrl.pathname.endsWith('/')
        ? new URL(manifest.main, manifestUrl).href
        : sourceUrl.href
    const packageUrl = new URL('./', manifestUrl)
    const entry = new URL(entryUrl)
    if (
      entry.origin !== packageUrl.origin
      || !entry.pathname.startsWith(packageUrl.pathname)
    ) {
      throw createDocxKitError('MANIFEST_INVALID', {
        detail: `Plugin entry "${manifest.main}" resolves outside its package URL`,
      })
    }

    return load(entryUrl, {
      manifest,
      authorizeManifest: () => manifest,
    })
  }
}

/**
 * Create a browser plugin loader with URL and same-origin support.
 *
 * @param options - Optional compatibility, manifest validation, and security settings
 * @returns A browser plugin loader using the supplied settings
 *
 * @example
 *
 * ```typescript
 * import { createPluginLoader } from '@docxkit/loader/browser'
 *
 * const loader = createPluginLoader()
 * const { plugin } = await loader.load({ type: 'local', path: '/plugins/chart/' })
 * console.log(plugin.name)
 * ```
 */
export function createPluginLoader(
  options: PluginLoaderOptions = {},
): PluginLoader {
  return new BrowserPluginLoader({
    ...options,
    kitVersion: options.kitVersion ?? DOCX_KIT_VERSION,
  })
}
