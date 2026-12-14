/**
 * Plugin loader — loads plugins from various sources,
 * validates manifests, and returns DocxPlugin instances.
 *
 * Plugins are loaded asynchronously from npm, URL, local files,
 * or inline references, then passed to {@link DocxBuilder.use}.
 *
 * @module loader/PluginLoader
 */

import { createDocxKitError, DocxKitError } from '@docxkit/errors'
import { isValid, isValidRange, satisfies } from 'verkit'
import { validateManifest } from './manifest'
import type {
  DocxPlugin,
  MaybePromise,
  PluginRenderContext,
} from '@docxkit/types'
import type { PluginManifest } from './manifest'

// Re-export manifest types for convenience
export type { PluginManifest } from './manifest'

/**
 * Options for creating a {@link PluginLoader} instance.
 */
export interface PluginLoaderOptions {
  /**
   * Host version used for compatibility checks. Platform loaders supply the installed version.
   * @default "0.0.0" for the base loader
   */
  kitVersion?: string

  /**
   * Custom security policy hooks.
   * @default {}
   */
  security?: PluginSecurityPolicy

  /**
   * Validate manifests before loading.
   * @default true
   */
  validateManifest?: boolean
}

/**
 * Result of loading a plugin from an external source.
 *
 * Carries the resolved manifest (if available) plus the loaded
 * `DocxPlugin` instance ready for `.use()`.
 *
 * @template TName - Plugin name literal
 * @template TOptions - Plugin options type
 */
export interface PluginLoadResult<
  TName extends string = string,
  TOptions = unknown,
  TRender = unknown,
> {
  /**
   * Resolved manifest (`null` for inline sources).
   */
  manifest: PluginManifest | null

  /**
   * The loaded plugin instance.
   */
  plugin: DocxPlugin<TName, TOptions, TRender>

  /**
   * The source used to load this plugin.
   */
  source: PluginSource
}

/**
 * Callback invoked by a platform source loader after reading a manifest
 * and before importing the plugin module.
 */
export type PluginManifestAuthorizer = (
  manifest: unknown,
) => MaybePromise<PluginManifest>

/**
 * Security policy for plugin loading.
 *
 * Consumers can implement sandboxing hooks to restrict
 * what plugins can do at load time and runtime.
 *
 * @example
 * ```ts
 * import { createPluginLoader } from '@docxkit/loader/browser'
 *
 * const loader = createPluginLoader({
 *   security: {
 *     allowLoad(source) {
 *       return source.type !== 'url'
 *         || new URL(source.url).origin === 'https://trusted.example.com'
 *     },
 *   },
 * })
 * ```
 */
export interface PluginSecurityPolicy {
  /**
   * Called before loading a plugin.
   *
   * Return `false` to block the load. Default behavior (if omitted)
   * allows all sources.
   *
   * @example
   *
   * ```typescript
   * import type { PluginSecurityPolicy } from '@docxkit/core'
   *
   * const policy: PluginSecurityPolicy = { allowLoad: source => source.type === 'inline' }
   * console.log(await policy.allowLoad?.({ type: 'local', path: './chart' })) // false
   * ```
   */
  allowLoad?(source: PluginSource): MaybePromise<boolean>

  /**
   * Called after the manifest is loaded but before the plugin code
   * is executed.
   *
   * Return `false` to block execution. Default behavior (if omitted)
   * allows execution.
   *
   * @example
   *
   * ```typescript
   * import { validateManifest } from '@docxkit/core'
   * import type { PluginSecurityPolicy } from '@docxkit/core'
   *
   * const policy: PluginSecurityPolicy = { allowExecute: manifest => manifest.plugin.name === 'chart' }
   * const manifest = validateManifest({
   *   name: 'chart', version: '1.0.0', docxKit: '*', main: './index.js', plugin: { name: 'chart' },
   * })
   * console.log(await policy.allowExecute?.(manifest, { type: 'local', path: './chart' })) // true
   * ```
   */
  allowExecute?(
    manifest: PluginManifest,
    source: PluginSource,
  ): MaybePromise<boolean>
}

/**
 * Discriminated union of plugin loading sources.
 *
 * | Source    | Platform    | Description                          |
 * |-----------|-------------|--------------------------------------|
 * | `npm`     | Node.js     | Load from `node_modules`             |
 * | `url`     | Browser     | Load from a remote URL               |
 * | `local`   | Both        | Load from a local file path          |
 * | `inline`  | Both        | Already-loaded plugin (identity)     |
 */
export type PluginSource =
  | { package: string; type: 'npm' }
  | { path: string; type: 'local' }
  | { plugin: InlinePlugin; type: 'inline' }
  | { type: 'url'; url: string }

/**
 * Schema sources erase concrete option types. Method variance accepts typed
 * render hooks here, while fluent registration retains their original types.
 */
interface InlinePlugin extends Omit<DocxPlugin, 'render'> {
  /**
   * Invoke the supplied plugin with options from the inline source.
   */
  render(options: unknown, context: PluginRenderContext): unknown
}

/**
 * Settings resolved from user options with defaults applied.
 */
interface ResolvedOptions {
  /**
   * Host version used for compatibility checks.
   * @default "0.0.0"
   */
  kitVersion: string
  /**
   * Hooks consulted before loading and executing external plugins.
   * @default {}
   */
  security: PluginSecurityPolicy
  /**
   * Check the manifest structure during authorization.
   * @default true
   */
  validateManifest: boolean
}

/**
 * Plugin loader — loads plugins from various sources,
 * validates manifests, and returns `DocxPlugin` instances.
 *
 * The loader is platform-agnostic. Platform-specific source
 * resolution is injected via constructor overrides or by using
 * the platform entry points (`docx-kit/loader/node`,
 * `docx-kit/loader/browser`).
 *
 * @example
 * ```ts
 * import { createDocx, qrcodePlugin } from 'docx-kit'
 * import { createPluginLoader } from 'docx-kit/loader'
 *
 * const loader = createPluginLoader()
 * const { plugin } = await loader.load({ type: 'inline', plugin: qrcodePlugin() })
 *
 * const doc = createDocx().use(plugin)
 * ```
 */
export class PluginLoader {
  /**
   * Resolved compatibility and policy settings for this loader.
   */
  private readonly options: ResolvedOptions

  /**
   * Initialize shared policy hooks and compatibility checks for all plugin sources.
   *
   * @example
   *
   * ```typescript
   * import { PluginLoader } from '@docxkit/core'
   *
   * const loader = new PluginLoader({ validateManifest: true })
   * ```
   */
  constructor(options: PluginLoaderOptions = {}) {
    this.options = {
      kitVersion: options.kitVersion ?? '0.0.0',
      security: options.security ?? {},
      validateManifest: options.validateManifest !== false,
    }
  }

  // ---------- Public API ----------

  /**
   * Load a single plugin from a source.
   *
   * Dispatches to the appropriate internal loader based on
   * `source.type`. Returns a {@link PluginLoadResult} containing
   * the plugin instance, manifest, and source info.
   *
   * @param source - The plugin source descriptor
   * @returns A result with the loaded plugin
   * @throws {DocxKitError} `PLUGIN_LOAD_FAILED` on import/network errors
   * @throws {DocxKitError} `MANIFEST_INVALID` on manifest validation failure
   * @throws {DocxKitError} `PLUGIN_VERSION_MISMATCH` on incompatible version
   *
   * @example
   *
   * ```typescript
   * import { badgePlugin, createPluginLoader } from 'docx-kit'
   *
   * const loader = createPluginLoader()
   * const result = await loader.load({ type: 'inline', plugin: badgePlugin() })
   * console.log(result.plugin.name) // 'badge'
   * ```
   */
  async load<
    TName extends string = string,
    TOptions = unknown,
    TRender = unknown,
  >(source: PluginSource): Promise<PluginLoadResult<TName, TOptions, TRender>> {
    // Security check: allowLoad
    await this.checkAllowLoad(source)

    let result: { manifest: PluginManifest | null; plugin: DocxPlugin }

    try {
      switch (source.type) {
        case 'inline':
          result = this._loadInline(source.plugin)
          break
        case 'local':
          result = await this._loadLocal(source.path, manifest =>
            this.authorizeManifest(manifest, source),
          )
          break
        case 'npm':
          result = await this._loadNpm(source.package, manifest =>
            this.authorizeManifest(manifest, source),
          )
          break
        case 'url':
          result = await this._loadUrl(source.url, manifest =>
            this.authorizeManifest(manifest, source),
          )
          break
        /* v8 ignore next 2 */
        default:
          throw new Error(
            `Unknown plugin source type: ${(source as { type: string }).type}`,
          )
      }
    } catch (error) {
      if (error instanceof DocxKitError) {
        throw error
      }
      throw createDocxKitError(
        'PLUGIN_LOAD_FAILED',
        {
          detail: `Failed to load plugin from ${source.type} source`,
          reason: 'import',
        },
        { cause: error },
      )
    }

    return {
      manifest: result.manifest,
      plugin: result.plugin as DocxPlugin<TName, TOptions, TRender>,
      source,
    }
  }

  /**
   * Load multiple plugins in parallel.
   *
   * Uses `Promise.allSettled` to collect results. Successful loads
   * are gathered into the returned array; failed loads emit warnings
   * but do NOT reject the returned promise.
   *
   * @param sources - Array of plugin source descriptors
   * @returns Array of successful load results
   *
   * @example
   *
   * ```typescript
   * import { badgePlugin, createPluginLoader, tocPlugin } from 'docx-kit'
   *
   * const results = await createPluginLoader().loadAll([
   *   { type: 'inline', plugin: badgePlugin() },
   *   { type: 'inline', plugin: tocPlugin() },
   * ])
   * console.log(results.map(result => result.plugin.name)) // ['badge', 'toc']
   * ```
   */
  async loadAll(sources: PluginSource[]): Promise<PluginLoadResult[]> {
    const settled = await Promise.allSettled(
      sources.map(source => this.load(source)),
    )

    const results: PluginLoadResult[] = []
    for (const result of settled) {
      if (result.status === 'fulfilled') {
        results.push(result.value)
      } else {
        console.warn(
          `[docx-kit] Failed to load plugin: ${(result.reason as Error)?.message ?? String(result.reason)}`,
        )
      }
    }

    return results
  }

  // ---------- Internal: Core loaders ----------

  /**
   * Check that the plugin's `docxKit` semver range is compatible
   * with the running version.
   *
   * @internal
   */
  protected _checkCompatibility(manifest: PluginManifest) {
    const range = manifest.docxKit.trim()
    const kitVersion = this.options.kitVersion

    if (
      !isValid(kitVersion)
      || !isValidRange(range)
      || !satisfies(kitVersion, range)
    ) {
      throw createDocxKitError('PLUGIN_VERSION_MISMATCH', {
        kitVersion,
        pluginName: manifest.plugin.name,
        range,
      })
    }
  }

  /**
   * Wrap an already-loaded plugin instance as a load result.
   *
   * This is an identity operation — no loading or validation
   * occurs beyond the `allowLoad` security check.
   *
   * @internal
   */
  protected _loadInline(plugin: DocxPlugin): {
    manifest: null
    plugin: DocxPlugin
  } {
    return {
      manifest: null,
      plugin,
    }
  }

  /**
   * Load a plugin from a local file path.
   *
   * Platform-agnostic stub. Subclasses or platform adapters
   * can override to provide real filesystem or fetch-based loading.
   *
   * @internal
   */
  protected async _loadLocal(
    path: string,
    _authorizeManifest: PluginManifestAuthorizer,
  ): Promise<{ manifest: PluginManifest | null; plugin: DocxPlugin }> {
    throw createDocxKitError('PLUGIN_LOAD_FAILED', {
      detail: `Local plugin loading not available in this environment. Cannot load: "${path}"`,
      reason: 'environment',
    })
  }

  /**
   * Load a plugin from an npm package (Node.js only).
   *
   * Implementation provided by the platform adapter.
   * In the base class, throws an error directing users
   * to the platform-specific entry point.
   *
   * @internal
   */
  protected async _loadNpm(
    packageName: string,
    _authorizeManifest: PluginManifestAuthorizer,
  ): Promise<{ manifest: PluginManifest; plugin: DocxPlugin }> {
    throw createDocxKitError('PLUGIN_LOAD_FAILED', {
      reason: 'environment',
      detail:
        `npm plugin loading requires Node.js. Import from 'docx-kit/loader/node'. `
        + `Cannot load: "${packageName}"`,
    })
  }

  // ---------- Internal: Validation ----------

  /**
   * Load a plugin from a remote URL (browser only).
   *
   * Implementation provided by the platform adapter.
   * In the base class, throws an error directing users
   * to the platform-specific entry point.
   *
   * @internal
   */
  protected async _loadUrl(
    url: string,
    _authorizeManifest: PluginManifestAuthorizer,
  ): Promise<{ manifest: PluginManifest | null; plugin: DocxPlugin }> {
    throw createDocxKitError('PLUGIN_LOAD_FAILED', {
      reason: 'environment',
      detail:
        `URL plugin loading requires browser. Import from 'docx-kit/loader/browser'. `
        + `Cannot load: "${url}"`,
    })
  }

  /**
   * Validate a manifest and check docx-kit version compatibility.
   *
   * @internal
   */
  protected _validateAndCheck(raw: unknown): PluginManifest {
    const manifest = this.options.validateManifest
      ? validateManifest(raw)
      : (raw as PluginManifest)

    // Version compatibility check
    this._checkCompatibility(manifest)

    return manifest
  }

  // ---------- Internal: Security ----------

  /**
   * Validate, compatibility-check, and authorize a manifest before import.
   *
   * Platform adapters receive this callback and must invoke it before
   * evaluating any plugin module.
   *
   * @internal
   */
  private async authorizeManifest(
    raw: unknown,
    source: PluginSource,
  ): Promise<PluginManifest> {
    const manifest = this._validateAndCheck(raw)
    await this.checkAllowExecute(manifest, source)
    return manifest
  }

  /**
   * Call the `allowExecute` security hook (if defined).
   *
   * @internal
   */
  private async checkAllowExecute(
    manifest: PluginManifest,
    source: PluginSource,
  ) {
    if (this.options.security.allowExecute) {
      const allowed = await this.options.security.allowExecute(manifest, source)
      if (!allowed) {
        throw createDocxKitError('PLUGIN_LOAD_FAILED', {
          detail: `Plugin execution blocked by security policy: ${manifest.plugin.name}`,
          reason: 'security',
        })
      }
    }
  }

  /**
   * Call the `allowLoad` security hook (if defined).
   *
   * @internal
   */
  private async checkAllowLoad(source: PluginSource) {
    if (this.options.security.allowLoad) {
      const allowed = await this.options.security.allowLoad(source)
      if (!allowed) {
        throw createDocxKitError('PLUGIN_LOAD_FAILED', {
          detail: `Plugin loading blocked by security policy: ${source.type}`,
          reason: 'security',
        })
      }
    }
  }
}

/**
 * Create a PluginLoader instance.
 *
 * This is the recommended way to obtain a loader. It returns
 * the base {@link PluginLoader} class, which supports inline
 * loading out of the box. For platform-specific source loaders
 * (npm, url), import from `docx-kit/loader/node` or
 * `docx-kit/loader/browser`.
 *
 * @param options - Loader configuration
 * @returns A configured PluginLoader
 *
 * @example
 * ```ts
 * import { createPluginLoader, qrcodePlugin } from 'docx-kit'
 *
 * const loader = createPluginLoader({
 *   validateManifest: true,
 *   kitVersion: '0.3.0',
 * })
 *
 * const { plugin } = await loader.load({
 *   type: 'inline',
 *   plugin: qrcodePlugin(),
 * })
 * ```
 */
export function createPluginLoader(
  options: PluginLoaderOptions = {},
): PluginLoader {
  return new PluginLoader(options)
}
