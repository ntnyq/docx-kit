/**
 * Plugin registry — local registry class for discovering and
 * querying docx-kit plugins.
 *
 * @module registry/PluginRegistry
 */

import { getPlugin, searchPlugins } from './PluginSearch'
import type { RegistryPluginEntry } from './types'

/**
 * Cache entry with TTL.
 */
interface CacheEntry {
  /**
   * Results of one search or a single package lookup.
   */
  entries: RegistryPluginEntry[]
  /**
   * Expiration time in milliseconds on the performance clock.
   */
  expiresAt: number
}

/**
 * Default cache TTL in milliseconds (5 minutes).
 */
const DEFAULT_CACHE_TTL = 5 * 60 * 1000
/**
 * Maximum number of distinct cached requests before the oldest is evicted.
 */
const MAX_CACHE_ENTRIES = 256

/**
 * Plugin registry — discovers and queries docx-kit plugins
 * from the npm registry with local caching. At most 256 recent results
 * are kept. Set cacheTTL to zero or a negative value to disable caching.
 *
 * @example
 * ```ts
 * import { PluginRegistry } from 'docx-kit/registry'
 *
 * const registry = new PluginRegistry()
 * const plugins = await registry.search('chart')
 * console.log(plugins.map(p => p.name))
 *
 * const chartPlugin = await registry.get('docx-kit-plugin-chart')
 * if (chartPlugin?.manifest) {
 *   console.log(chartPlugin.manifest.plugin.name)
 * }
 * ```
 */
export class PluginRegistry {
  /**
   * Current result map, replaced on refresh to invalidate pending writes.
   */
  private cache = new Map<string, CacheEntry>()
  /**
   * Cache lifetime in milliseconds. Non-positive values disable storage.
   */
  private readonly cacheTTL: number

  /**
   * Configure the result cache.
   * @param options - Cache settings for this registry.
   * @param options.cacheTTL - Lifetime in milliseconds, defaulting to five minutes.
   *
   * @example
   *
   * ```typescript
   * import { PluginRegistry } from '@docxkit/registry'
   *
   * const registry = new PluginRegistry({ cacheTTL: 0 }) // Disable caching
   * ```
   */
  constructor(options?: { cacheTTL?: number }) {
    this.cacheTTL = options?.cacheTTL ?? DEFAULT_CACHE_TTL
  }

  /**
   * Get a specific plugin by its npm package name.
   *
   * @param packageName - npm package name (e.g. `docx-kit-plugin-chart`)
   * @returns Registry entry or null if not found
   *
   * @example
   *
   * ```typescript
   * import { createPluginRegistry } from '@docxkit/registry'
   *
   * const registry = createPluginRegistry()
   * const entry = await registry.get('docx-kit-plugin-chart')
   * console.log(entry?.name ?? 'Not found')
   * ```
   */
  async get(packageName: string): Promise<RegistryPluginEntry | null> {
    const cacheKey = `get:${packageName}`
    const cache = this.cache

    const cached = this.readCache(cacheKey)
    if (cached) {
      return cached.entries[0] ?? null
    }

    const entry = await getPlugin(packageName)

    if (entry) {
      this.store(cache, cacheKey, [entry])
    }

    return entry
  }

  /**
   * Refresh the cache — removes all cached entries.
   *
   * Subsequent `search()` or `get()` calls will fetch
   * fresh data from the npm registry.
   *
   * @example
   *
   * ```typescript
   * import { createPluginRegistry } from '@docxkit/registry'
   *
   * const registry = createPluginRegistry()
   * await registry.search('chart')
   * registry.refresh() // The next search fetches fresh results.
   * ```
   */
  refresh() {
    // Pending requests retain the old map and cannot restore stale entries.
    this.cache = new Map()
  }

  /**
   * Search for plugins matching a query.
   *
   * Results are cached for the configured TTL. Subsequent
   * calls with the same query return cached results until
   * the cache expires.
   *
   * @param query - Search terms (optional; returns all plugins if empty)
   * @returns Array of matching registry entries
   *
   * @example
   *
   * ```typescript
   * import { createPluginRegistry } from '@docxkit/registry'
   *
   * const registry = createPluginRegistry()
   * const results = await registry.search('chart')
   * console.log(results.map(entry => entry.name))
   * ```
   */
  async search(query?: string): Promise<RegistryPluginEntry[]> {
    const cacheKey = `search:${query ?? ''}`
    const cache = this.cache

    const cached = this.readCache(cacheKey)
    if (cached) {
      return cached.entries
    }

    const entries = await searchPlugins(query)

    this.store(cache, cacheKey, entries)
    return entries
  }

  /**
   * Discard expired results in insertion order before looking up a request.
   */
  private readCache(key: string) {
    const now = performance.now()
    // All entries share one TTL, so insertion order is also expiration order.
    for (const [oldest, value] of this.cache) {
      if (value.expiresAt > now) {
        break
      }
      this.cache.delete(oldest)
    }
    return this.cache.get(key)
  }

  /**
   * Cache a completed request only if its map is still current, evicting the oldest key at capacity.
   */
  private store(
    cache: Map<string, CacheEntry>,
    key: string,
    entries: RegistryPluginEntry[],
  ) {
    if (!(this.cacheTTL > 0) || cache !== this.cache) {
      return
    }
    // Concurrent requests for one key can finish in either order.
    cache.delete(key)
    if (cache.size >= MAX_CACHE_ENTRIES) {
      const oldest = cache.keys().next()
      if (!oldest.done) {
        cache.delete(oldest.value)
      }
    }
    cache.set(key, { entries, expiresAt: performance.now() + this.cacheTTL })
  }
}

/**
 * Create a PluginRegistry instance.
 *
 * @param options - Registry configuration
 * @param options.cacheTTL - Cache TTL in milliseconds
 * @returns A configured registry
 *
 * @example
 *
 * ```typescript
 * import { createPluginRegistry } from '@docxkit/registry'
 *
 * const registry = createPluginRegistry({ cacheTTL: 60_000 })
 * const results = await registry.search('chart') // Cached for one minute
 * ```
 */
export function createPluginRegistry(options?: {
  cacheTTL?: number
}): PluginRegistry {
  return new PluginRegistry(options)
}
