import { createDocxKitError, validateManifest } from '@docxkit/core'
import type { PluginManifest, PluginManifestAuthorizer } from '@docxkit/core'

/**
 * Manifest and authorization settings for an external module import.
 */
export interface ExternalPluginLoadOptions {
  /**
   * Manifest authorization callback supplied by PluginLoader.
   *
   * When present, the source loader must invoke it before importing code.
   */
  authorizeManifest?: PluginManifestAuthorizer
  /**
   * Manifest resolved independently from the executable module.
   */
  manifest?: unknown
}

/**
 * Authorize or validate a supplied manifest before loading its module.
 *
 * @param options - Manifest data and optional pre-import authorization callback.
 * @returns Null when both the manifest and the authorizer are absent.
 * @throws If authorization is requested without a manifest.
 *
 * @example
 *
 * ```typescript
 * console.log(await resolveManifest()) // null
 * ```
 */
export async function resolveManifest(
  options?: ExternalPluginLoadOptions,
): Promise<PluginManifest | null> {
  if (options?.manifest === undefined) {
    if (options?.authorizeManifest) {
      throw createDocxKitError('MANIFEST_MISSING', {
        detail:
          'A plugin manifest is required before external code can be authorized',
      })
    }
    return null
  }

  if (options.authorizeManifest) {
    return await options.authorizeManifest(options.manifest)
  }

  return validateManifest(options.manifest)
}
