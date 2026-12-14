/**
 * Node.js npm package plugin loader.
 *
 * Dynamically imports plugins from `node_modules` and
 * resolves their `docx-kit.plugin.json` manifests.
 *
 * This file is Node.js only. Import it from `docx-kit/loader/node`.
 *
 * @module loader/sources/npm
 */

import { existsSync } from 'node:fs'
import { readFile } from 'node:fs/promises'
import path from 'node:path'
import { fileURLToPath, pathToFileURL } from 'node:url'
import { createDocxKitError, DocxKitError } from '@docxkit/core'
import { resolvePluginExport } from '../utils'
import { resolveManifest } from './options'

import type { DocxPlugin, PluginManifestAuthorizer } from '@docxkit/core'

/**
 * Authorization hook for manifests read from installed npm packages.
 */
export interface LoadNpmPluginOptions {
  /**
   * Authorize the parsed manifest before importing the package entry.
   *
   * @param manifest - Parsed manifest to validate and authorize before importing plugin code
   * @returns The authorized manifest, or a promise that resolves to it
   * @throws If manifest validation, compatibility checks, or execution policy reject the plugin
   */
  authorizeManifest?: PluginManifestAuthorizer
}

/**
 * Load a plugin from an npm package in `node_modules`.
 *
 * Resolves the package path via `import.meta.resolve()`,
 * reads the `docx-kit.plugin.json` manifest, validates it,
 * then dynamically imports the plugin module.
 *
 * @param packageName - npm package name (e.g. `"docx-kit-chart"`)
 * @param options - Optional loading controls
 * @param options.authorizeManifest - Pre-import manifest authorization
 * @returns The loaded plugin and its manifest
 * @throws {DocxKitError} `MANIFEST_MISSING` if manifest is not found
 * @throws {DocxKitError} `MANIFEST_INVALID` if manifest validation fails
 * @throws {DocxKitError} `PLUGIN_LOAD_FAILED` if import fails
 *
 * @example
 *
 * ```typescript
 * import { loadNpmPlugin } from '@docxkit/loader/node'
 *
 * const result = await loadNpmPlugin('docx-kit-plugin-chart')
 * console.log(result.plugin.name) // Runtime name of the installed plugin
 * ```
 */
export async function loadNpmPlugin(
  packageName: string,
  options?: LoadNpmPluginOptions,
): Promise<{
  manifest: Awaited<ReturnType<typeof resolveManifest>>
  plugin: DocxPlugin
}> {
  // Resolve the package root directory
  let pkgPath: string

  try {
    // Use import.meta.resolve for Node 20.6+
    const resolved = import.meta.resolve(packageName)
    pkgPath = fileURLToPath(resolved)

    // Walk up from the resolved path to find package root
    // import.meta.resolve typically points to the main entry
    // e.g. .../node_modules/docx-kit-chart/dist/index.js
    // We need to walk up to the package root
    pkgPath = resolvePackageRoot(pkgPath)
  } catch {
    throw createDocxKitError('PLUGIN_LOAD_FAILED', {
      detail: `npm package "${packageName}" could not be resolved. Is it installed?`,
      reason: 'import',
    })
  }

  // Read and validate the manifest
  const manifestPath = path.join(pkgPath, 'docx-kit.plugin.json')

  if (!existsSync(manifestPath)) {
    throw createDocxKitError('MANIFEST_MISSING', {
      detail:
        `Plugin manifest not found for package "${packageName}". `
        + `Expected: ${manifestPath}`,
    })
  }

  let manifest: NonNullable<Awaited<ReturnType<typeof resolveManifest>>>
  try {
    const raw = await readFile(manifestPath, 'utf-8')
    manifest = (await resolveManifest({
      authorizeManifest: options?.authorizeManifest,
      manifest: JSON.parse(raw),
    }))!
  } catch (error) {
    if (error instanceof DocxKitError) {
      throw error
    }
    throw createDocxKitError(
      'MANIFEST_INVALID',
      { detail: `Failed to parse manifest for "${packageName}"` },
      { cause: error },
    )
  }

  // Resolve the main entry relative to the package root
  const entryPath = path.resolve(pkgPath, manifest.main)
  const packagePrefix = `${path.resolve(pkgPath)}${path.sep}`
  if (!entryPath.startsWith(packagePrefix)) {
    throw createDocxKitError('MANIFEST_INVALID', {
      detail: `Plugin entry "${manifest.main}" resolves outside package "${packageName}"`,
    })
  }

  // Dynamic import the plugin module
  let mod: DocxPlugin | { default?: unknown }
  try {
    mod = (await import(pathToFileURL(entryPath).href)) as
      DocxPlugin | { default?: unknown }
  } catch (error) {
    throw createDocxKitError(
      'PLUGIN_LOAD_FAILED',
      {
        detail: `Failed to import plugin module "${manifest.main}" from "${packageName}"`,
        reason: 'import',
      },
      { cause: error },
    )
  }

  const plugin = await resolvePluginExport(
    mod,
    packageName,
    manifest.plugin.name,
  )

  // If the manifest declares a different plugin name, verify it matches
  if (plugin.name !== manifest.plugin.name) {
    console.warn(
      `[docx-kit] Plugin name mismatch: manifest declares "${manifest.plugin.name}" `
        + `but plugin instance has "${plugin.name}"`,
    )
  }

  return {
    manifest,
    plugin,
  }
}

// ---------- Helpers ----------

/**
 * Walk up from a resolved module path to the package root directory.
 *
 * Starting from a resolved module path (file or directory), walks
 * up the directory tree looking for a `package.json` file.
 *
 * @param resolvedPath - The resolved module file or directory path
 * @returns The package root directory, or the original path if not found
 */
function resolvePackageRoot(resolvedPath: string): string {
  let dir = path.dirname(resolvedPath)

  // Walk up until we find package.json
  for (let i = 0; i < 10; i++) {
    if (existsSync(path.join(dir, 'package.json'))) {
      return dir
    }
    const parent = path.dirname(dir)
    if (!parent || parent === dir) {
      break
    }
    dir = parent
  }

  // If no package.json found, return the original directory
  return resolvedPath
}
