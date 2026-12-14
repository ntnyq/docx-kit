import { createDocxKitError } from '@docxkit/core'

/**
 * Resolve a browser-local plugin path against the current location.
 *
 * @param path - Module location relative to the current page.
 * @returns An HTTP or HTTPS URL on the current origin.
 * @throws If the resolved URL is outside the current origin or the location is unavailable.
 *
 * @example
 *
 * ```typescript
 * console.log(resolveLocalUrl('/plugins/chart.js').pathname) // '/plugins/chart.js'
 * ```
 */
export function resolveLocalUrl(path: string) {
  const { location, origin } = globalThis
  const url = location && new URL(path, location.href)
  if (
    !url
    || !['http:', 'https:'].includes(url.protocol)
    || url.origin !== location.origin
    || (origin !== undefined && url.origin !== origin)
  ) {
    throw createDocxKitError('PLUGIN_LOAD_FAILED', {
      detail: 'Local browser plugins must use the current page origin',
      reason: 'security',
    })
  }
  return url
}
