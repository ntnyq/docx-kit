import { createDocxKitError } from '@docxkit/core'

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
