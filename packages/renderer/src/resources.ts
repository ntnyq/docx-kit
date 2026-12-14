/**
 * Per-render media ownership for the pinned docx-preview adapter.
 */
interface PreviewDocument {
  /**
   * Convert document media into a URL that the preview can track and release.
   */
  blobToURL: (
    blob: Blob | null,
    path?: string,
  ) => string | Promise<string | null> | null
}

/**
 * Track URLs created by this parsed document, including late or failed renders.
 * Never patch the browser's global URL methods or revoke another preview's media.
 *
 * @param document - Parsed document whose media adapter will be wrapped.
 * @returns Cleanup function that revokes owned object URLs, including late arrivals.
 *
 * @example
 *
 * ```typescript
 * const adapter = { blobToURL: (blob: Blob) => URL.createObjectURL(blob) }
 * const dispose = trackDocumentResources(adapter)
 * await adapter.blobToURL(new Blob(['image']))
 * dispose() // Revoke the tracked URL
 * ```
 */
export function trackDocumentResources(document: unknown): () => void {
  if (!isPreviewDocument(document)) {
    throw new Error('Unsupported docx-preview media adapter')
  }
  const urls = new Set<string>()
  const createURL = document.blobToURL.bind(document)
  let isDisposed = false

  document.blobToURL = async (blob, path) => {
    const url = await createURL(blob, path)
    if (url?.startsWith('blob:')) {
      if (isDisposed) {
        URL.revokeObjectURL(url)
      } else {
        urls.add(url)
      }
    }
    return url
  }

  return () => {
    isDisposed = true
    for (const url of urls) {
      URL.revokeObjectURL(url)
    }
    urls.clear()
  }
}

/**
 * Check that the parsed document exposes the expected media URL adapter.
 */
function isPreviewDocument(document: unknown): document is PreviewDocument {
  return (
    typeof document === 'object'
    && document !== null
    && 'blobToURL' in document
    && typeof document.blobToURL === 'function'
  )
}
