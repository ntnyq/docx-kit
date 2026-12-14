/**
 * Document packaging — converts a `docx` `Document` instance to
 * various output formats (Blob, Buffer, base64, file).
 *
 * These are thin wrappers around the `docx` `Packer` API, with
 * normalization for cross-platform compatibility.
 *
 * @module renderer/pack
 */

import { createDocxKitError } from '@docxkit/errors'
import { Packer } from 'docx'
import type { Document } from 'docx'

/**
 * Pack a document to a base64-encoded string.
 *
 * @param doc - A compiled `docx` `Document` instance
 * @returns Base64-encoded .docx data
 *
 * @example
 * ```ts
 * import { createDocx } from '@docxkit/core'
 *
 * const doc = await createDocx().p('Hello').toDocument()
 * const b64 = await packToBase64String(doc)
 * ```
 */
export async function packToBase64String(doc: Document): Promise<string> {
  try {
    return await Packer.toBase64String(doc)
  } catch (error) {
    throw createDocxKitError(
      'EXPORT_FAILED',
      { format: 'base64' },
      { cause: error },
    )
  }
}

/**
 * Pack a document to a `Blob` (browser-friendly).
 *
 * @param doc - A compiled `docx` `Document` instance
 * @returns A `Blob` containing the .docx binary
 *
 * @example
 * ```ts
 * import { createDocx } from '@docxkit/core'
 *
 * const doc = await createDocx().p('Hello').toDocument()
 * const blob = await packToBlob(doc)
 * const url = URL.createObjectURL(blob)
 * // trigger download in browser
 * ```
 */
export async function packToBlob(doc: Document): Promise<Blob> {
  try {
    return await Packer.toBlob(doc)
  } catch (error) {
    throw createDocxKitError(
      'EXPORT_FAILED',
      { format: 'blob' },
      { cause: error },
    )
  }
}

/**
 * Pack a document to a `Uint8Array` (browser & Node.js).
 *
 * Uses ArrayBuffer output so no Node.js Buffer global is required.
 *
 * @param doc - A compiled `docx` `Document` instance
 * @returns Raw .docx bytes as `Uint8Array`
 *
 * @example
 * ```ts
 * import { createDocx } from '@docxkit/core'
 *
 * const doc = await createDocx().p('Hello').toDocument()
 * const bytes = await packToBuffer(doc)
 * // In Node.js:
 * import { writeFileSync } from 'node:fs'
 * writeFileSync('output.docx', bytes)
 * ```
 */
export async function packToBuffer(doc: Document): Promise<Uint8Array> {
  try {
    const buffer = await Packer.toArrayBuffer(doc)
    return new Uint8Array(buffer)
  } catch (error) {
    throw createDocxKitError(
      'EXPORT_FAILED',
      { format: 'buffer' },
      { cause: error },
    )
  }
}
