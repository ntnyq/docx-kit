/**
 * Node.js filesystem utilities for saving documents to disk.
 *
 * @module node/fs
 */

import { Readable } from 'node:stream'
import { Packer } from 'docx'
import { writeDocument } from '../../../../packages-internal/node/writeDocument'
import type { Document } from 'docx'

/**
 * Save a compiled document to a file on disk.
 *
 * Writes to a temporary file and replaces the destination after closing it.
 * The destination must be a regular file or a new path. Node.js only.
 *
 * @param doc - A compiled `docx` `Document` instance
 * @param filename - Output file path (e.g. `"report.docx"`)
 * @returns A promise that resolves when the file has been written
 *
 * @example
 * ```ts
 * import { createDocx, saveDocument } from 'docx-kit/node'
 *
 * const doc = await createDocx().h1('Report').toDocument()
 * await saveDocument(doc, 'report.docx')
 * ```
 */
export async function saveDocument(doc: Document, filename: string) {
  await writeDocument(filename, streamDocument(doc))
}

/**
 * Pack a compiled document on first read. The packer produces a complete
 * buffer, which the stream delivers as a single chunk.
 *
 * @param doc - A compiled `docx` `Document` instance
 * @returns A readable stream containing the DOCX package
 *
 * @example
 *
 * ```typescript
 * import { createDocx, streamDocument } from 'docx-kit/node'
 *
 * const document = await createDocx().p('Report').toDocument()
 * const stream = streamDocument(document) // Readable DOCX bytes
 * ```
 */
export function streamDocument(doc: Document): Readable {
  async function* pack() {
    yield await Packer.toBuffer(doc)
  }

  return Readable.from(pack(), { objectMode: false })
}
