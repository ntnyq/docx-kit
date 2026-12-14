import { Buffer } from 'node:buffer'
import { mkdtemp, readdir, readFile, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { PassThrough, Writable } from 'node:stream'
import { buffer } from 'node:stream/consumers'
import { pipeline } from 'node:stream/promises'
import { setImmediate } from 'node:timers/promises'
import { Document, Packer, Paragraph } from 'docx'
import JSZip from 'jszip'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { writeDocument } from '../../../packages-internal/node/writeDocument'
import { createDocx, saveDocument, streamDocument } from '../src/node'

/**
 * Create a one-paragraph document with recognizable content.
 */
function documentWith(text: string) {
  return new Document({ sections: [{ children: [new Paragraph(text)] }] })
}

/**
 * Check archive integrity and read the main document XML.
 */
async function documentXml(bytes: Uint8Array) {
  const zip = await JSZip.loadAsync(bytes, { checkCRC32: true })
  return zip.file('word/document.xml')!.async('string')
}

afterEach(() => vi.restoreAllMocks())

describe('streamDocument', () => {
  it('keeps the real package available to a delayed pipe', async () => {
    const pack = vi.spyOn(Packer, 'toBuffer')
    const stream = streamDocument(documentWith('Delayed'))
    await setImmediate()
    expect(pack).not.toHaveBeenCalled()
    const output = new PassThrough()
    const contents = buffer(output)
    await pipeline(stream, output)
    expect(await documentXml(await contents)).toContain('Delayed')
  })

  it('supports async iteration in binary mode', async () => {
    const stream = streamDocument(documentWith('Iteration'))
    expect(stream.readableObjectMode).toBe(false)
    const chunks: Uint8Array[] = []
    for await (const chunk of stream) {
      chunks.push(chunk)
    }
    expect(await documentXml(Buffer.concat(chunks))).toContain('Iteration')
  })

  it('propagates packing errors to the reader', async () => {
    vi.spyOn(Packer, 'toBuffer').mockRejectedValueOnce(
      new Error('Packing failed'),
    )
    await expect(buffer(streamDocument(documentWith('Error')))).rejects.toThrow(
      'Packing failed',
    )
  })

  it('closes the reader when the destination fails', async () => {
    const stream = streamDocument(documentWith('Abort'))
    const sink = new Writable({
      write(_chunk, _encoding, callback) {
        callback(new Error('Destination aborted'))
      },
    })
    await expect(pipeline(stream, sink)).rejects.toThrow('Destination aborted')
    expect(stream.destroyed).toBe(true)
  })
})

describe('atomic document output', () => {
  let directory: string
  let filename: string

  beforeEach(async () => {
    directory = await mkdtemp(join(tmpdir(), 'docx-kit-node-'))
    filename = join(directory, 'report.docx')
    return () => rm(directory, { force: true, recursive: true })
  })

  it('keeps existing bytes and removes temporary files on a partial write', async () => {
    const original = await Packer.toBuffer(documentWith('Original'))
    await writeFile(filename, original)
    async function* interrupted() {
      yield Buffer.from('partial package')
      throw new Error('Write interrupted')
    }
    await expect(writeDocument(filename, interrupted())).rejects.toThrow(
      'Write interrupted',
    )
    expect(await readFile(filename)).toEqual(original)
    expect(await readdir(directory)).toEqual(['report.docx'])
  })

  it('preserves an existing document when packing fails', async () => {
    await writeFile(filename, 'Original')
    vi.spyOn(Packer, 'toBuffer').mockRejectedValueOnce(
      new Error('Packing failed'),
    )
    await expect(saveDocument(documentWith('Error'), filename)).rejects.toThrow(
      'Packing failed',
    )
    expect(await readFile(filename, 'utf8')).toBe('Original')
    expect(await readdir(directory)).toEqual(['report.docx'])
  })

  it('publishes exactly one complete document under concurrent writes', async () => {
    await writeFile(filename, 'Original', { mode: 0o600 })
    const contents = ['First document', 'Second document'.repeat(500)]
    await Promise.all(
      contents.map(text => saveDocument(documentWith(text), filename)),
    )
    const xml = await documentXml(await readFile(filename))
    expect(contents.filter(text => xml.includes(text))).toHaveLength(1)
    expect(await readdir(directory)).toEqual(['report.docx'])
  })

  it('snapshots the builder when save and toStream are called', async () => {
    const builder = createDocx().p('First paragraph')
    const save = builder.save(filename)
    const stream = builder.toStream()
    builder.p('Second paragraph')
    await save
    for (const bytes of [
      await readFile(filename),
      await buffer(await stream),
    ]) {
      const xml = await documentXml(bytes)
      expect(xml).toContain('First paragraph')
      expect(xml).not.toContain('Second paragraph')
    }
    expect(await documentXml(await builder.toBuffer())).toContain(
      'Second paragraph',
    )
  })
})
