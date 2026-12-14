import {
  lstat,
  mkdtemp,
  readFile,
  rm,
  symlink,
  writeFile,
} from 'node:fs/promises'
import { tmpdir } from 'node:os'
import path from 'node:path'
import process from 'node:process'
import { describe, expect, it } from 'vitest'
import { createDocument } from '../src/tools/createDocx'

describe('createDocument output paths', () => {
  it.each([
    { location: 'inside', targetExists: true },
    { location: 'outside', targetExists: true },
    { location: 'inside', targetExists: false },
    { location: 'outside', targetExists: false },
  ])(
    'rejects a leaf symlink $location the output directory (target exists: $targetExists)',
    async ({ location, targetExists }) => {
      const directory = await mkdtemp(path.join(tmpdir(), 'docx-kit-mcp-'))
      const outside = await mkdtemp(
        path.join(tmpdir(), 'docx-kit-mcp-outside-'),
      )
      try {
        const target = path.join(
          location === 'inside' ? directory : outside,
          'original.docx',
        )
        const link = path.join(directory, 'linked.docx')
        if (targetExists) {
          await writeFile(target, 'original')
        }
        await symlink(target, link, 'file')
        expect((await lstat(link)).isSymbolicLink()).toBe(true)

        await expect(
          createDocument(
            { outputPath: 'linked.docx', schema: { content: [] } },
            { outputDirectory: directory },
          ),
        ).rejects.toThrow('Output path must not be a symbolic link')

        const contentsOrError = await readFile(target, 'utf8').catch(
          (error: unknown) => error,
        )
        const missingFileError = expect.objectContaining({ code: 'ENOENT' })
        expect(contentsOrError).toEqual(
          targetExists ? 'original' : missingFileError,
        )
        expect((await lstat(link)).isSymbolicLink()).toBe(true)
      } finally {
        await Promise.all([
          rm(directory, { force: true, recursive: true }),
          rm(outside, { force: true, recursive: true }),
        ])
      }
    },
  )

  it.skipIf(process.platform === 'win32')(
    'keeps server output private on replacement',
    async () => {
      const directory = await mkdtemp(path.join(tmpdir(), 'docx-kit-mcp-'))
      try {
        const filePath = path.join(directory, 'result.docx')
        await writeFile(filePath, 'old', { mode: 0o644 })
        await createDocument(
          { outputPath: 'result.docx', schema: { content: [] } },
          { outputDirectory: directory },
        )
        expect((await lstat(filePath)).mode & 0o077).toBe(0)
      } finally {
        await rm(directory, { force: true, recursive: true })
      }
    },
  )

  it.each([false, true])(
    'writes a regular file (already exists: %s)',
    async fileExists => {
      const directory = await mkdtemp(path.join(tmpdir(), 'docx-kit-mcp-'))
      try {
        const filePath = path.join(directory, 'result.docx')
        if (fileExists) {
          await writeFile(filePath, 'x'.repeat(100_000))
        }

        const result = await createDocument(
          { outputPath: 'result.docx', schema: { content: [] } },
          { outputDirectory: directory },
        )
        const bytes = await readFile(filePath)

        expect(result.filePath).toBe(filePath)
        expect(result.size).toBe(bytes.byteLength)
        expect([...bytes.subarray(0, 2)]).toEqual([0x50, 0x4b])
        expect(bytes.byteLength).toBeLessThan(100_000)
      } finally {
        await rm(directory, { force: true, recursive: true })
      }
    },
  )
})
