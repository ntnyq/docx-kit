import { randomUUID } from 'node:crypto'
import { constants } from 'node:fs'
import { access, lstat, open, rename, unlink } from 'node:fs/promises'
import { dirname, join, resolve } from 'node:path'

/**
 * Commit only a complete, closed package. Each writer owns one exclusive
 * temporary file in the destination directory, including on Windows.
 */
export async function writeDocument(
  filename: string,
  data: AsyncIterable<Uint8Array> | Uint8Array,
  mode = 0o666,
) {
  const target = resolve(filename)
  const existing = await lstat(target).catch((error: NodeJS.ErrnoException) => {
    if (error.code !== 'ENOENT') {
      throw error
    }
  })
  if (existing) {
    if (existing.isSymbolicLink()) {
      throw new Error('Output path must not be a symbolic link')
    }
    if (!existing.isFile()) {
      throw new Error('Output path must be a regular file')
    }
    // Rename only needs directory permissions. Also enforce file permissions.
    await access(target, constants.W_OK)
  }

  const temporary = join(dirname(target), `.docx-kit-${randomUUID()}.tmp`)
  const file = await open(temporary, 'wx', existing ? 0o600 : mode)
  try {
    try {
      await file.writeFile(data)
      if (existing) {
        await file.chmod(existing.mode & mode)
      }
    } finally {
      await file.close()
    }
    await rename(temporary, target)
  } catch (error) {
    await unlink(temporary)
    throw error
  }
}
