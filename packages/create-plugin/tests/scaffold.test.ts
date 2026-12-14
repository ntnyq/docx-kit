import fs from 'node:fs/promises'
import { tmpdir } from 'node:os'
import path from 'node:path'
import process from 'node:process'
import { beforeEach, describe, expect, it, vi } from 'vitest'
import packageJson from '../package.json'
import { createPlugin } from '../src/commands/create-plugin'

// Mock prompts to avoid interactive input during tests
vi.mock('prompts', () => ({
  default: vi.fn(async questions => {
    const answers: Record<string, string> = {}
    for (const q of questions) {
      answers[q.name] = q.initial ?? 'test-answer'
    }
    return answers
  }),
}))

describe('createPlugin', () => {
  let tmpDir: string

  beforeEach(async () => {
    const directory = await fs.mkdtemp(
      path.join(tmpdir(), 'docx-kit-scaffold-'),
    )
    tmpDir = directory
    const markers = ['__test_scaffold__', 'test-answer'].map(name =>
      path.join(directory, name, 'marker'),
    )
    for (const marker of markers) {
      await fs.mkdir(path.dirname(marker))
      await fs.writeFile(marker, 'existing')
    }
    vi.spyOn(process, 'cwd').mockReturnValue(directory)

    return async () => {
      vi.restoreAllMocks()
      try {
        for (const marker of markers) {
          expect(await fs.readFile(marker, 'utf8')).toBe('existing')
        }
      } finally {
        await fs.rm(directory, { force: true, recursive: true })
      }
    }
  })

  it('creates plugin project directory with all files', async () => {
    await createPlugin('docx-kit-plugin-test')

    // Check all expected files exist
    const projectDir = path.join(tmpDir, 'docx-kit-plugin-test')

    const expectedFiles = [
      'docx-kit.plugin.json',
      'eslint.config.mjs',
      path.join('src', 'index.ts'),
      path.join('tests', 'index.test.ts'),
      'package.json',
      'tsconfig.json',
      'tsdown.config.ts',
      'README.md',
    ]

    for (const file of expectedFiles) {
      await expect(
        fs.access(path.join(projectDir, file)),
      ).resolves.toBeUndefined()
    }

    // Verify manifest content
    const manifest = JSON.parse(
      await fs.readFile(path.join(projectDir, 'docx-kit.plugin.json'), 'utf-8'),
    )
    expect(manifest.name).toBe('docx-kit-plugin-test')
    expect(manifest.plugin.name).toBe('test')
    expect(manifest.docxKit).toBe(`^${packageJson.version}`)

    // Verify package.json content
    const pkg = JSON.parse(
      await fs.readFile(path.join(projectDir, 'package.json'), 'utf-8'),
    )
    expect(pkg.name).toBe('docx-kit-plugin-test')
    expect(pkg.keywords).toContain('docx-kit-plugin')
    expect(pkg.peerDependencies['docx-kit']).toBe(`^${packageJson.version}`)
    expect(pkg.devDependencies['docx-kit']).toBe(`^${packageJson.version}`)
    expect(pkg.devDependencies.tsdown).toBe('^0.23.10')
  })

  it('does not overwrite existing directory', async () => {
    // Create an existing directory
    await fs.mkdir(path.join(tmpDir, 'existing-project'), { recursive: true })

    const consoleErrorSpy = vi
      .spyOn(console, 'error')
      .mockImplementation(() => {})

    // This should fail because directory already exists
    await createPlugin('existing-project')

    expect(consoleErrorSpy).toHaveBeenCalled()

    consoleErrorSpy.mockRestore()
  })

  it('uses the selected license in both package metadata and README', async () => {
    const promptsModule = await import('prompts')
    vi.mocked(promptsModule.default).mockResolvedValueOnce({
      author: 'Author',
      license: 'Apache-2.0',
      pluginName: 'custom-license',
    })
    await createPlugin()
    const projectDir = path.join(tmpDir, 'custom-license')
    const pkg = JSON.parse(
      await fs.readFile(path.join(projectDir, 'package.json'), 'utf8'),
    )
    const readme = await fs.readFile(path.join(projectDir, 'README.md'), 'utf8')
    expect(pkg.license).toBe('Apache-2.0')
    expect(readme).toContain(`\n${pkg.license} — Author\n`)
  })

  it('allows only one concurrent scaffold to claim a directory', async () => {
    const errors = vi.spyOn(console, 'error').mockImplementation(() => {})
    const writes = vi.spyOn(fs, 'writeFile')
    await Promise.all([createPlugin('concurrent'), createPlugin('concurrent')])
    expect(errors).toHaveBeenCalledOnce()
    expect(writes).toHaveBeenCalledTimes(8)
  })

  it('treats a dangling symbolic link as an existing target', async () => {
    const target = path.join(tmpDir, 'linked-project')
    await fs.symlink(path.join(tmpDir, 'missing-project'), target, 'dir')
    const errors = vi.spyOn(console, 'error').mockImplementation(() => {})
    await expect(createPlugin('linked-project')).resolves.toBeUndefined()
    expect(errors).toHaveBeenCalledOnce()
    expect((await fs.lstat(target)).isSymbolicLink()).toBe(true)
  })

  it('handles user cancellation gracefully', async () => {
    // Mock prompts to return null (user cancelled)
    const promptsModule = await import('prompts')
    vi.mocked(promptsModule.default).mockResolvedValueOnce(null as any)

    const consoleLogSpy = vi.spyOn(console, 'log').mockImplementation(() => {})

    await createPlugin()

    expect(consoleLogSpy).toHaveBeenCalledWith('Scaffold cancelled.')

    consoleLogSpy.mockRestore()
  })
})
