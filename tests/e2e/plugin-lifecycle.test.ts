import { execFile } from 'node:child_process'
import { readFile } from 'node:fs/promises'
import { resolve } from 'node:path'
import process from 'node:process'
import { fileURLToPath } from 'node:url'
import { promisify } from 'node:util'
import { createDocx, renderDocx, validateManifest } from '@docxkit/core'
import JSZip from 'jszip'
import { afterEach, describe, expect, it, vi } from 'vitest'
import { chartPlugin } from '../../packages/docx-kit/tests/fixtures/chart-plugin'
import { createPluginLoader } from '../../packages/loader/src/loader-node'
import { PluginRegistry } from '../../packages/registry/src/PluginRegistry'

const execFileAsync = promisify(execFile)
const fixtureRoot = fileURLToPath(
  new URL('./fixtures/plugin-lifecycle', import.meta.url),
)
const repositoryRoot = resolve(fixtureRoot, '../../../..')

afterEach(() => {
  vi.restoreAllMocks()
})

describe('third-party plugin lifecycle', () => {
  it('exports the authoring guide example through the builder and schema', async () => {
    const options = {
      data: [10, 20, 3000],
      title: 'Revenue Chart',
      type: 'bar' as const,
    }
    const plugin = chartPlugin()
    const setup = vi.spyOn(plugin, 'setup')
    const document = createDocx().use(plugin).plugin('chart', options)
    expect(setup.mock.calls).toEqual([[]])
    const schema = await renderDocx({
      content: [{ name: 'chart', options, type: 'plugin' }],
      plugins: [{ plugin: chartPlugin(), type: 'inline' }],
    })
    for (const builder of [document, schema]) {
      const archive = await JSZip.loadAsync(await builder.toBuffer())
      const xml = await archive.file('word/document.xml')?.async('string')
      expect(xml).toContain('Revenue Chart')
      expect(xml).toContain('(bar) 10, 20, 3,000')
    }
    expect(setup).toHaveBeenCalledOnce()
  })

  it('builds, discovers, loads, registers, and renders a manifest plugin', async () => {
    await buildFixture()

    const rawManifest = JSON.parse(
      await readFile(resolve(fixtureRoot, 'docx-kit.plugin.json'), 'utf8'),
    )
    const manifest = validateManifest(rawManifest)
    expect(manifest).toMatchObject({
      docxKit: '^0.4.0',
      main: './dist/index.js',
      plugin: { name: 'lifecycle-banner' },
      types: './dist/index.d.ts',
    })
    await expect(
      readFile(resolve(fixtureRoot, 'dist/index.d.ts'), 'utf8'),
    ).resolves.toContain('lifecyclePlugin')

    mockRegistry(manifest)
    const registry = new PluginRegistry()
    const registryEntry = await registry.get(manifest.name)
    expect(registryEntry).toMatchObject({
      manifest,
      name: manifest.name,
      version: manifest.version,
      quality: {
        hasManifest: true,
        hasTests: true,
        hasTypescript: true,
      },
    })

    // Pair this static fixture with a fixed host version, independent of releases.
    const loader = createPluginLoader({ kitVersion: '0.4.0' })
    const loaded = await loader.load({
      path: fixtureRoot,
      type: 'local',
    })
    expect(loaded.manifest).toEqual(manifest)
    expect(loaded.plugin.name).toBe(manifest.plugin.name)

    const document = await renderDocx(
      {
        plugins: [{ path: fixtureRoot, type: 'local' }],
        content: [
          {
            name: 'lifecycle-banner',
            options: { message: 'create → build → render' },
            type: 'plugin',
          },
        ],
      },
      { pluginLoader: loader },
    )
    const archive = await JSZip.loadAsync(await document.toBuffer())
    const documentXml = await archive.file('word/document.xml')?.async('string')

    expect(documentXml).toContain('Plugin lifecycle: create → build → render')
    expect(documentXml).toContain('<w:color w:val="1D4ED8"/>')
    expect(documentXml).toContain('<w:shd w:fill="EFF6FF"')
  }, 30_000)
})

async function buildFixture() {
  await execFileAsync(
    process.execPath,
    [
      resolve(repositoryRoot, 'node_modules/tsdown/dist/run.mjs'),
      '--config',
      resolve(fixtureRoot, 'tsdown.config.ts'),
    ],
    {
      cwd: fixtureRoot,
      maxBuffer: 1024 * 1024,
    },
  )
}

function mockRegistry(manifest: ReturnType<typeof validateManifest>) {
  vi.spyOn(globalThis, 'fetch').mockImplementation(async url => {
    const requestUrl = String(url)

    if (requestUrl.startsWith('https://registry.npmjs.org/')) {
      return Response.json({
        description: manifest.plugin.description,
        'dist-tags': { latest: manifest.version },
        keywords: ['docx-kit-plugin', 'typescript', 'vitest'],
        name: manifest.name,
        versions: {
          [manifest.version]: {
            keywords: ['docx-kit-plugin', 'typescript', 'vitest'],
          },
        },
      })
    }

    if (requestUrl.startsWith('https://unpkg.com/')) {
      return Response.json(manifest)
    }

    return new Response(null, { status: 404 })
  })
}
