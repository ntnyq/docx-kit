import { afterEach, beforeEach, expect, it, vi } from 'vitest'
import { loadLocalPlugin as loadGenericLocalPlugin } from '../src'
import {
  createPluginLoader,
  loadLocalPlugin as loadBrowserLocalPlugin,
} from '../src/loader-browser'
import { loadLocalPlugin } from '../src/sources/local'
import { loadUrlPlugin } from '../src/sources/url'

vi.mock('../src/sources/local', () => ({
  loadLocalPlugin: vi.fn(),
}))
vi.mock('../src/sources/url', () => ({
  loadUrlPlugin: vi.fn(),
}))

/**
 * Browser fixture manifest with a package-relative entry.
 */
const manifest = {
  docxKit: '*',
  main: './index.mjs',
  name: 'fixture',
  plugin: { name: 'fixture' },
  version: '1.0.0',
}
/**
 * Expected loader result for the browser fixture.
 */
const result = { manifest, plugin: { name: 'fixture', render: () => [] } }

beforeEach(() => {
  vi.stubGlobal('location', new URL('https://app.example.test/editor/'))
  vi.stubGlobal('fetch', vi.fn().mockResolvedValue(Response.json(manifest)))
  vi.mocked(loadLocalPlugin).mockResolvedValue(result)
  vi.mocked(loadUrlPlugin).mockResolvedValue(result)
})

afterEach(() => {
  vi.unstubAllGlobals()
  vi.clearAllMocks()
})

it('resolves same-origin local sources relative to the page', async () => {
  await createPluginLoader().load({ path: './plugin/', type: 'local' })
  expect(fetch).toHaveBeenCalledWith(
    new URL('https://app.example.test/editor/plugin/docx-kit.plugin.json'),
    { redirect: 'error' },
  )
  expect(loadLocalPlugin).toHaveBeenCalledWith(
    'https://app.example.test/editor/plugin/index.mjs',
    expect.anything(),
  )
})

it.each([
  '//other.example.test/plugin/',
  'https://other.example.test/plugin/',
  'http://app.example.test/plugin/',
  'https://app.example.test:8443/plugin/',
  'data:text/javascript,',
])('rejects local source %s before fetching', async path => {
  await expect(
    createPluginLoader().load({ path, type: 'local' }),
  ).rejects.toThrow('current page origin')
  expect(fetch).not.toHaveBeenCalled()
})

it.each([undefined, new URL('file:///editor/')])(
  'rejects local sources when the page origin is unavailable',
  async location => {
    vi.stubGlobal('location', location)
    await expect(
      createPluginLoader().load({ path: './plugin/', type: 'local' }),
    ).rejects.toThrow('current page origin')
    expect(fetch).not.toHaveBeenCalled()
  },
)

it('guards the direct browser local import as well as the loader', async () => {
  await expect(
    loadBrowserLocalPlugin('https://other.example.test/plugin.mjs'),
  ).rejects.toThrow('current page origin')
  expect(loadLocalPlugin).not.toHaveBeenCalled()
})

it('enforces local origins through the cross-platform entry in browsers', async () => {
  await expect(
    loadGenericLocalPlugin('//other.example.test/plugin.mjs'),
  ).rejects.toThrow('current page origin')
  expect(loadLocalPlugin).not.toHaveBeenCalled()
  await loadGenericLocalPlugin('./plugin.mjs')
  expect(loadLocalPlugin).toHaveBeenCalledWith(
    'https://app.example.test/editor/plugin.mjs',
    undefined,
  )
})

it('rejects local sources from an opaque window origin', async () => {
  vi.stubGlobal('origin', 'null')
  await expect(
    createPluginLoader().load({ path: './plugin/', type: 'local' }),
  ).rejects.toThrow('current page origin')
  expect(fetch).not.toHaveBeenCalled()
})

it('rejects a manifest redirect before importing any code', async () => {
  const response = Response.json(manifest)
  Object.defineProperty(response, 'redirected', { value: true })
  vi.mocked(fetch).mockResolvedValue(response)
  await expect(
    createPluginLoader().load({ path: './plugin/', type: 'local' }),
  ).rejects.toThrow('redirects')
  expect(loadLocalPlugin).not.toHaveBeenCalled()
})

it('uses the URL policy for explicitly authorized remote plugins', async () => {
  const source = {
    type: 'url' as const,
    url: 'https://cdn.example.test/plugin/',
  }
  const allowLoad = vi.fn(() => true)
  await createPluginLoader({ security: { allowLoad } }).load(source)
  expect(allowLoad).toHaveBeenCalledWith(source)
  expect(loadUrlPlugin).toHaveBeenCalledWith(
    'https://cdn.example.test/plugin/index.mjs',
    expect.anything(),
  )
})
