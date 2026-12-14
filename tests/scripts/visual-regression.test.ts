import {
  mkdirSync,
  mkdtempSync,
  readdirSync,
  readFileSync,
  renameSync,
  rmSync,
  writeFileSync,
} from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { beforeEach, expect, it, vi } from 'vitest'
import { finishVisualRun } from '../../scripts/visual-regression/finishVisualRun'

vi.mock(import('node:fs'), async importOriginal => {
  const fs = await importOriginal()
  return {
    ...fs,
    renameSync: vi.fn(fs.renameSync),
  }
})

let directory: string
let baselineRoot: string
let page: string

beforeEach(() => {
  directory = mkdtempSync(join(tmpdir(), 'docx-kit-visual-'))
  baselineRoot = join(directory, 'baselines')
  mkdirSync(baselineRoot)
  writeFileSync(join(baselineRoot, 'fixture-1.png'), 'original')
  writeFileSync(join(baselineRoot, 'stale.png'), 'original stale')
  page = join(directory, 'fixture-1.png')
  writeFileSync(page, 'new')
  return () => rmSync(directory, { force: true, recursive: true })
})

function baselines() {
  return readdirSync(baselineRoot)
    .sort()
    .map(name => [name, readFileSync(join(baselineRoot, name))])
}

function run(
  errors: string[],
  expectedPages = 1,
  updateBaselines = true,
  pages = [page],
) {
  finishVisualRun({
    artifactRoot: directory,
    baselineRoot,
    currentPages: expectedPages ? pages : [],
    errors,
    fixtures: expectedPages ? [{ expectedPages, name: 'fixture' }] : [],
    libreOffice: 'test',
    renderer: 'test',
    updateBaselines,
  })
  return JSON.parse(readFileSync(join(directory, 'report.json'), 'utf8'))
}

it.each([
  { errors: ['fixture did not produce a PDF'], expected: 1 },
  { errors: ['fixture-1.png appears blank'], expected: 1 },
  { errors: [], expected: 2 },
  { errors: [], expected: 0 },
])('preserves all existing baselines on failure %j', ({ errors, expected }) => {
  const original = baselines()
  expect(run(errors, expected).errors.length).toBeGreaterThan(0)
  expect(baselines()).toEqual(original)
})

it('reports a successful comparison without changing baselines', () => {
  const original = baselines()
  expect(run([], 1, false).errors).toEqual([])
  expect(baselines()).toEqual(original)
})

it('keeps unrelated files and replaces all pages on success', () => {
  const notes = join(baselineRoot, 'review.md')
  writeFileSync(notes, 'notes')
  expect(run([]).errors).toEqual([])
  expect(readFileSync(notes, 'utf8')).toBe('notes')
  expect(readdirSync(baselineRoot).sort()).toEqual([
    'fixture-1.png',
    'review.md',
  ])
  expect(readFileSync(join(baselineRoot, 'fixture-1.png'))).toEqual(
    readFileSync(page),
  )
})

it('reports a conflicting directory without changing any page', () => {
  mkdirSync(join(baselineRoot, 'fixture-2.png'))
  const report = run([])
  expect(report.errors).toEqual([expect.stringContaining('fixture-2.png')])
  expect(readFileSync(join(baselineRoot, 'fixture-1.png'), 'utf8')).toBe(
    'original',
  )
})

it('rolls back a failed second rename, including stale pages', async () => {
  const original = baselines()
  const second = join(directory, 'fixture-2.png')
  writeFileSync(second, 'second')
  const fs = await vi.importActual<typeof import('node:fs')>('node:fs')
  vi.mocked(renameSync).mockImplementation((from, to) => {
    if (to === join(baselineRoot, 'fixture-2.png')) {
      throw new Error('Page is locked')
    }
    fs.renameSync(from, to)
  })
  try {
    const report = run([], 2, true, [page, second])
    expect(report.errors).toEqual([expect.stringContaining('Page is locked')])
    expect(baselines()).toEqual(original)
  } finally {
    vi.mocked(renameSync).mockReset()
  }
})
