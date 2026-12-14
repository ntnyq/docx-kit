import {
  copyFileSync,
  mkdirSync,
  mkdtempSync,
  readdirSync,
  renameSync,
  rmSync,
  writeFileSync,
} from 'node:fs'
import { basename, join } from 'node:path'

interface VisualRun {
  artifactRoot: string
  baselineRoot: string
  currentPages: string[]
  errors: string[]
  fixtures: { expectedPages: number; name: string }[]
  libreOffice: string
  renderer: string
  updateBaselines: boolean
}

/** Record the outcome before touching any existing baselines. */
export function finishVisualRun({
  artifactRoot,
  baselineRoot,
  currentPages,
  errors,
  fixtures,
  libreOffice,
  renderer,
  updateBaselines,
}: VisualRun) {
  const names = new Set(currentPages.map(path => basename(path)))
  const expected = fixtures.reduce((sum, item) => sum + item.expectedPages, 0)
  if (
    expected <= 0
    || expected !== names.size
    || expected !== currentPages.length
  ) {
    errors.push(
      `Expected ${expected} visual pages, received ${names.size} distinct pages`,
    )
  }

  const report = {
    errors,
    fixtureCount: fixtures.length,
    libreOffice,
    pageCount: currentPages.length,
    renderer,
    updateBaselines,
  }
  function writeReport() {
    writeFileSync(
      join(artifactRoot, 'report.json'),
      `${JSON.stringify(report, null, 2)}\n`,
    )
  }
  writeReport()
  if (!updateBaselines || errors.length > 0) {
    return
  }

  try {
    replacePages(baselineRoot, currentPages)
  } catch (error) {
    errors.push(`Baseline update failed: ${String(error)}`)
    writeReport()
  }
}

function replacePages(baselineRoot: string, currentPages: string[]) {
  mkdirSync(baselineRoot, { recursive: true })
  const originals = readdirSync(baselineRoot, { withFileTypes: true }).filter(
    entry => entry.name.endsWith('.png'),
  )
  for (const entry of originals) {
    if (!entry.isFile()) {
      throw new Error(`Expected a regular baseline file: ${entry.name}`)
    }
  }

  const staging = mkdtempSync(join(baselineRoot, '.update-'))
  const backup = join(staging, 'previous')
  const moved: string[] = []
  const published: string[] = []
  let keepBackup = false
  try {
    mkdirSync(backup)
    for (const path of currentPages) {
      copyFileSync(path, join(staging, basename(path)))
    }
    // Keep stale pages too until the entire new set has been published.
    for (const { name } of originals) {
      renameSync(join(baselineRoot, name), join(backup, name))
      moved.push(name)
    }
    for (const path of currentPages) {
      const name = basename(path)
      renameSync(join(staging, name), join(baselineRoot, name))
      published.push(name)
    }
  } catch (error) {
    // Preserve the backup for manual recovery if rollback itself fails.
    try {
      for (const name of published) {
        rmSync(join(baselineRoot, name))
      }
      for (const name of moved) {
        renameSync(join(backup, name), join(baselineRoot, name))
      }
    } catch (rollbackError) {
      keepBackup = true
      throw new AggregateError(
        [error, rollbackError],
        `Rollback failed. Remaining original pages are in ${backup}`,
        { cause: rollbackError },
      )
    }
    throw error
  } finally {
    if (!keepBackup) {
      rmSync(staging, { force: true, recursive: true })
    }
  }
}
