/**
 * Scaffold command — creates a new docx-kit plugin project directory.
 *
 * @module commands/create-plugin
 */

import fs from 'node:fs/promises'
import path from 'node:path'
import process from 'node:process'
import prompts from 'prompts'
import {
  renderEslintConfig,
  renderManifest,
  renderPackageJson,
  renderPluginSource,
  renderPluginTest,
  renderReadme,
  renderTsconfigJson,
  renderTsdownConfig,
} from '../templates/plugin/index'
import { DOCX_KIT_RANGE } from '../version'

/**
 * Resolved scaffold options.
 */
interface ScaffoldOptions {
  /**
   * Author credited in the package metadata and README.
   */
  author: string
  /**
   * Summary used in the manifest and generated package documentation.
   */
  description: string
  /**
   * Project directory resolved against the current working directory.
   */
  directory: string
  /**
   * License identifier written to the package metadata.
   */
  license: string
  /**
   * Full npm package name, including any scope.
   */
  pluginName: string
  /**
   * Unscoped plugin identifier used in the generated source and tests.
   */
  shortName: string
  /**
   * Initial package and manifest version.
   */
  version: string
}

/**
 * Run the scaffold command.
 *
 * Creates a new plugin project directory with all necessary
 * files: manifest, source, test, package.json, tsconfig, and README.
 *
 * @param nameArg - Optional plugin name from CLI argument
 *
 * @example
 *
 * ```typescript
 * await createPlugin('docx-kit-plugin-chart') // Start the interactive scaffold
 * ```
 */
export async function createPlugin(nameArg?: string) {
  const options = await promptOptions(nameArg)

  if (!options) {
    console.log('Scaffold cancelled.')
    return
  }

  const targetDir = path.resolve(process.cwd(), options.directory)

  // Claim the project directory atomically before writing any files. Recursive
  // creation is only for parents, including the scope of scoped package names.
  await fs.mkdir(path.dirname(targetDir), { recursive: true })
  try {
    await fs.mkdir(targetDir)
  } catch (error) {
    if (error instanceof Error && 'code' in error && error.code === 'EEXIST') {
      console.error(
        `Directory "${options.directory}" already exists. Choose a different name.`,
      )
      return
    }
    throw error
  }

  console.log(`Creating plugin project: ${options.pluginName}`)
  console.log(`  Directory: ${targetDir}`)

  await writeScaffold(targetDir, options)

  console.log('')
  console.log('  Plugin project created successfully!')
  console.log('')
  console.log('  Next steps:')
  console.log(`    cd ${options.directory}`)
  console.log('    pnpm install')
  console.log('    pnpm run test')
  console.log('')
  console.log('  Happy plugin development!')
}

/**
 * Extract the short plugin name from a package name.
 *
 * Removes `docx-kit-plugin-` prefix if present.
 */
function deriveShortName(packageName: string): string {
  const unscopedName = packageName.split('/').at(-1) ?? packageName
  const prefix = 'docx-kit-plugin-'
  if (unscopedName.startsWith(prefix)) {
    return unscopedName.slice(prefix.length)
  }
  return unscopedName
}

/**
 * Interactive prompts for scaffold options.
 *
 * @param initialName - Optional name from CLI argument
 */
async function promptOptions(
  initialName?: string,
): Promise<ScaffoldOptions | null> {
  const namePrompt = initialName ?? 'my-plugin'
  let isCancelled = false

  const result = await prompts(
    [
      {
        initial: namePrompt,
        message: 'Plugin package name:',
        name: 'pluginName',
        type: 'text',
      },
      {
        initial: 'A docx-kit plugin',
        message: 'Description:',
        name: 'description',
        type: 'text',
      },
      {
        message: 'Author:',
        name: 'author',
        type: 'text',
      },
      {
        initial: 'MIT',
        message: 'License:',
        name: 'license',
        type: 'text',
      },
      {
        initial: '0.1.0',
        message: 'Initial version:',
        name: 'version',
        type: 'text',
      },
    ],
    {
      onCancel() {
        isCancelled = true
        return false
      },
    },
  )

  // Cancellation returns answers collected before the aborted question.
  if (isCancelled || !result || !result.pluginName) {
    return null
  }

  return {
    author: result.author ?? '',
    description: result.description ?? 'A docx-kit plugin',
    directory: result.pluginName,
    license: result.license ?? 'MIT',
    pluginName: result.pluginName,
    shortName: deriveShortName(result.pluginName),
    version: result.version ?? '0.1.0',
  }
}

/**
 * Write all scaffold files to the target directory.
 */
async function writeScaffold(targetDir: string, options: ScaffoldOptions) {
  const srcDir = path.join(targetDir, 'src')
  const testDir = path.join(targetDir, 'tests')

  await fs.mkdir(srcDir, { recursive: true })
  await fs.mkdir(testDir, { recursive: true })

  await fs.writeFile(
    path.join(targetDir, 'docx-kit.plugin.json'),
    renderManifest(
      options.pluginName,
      options.version,
      DOCX_KIT_RANGE,
      options.description,
    ),
  )

  await fs.writeFile(
    path.join(srcDir, 'index.ts'),
    renderPluginSource(options.shortName),
  )

  await fs.writeFile(
    path.join(testDir, 'index.test.ts'),
    renderPluginTest(options.shortName),
  )

  await fs.writeFile(
    path.join(targetDir, 'package.json'),
    renderPackageJson(
      options.pluginName,
      options.shortName,
      options.description,
      options.author,
      options.license,
      options.version,
    ),
  )

  await fs.writeFile(
    path.join(targetDir, 'tsconfig.json'),
    renderTsconfigJson(),
  )

  await fs.writeFile(
    path.join(targetDir, 'tsdown.config.ts'),
    renderTsdownConfig(),
  )

  await fs.writeFile(
    path.join(targetDir, 'eslint.config.mjs'),
    renderEslintConfig(),
  )

  await fs.writeFile(
    path.join(targetDir, 'README.md'),
    renderReadme(
      options.pluginName,
      options.shortName,
      options.description,
      options.author,
      options.license,
    ),
  )
}
