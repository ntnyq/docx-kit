/**
 * README template — generates a README.md for a plugin project.
 *
 * @module templates/plugin/readme-md
 */

import { toIdentifier } from './naming'

/**
 * Render a README.md for a docx-kit plugin.
 *
 * @param pluginName - npm package name (e.g. `docx-kit-plugin-chart`)
 * @param shortName - Plugin name without prefix (e.g. `chart`)
 * @param description - Plugin description
 * @param author - Author name
 * @param license - SPDX license selected for the package
 * @returns Markdown for the generated README.
 *
 * @example
 *
 * ```typescript
 * const readme = renderReadme('docx-kit-plugin-chart', 'chart')
 * ```
 */
export function renderReadme(
  pluginName: string,
  shortName: string,
  description: string = 'A docx-kit plugin',
  author: string = '',
  license: string = 'MIT',
): string {
  const identifier = toIdentifier(shortName)
  return `# ${pluginName}

${description}

## Install

\`\`\`bash
npm install ${pluginName}
\`\`\`

## Usage

\`\`\`ts
import { createDocx } from 'docx-kit'
import { ${identifier}Plugin } from '${pluginName}'

const doc = createDocx()
  .use(${identifier}Plugin())
  .plugin('${shortName}', { text: 'Hello' })

const bytes = await doc.toUint8Array()
\`\`\`

## Plugin Manifest

This plugin declares a \`docx-kit.plugin.json\` manifest for compatibility
checking and metadata. See the [Plugin Authoring Guide](https://github.com/ntnyq/docx-kit/blob/main/docs/ecosystem/creating-plugins.md)
for details.

## License

${license}${author ? ` — ${author}` : ''}
`
}
