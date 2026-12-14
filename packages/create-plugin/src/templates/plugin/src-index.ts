/**
 * Plugin source template — generates the main `src/index.ts` file.
 *
 * @module templates/plugin/src-index
 */

import { toIdentifier, toPascalCase } from './naming'

/**
 * Render the plugin source entry file.
 *
 * @param pluginName - The plugin name (e.g. `chart`)
 * @returns TypeScript source for the plugin entry.
 *
 * @example
 *
 * ```typescript
 * const source = renderPluginSource('sales-chart')
 * ```
 */
export function renderPluginSource(pluginName: string): string {
  const identifier = toIdentifier(pluginName)
  const typeName = toPascalCase(pluginName)
  return `import { Paragraph } from 'docx'
import { createPluginStyle, definePlugin } from 'docx-kit'

export interface ${typeName}Options {
  text: string
}

export function ${identifier}Plugin() {
  return definePlugin<'${pluginName}', ${typeName}Options>({
    name: '${pluginName}',
    render(options, context) {
      const styles = createPluginStyle(context.style)

      // TODO: implement plugin rendering
      return new Paragraph(styles.paragraph({ text: options.text }))
    },
  })
}

// The loader uses the default factory; consumers can also import it by name.
export default ${identifier}Plugin
`
}
