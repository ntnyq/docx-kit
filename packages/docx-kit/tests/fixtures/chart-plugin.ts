import { Paragraph, TextRun } from 'docx'
import { createPluginStyle, definePlugin } from 'docx-kit'

/**
 * Options accepted by the external chart plugin fixture.
 */
export interface ChartOptions {
  /**
   * Numeric series rendered by the fixture.
   */
  data: number[]
  /**
   * Chart heading displayed with the formatted values.
   */
  title: string
  /**
   * Chart category included in the fixture output.
   */
  type: 'bar' | 'line' | 'pie'
}

/**
 * Create a test plugin whose formatter is initialized during setup.
 */
export function chartPlugin() {
  let formatter: Intl.NumberFormat
  return definePlugin<'chart', ChartOptions>({
    name: 'chart',
    render(options, context) {
      const styles = createPluginStyle(context.style)
      const values = options.data.map(value => formatter.format(value))
      return new Paragraph(
        styles.paragraph({
          children: [
            new TextRun(styles.text({ bold: true, text: options.title })),
            new TextRun(
              styles.text({ text: ` (${options.type}) ${values.join(', ')}` }),
            ),
          ],
        }),
      )
    },
    setup() {
      formatter = new Intl.NumberFormat('en-US')
    },
  })
}

export default chartPlugin
