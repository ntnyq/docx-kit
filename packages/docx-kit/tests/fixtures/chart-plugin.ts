import { Paragraph, TextRun } from 'docx'
import { createPluginStyle, definePlugin } from 'docx-kit'

export interface ChartOptions {
  data: number[]
  title: string
  type: 'bar' | 'line' | 'pie'
}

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
