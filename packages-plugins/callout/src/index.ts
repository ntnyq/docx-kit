/**
 * Callout plugin — colored info / warning / success / danger boxes.
 *
 * Renders a padded single-cell table with a prominent left border, a tinted
 * background, an optional bold title, and body text.
 *
 * @module plugins/callout
 *
 * @example
 * ```ts
 * import { createDocx, calloutPlugin } from 'docx-kit/node'
 *
 * await createDocx()
 *   .use(calloutPlugin())
 *   .plugin('callout', {
 *     type: 'warning',
 *     title: '注意',
 *     content: '此操作不可撤销，请确认后再提交。',
 *   })
 *   .save('callout.docx')
 * ```
 */

import {
  createPluginStyle,
  definePlugin,
  normalizeHexColor,
} from '@docxkit/core'
import {
  AlignmentType,
  BorderStyle,
  Paragraph,
  ShadingType,
  Table,
  TableCell,
  TableRow,
  TextRun,
  WidthType,
} from 'docx'

import type {
  CellStyleRule,
  ParagraphStyleRule,
  TextStyleRule,
} from '@docxkit/core'

/**
 * Defaults shared by all calls using this plugin instance.
 */
export interface CalloutConfig {
  /**
   * Default styles, overridden by invocation styles.
   */
  styles?: CalloutStyles
}

/**
 * Independently configurable Callout parts.
 */
export interface CalloutStyles {
  /**
   * Container shading, borders and padding.
   */
  cell?: Omit<CellStyleRule, 'height'>
  /**
   * Body run typography.
   */
  content?: TextStyleRule
  /**
   * Shared paragraph alignment, spacing and flow.
   */
  paragraph?: ParagraphStyleRule
  /**
   * Title run typography.
   */
  title?: TextStyleRule
}

/**
 * Default callout fill and border colors by message severity.
 */
const CALLOUT_PRESETS = {
  /**
   * Error or critical notice.
   */
  danger: {
    bg: 'FCE4D6',
    border: 'B91C1C',
  },
  /**
   * General information.
   */
  info: {
    bg: 'D6E4F0',
    border: '4472C4',
  },
  /**
   * Successful outcome.
   */
  success: {
    bg: 'E2F0D9',
    border: '2E7D32',
  },
  /**
   * Warning or precaution.
   */
  warning: {
    bg: 'FFF2CC',
    border: '9A6700',
  },
} as const

/**
 * Options for the Callout plugin.
 */
export interface CalloutOptions {
  /**
   * Body text of the callout.
   */
  content: string
  /**
   * Callout style — controls color and tone.
   */
  type: 'danger' | 'info' | 'success' | 'warning'
  /**
   * Per-part styles for this invocation.
   */
  styles?: CalloutStyles
  /**
   * Optional bold title line placed before the content.
   */
  title?: string
}

/**
 * Create a Callout plugin instance.
 *
 * @param pluginConfig - Default part styles shared by this plugin instance.
 * @returns A configured DocxPlugin for `'callout'`
 *
 * @example
 * ```ts
 * import { createDocx, calloutPlugin } from 'docx-kit'
 *
 * const doc = createDocx()
 *   .use(calloutPlugin())
 *   .plugin('callout', { type: 'info', content: '系统将在今晚 22:00 升级。' })
 * ```
 */
export function calloutPlugin(pluginConfig: CalloutConfig = {}) {
  return definePlugin<'callout', CalloutOptions>({
    name: 'callout',
    render(options, context) {
      const { config } = context
      const partStyle = (part: keyof CalloutStyles) =>
        createPluginStyle(context.style, {
          defaults: [pluginConfig.styles?.[part]],
          overrides: [options.styles?.[part]],
          theme: config.theme,
        })
      const titleStyle = partStyle('title')
      const contentStyle = partStyle('content')
      const paragraphStyle = partStyle('paragraph')
      const cellStyle = partStyle('cell')
      const colors = config.theme?.colors
      const tone = normalizeHexColor(
        colors?.[options.type] ?? CALLOUT_PRESETS[options.type].border,
      )
      const preset = CALLOUT_PRESETS[options.type]
      const runs: TextRun[] = []

      if (options.title) {
        runs.push(
          new TextRun(
            titleStyle.text({ bold: true, color: tone, text: options.title }),
          ),
        )
      }

      runs.push(
        new TextRun(
          contentStyle.text({
            break: options.title ? 1 : undefined,
            text: options.content,
          }),
        ),
      )

      // Cell margins are supported by both Word and the DOM preview;
      // paragraph border spacing is ignored by docx-preview.
      const noBorder = { color: tone, size: 0, style: BorderStyle.NONE }
      return new Table({
        width: { size: 100, type: WidthType.PERCENTAGE },
        borders: {
          bottom: noBorder,
          insideHorizontal: noBorder,
          insideVertical: noBorder,
          left: noBorder,
          right: noBorder,
          top: noBorder,
        },
        rows: [
          new TableRow({
            cantSplit: true,
            children: [
              new TableCell(
                cellStyle.cell({
                  margins: { bottom: 140, left: 180, right: 180, top: 140 },
                  borders: {
                    bottom: noBorder,
                    left: { color: tone, size: 18, style: BorderStyle.SINGLE },
                    right: noBorder,
                    top: noBorder,
                  },
                  children: [
                    new Paragraph(
                      paragraphStyle.paragraph({
                        alignment: AlignmentType.LEFT,
                        children: runs,
                        indent: { firstLine: 0, left: 0, right: 0 },
                        keepLines: true,
                        spacing: { after: 0, before: 0, line: 336 },
                      }),
                    ),
                  ],
                  shading: {
                    fill: normalizeHexColor(colors?.surface) ?? preset.bg,
                    type: ShadingType.CLEAR,
                  },
                }),
              ),
            ],
          }),
        ],
      })
    },
  })
}
