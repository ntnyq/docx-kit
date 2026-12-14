import {
  createPluginStyle,
  definePlugin,
  normalizeHexColor,
} from '@docxkit/core'
import { BorderStyle, Paragraph } from 'docx'

import type { ParagraphStyleRule } from '@docxkit/core'

/**
 * Map divider patterns to Word paragraph border styles.
 */
const DIVIDER_STYLES = {
  /**
   * Separated strokes.
   */
  dashed: BorderStyle.DASHED,
  /**
   * Row of dots.
   */
  dotted: BorderStyle.DOTTED,
  /**
   * Two parallel strokes.
   */
  double: BorderStyle.DOUBLE,
  /**
   * Single continuous stroke.
   */
  solid: BorderStyle.SINGLE,
} as const

/**
 * Defaults shared by all calls using this plugin instance.
 */
export interface DividerConfig {
  /**
   * Default styles, overridden by invocation styles.
   */
  styles?: DividerStyles
}

/**
 * Bottom border and spacing of an otherwise empty paragraph.
 */
export interface DividerOptions {
  /**
   * Divider stroke color.
   * @default "D9D9D9"
   */
  color?: string
  /**
   * Space following the divider in twips.
   * @default 200
   */
  spacingAfter?: number
  /**
   * Space preceding the divider in twips.
   * @default 200
   */
  spacingBefore?: number
  /**
   * Stroke pattern for the paragraph border.
   * @default "solid"
   */
  style?: keyof typeof DIVIDER_STYLES
  /**
   * Per-part styles for this invocation.
   */
  styles?: DividerStyles
}

/**
 * Independently configurable Divider parts.
 */
export interface DividerStyles {
  /**
   * Paragraph alignment, spacing and flow.
   */
  paragraph?: ParagraphStyleRule
}

/**
 * Create a plugin that draws a horizontal rule with a paragraph border.
 *
 * @param pluginConfig - Default part styles shared by this plugin instance.
 * @returns A plugin for the runtime name "divider".
 *
 * @example
 *
 * ```typescript
 * import { createDocx, dividerPlugin } from 'docx-kit'
 *
 * const doc = createDocx()
 *   .use(dividerPlugin())
 *   .plugin('divider', { style: 'dashed', color: '#456789' })
 * ```
 */
export function dividerPlugin(pluginConfig: DividerConfig = {}) {
  return definePlugin<'divider', DividerOptions>({
    name: 'divider',
    render(options, context) {
      const partStyle = (...parts: (keyof DividerStyles)[]) =>
        createPluginStyle(context.style, {
          defaults: parts.map(part => pluginConfig.styles?.[part]),
          overrides: parts.map(part => options.styles?.[part]),
          theme: context.config.theme,
        })
      const paragraphStyle = partStyle('paragraph')
      const color = normalizeHexColor(options.color ?? 'D9D9D9')
      const style = DIVIDER_STYLES[options.style ?? 'solid']

      return new Paragraph(
        paragraphStyle.paragraph({
          border: {
            bottom: {
              color,
              // A double border needs room for two strokes and their gap.
              size: options.style === 'double' ? 18 : 6,
              space: 1,
              style,
            },
          },
          spacing: {
            after: options.spacingAfter ?? 200,
            before: options.spacingBefore ?? 200,
          },
        }),
      )
    },
  })
}
