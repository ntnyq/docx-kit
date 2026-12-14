/**
 * Compile a heading node into a `docx` Paragraph with heading level.
 *
 * @module compiler/nodes/compileHeading
 */

import { HeadingLevel, Paragraph, TextRun } from 'docx'
import { resolveStyle } from '../../style/normalizeStyle'
import { compileParagraphStyle, compileTextStyle } from '../compileStyle'
import type { DocxKitConfig, HeadingNode, StyleSheet } from '@docxkit/types'

/**
 * Map heading level numbers to `docx` `HeadingLevel` enum values.
 */
export const HEADING_MAP = {
  /**
   * Word Heading 1 for an h1 node.
   */
  1: HeadingLevel.HEADING_1,
  /**
   * Word Heading 2 for an h2 node.
   */
  2: HeadingLevel.HEADING_2,
  /**
   * Word Heading 3 for an h3 node.
   */
  3: HeadingLevel.HEADING_3,
  /**
   * Word Heading 4 for an h4 node.
   */
  4: HeadingLevel.HEADING_4,
  /**
   * Word Heading 5 for an h5 node.
   */
  5: HeadingLevel.HEADING_5,
  /**
   * Word Heading 6 for an h6 node.
   */
  6: HeadingLevel.HEADING_6,
} as const

/**
 * Create a heading paragraph, falling back to the matching h1–h6 class when defined.
 *
 * @template TStyles - Named styles available to this document.
 * @param node - Heading text, level and optional style overrides.
 * @param config - Document defaults, stylesheet and theme used for formatting.
 * @returns A paragraph with the corresponding Word heading level.
 *
 * @example
 *
 * ```typescript
 * const title = compileHeading({ type: 'heading', level: 1, text: 'Title' }, {})
 * ```
 */
export function compileHeading<TStyles extends StyleSheet>(
  node: HeadingNode<TStyles>,
  config: DocxKitConfig<TStyles>,
) {
  const defaultClassName = `h${node.level}`
  const className =
    node.className
    ?? (config.styles?.[defaultClassName] ? defaultClassName : undefined)
  const style = resolveStyle({
    base: config.defaults?.text,
    className,
    inline: node.style,
    styles: config.styles,
    theme: config.theme,
  })

  const paragraphStyle = compileParagraphStyle(style)

  return new Paragraph({
    ...paragraphStyle,
    heading: HEADING_MAP[node.level],
    children: [
      new TextRun({
        text: node.text,
        ...compileTextStyle(style),
      }),
    ],
  })
}
