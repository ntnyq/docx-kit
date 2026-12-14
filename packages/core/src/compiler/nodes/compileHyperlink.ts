/**
 * Compile a hyperlink node into an `ExternalHyperlink` containing `TextRun`s.
 *
 * @module compiler/nodes/compileHyperlink
 */

import { ExternalHyperlink, InternalHyperlink, Paragraph, TextRun } from 'docx'
import { resolveStyle } from '../../style/normalizeStyle'
import { compileParagraphStyle, compileTextStyle } from '../compileStyle'
import type {
  DocxKitConfig,
  DocxStyleRule,
  HyperlinkNode,
  StyleSheet,
} from '@docxkit/types'

/**
 * Wrap the compiled link in a paragraph for block-level placement.
 *
 * @template TStyles - Named styles available to this document.
 * @param node - Link destination and visible text runs.
 * @param config - Document defaults, stylesheet and theme used for formatting.
 * @returns A paragraph containing an internal or external link.
 *
 * @example
 *
 * ```typescript
 * const link = compileHyperlink({ type: 'hyperlink', anchor: 'intro', children: ['Intro'] }, {})
 * ```
 */
export function compileHyperlink<TStyles extends StyleSheet>(
  node: HyperlinkNode<TStyles>,
  config: DocxKitConfig<TStyles>,
) {
  const style = resolveStyle({
    base: [config.defaults?.text, config.defaults?.paragraph],
    className: node.className,
    inline: node.style,
    styles: config.styles,
    theme: config.theme,
  })
  return new Paragraph({
    ...compileParagraphStyle(style),
    children: [compileInlineHyperlink(node, config, style)],
  })
}

/**
 * Compile a hyperlink for use inside another paragraph-like container.
 *
 * @template TStyles - The document's stylesheet type
 * @param node - External or internal hyperlink node
 * @param config - Document configuration providing default styles, classes, and theme tokens
 * @param baseStyle - Optional inherited text style
 * @returns An internal or external hyperlink containing styled text runs
 * @throws {DocxKitError} If a referenced style class is missing or has circular inheritance
 *
 * @example
 *
 * ```typescript
 * const link = compileInlineHyperlink({ type: 'hyperlink', url: 'https://example.com', children: ['Site'] }, {})
 * ```
 */
export function compileInlineHyperlink<TStyles extends StyleSheet>(
  node: HyperlinkNode<TStyles>,
  config: DocxKitConfig<TStyles>,
  baseStyle?: DocxStyleRule,
) {
  const style = resolveStyle({
    base: [config.defaults?.text, baseStyle],
    className: node.className,
    inline: node.style,
    styles: config.styles,
    theme: config.theme,
  })

  const children = node.children.map(child => {
    if (typeof child === 'string') {
      return new TextRun({ text: child, ...compileTextStyle(style) })
    }
    return new TextRun({
      text: child.text,
      ...compileTextStyle(
        resolveStyle({
          base: style,
          className: child.className,
          inline: child.style,
          styles: config.styles,
          theme: config.theme,
        }),
      ),
    })
  })

  if (node.anchor) {
    return new InternalHyperlink({
      anchor: node.anchor,
      children,
    })
  }

  return new ExternalHyperlink({
    children,
    link: node.url ?? '',
  })
}
