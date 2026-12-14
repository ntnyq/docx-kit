/**
 * Style compiler — maps `DocxStyleRule` (CSS-like) → `docx` constructor options.
 *
 * Each exported function converts one aspect of a style rule into the shape
 * expected by the underlying `docx` library.
 *
 * @module compiler/compileStyle
 */

import {
  AlignmentType,
  BorderStyle,
  LineRuleType,
  ShadingType,
  UnderlineType,
  VerticalAlign,
  WidthType,
} from 'docx'
import { normalizeHexColor } from '../utils/color'
import { parseShorthandTwip, toPtEighth, toPtHalf, toTwip } from './units'
import type {
  CellStyleRule,
  DocxStyleRule,
  ParagraphStyleRule,
  TextStyleRule,
} from '@docxkit/types'

// ---------- Text / Run ----------

/**
 * Compile all border properties from a `DocxStyleRule`.
 *
 * Returns `undefined` if no borders are specified.
 *
 * @param style - The resolved style rule
 * @returns Border options for `docx` or `undefined`
 *
 * @example
 * ```ts
 * compileBorder({ border: { style: 'single', color: '#333', width: '1pt' } })
 * // => { top: {...}, right: {...}, bottom: {...}, left: {...} }
 * ```
 */
export function compileBorder(style: CellStyleRule | ParagraphStyleRule) {
  const b = style.border
  const bt = style.borderTop ?? b
  const br = style.borderRight ?? b
  const bb = style.borderBottom ?? b
  const bl = style.borderLeft ?? b

  if (!bt && !br && !bb && !bl) {
    return undefined
  }

  return {
    bottom: bb ? compileBorderRule(bb!) : undefined,
    left: bl ? compileBorderRule(bl!) : undefined,
    right: br ? compileBorderRule(br!) : undefined,
    top: bt ? compileBorderRule(bt!) : undefined,
  }
}

// ---------- Border ----------

/**
 * Compile a single border side into `docx` border options.
 *
 * @param rule - Stroke style, color and width for one edge.
 * @returns Word border options with width in eighths of a point.
 *
 * @example
 *
 * ```typescript
 * console.log(compileBorderRule({ width: '1pt' }).size) // 8
 * ```
 */
export function compileBorderRule(rule: NonNullable<DocxStyleRule['border']>) {
  return {
    color: normalizeHexColor(rule.color),
    size: rule.width == null ? 1 : toPtEighth(rule.width),
    style: compileBorderStyle(rule.style),
  }
}

// ---------- Cell ----------

/**
 * Compile a `DocxStyleRule` into `docx` table cell options
 * (vertical alignment, margins, shading).
 *
 * Applies sensible default cell padding (7 pt left/right, 4 pt top/bottom)
 * when no margins are explicitly set.
 *
 * @param style - The resolved style rule
 * @returns Options object suitable for `new TableCell(...)`
 *
 * @example
 * ```ts
 * compileCellStyle({ verticalAlign: 'middle', backgroundColor: '#f0f0f0' })
 * // => { verticalAlign: VerticalAlign.CENTER, shading: { fill: 'f0f0f0', ... } }
 * ```
 */
export function compileCellStyle(style: CellStyleRule) {
  const shorthand =
    style.margin == null ? undefined : parseShorthandTwip(style.margin)

  // Default cell padding: 7 pt left/right and 4 pt top/bottom.
  // These are overridden when any margin value is explicitly provided.
  const bottom = toTwip(style.marginBottom) ?? shorthand?.bottom
  const left = toTwip(style.marginLeft) ?? shorthand?.left
  const right = toTwip(style.marginRight) ?? shorthand?.right
  const top = toTwip(style.marginTop) ?? shorthand?.top

  const hasAnyMargin =
    bottom != null || left != null || right != null || top != null

  return {
    borders: compileBorder(style),
    verticalAlign: compileVerticalAlign(style.verticalAlign),
    margins: hasAnyMargin
      ? {
          bottom: bottom ?? 0,
          left: left ?? 0,
          right: right ?? 0,
          top: top ?? 0,
        }
      : {
          bottom: 80,
          left: 140,
          right: 140,
          top: 80,
        },
    shading:
      style.backgroundColor == null
        ? undefined
        : {
            fill: normalizeHexColor(style.backgroundColor),
            type: ShadingType.CLEAR,
          },
  }
}

// ---------- Border ----------

/**
 * Compile a column width value.
 *
 * If the value is a percentage string (e.g. `"30%"`), returns
 * a percentage width config. Otherwise returns `undefined`.
 *
 * @param width - Column width value
 * @returns Width config or `undefined`
 *
 * @example
 * ```ts
 * compileColumnWidth('25%')
 * // => { size: 25, type: WidthType.PERCENTAGE }
 * ```
 */
export function compileColumnWidth(width: unknown) {
  if (typeof width === 'string' && width.endsWith('%')) {
    return {
      size: Number(width.slice(0, -1)),
      type: WidthType.PERCENTAGE,
    }
  }
  if (typeof width === 'number' || typeof width === 'string') {
    return {
      size: toTwip(width) ?? 0,
      type: WidthType.DXA,
    }
  }
  return undefined
}

/**
 * Compile paragraph-level borders (separate from cell borders).
 *
 * @param style - Paragraph style containing border declarations
 * @returns Paragraph border options, or an empty object if no borders are configured
 *
 * @example
 *
 * ```typescript
 * const options = compileParagraphBorder({ borderBottom: { width: 1 } }) // Bottom rule
 * ```
 */
export function compileParagraphBorder(style: ParagraphStyleRule) {
  const borders = compileBorder(style)
  if (!borders) {
    return {}
  }
  return {
    border: borders,
  }
}

// ---------- Column width ----------

/**
 * Compile a `DocxStyleRule` into `docx` paragraph-level options
 * (alignment, indent, spacing).
 *
 * @param style - The resolved style rule
 * @returns Options object suitable for `new Paragraph(...)`
 *
 * @example
 * ```ts
 * compileParagraphStyle({ textAlign: 'center', marginTop: '10pt' })
 * // => { alignment: AlignmentType.CENTER, spacing: { before: 200, ... } }
 * ```
 */
export function compileParagraphStyle(style: ParagraphStyleRule) {
  const spacing = resolveSpacing(style)
  const indent = resolveIndent(style)

  return {
    alignment: compileAlignment(style.textAlign),
    shading:
      style.backgroundColor === undefined
        ? undefined
        : {
            fill: normalizeHexColor(style.backgroundColor),
            type: ShadingType.CLEAR,
          },
    ...compileParagraphBorder(style),
    indent,
    keepLines: style.keepLines,
    keepNext: style.keepNext,
    outlineLevel: style.outlineLevel,
    pageBreakBefore: style.pageBreakBefore,
    spacing,
    widowControl: style.widowControl,
    tabStops: style.tabStops?.map(tabStop => ({
      leader: tabStop.leader,
      position: toTwip(tabStop.position)!,
      type: tabStop.type,
    })),
  }
}

// ---------- Helpers ----------

/**
 * Compile a `DocxStyleRule` into `docx` run-level options
 * (font, color, size, bold, italic, underline, etc.).
 *
 * Also merges any passthrough properties from `style.docx`.
 *
 * @param style - The resolved style rule
 * @returns Options object suitable for `new TextRun(...)`
 *
 * @example
 * ```ts
 * compileTextStyle({ fontSize: 14, fontWeight: 'bold', color: '#ff0000' })
 * // => { size: 28, bold: true, color: 'ff0000' }
 * ```
 */
export function compileTextStyle(style: TextStyleRule) {
  const result: Record<string, unknown> = {
    allCaps: style.allCaps,
    color: normalizeHexColor(style.color),
    doubleStrike: style.doubleStrike,
    emboss: style.emboss,
    highlight: compileHighlight(style.highlight),
    imprint: style.imprint,
    rightToLeft: style.rightToLeft,
    size: toPtHalf(style.fontSize),
    smallCaps: style.smallCaps,
    strike: style.strike,
    subScript: style.subScript,
    superScript: style.superScript,
    bold:
      style.bold
      ?? (style.fontWeight == null
        ? undefined
        : style.fontWeight === 'bold' || Number(style.fontWeight) >= 600),
    characterSpacing:
      style.letterSpacing == null
        ? style.characterSpacing
        : toTwip(style.letterSpacing),
    font: style.fontFamilyEastAsia
      ? {
          ascii: normalizeFontFamily(style.fontFamily),
          cs: normalizeFontFamily(style.fontFamily),
          eastAsia: normalizeFontFamily(style.fontFamilyEastAsia),
          hAnsi: normalizeFontFamily(style.fontFamily),
        }
      : normalizeFontFamily(style.fontFamily),
    italics:
      style.italic
      ?? (style.fontStyle == null ? undefined : style.fontStyle === 'italic'),
    shading:
      style.backgroundColor == null
        ? undefined
        : {
            fill: normalizeHexColor(style.backgroundColor),
            type: ShadingType.CLEAR,
          },
    underline:
      style.underline === 'double'
        ? { type: UnderlineType.DOUBLE }
        : style.underline
          ? { type: UnderlineType.SINGLE }
          : style.underline === false
            ? { type: UnderlineType.NONE }
            : undefined,
  }

  // Merge docx escape hatch
  if (style.docx) {
    Object.assign(result, style.docx)
  }

  return result
}

/**
 * Map the CSS-like text-align value to a `docx` `AlignmentType`.
 */
function compileAlignment(value: DocxStyleRule['textAlign']) {
  if (value === 'center') {
    return AlignmentType.CENTER
  }
  if (value === 'right') {
    return AlignmentType.RIGHT
  }
  if (value === 'justify') {
    return AlignmentType.JUSTIFIED
  }
  return AlignmentType.LEFT
}

/**
 * Map a CSS-like border-style string to a `docx` `BorderStyle` enum value.
 */
function compileBorderStyle(style?: import('@docxkit/types').BorderStyle) {
  if (style === 'dashed') {
    return BorderStyle.DASHED
  }
  if (style === 'dotted') {
    return BorderStyle.DOTTED
  }
  if (style === 'double') {
    return BorderStyle.DOUBLE
  }
  if (style === 'none') {
    return BorderStyle.NONE
  }
  return BorderStyle.SINGLE
}

/**
 * Map a highlight color name to `docx` `HighlightColor`.
 */
function compileHighlight(color?: import('@docxkit/types').HighlightColor) {
  // The public colors already match docx's enum values, not its enum keys.
  return color
}

/**
 * Convert line-height multiplier to twips. 1 → 240 (single-spacing).
 *
 * @param value - Line-height multiplier or explicit unit value
 * @returns Line spacing in twips, or `undefined` when the value is absent
 */
function compileLineHeight(value: DocxStyleRule['lineHeight']) {
  if (typeof value === 'number') {
    return Math.round(value * 240)
  }
  return toTwip(value)
}

/**
 * Map the CSS-like vertical-align to a `docx` `VerticalAlign` enum value.
 */
function compileVerticalAlign(value: DocxStyleRule['verticalAlign']) {
  if (value === 'middle') {
    return VerticalAlign.CENTER
  }
  if (value === 'bottom') {
    return VerticalAlign.BOTTOM
  }
  return VerticalAlign.TOP
}

/**
 * Word accepts one family per script, not a CSS fallback list. Preserve quoted
 * family names (including commas) while selecting the first family in a stack.
 */
function normalizeFontFamily(value: string | undefined): string | undefined {
  const match = value?.match(/^\s*(?:"([^"]+)"|'([^']+)'|([^,]+))/)
  return (match?.[1] ?? match?.[2] ?? match?.[3])?.trim() || undefined
}

/**
 * Resolve paragraph indent from a `DocxStyleRule`.
 *
 * Handles margin shorthand, explicit left/right margin, and text-indent.
 */
function resolveIndent(style: DocxStyleRule) {
  const shorthand =
    style.margin == null ? undefined : parseShorthandTwip(style.margin)

  const left = toTwip(style.marginLeft) ?? shorthand?.left
  const right = toTwip(style.marginRight) ?? shorthand?.right
  const firstLine = toTwip(style.textIndent)

  if (left == null && right == null && firstLine == null) {
    return undefined
  }
  return {
    firstLine,
    left,
    right,
  }
}

/**
 * Resolve paragraph spacing from a `DocxStyleRule`.
 *
 * Handles margin shorthand for top/bottom spacing and line height.
 */
function resolveSpacing(style: DocxStyleRule) {
  const shorthand =
    style.margin == null ? undefined : parseShorthandTwip(style.margin)

  const before = toTwip(style.marginTop) ?? shorthand?.top
  const after = toTwip(style.marginBottom) ?? shorthand?.bottom
  const line = compileLineHeight(style.lineHeight)

  if (before == null && after == null && line == null) {
    return undefined
  }
  return {
    after,
    before,
    line,
    lineRule:
      line == null
        ? undefined
        : typeof style.lineHeight === 'number'
          ? LineRuleType.AUTO
          : LineRuleType.EXACT,
  }
}
