/**
 * Content node DSL types.
 *
 * Every piece of content is a **node**. Block nodes represent
 * top-level document sections (headings, paragraphs, tables, images,
 * page breaks, plugins). Inline nodes appear inside text flow.
 *
 * @module dsl/nodes
 */

import type { SectionConfig } from '../document.js'
import type { BorderRule, DocxStyleRule, StyleSheet } from '../style.js'
import type { AbsoluteLength, UnitValue } from '../utility.js'

/**
 * Common properties shared by all nodes.
 *
 * @template TStyles - The user's stylesheet type
 */
export interface BaseNode<TStyles extends StyleSheet = StyleSheet> {
  /**
   * CSS-like class name(s) referencing stylesheet entries.
   *
   * Can be a single string, an array, or a space-separated string.
   */
  className?: string | ClassName<TStyles> | ClassName<TStyles>[]
  /**
   * Optional unique identifier (for templating / references).
   */
  id?: string
  /**
   * Inline style override for this specific node.
   */
  style?: DocxStyleRule
}

/**
 * Union of all top-level content node types.
 *
 * @template TStyles - The user's stylesheet type
 */
export type BlockNode<TStyles extends StyleSheet = StyleSheet> =
  | BookmarkNode<TStyles>
  | BulletListNode<TStyles>
  | CheckboxNode<TStyles>
  | ColumnBreakNode
  | CommentNode<TStyles>
  | FootnoteNode<TStyles>
  | HeadingNode<TStyles>
  | HyperlinkNode<TStyles>
  | ImageNode<TStyles>
  | MathNode
  | NumberedListNode<TStyles>
  | PageBreakNode
  | ParagraphNode<TStyles>
  | PluginNode<string, unknown, TStyles>
  | RevisionNode<TStyles>
  | SectionBreakNode
  | TableNode<Record<string, unknown>, TStyles>
  | TextBoxNode<TStyles>
  | ThematicBreakNode<TStyles>

// ---- Utility types ----

/**
 * A named bookmark that can be targeted by an internal hyperlink.
 */
export interface BookmarkNode<
  TStyles extends StyleSheet = StyleSheet,
> extends BaseNode<TStyles> {
  /**
   * Text or styled text runs contained by the bookmark.
   */
  children: (string | TextNode<TStyles>)[]
  /**
   * Stable bookmark name.
   */
  name: string
  /**
   * Named range for links and references.
   */
  type: 'bookmark'
}

// ---- Block nodes ----

/**
 * A structured list item (for rich bullet/numbered items).
 *
 * @template TStyles - The user's stylesheet type
 */
export interface BulletItem<
  TStyles extends StyleSheet = StyleSheet,
> extends BaseNode<TStyles> {
  /**
   * Optional inline children override (instead of text).
   */
  children?: InlineNode<TStyles>[]
  /**
   * Per-item nested list level (0–8). Overrides the list-level default.
   */
  level?: number
  /**
   * Item text content, used when `children` is absent.
   */
  text?: string
}

/**
 * A bullet list node.
 *
 * Supports plain string items or structured items with children.
 *
 * @template TStyles - The user's stylesheet type
 */
export interface BulletListNode<
  TStyles extends StyleSheet = StyleSheet,
> extends BaseNode<TStyles> {
  /**
   * List items — strings or structured items.
   */
  items: (string | BulletItem<TStyles>)[]
  /**
   * Unordered list with a bullet marker.
   */
  type: 'bulletList'
  /**
   * Bullet character / style. Default: `'•'`.
   */
  bullet?: string
  /**
   * Zero-based nesting level, clamped to the range 0–8.
   * @default 0
   */
  level?: number
}

/**
 * A Word checkbox content control.
 */
export interface CheckboxNode<
  TStyles extends StyleSheet = StyleSheet,
> extends BaseNode<TStyles> {
  /**
   * Word checkbox control.
   */
  type: 'checkbox'
  /**
   * Accessible alias for the checkbox control.
   */
  alias?: string
  /**
   * Whether the checkbox is checked.
   */
  checked?: boolean
  /**
   * Checked-state glyph and font.
   */
  checkedState?: CheckboxSymbol
  /**
   * Optional label rendered after the checkbox.
   */
  label?: string
  /**
   * Unchecked-state glyph and font.
   */
  uncheckedState?: CheckboxSymbol
}

/**
 * Checkbox glyph customization.
 */
export interface CheckboxSymbol {
  /**
   * Font containing the glyph.
   */
  font?: string
  /**
   * Unicode code point expressed as a hexadecimal string.
   */
  value?: string
}

/**
 * Extract valid class name keys from a stylesheet type.
 *
 * @template TStyles - The user's stylesheet type
 */
export type ClassName<TStyles extends StyleSheet> = Extract<
  keyof TStyles,
  string
>

/**
 * A forced column break.
 */
export interface ColumnBreakNode {
  /**
   * Break advancing to the next column.
   */
  type: 'columnBreak'
}

/**
 * An annotated content range backed by a Word comment.
 */
export interface CommentNode<
  TStyles extends StyleSheet = StyleSheet,
> extends BaseNode<TStyles> {
  /**
   * Comment author.
   */
  author: string
  /**
   * Annotated inline content.
   */
  children: InlineNode<TStyles>[]
  /**
   * Comment body paragraphs or plain text.
   */
  comment: (string | ParagraphNode<TStyles>)[]
  /**
   * Annotated range with a separate comment body.
   */
  type: 'comment'
  /**
   * ISO-8601 creation timestamp.
   */
  date?: string
  /**
   * Author initials.
   */
  initials?: string
}

/**
 * A footnote reference and its document-level footnote content.
 */
export interface FootnoteNode<
  TStyles extends StyleSheet = StyleSheet,
> extends BaseNode<TStyles> {
  /**
   * Footnote body paragraphs or plain text.
   */
  content: (string | ParagraphNode<TStyles>)[]
  /**
   * Reference to a footnote body.
   */
  type: 'footnote'
}

// ---- Inline nodes ----

/**
 * A heading node (h1–h6).
 *
 * @template TStyles - The user's stylesheet type
 */
export interface HeadingNode<
  TStyles extends StyleSheet = StyleSheet,
> extends BaseNode<TStyles> {
  /**
   * Heading level (1 = largest, 6 = smallest).
   */
  level: 1 | 2 | 3 | 4 | 5 | 6
  /**
   * Heading text content.
   */
  text: string
  /**
   * Paragraph with a heading level.
   */
  type: 'heading'
}

/**
 * A hyperlink node (inline content that creates a clickable link).
 *
 * @template TStyles - The user's stylesheet type
 */
export interface HyperlinkNode<
  TStyles extends StyleSheet = StyleSheet,
> extends BaseNode<TStyles> {
  /**
   * Display text or inline children.
   */
  children: (string | TextNode<TStyles>)[]
  /**
   * Link to a bookmark or external address.
   */
  type: 'hyperlink'
  /**
   * Internal bookmark target (used instead of `url`).
   */
  anchor?: string
  /**
   * External link target URL.
   */
  url?: string
}

/**
 * An image node.
 *
 * Supports raw bytes, Blob, data URLs, and file paths via docx-kit/node or
 * the document's resolveImage adapter. Core/browser do not read files implicitly.
 *
 * @template TStyles - The user's stylesheet type
 */
export interface ImageNode<
  TStyles extends StyleSheet = StyleSheet,
> extends BaseNode<TStyles> {
  /**
   * Image bytes, blob, data URL, or an explicitly resolved file path.
   */
  data: string | ArrayBuffer | Blob | Uint8Array
  /**
   * Embedded image.
   */
  type: 'image'
  /**
   * Alt text for accessibility.
   */
  alt?: string
  /**
   * Display height.
   */
  height?: AbsoluteLength
  /**
   * Image format hint. Auto-detected if omitted.
   */
  imageType?: 'bmp' | 'gif' | 'jpeg' | 'jpg' | 'png'
  /**
   * Display width.
   */
  width?: AbsoluteLength
  /**
   * Floating layout configuration.
   *
   * - `true` enables default floating
   * - Object allows wrap mode and position offsets
   */
  floating?:
    | boolean
    | {
        /**
         * Text wrap mode.
         */
        wrap?: 'square' | 'tight' | 'topAndBottom'
        /**
         * Horizontal offset.
         */
        x?: AbsoluteLength
        /**
         * Vertical offset.
         */
        y?: AbsoluteLength
      }
}

/**
 * Union of inline content node types (appear inside paragraphs).
 *
 * @template TStyles - The user's stylesheet type
 */
export type InlineNode<TStyles extends StyleSheet = StyleSheet> =
  | BookmarkNode<TStyles>
  | CheckboxNode<TStyles>
  | CommentNode<TStyles>
  | FootnoteNode<TStyles>
  | HyperlinkNode<TStyles>
  | ImageNode<TStyles>
  | MathNode
  | RevisionNode<TStyles>
  | TextNode<TStyles>

/**
 * A recursive expression used by {@link MathNode}.
 */
export type MathExpression =
  | MathFractionExpression
  | MathFunctionExpression
  | MathIntegralExpression
  | MathRadicalExpression
  | MathScriptExpression
  | MathSumExpression
  | MathTextExpression

/**
 * A mathematical fraction.
 */
export interface MathFractionExpression {
  /**
   * Expressions below the fraction bar.
   */
  denominator: MathExpression[]
  /**
   * Expressions above the fraction bar.
   */
  numerator: MathExpression[]
  /**
   * Stacked numerator and denominator.
   */
  type: 'fraction'
}

/**
 * A named mathematical function.
 */
export interface MathFunctionExpression {
  /**
   * Expressions supplied to the function.
   */
  arguments: MathExpression[]
  /**
   * Expressions forming the function name.
   */
  name: MathExpression[]
  /**
   * Named function with arguments.
   */
  type: 'function'
}

/**
 * A mathematical integral.
 */
export interface MathIntegralExpression {
  /**
   * Integrand and any differential terms.
   */
  children: MathExpression[]
  /**
   * Integral with optional limits.
   */
  type: 'integral'
  /**
   * Lower integration limit.
   */
  subScript?: MathExpression[]
  /**
   * Upper integration limit.
   */
  superScript?: MathExpression[]
}

/**
 * An Office Math (OMML) expression.
 */
export interface MathNode {
  /**
   * Structured mathematical expression tree.
   */
  children: MathExpression[]
  /**
   * Office Math expression.
   */
  type: 'math'
}

/**
 * A mathematical radical with an optional degree.
 */
export interface MathRadicalExpression {
  /**
   * Radicand enclosed by the root symbol.
   */
  children: MathExpression[]
  /**
   * Root with an optional index.
   */
  type: 'radical'
  /**
   * Root index for a non-square root.
   */
  degree?: MathExpression[]
}

/**
 * Subscript, superscript, or combined script.
 */
export interface MathScriptExpression {
  /**
   * Base to which the scripts attach.
   */
  children: MathExpression[]
  /**
   * Base with optional subscript and superscript.
   */
  type: 'script'
  /**
   * Expressions below the baseline.
   */
  subScript?: MathExpression[]
  /**
   * Expressions above the baseline.
   */
  superScript?: MathExpression[]
}

/**
 * A mathematical sum.
 */
export interface MathSumExpression {
  /**
   * Summand following the sigma symbol.
   */
  children: MathExpression[]
  /**
   * Summation with optional limits.
   */
  type: 'sum'
  /**
   * Lower limit or initial index.
   */
  subScript?: MathExpression[]
  /**
   * Upper summation limit.
   */
  superScript?: MathExpression[]
}

/**
 * Plain text inside a mathematical expression.
 */
export interface MathTextExpression {
  /**
   * Literal characters in the math run.
   */
  text: string
  /**
   * Literal text run.
   */
  type: 'text'
}

/**
 * A numbered / ordered list node.
 *
 * @template TStyles - The user's stylesheet type
 */
export interface NumberedListNode<
  TStyles extends StyleSheet = StyleSheet,
> extends BaseNode<TStyles> {
  /**
   * List items.
   */
  items: (string | BulletItem<TStyles>)[]
  /**
   * Ordered list with numbering levels.
   */
  type: 'numberedList'
  /**
   * Zero-based nesting level, clamped to the range 0–8.
   * @default 0
   */
  level?: number
  /**
   * First number at the root level of this list.
   * @default 1
   */
  start?: number
  /**
   * Numbering format.
   *
   * {@link `LevelFormat.DECIMAL`} by default.
   * e.g. `'decimal'`, `'upperRoman'`, `'lowerLetter'`
   */
  numberingFormat?:
    'decimal' | 'lowerLetter' | 'lowerRoman' | 'upperLetter' | 'upperRoman'
}

/**
 * A forced page break.
 */
export interface PageBreakNode {
  /**
   * Break advancing to a new page.
   */
  type: 'pageBreak'
}

/**
 * A paragraph containing text and/or inline children.
 *
 * @template TStyles - The user's stylesheet type
 */
export interface ParagraphNode<
  TStyles extends StyleSheet = StyleSheet,
> extends BaseNode<TStyles> {
  /**
   * Paragraph containing text or inline content.
   */
  type: 'paragraph'
  /**
   * Inline children (text runs, inline images, etc.).
   */
  children?: InlineNode<TStyles>[]
  /**
   * Plain-text content (used when `children` is not provided).
   */
  text?: string
}

/**
 * A plugin-invocation node.
 *
 * Plugins extend the DSL with arbitrary content types.
 *
 * @template TName - Plugin name (string literal)
 * @template TOptions - Plugin-specific options shape
 * @template TStyles - The user's stylesheet type
 */
export interface PluginNode<
  TName extends string = string,
  TOptions = unknown,
  TStyles extends StyleSheet = StyleSheet,
> extends BaseNode<TStyles> {
  /**
   * Registered plugin name.
   */
  name: TName
  /**
   * Plugin-specific options.
   */
  options: TOptions
  /**
   * Invocation of a registered plugin.
   */
  type: 'plugin'
}

/**
 * An inserted or deleted text revision.
 */
export interface RevisionNode<
  TStyles extends StyleSheet = StyleSheet,
> extends BaseNode<TStyles> {
  /**
   * Revision author.
   */
  author: string
  /**
   * Text or styled text runs in the revision.
   */
  children: (string | TextNode<TStyles>)[]
  /**
   * ISO-8601 revision timestamp.
   */
  date: string
  /**
   * Document-unique revision identifier.
   */
  revisionId: number
  /**
   * Revision kind.
   */
  type: 'deletedText' | 'insertedText'
}

/**
 * Internal marker node that represents a section boundary.
 *
 * Created automatically by {@link DocxBuilder.section} — users should
 * not create this node directly.
 *
 * When the compiler encounters this marker, it starts a new section
 * with the provided configuration.
 */
export interface SectionBreakNode {
  /**
   * Boundary between document sections.
   */
  type: 'sectionBreak'
  /**
   * Optional per-section page/header/footer overrides.
   */
  config?: SectionConfig
}

/**
 * Table-level border configuration.
 */
export interface TableBordersConfig {
  /**
   * Outer bottom edge.
   */
  bottom?: BorderRule
  /**
   * Horizontal lines between adjacent rows.
   */
  insideHorizontal?: BorderRule
  /**
   * Vertical lines between adjacent columns.
   */
  insideVertical?: BorderRule
  /**
   * Outer left edge.
   */
  left?: BorderRule
  /**
   * Outer right edge.
   */
  right?: BorderRule
  /**
   * Outer top edge.
   */
  top?: BorderRule
}

/**
 * Per-cell style resolver.
 *
 * @template TData - The shape of each table data row
 * @param value - Current cell value
 * @param row - Complete data row containing the cell
 * @param rowIndex - Zero-based index of the data row
 * @param column - Column definition for the current cell
 * @returns Style overrides for the current data cell
 */
export type TableCellStyleResolver<
  TData extends Record<string, unknown> = Record<string, unknown>,
> = (
  value: TData[keyof TData],
  row: TData,
  rowIndex: number,
  column: TableColumn<TData>,
) => DocxStyleRule

/**
 * A column definition for a table.
 *
 * @template TData - The row data type
 */
export interface TableColumn<
  TData extends Record<string, unknown> = Record<string, unknown>,
> {
  /**
   * Key in the data object this column maps to.
   */
  key: Extract<keyof TData, string>
  /**
   * Column header text.
   */
  title: string
  /**
   * Cell text alignment.
   */
  align?: 'center' | 'left' | 'right'
  /**
   * Per-column data cell style or resolver.
   */
  cellStyle?: DocxStyleRule | TableCellStyleResolver<TData>
  /**
   * Span multiple columns horizontally.
   *
   * Applied to all cells in this column.
   * Covered columns are omitted from the header and data rows.
   * Must be a positive integer that fits within the table grid.
   */
  colSpan?: number
  /**
   * Per-column header cell style.
   */
  headerCellStyle?: DocxStyleRule
  /**
   * Span multiple rows vertically (per-cell via data hints).
   *
   * Set a keyed `_${key}_rowSpan: N` hint on an individual data object,
   * use `_rowSpan: N` for every cell in that row, or keep this as a static
   * column default.
   * Covered cells in subsequent rows are omitted. Spans are clipped at the
   * final data row and must be positive integers.
   */
  rowSpan?: number
  /**
   * Column width. Supports percentage strings (e.g. `"30%"`).
   */
  width?: UnitValue
  /**
   * Custom cell renderer.
   *
   * Receives the raw value, full row data, and row index.
   * Returns a string or inline nodes.
   *
   * @example
   *
   * ```typescript
   * import { createDocx } from '@docxkit/core'
   *
   * const doc = createDocx().table({
   *   columns: [{ key: 'score', title: 'Score', render: value => String(value) + '%' }],
   *   data: [{ score: 95 }],
   * }) // The cell displays 95%.
   * ```
   */
  render?: (
    value: TData[keyof TData],
    row: TData,
    index: number,
  ) => string | InlineNode[]
}

/**
 * Floating table positioning.
 */
export interface TableFloatingOptions {
  /**
   * Bottom distance from surrounding text.
   */
  bottomFromText?: AbsoluteLength
  /**
   * Horizontal anchor.
   */
  horizontalAnchor?: 'margin' | 'page' | 'text'
  /**
   * Left distance from surrounding text.
   */
  leftFromText?: AbsoluteLength
  /**
   * Whether the table may overlap other floating objects.
   */
  overlap?: boolean
  /**
   * Right distance from surrounding text.
   */
  rightFromText?: AbsoluteLength
  /**
   * Top distance from surrounding text.
   */
  topFromText?: AbsoluteLength
  /**
   * Vertical anchor.
   */
  verticalAnchor?: 'margin' | 'page' | 'text'
  /**
   * Absolute horizontal offset.
   */
  x?: AbsoluteLength
  /**
   * Absolute vertical offset.
   */
  y?: AbsoluteLength
  /**
   * Relative horizontal placement.
   */
  relativeHorizontalPosition?:
    'center' | 'inside' | 'left' | 'outside' | 'right'
  /**
   * Relative vertical placement.
   */
  relativeVerticalPosition?:
    'bottom' | 'center' | 'inline' | 'inside' | 'outside' | 'top'
}

/**
 * Native Word table-look flags.
 */
export interface TableLookOptions {
  /**
   * Apply the table style’s conditional formatting for the first column.
   */
  firstColumn?: boolean
  /**
   * Apply the table style’s conditional formatting for the first row.
   */
  firstRow?: boolean
  /**
   * Apply the table style’s conditional formatting for the last column.
   */
  lastColumn?: boolean
  /**
   * Apply the table style’s conditional formatting for the last row.
   */
  lastRow?: boolean
  /**
   * Disable alternating row bands.
   */
  noHBand?: boolean
  /**
   * Disable alternating column bands.
   */
  noVBand?: boolean
}

/**
 * A table node with column definitions and data rows.
 *
 * @template TData - The row data type
 * @template TStyles - The user's stylesheet type
 */
export interface TableNode<
  TData extends Record<string, unknown> = Record<string, unknown>,
  TStyles extends StyleSheet = StyleSheet,
> extends BaseNode<TStyles> {
  /**
   * Column definitions.
   */
  columns: TableColumn<TData>[]
  /**
   * Row data objects.
   */
  data: TData[]
  /**
   * Tabular data with column definitions.
   */
  type: 'table'
  /**
   * Horizontal table alignment.
   */
  alignment?: 'center' | 'left' | 'right'
  /**
   * Show the default table borders when explicit borders are absent.
   * @default true
   */
  bordered?: boolean
  /**
   * Explicit outer and inner table borders.
   */
  borders?: TableBordersConfig
  /**
   * Default data cell style or per-cell resolver.
   */
  cellStyle?: DocxStyleRule | TableCellStyleResolver<TData>
  /**
   * Floating table positioning. Enables side-by-side layouts.
   */
  floating?: TableFloatingOptions
  /**
   * Show the column headings above the body rows.
   * @default true
   */
  header?: boolean
  /**
   * Style for header cells.
   */
  headerCellStyle?: DocxStyleRule
  /**
   * Word table layout algorithm.
   */
  layout?: 'autofit' | 'fixed'
  /**
   * Alternate row shading.
   * @default false
   */
  striped?: boolean
  /**
   * Native Word table style ID.
   */
  styleName?: string
  /**
   * Native Word table-look flags.
   */
  tableLook?: TableLookOptions
  /**
   * Render the table grid from right to left.
   */
  visuallyRightToLeft?: boolean
  /**
   * Overall table width.
   */
  width?: UnitValue
}

/**
 * A Word text box positioned as a block-level DrawingML shape.
 */
export interface TextBoxNode<
  TStyles extends StyleSheet = StyleSheet,
> extends BaseNode<TStyles> {
  /**
   * Text box dimensions and positioning.
   */
  box: TextBoxOptions
  /**
   * Positioned text container.
   */
  type: 'textBox'
  /**
   * Inline children (used instead of `text`).
   */
  children?: InlineNode<TStyles>[]
  /**
   * Plain text content.
   */
  text?: string
}

/**
 * Text box dimensions and positioning.
 */
export interface TextBoxOptions {
  /**
   * Text box width.
   */
  width: AbsoluteLength
  /**
   * Text box height.
   */
  height?: AbsoluteLength
  /**
   * Horizontal offset.
   */
  left?: AbsoluteLength
  /**
   * Shape positioning mode.
   */
  position?: 'absolute' | 'relative' | 'static'
  /**
   * Vertical offset.
   */
  top?: AbsoluteLength
  /**
   * Text wrapping behavior.
   */
  wrap?: 'none' | 'square'
}

/**
 * A text run node (inline content).
 *
 * @template TStyles - The user's stylesheet type
 */
export interface TextNode<
  TStyles extends StyleSheet = StyleSheet,
> extends BaseNode<TStyles> {
  /**
   * Text content.
   */
  text: string
  /**
   * Literal text run.
   */
  type: 'text'
}

/**
 * A horizontal thematic break rendered as a paragraph border.
 */
export interface ThematicBreakNode<
  TStyles extends StyleSheet = StyleSheet,
> extends BaseNode<TStyles> {
  /**
   * Horizontal divider.
   */
  type: 'thematicBreak'
}
