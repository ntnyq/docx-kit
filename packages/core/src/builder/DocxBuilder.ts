/**
 * DocxBuilder — the primary fluent API for building Word documents.
 *
 * Chain method calls to add content, then export to Blob, Buffer,
 * or base64 string. Use the `docx-kit/node` entry for filesystem save.
 *
 * @module builder/DocxBuilder
 *
 * @example
 * ```ts
 * import { createDocx } from 'docx-kit/node'
 *
 * const doc = createDocx()
 * await doc
 *   .h1('Annual Report')
 *   .p('Summary of results...')
 *   .table({
 *     columns: [{ key: 'name', title: 'Name' }],
 *     data: [{ name: 'Alice' }, { name: 'Bob' }],
 *   })
 *   .save('report.docx')
 * ```
 */

import { PluginManager } from './PluginManager'
import type {
  BlockNode,
  BookmarkNode,
  BulletItem,
  BulletListNode,
  CheckboxNode,
  CommentNode,
  DocxKitConfig,
  DocxPlugin,
  DocxStyleRule,
  FootnoteNode,
  HeadingNode,
  HyperlinkNode,
  ImageNode,
  InlineNode,
  MathNode,
  NumberedListNode,
  ParagraphNode,
  PluginRegistry,
  RevisionNode,
  SectionConfig,
  StyleSheet,
  TableNode,
  TextBoxNode,
  TextNode,
  ThematicBreakNode,
} from '@docxkit/types'

/**
 * Fluent document builder.
 *
 * Use `createDocx()` to instantiate, then chain `.h1()`, `.p()`, `.table()`,
 * etc. to build content. Cross-platform builders support `.toBlob()`,
 * `.toBuffer()`, and `.toBase64()`. The `docx-kit/node` entry installs
 * `.save()` for filesystem output.
 *
 * @template TStyles - Inferred stylesheet type from `config.styles`
 * @template TPlugins - Accumulated plugin registry (built via `.use()`)
 */
export class DocxBuilder<
  TStyles extends StyleSheet = StyleSheet,
  TPlugins extends PluginRegistry = Record<never, never>,
> {
  /**
   * Save the document to a file (Node.js only).
   *
   * **Not available in `@docxkit/core` or `docx-kit/browser`.**
   * Import `createDocx` from `docx-kit/node`, which installs this method
   * with the Node.js filesystem implementation.
   *
   * @example
   * ```ts
   * import { createDocx } from 'docx-kit/node'
   *
   * const doc = createDocx().h1('Annual Report').p('Summary of results...')
   * await doc.save('report.docx')
   * ```
   */
  declare save?: (filename: string) => Promise<void>
  /**
   * Document settings used when compiling the accumulated nodes.
   */
  private readonly config: DocxKitConfig<TStyles>
  /**
   * Block nodes in insertion order, including section boundaries.
   */
  private readonly nodes: BlockNode<TStyles>[] = []

  /**
   * Plugin registrations and setup state for this builder.
   */
  private readonly plugins: PluginManager<TPlugins>

  // ---------- Plugin registration ----------

  /**
   * Create a document builder with optional document configuration.
   *
   * @example
   * ```ts
   * import { DocxBuilder } from '@docxkit/core'
   *
   * const doc = new DocxBuilder({
   *   metadata: { title: 'Annual Report' },
   *   page: { size: 'A4' },
   * })
   * doc.h1('Annual Report')
   * ```
   */
  constructor(config: DocxKitConfig<TStyles> = {}) {
    this.config = config
    this.plugins = new PluginManager()
  }

  // ---------- Content DSL ----------

  /**
   * Add a raw DSL node to the document.
   *
   * @param node - Any block-level node
   * @returns The builder (for chaining)
   *
   * @example
   * ```ts
   * import { createDocx } from '@docxkit/core'
   *
   * const doc = createDocx()
   * doc.add({ text: 'Summary of results...', type: 'paragraph' })
   * ```
   */
  add(node: BlockNode<TStyles>): this {
    this.nodes.push(node)
    return this
  }

  /**
   * Add a named bookmark.
   *
   * @param name - Bookmark identifier used by internal hyperlinks
   * @param children - Text content enclosed by the bookmark
   * @param options - Optional bookmark styling
   * @returns This builder instance for chaining
   *
   * @example
   * ```ts
   * import { createDocx } from '@docxkit/core'
   *
   * const doc = createDocx()
   * doc
   *   .bookmark('summary', [doc.span('Summary', { bold: true })])
   *   .p('Summary of results...')
   *   .internalLink('summary', 'Back to summary')
   * ```
   */
  bookmark(
    name: string,
    children: (string | TextNode<TStyles>)[],
    options: Omit<
      Partial<BookmarkNode<TStyles>>,
      'children' | 'name' | 'type'
    > = {},
  ): this {
    return this.add({
      children,
      name,
      type: 'bookmark',
      ...options,
    })
  }

  /**
   * Add a bullet (unordered) list.
   *
   * @param items - Plain text or rich items with optional nesting levels.
   * @param options - List marker, initial nesting level and formatting.
   * @returns This builder for chaining.
   *
   * @example
   * ```ts
   * import { createDocx } from '@docxkit/core'
   *
   * const doc = createDocx()
   * doc.bulletList([
   *   'Highlights',
   *   { text: 'Revenue increased', level: 1 },
   *   { children: [doc.span('Next steps', { bold: true })] },
   * ])
   * ```
   */
  bulletList(
    items: (string | BulletItem<TStyles>)[],
    options: Omit<Partial<BulletListNode<TStyles>>, 'items' | 'type'> = {},
  ): this {
    const node: BulletListNode<TStyles> = {
      items,
      type: 'bulletList',
      ...options,
    }
    return this.add(node)
  }

  /**
   * Add a Word checkbox content control.
   *
   * @param options - Optional checkbox state, label, and styling
   * @returns This builder instance for chaining
   *
   * @example
   * ```ts
   * import { createDocx } from '@docxkit/core'
   *
   * const doc = createDocx()
   * doc
   *   .checkbox({ checked: true, label: 'Draft reviewed' })
   *   .checkbox({ label: 'Ready to publish' })
   * ```
   */
  checkbox(options: Omit<CheckboxNode<TStyles>, 'type'> = {}): this {
    return this.add({ type: 'checkbox', ...options })
  }

  /**
   * Add a forced column break.
   *
   * @returns This builder instance for chaining
   *
   * @example
   * ```ts
   * import { createDocx } from '@docxkit/core'
   *
   * const doc = createDocx()
   * doc
   *   .section({ columns: { count: 2 } })
   *   .p('First column')
   *   .columnBreak()
   *   .p('Second column')
   * ```
   */
  columnBreak(): this {
    return this.add({ type: 'columnBreak' })
  }

  /**
   * Add an annotated comment range.
   *
   * @param options - Annotated content, comment body, author, and optional metadata
   * @returns This builder instance for chaining
   *
   * @example
   * ```ts
   * import { createDocx } from '@docxkit/core'
   *
   * const doc = createDocx()
   * doc.comment({
   *   author: 'Alice',
   *   children: [doc.span('Revenue increased by 20%.')],
   *   comment: ['Please verify this figure.'],
   * })
   * ```
   */
  comment(options: Omit<CommentNode<TStyles>, 'type'>): this {
    return this.add({ type: 'comment', ...options })
  }

  /**
   * Add deleted text with tracked-revision metadata.
   *
   * @param options - Deleted content, revision ID, author, date, and optional styling
   * @returns This builder instance for chaining
   *
   * @example
   * ```ts
   * import { createDocx } from '@docxkit/core'
   *
   * const doc = createDocx()
   * doc.deletedText({
   *   author: 'Alice',
   *   children: ['Previous wording'],
   *   date: '2026-09-03T00:00:00Z',
   *   revisionId: 1,
   * })
   * ```
   */
  deletedText(options: Omit<RevisionNode<TStyles>, 'type'>): this {
    return this.add({ type: 'deletedText', ...options })
  }

  /**
   * Add a footnote reference and its body content.
   *
   * @param content - Block content for the footnote body
   * @param options - Optional footnote node configuration
   * @returns This builder instance for chaining
   *
   * @example
   * ```ts
   * import { createDocx } from '@docxkit/core'
   *
   * const doc = createDocx()
   * doc
   *   .p('Revenue increased compared with the previous year.')
   *   .footnote(['Source: audited annual financial statements.'])
   * ```
   */
  footnote(
    content: FootnoteNode<TStyles>['content'],
    options: Omit<Partial<FootnoteNode<TStyles>>, 'content' | 'type'> = {},
  ): this {
    return this.add({ content, type: 'footnote', ...options })
  }

  /**
   * Add a level-1 heading.
   *
   * @param text - Heading text.
   * @param options - Style and class overrides for the heading.
   * @returns This builder for chaining.
   *
   * @example
   * ```ts
   * import { createDocx } from '@docxkit/core'
   *
   * const doc = createDocx()
   * doc.h1('Annual Report', { style: { textAlign: 'center' } })
   * ```
   */
  h1(
    text: string,
    options: Omit<
      Partial<HeadingNode<TStyles>>,
      'level' | 'text' | 'type'
    > = {},
  ): this {
    return this.add({ level: 1, text, type: 'heading', ...options })
  }

  /**
   * Add a level-2 heading.
   *
   * @param text - Heading text
   * @param options - Optional heading styling
   * @returns This builder instance for chaining
   *
   * @example
   * ```ts
   * import { createDocx } from '@docxkit/core'
   *
   * const doc = createDocx()
   * doc.h2('Financial Overview')
   * ```
   */
  h2(
    text: string,
    options: Omit<
      Partial<HeadingNode<TStyles>>,
      'level' | 'text' | 'type'
    > = {},
  ): this {
    return this.add({ level: 2, text, type: 'heading', ...options })
  }

  /**
   * Add a level-3 heading.
   *
   * @param text - Heading text
   * @param options - Optional heading styling
   * @returns This builder instance for chaining
   *
   * @example
   * ```ts
   * import { createDocx } from '@docxkit/core'
   *
   * const doc = createDocx()
   * doc.h3('Revenue Breakdown')
   * ```
   */
  h3(
    text: string,
    options: Omit<
      Partial<HeadingNode<TStyles>>,
      'level' | 'text' | 'type'
    > = {},
  ): this {
    return this.add({ level: 3, text, type: 'heading', ...options })
  }

  /**
   * Add a level-4 heading.
   *
   * @param text - Heading text
   * @param options - Optional heading styling
   * @returns This builder instance for chaining
   *
   * @example
   * ```ts
   * import { createDocx } from '@docxkit/core'
   *
   * const doc = createDocx()
   * doc.h4('Regional Performance')
   * ```
   */
  h4(
    text: string,
    options: Omit<
      Partial<HeadingNode<TStyles>>,
      'level' | 'text' | 'type'
    > = {},
  ): this {
    return this.add({ level: 4, text, type: 'heading', ...options })
  }

  /**
   * Add a level-5 heading.
   *
   * @param text - Heading text
   * @param options - Optional heading styling
   * @returns This builder instance for chaining
   *
   * @example
   * ```ts
   * import { createDocx } from '@docxkit/core'
   *
   * const doc = createDocx()
   * doc.h5('Asia Pacific')
   * ```
   */
  h5(
    text: string,
    options: Omit<
      Partial<HeadingNode<TStyles>>,
      'level' | 'text' | 'type'
    > = {},
  ): this {
    return this.add({ level: 5, text, type: 'heading', ...options })
  }

  /**
   * Add a level-6 heading.
   *
   * @param text - Heading text
   * @param options - Optional heading styling
   * @returns This builder instance for chaining
   *
   * @example
   * ```ts
   * import { createDocx } from '@docxkit/core'
   *
   * const doc = createDocx()
   * doc.h6('Quarterly Notes')
   * ```
   */
  h6(
    text: string,
    options: Omit<
      Partial<HeadingNode<TStyles>>,
      'level' | 'text' | 'type'
    > = {},
  ): this {
    return this.add({ level: 6, text, type: 'heading', ...options })
  }

  /**
   * Add a hyperlink.
   *
   * @param url - External destination for the link.
   * @param text - Visible link label.
   * @param options - Link formatting and metadata.
   * @returns This builder for chaining.
   *
   * @example
   * ```ts
   * import { createDocx } from '@docxkit/core'
   *
   * const doc = createDocx()
   * doc.hyperlink('https://example.com', 'Visit our website', {
   *   style: { color: '#2563eb' },
   * })
   * ```
   */
  hyperlink(
    url: string,
    text: string,
    options: Omit<
      Partial<HyperlinkNode<TStyles>>,
      'children' | 'type' | 'url'
    > = {},
  ): this {
    const node: HyperlinkNode<TStyles> = {
      children: [text],
      type: 'hyperlink',
      url,
      ...options,
    }
    return this.add(node)
  }

  /**
   * Add an image node.
   *
   * @param options - Image source, display dimensions and optional floating layout.
   * @returns This builder for chaining.
   *
   * @example
   * ```ts
   * import { createDocx } from '@docxkit/core'
   *
   * const doc = createDocx()
   * const imageData = await fetch('/logo.png').then(response => response.blob())
   * doc.image({ data: imageData, alt: 'Company logo', width: 120, height: 120 })
   * ```
   */
  image(options: Omit<ImageNode<TStyles>, 'type'>): this {
    return this.add({ type: 'image', ...options })
  }

  /**
   * Create an inline image node for use in paragraph children.
   *
   * Returns an `ImageNode` object that can be passed directly to
   * `p()` via the `children` option.
   *
   * @param options - Image source, optional dimensions and run formatting.
   * @returns An image node for paragraph children, without appending a block.
   *
   * @example
   * ```ts
   * import { createDocx } from '@docxkit/core'
   *
   * const doc = createDocx()
   * const iconUrl = await fetch('/icon.png').then(response => response.blob())
   * doc.p([
   *   doc.span('Icon: '),
   *   doc.inlineImg({ data: iconUrl, width: 16, height: 16 }),
   * ])
   * ```
   */
  inlineImg(options: Omit<ImageNode<TStyles>, 'type'>): ImageNode<TStyles> {
    const node: ImageNode<TStyles> = { type: 'image', ...options }
    return node
  }

  /**
   * Add inserted text with tracked-revision metadata.
   *
   * @param options - Inserted content, revision ID, author, date, and optional styling
   * @returns This builder instance for chaining
   *
   * @example
   * ```ts
   * import { createDocx } from '@docxkit/core'
   *
   * const doc = createDocx()
   * doc.insertedText({
   *   author: 'Alice',
   *   children: ['Updated wording'],
   *   date: '2026-09-03T00:00:00Z',
   *   revisionId: 2,
   * })
   * ```
   */
  insertedText(options: Omit<RevisionNode<TStyles>, 'type'>): this {
    return this.add({ type: 'insertedText', ...options })
  }

  /**
   * Add a hyperlink targeting a bookmark in the same document.
   *
   * @param anchor - Target bookmark identifier in the same document
   * @param text - Visible hyperlink text
   * @param options - Optional hyperlink styling
   * @returns This builder instance for chaining
   *
   * @example
   * ```ts
   * import { createDocx } from '@docxkit/core'
   *
   * const doc = createDocx()
   * doc
   *   .internalLink('appendix', 'See the appendix')
   *   .pageBreak()
   *   .bookmark('appendix', ['Appendix'])
   * ```
   */
  internalLink(
    anchor: string,
    text: string,
    options: Omit<
      Partial<HyperlinkNode<TStyles>>,
      'anchor' | 'children' | 'type' | 'url'
    > = {},
  ): this {
    return this.add({
      anchor,
      children: [text],
      type: 'hyperlink',
      ...options,
    })
  }

  /**
   * Add a structured Office Math expression.
   *
   * @param children - Structured math expressions to include
   * @returns This builder instance for chaining
   *
   * @example
   * ```ts
   * import { createDocx } from '@docxkit/core'
   *
   * const doc = createDocx()
   * doc.math([
   *   { text: 'x = ', type: 'text' },
   *   {
   *     numerator: [{ text: '1', type: 'text' }],
   *     denominator: [{ text: '2', type: 'text' }],
   *     type: 'fraction',
   *   },
   * ])
   * ```
   */
  math(children: MathNode['children']): this {
    return this.add({ children, type: 'math' })
  }

  /**
   * Add a numbered (ordered) list.
   *
   * @param items - Plain text or rich items in display order.
   * @param options - Numbering format, starting number, level and formatting.
   * @returns This builder for chaining.
   *
   * @example
   * ```ts
   * import { createDocx } from '@docxkit/core'
   *
   * const doc = createDocx()
   * doc.numberedList(['Collect data', 'Review findings', 'Publish report'], {
   *   start: 1,
   *   numberingFormat: 'upperRoman',
   * })
   * ```
   */
  numberedList(
    items: (string | BulletItem<TStyles>)[],
    options: Omit<Partial<NumberedListNode<TStyles>>, 'items' | 'type'> = {},
  ): this {
    const node: NumberedListNode<TStyles> = {
      items,
      type: 'numberedList',
      ...options,
    }
    return this.add(node)
  }

  /**
   * Add a paragraph with inline children (rich content).
   *
   * Use {@link span} and {@link inlineImg} helpers to build the
   * children array.
   *
   * @param children - Inline nodes (TextRun, inline images, etc.)
   * @param options - Paragraph options (className, id, style, etc.)
   * @returns The builder (for chaining)
   *
   * @example
   * ```ts
   * import { createDocx } from '@docxkit/core'
   *
   * const doc = createDocx()
   * doc.p([
   *   doc.span('Normal, '),
   *   doc.span('bold red', { bold: true, color: '#e11d48' }),
   * ])
   * ```
   */
  p(
    children: InlineNode<TStyles>[],
    options?: Omit<Partial<ParagraphNode<TStyles>>, 'children' | 'type'>,
  ): this
  /**
   * Add a plain-text paragraph.
   *
   * @param text - Paragraph text content
   * @param options - Paragraph options (className, id, style, etc.)
   * @returns The builder (for chaining)
   *
   * @example
   * ```ts
   * import { createDocx } from '@docxkit/core'
   *
   * const doc = createDocx()
   * doc.p('Summary of results...', { style: { fontSize: '12pt' } })
   * ```
   */
  p(
    text: string,
    options?: Omit<Partial<ParagraphNode<TStyles>>, 'text' | 'type'>,
  ): this
  /**
   * Append a paragraph from either plain text or a sequence of inline nodes.
   *
   * @param textOrChildren - Plain paragraph text or ordered inline nodes.
   * @param options - Paragraph formatting and metadata.
   * @returns This builder for chaining.
   *
   * @example
   *
   * ```typescript
   * import { createDocx } from '@docxkit/core'
   *
   * const doc = createDocx().p('Summary')
   * ```
   */
  p(
    textOrChildren: string | InlineNode<TStyles>[],
    options:
      | Omit<Partial<ParagraphNode<TStyles>>, 'children' | 'type'>
      | Omit<Partial<ParagraphNode<TStyles>>, 'text' | 'type'> = {},
  ): this {
    if (Array.isArray(textOrChildren)) {
      return this.add({
        children: textOrChildren,
        type: 'paragraph',
        ...options,
      })
    }
    return this.add({
      text: textOrChildren,
      type: 'paragraph',
      ...options,
    })
  }

  /**
   * Add a forced page break.
   *
   * @returns This builder instance for chaining
   *
   * @example
   * ```ts
   * import { createDocx } from '@docxkit/core'
   *
   * const doc = createDocx()
   * doc.h1('Chapter One').p('First chapter...').pageBreak().h1('Chapter Two')
   * ```
   */
  pageBreak(): this {
    return this.add({ type: 'pageBreak' })
  }

  /**
   * Invoke a registered plugin.
   *
   * @template TName - Registered name that determines the invocation options.
   * @param name - Runtime name registered through use().
   * @param options - Invocation data for the selected plugin.
   * @param style - Common formatting applied before part-specific overrides.
   * @returns This builder for chaining.
   *
   * @example
   * ```ts
   * import { createDocx, qrcodePlugin } from 'docx-kit'
   *
   * const doc = createDocx().use(qrcodePlugin())
   * doc.plugin(
   *   'qrcode',
   *   { text: 'https://example.com', caption: 'Visit our website' },
   *   { textAlign: 'center' },
   * )
   * ```
   */
  plugin<TName extends string & keyof TPlugins>(
    name: TName,
    options: TPlugins[TName],
    style?: DocxStyleRule,
  ): this {
    return this.add(this.plugins.createNode(name, options, style))
  }

  /**
   * Start a new document section.
   *
   * @param config - Page, column, header and footer settings for the new section.
   * @returns This builder for chaining.
   *
   * @example
   * ```ts
   * import { createDocx } from '@docxkit/core'
   *
   * const doc = createDocx()
   * doc
   *   .h1('Annual Report')
   *   .section({ page: { orientation: 'landscape' } })
   *   .h1('Detailed Results')
   * ```
   */
  section(config?: SectionConfig): this {
    return this.add({ config, type: 'sectionBreak' })
  }

  /**
   * Create a styled inline text span for use in paragraph children.
   *
   * Returns a `TextNode` object that can be passed directly to
   * `p()` via the `children` option.
   *
   * @param text - Literal characters in the run.
   * @param style - Formatting specific to this run.
   * @returns A text node for inline content, without appending a paragraph.
   *
   * @example
   * ```ts
   * import { createDocx } from '@docxkit/core'
   *
   * const doc = createDocx()
   * doc.p([
   *   doc.span('Normal, '),
   *   doc.span('bold red', { bold: true, color: '#f00' }),
   * ])
   * ```
   */
  span(text: string, style?: DocxStyleRule): TextNode {
    const node: TextNode = { text, type: 'text' }
    if (style) {
      node.style = style
    }
    return node
  }

  /**
   * Add a table.
   *
   * @template TData - Row shape used to infer column keys and cell values.
   * @param options - Column definitions, row records and table formatting.
   * @returns This builder for chaining.
   *
   * @example
   * ```ts
   * import { createDocx } from '@docxkit/core'
   *
   * const doc = createDocx()
   * doc.table({
   *   columns: [
   *     { key: 'name', title: 'Name' },
   *     { key: 'score', title: 'Score', align: 'right' },
   *   ],
   *   data: [
   *     { name: 'Alice', score: 95 },
   *     { name: 'Bob', score: 88 },
   *   ],
   *   bordered: true,
   *   striped: true,
   * })
   * ```
   */
  table<TData extends Record<string, unknown>>(
    options: Omit<TableNode<TData, TStyles>, 'type'>,
  ): this {
    const node: TableNode<TData, TStyles> = {
      type: 'table',
      ...options,
    }
    return this.add(node as unknown as BlockNode<TStyles>)
  }

  /**
   * Add a positioned Word text box.
   *
   * @param options - Text box content, dimensions, positioning, and optional styling
   * @returns This builder instance for chaining
   *
   * @example
   * ```ts
   * import { createDocx } from '@docxkit/core'
   *
   * const doc = createDocx()
   * doc.textBox({
   *   text: 'Key takeaway: revenue increased.',
   *   box: {
   *     width: '180pt',
   *     height: '60pt',
   *     position: 'absolute',
   *     left: '24pt',
   *     top: '24pt',
   *     wrap: 'square',
   *   },
   * })
   * ```
   */
  textBox(options: Omit<TextBoxNode<TStyles>, 'type'>): this {
    return this.add({ type: 'textBox', ...options })
  }

  /**
   * Add a horizontal thematic break.
   *
   * @param options - Optional styling that overrides the default horizontal rule
   * @returns This builder instance for chaining
   *
   * @example
   * ```ts
   * import { createDocx } from '@docxkit/core'
   *
   * const doc = createDocx()
   * doc.p('End of summary.').thematicBreak().h2('Detailed Results')
   * ```
   */
  thematicBreak(
    options: Omit<Partial<ThematicBreakNode<TStyles>>, 'type'> = {},
  ): this {
    return this.add({ type: 'thematicBreak', ...options })
  }

  // ---------- Output ----------

  /**
   * Export the document as a base64-encoded string.
   *
   * @returns Base64-encoded DOCX bytes without a data URL prefix.
   *
   * @example
   * ```ts
   * import { createDocx } from '@docxkit/core'
   *
   * const doc = createDocx()
   * const base64 = await doc.h1('Annual Report').toBase64()
   * const payload = JSON.stringify({ filename: 'report.docx', content: base64 })
   * ```
   */
  async toBase64(): Promise<string> {
    const document = await this.toDocument()
    const { packToBase64String } = await import('../renderer/pack')
    return packToBase64String(document)
  }

  /**
   * Export the document as a `Blob` (browser-friendly).
   *
   * @returns A Blob containing the packaged DOCX file.
   *
   * @example
   * ```ts
   * import { createDocx } from '@docxkit/core'
   *
   * const doc = createDocx()
   * const blob = await doc.h1('Annual Report').toBlob()
   * const file = new File([blob], 'report.docx', { type: blob.type })
   * ```
   */
  async toBlob(): Promise<Blob> {
    const document = await this.toDocument()
    const { packToBlob } = await import('../renderer/pack')
    return packToBlob(document)
  }

  /**
   * Export the document as a `Uint8Array` (alias for {@link toUint8Array}).
   *
   * @returns The same portable byte representation as toUint8Array().
   *
   * @example
   * ```ts
   * import { createDocx } from '@docxkit/core'
   * import { writeFile } from 'node:fs/promises'
   *
   * const doc = createDocx()
   * const buffer = await doc.h1('Annual Report').toBuffer()
   * await writeFile('report.docx', buffer)
   * ```
   */
  async toBuffer(): Promise<Uint8Array> {
    return this.toUint8Array()
  }

  /**
   * Compile and return the internal `docx` {@link Document} instance.
   *
   * @returns A compiled Word document ready to pass to the docx packer.
   *
   * @example
   * ```ts
   * import { createDocx } from '@docxkit/core'
   * import { Packer } from 'docx'
   *
   * const doc = createDocx()
   * const document = await doc.h1('Annual Report').toDocument()
   * const blob = await Packer.toBlob(document)
   * ```
   */
  async toDocument() {
    // Capture both collections before yielding to further builder calls.
    const nodes = this.nodes.slice()
    const plugins = await this.plugins.snapshot()
    const { compileDocument } = await import('../compiler/compileDocument')
    return compileDocument({ config: this.config, nodes, plugins })
  }

  /**
   * Return a shallow view of the document config and content for inspection.
   *
   * This is not a lossless persistence format. Registered plugin instances are
   * omitted; callbacks, binary inputs, and runtime adapters do not survive a
   * JSON stringify/parse round trip. Keep serializable schemas separately and
   * restore trusted plugins and adapters before exporting them.
   *
   * @returns The current configuration and ordered content nodes.
   *
   * @example
   * ```ts
   * import { createDocx } from '@docxkit/core'
   *
   * const doc = createDocx()
   * const schema = doc.h1('Annual Report').p('Summary of results...').toJSON()
   * const json = JSON.stringify(schema, null, 2)
   * ```
   */
  toJSON() {
    return {
      ...this.config,
      content: this.nodes,
    }
  }

  /**
   * Export the document as a `Uint8Array`.
   *
   * @returns Packed DOCX bytes suitable for writing to a file or response.
   *
   * @example
   * ```ts
   * import { createDocx } from '@docxkit/core'
   *
   * const doc = createDocx()
   * const bytes = await doc.h1('Annual Report').toUint8Array()
   * console.log(bytes.byteLength)
   * ```
   */
  async toUint8Array(): Promise<Uint8Array> {
    const document = await this.toDocument()
    const { packToBuffer } = await import('../renderer/pack')
    return packToBuffer(document)
  }

  /**
   * Register a plugin.
   *
   * The plugin's name and options type are accumulated into the builder's
   * type-level plugin registry, enabling type-safe `.plugin()` calls.
   *
   * @param plugin - The plugin definition returned by `definePlugin()`
   * @returns The builder with the plugin type merged into `TPlugins`
   *
   * @example
   * ```ts
   * import { createDocx, qrcodePlugin } from 'docx-kit'
   *
   * const doc = createDocx()
   *   .use(qrcodePlugin())
   *   .plugin('qrcode', { text: 'https://example.com' })
   * ```
   */
  use<TName extends string, TOptions, TRender>(
    plugin: DocxPlugin<TName, TOptions, TRender>,
  ): DocxBuilder<TStyles, Record<TName, TOptions> & TPlugins> {
    this.plugins.register(plugin)
    return this as unknown as DocxBuilder<
      TStyles,
      Record<TName, TOptions> & TPlugins
    >
  }
}
