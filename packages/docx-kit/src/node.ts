/**
 * docx-kit — Node.js platform entry.
 *
 * Import from 'docx-kit/node'.
 *
 * @module docx-kit/node
 * @packageDocumentation
 */

import { readFile } from 'node:fs/promises'
// ---------- Core ----------
import {
  createDocx as createCoreDocx,
  renderDocx as renderCoreDocx,
} from '@docxkit/core'
import { createPluginLoader } from '@docxkit/loader/node'
// ---------- Style Presets ----------
import { academicPreset } from '@docxkit/preset-academic'
import { classicPreset } from '@docxkit/preset-classic'
import { modernPreset } from '@docxkit/preset-modern'
// ---------- Themes ----------
import { minimalTheme } from '@docxkit/theme-minimal'
import { oceanTheme } from '@docxkit/theme-ocean'
import { warmTheme } from '@docxkit/theme-warm'
import { saveDocument, streamDocument } from './node/index'
// Plugin type map augmentation (must be imported before any code that uses DocxBuilder)
import './types/plugin-map'
import type { Readable } from 'node:stream'
import type {
  DocxBuilder,
  DocxKitConfig,
  DocxPlugin,
  DocxPreset,
  DocxSchema,
  DocxTheme,
  PluginRegistry,
  RenderDocxOptions,
  StyleSheet,
} from '@docxkit/core'

export * from '@docxkit/core'

/**
 * A {@link DocxBuilder} with the Node.js filesystem save adapter installed.
 */
export interface NodeDocxBuilder<
  TStyles extends StyleSheet = StyleSheet,
  TPlugins extends PluginRegistry = Record<never, never>,
> extends DocxBuilder<TStyles, TPlugins> {
  /**
   * Save the generated document to the local filesystem.
   *
   * @param filename - Destination path for the generated DOCX file
   * @returns A promise that resolves after the document is written
   * @throws If plugin setup, document compilation, packing, or filesystem writing fails
   *
   * @example
   *
   * ```typescript
   * import { createDocx } from 'docx-kit/node'
   *
   * await createDocx().p('Hello').save('hello.docx')
   * ```
   */
  save: (filename: string) => Promise<void>
  /**
   * Pack the generated document as a Node.js stream.
   *
   * @returns A promise that resolves to a readable DOCX stream
   * @throws If plugin setup, document compilation, or stream creation fails
   *
   * @example
   *
   * ```typescript
   * import { createDocx } from 'docx-kit/node'
   * import { createWriteStream } from 'node:fs'
   * import { pipeline } from 'node:stream/promises'
   *
   * const stream = await createDocx().p('Hello').toStream()
   * await pipeline(stream, createWriteStream('hello.docx'))
   * ```
   */
  toStream: () => Promise<Readable>
  /**
   * Register a plugin while preserving the Node.js save method and inferred options.
   *
   * @example
   *
   * ```typescript
   * import { badgePlugin, createDocx } from 'docx-kit/node'
   *
   * const doc = createDocx().use(badgePlugin())
   * await doc.plugin('badge', { text: 'Draft' }).save('draft.docx')
   * ```
   */
  use: <TName extends string, TOptions, TRender>(
    plugin: DocxPlugin<TName, TOptions, TRender>,
  ) => NodeDocxBuilder<TStyles, Record<TName, TOptions> & TPlugins>
}

/**
 * Create a fluent document builder with Node.js filesystem saving enabled.
 *
 * @param config - Document settings and an optional custom image resolver.
 * @returns A builder with local image resolution, stream output and filesystem saving.
 *
 * @example
 *
 * ```typescript
 * import { createDocx } from 'docx-kit/node'
 *
 * const doc = createDocx().h1('Report')
 * await doc.save('report.docx')
 * ```
 */
export function createDocx<const TStyles extends StyleSheet = StyleSheet>(
  config: DocxKitConfig<TStyles> = {},
): NodeDocxBuilder<TStyles> {
  return attachNodeSave(
    createCoreDocx({
      ...config,
      resolveImage: config.resolveImage ?? resolveNodeImage,
    }),
  ) as NodeDocxBuilder<TStyles>
}

/**
 * Render a JSON document schema with Node.js filesystem saving enabled.
 *
 * @param schema - Document content and configuration
 * @param options - Override or disable the trusted-schema platform adapters
 * @returns A builder with Node.js save and stream methods
 *
 * @example
 *
 * ```typescript
 * import { renderDocx } from 'docx-kit/node'
 *
 * const doc = await renderDocx({ content: [{ type: 'paragraph', text: 'Hello' }] })
 * await doc.save('hello.docx')
 * ```
 */
export async function renderDocx<const TStyles extends StyleSheet = StyleSheet>(
  schema: DocxSchema<TStyles>,
  options: RenderDocxOptions = {},
): Promise<NodeDocxBuilder<TStyles>> {
  return attachNodeSave(
    await renderCoreDocx(schema, {
      pluginLoader: options.pluginLoader ?? createPluginLoader(),
      resolveImage: options.resolveImage ?? resolveNodeImage,
    }),
  )
}

/**
 * Attach filesystem export to the existing builder without copying its document state.
 */
function attachNodeSave<
  TStyles extends StyleSheet,
  TPlugins extends PluginRegistry,
>(builder: DocxBuilder<TStyles, TPlugins>): NodeDocxBuilder<TStyles, TPlugins> {
  const nodeBuilder = builder as NodeDocxBuilder<TStyles, TPlugins>
  nodeBuilder.save = async filename => {
    await saveDocument(await nodeBuilder.toDocument(), filename)
  }
  nodeBuilder.toStream = async () =>
    streamDocument(await nodeBuilder.toDocument())
  return nodeBuilder
}

/**
 * Read local image paths only; URL fetching requires an explicit caller adapter.
 */
async function resolveNodeImage(source: string): Promise<Uint8Array> {
  return readFile(source.startsWith('file:') ? new URL(source) : source)
}

export { tocPlugin } from '@docxkit/plugin-toc'
// ---------- Node.js–specific APIs ----------
export { dataUrlToUint8Array } from './node/index'
// ---------- Built-in plugins (except echarts — browser only) ----------
export { badgePlugin } from '@docxkit/plugin-badge'
export { figurePlugin } from '@docxkit/plugin-figure'
export { qrcodePlugin } from '@docxkit/plugin-qrcode'
export { barcodePlugin } from '@docxkit/plugin-barcode'
export { calloutPlugin } from '@docxkit/plugin-callout'
export { dividerPlugin } from '@docxkit/plugin-divider'
export { invoicePlugin } from '@docxkit/plugin-invoice'
export { glossaryPlugin } from '@docxkit/plugin-glossary'
export { timelinePlugin } from '@docxkit/plugin-timeline'
export { changelogPlugin } from '@docxkit/plugin-changelog'
export { checklistPlugin } from '@docxkit/plugin-checklist'
export { watermarkPlugin } from '@docxkit/plugin-watermark'
export { codeBlockPlugin } from '@docxkit/plugin-code-block'
export { coverPagePlugin } from '@docxkit/plugin-cover-page'
export { saveDocument, streamDocument }
export { dataTablePlugin } from '@docxkit/plugin-data-table'
export { letterheadPlugin } from '@docxkit/plugin-letterhead'

export { metricCardPlugin } from '@docxkit/plugin-metric-card'
export { pageNumberPlugin } from '@docxkit/plugin-page-number'
export { bibliographyPlugin } from '@docxkit/plugin-bibliography'
export { propertyTablePlugin } from '@docxkit/plugin-property-table'
export { crossReferencePlugin } from '@docxkit/plugin-cross-reference'
export { meetingMinutesPlugin } from '@docxkit/plugin-meeting-minutes'
export { signatureBlockPlugin } from '@docxkit/plugin-signature-block'
export type { TocConfig, TocOptions, TocStyles } from '@docxkit/plugin-toc'
// ---------- Plugin option types ----------
export type {
  BadgeConfig,
  BadgeOptions,
  BadgeStyles,
} from '@docxkit/plugin-badge'
export type {
  FigureConfig,
  FigureOptions,
  FigureStyles,
} from '@docxkit/plugin-figure'
export type {
  CalloutConfig,
  CalloutOptions,
  CalloutStyles,
} from '@docxkit/plugin-callout'
export type {
  DividerConfig,
  DividerOptions,
  DividerStyles,
} from '@docxkit/plugin-divider'
export type {
  QRCodeConfig,
  QRCodePluginOptions,
  QRCodeStyles,
} from '@docxkit/plugin-qrcode'
export type {
  WatermarkConfig,
  WatermarkOptions,
  WatermarkStyles,
} from '@docxkit/plugin-watermark'
export type {
  CodeBlockConfig,
  CodeBlockOptions,
  CodeBlockStyles,
} from '@docxkit/plugin-code-block'
export type {
  CoverPageConfig,
  CoverPageOptions,
  CoverPageStyles,
} from '@docxkit/plugin-cover-page'
export type {
  LetterheadConfig,
  LetterheadOptions,
  LetterheadStyles,
} from '@docxkit/plugin-letterhead'
export type {
  PageNumberConfig,
  PageNumberOptions,
  PageNumberStyles,
} from '@docxkit/plugin-page-number'

export { academicPreset, classicPreset, modernPreset }

/**
 * Built-in document presets indexed by ID.
 */
export const BUILTIN_PRESETS: ReadonlyMap<string, DocxPreset> = new Map([
  [academicPreset.id, academicPreset],
  [classicPreset.id, classicPreset],
  [modernPreset.id, modernPreset],
])

/**
 * Presets in display order for selection menus.
 */
export const PRESET_LIST: readonly DocxPreset[] = [
  classicPreset,
  modernPreset,
  academicPreset,
]

/**
 * Look up a built-in preset by ID.
 *
 * @param id - Built-in preset ID, such as classic.
 * @returns The matching preset or undefined for an unknown ID.
 *
 * @example
 *
 * ```typescript
 * import { usePreset } from 'docx-kit/node'
 *
 * const preset = usePreset('classic')
 * console.log(preset?.id) // 'classic'
 * ```
 */
export function usePreset(id: string): DocxPreset | undefined {
  return BUILTIN_PRESETS.get(id)
}

export { minimalTheme, oceanTheme, warmTheme }

/**
 * Built-in theme tokens indexed by theme ID.
 */
export const BUILTIN_THEMES: ReadonlyMap<string, DocxTheme> = new Map([
  [minimalTheme.id, minimalTheme],
  [oceanTheme.id, oceanTheme],
  [warmTheme.id, warmTheme],
])

/**
 * Themes in display order for selection menus.
 */
export const THEME_LIST: readonly DocxTheme[] = [
  minimalTheme,
  oceanTheme,
  warmTheme,
]

/**
 * Look up a built-in theme by ID.
 *
 * @param id - Built-in theme ID, such as ocean.
 * @returns The matching theme or undefined for an unknown ID.
 *
 * @example
 *
 * ```typescript
 * import { useTheme } from 'docx-kit/node'
 *
 * const theme = useTheme('ocean')
 * console.log(theme?.colors?.primary) // Ocean palette
 * ```
 */
export function useTheme(id: string): DocxTheme | undefined {
  return BUILTIN_THEMES.get(id)
}

export type {
  BarcodeConfig,
  BarcodeFormat,
  BarcodeOptions,
  BarcodeStyles,
} from '@docxkit/plugin-barcode'

export type {
  GlossaryConfig,
  GlossaryEntry,
  GlossaryOptions,
  GlossaryStyles,
} from '@docxkit/plugin-glossary'
export type {
  TimelineConfig,
  TimelineEvent,
  TimelineOptions,
  TimelineStyles,
} from '@docxkit/plugin-timeline'
export type {
  ChecklistConfig,
  ChecklistItem,
  ChecklistOptions,
  ChecklistStyles,
} from '@docxkit/plugin-checklist'
export type {
  ChangelogConfig,
  ChangelogEntry,
  ChangelogOptions,
  ChangelogStyles,
} from '@docxkit/plugin-changelog'
export type {
  MetricCardConfig,
  MetricCardOptions,
  MetricCardStyles,
  MetricItem,
} from '@docxkit/plugin-metric-card'
export type {
  CrossReferenceConfig,
  CrossReferenceOptions,
  CrossReferenceStyles,
} from '@docxkit/plugin-cross-reference'

export type {
  ColAlign,
  ColFormat,
  DataTableConfig,
  DataTableOptions,
  DataTableStyles,
} from '@docxkit/plugin-data-table'
export type {
  InvoiceConfig,
  InvoiceLineItem,
  InvoiceOptions,
  InvoiceParty,
  InvoiceStyles,
} from '@docxkit/plugin-invoice'

export type {
  PropertyItem,
  PropertyTableConfig,
  PropertyTableOptions,
  PropertyTableStyles,
} from '@docxkit/plugin-property-table'
export type {
  AgendaItem,
  MeetingMinutesConfig,
  MeetingMinutesOptions,
  MeetingMinutesStyles,
} from '@docxkit/plugin-meeting-minutes'

export type {
  SignatureBlockConfig,
  SignatureBlockOptions,
  SignatureBlockStyles,
  SignatureParty,
} from '@docxkit/plugin-signature-block'
export type {
  BibliographyBaseOptions,
  BibliographyCitationOptions,
  BibliographyConfig,
  BibliographyEntry,
  BibliographyListOptions,
  BibliographyOptions,
  BibliographyStyles,
} from '@docxkit/plugin-bibliography'
