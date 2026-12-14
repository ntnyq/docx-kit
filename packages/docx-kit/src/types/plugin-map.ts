/**
 * Built-in plugin type map — augments {@link BuiltinPluginMap} from `@docxkit/core`
 * with all built-in plugins so they are type-safe without explicit `.use()` calls.
 *
 * @module docx-kit/plugin-map
 */

import type { BadgeOptions } from '@docxkit/plugin-badge'
import type { BarcodeOptions } from '@docxkit/plugin-barcode'
import type { BibliographyOptions } from '@docxkit/plugin-bibliography'
import type { CalloutOptions } from '@docxkit/plugin-callout'
import type { ChangelogOptions } from '@docxkit/plugin-changelog'
import type { ChecklistOptions } from '@docxkit/plugin-checklist'
import type { CodeBlockOptions } from '@docxkit/plugin-code-block'
import type { CoverPageOptions } from '@docxkit/plugin-cover-page'
import type { CrossReferenceOptions } from '@docxkit/plugin-cross-reference'
import type { DataTableOptions } from '@docxkit/plugin-data-table'
import type { DividerOptions } from '@docxkit/plugin-divider'
import type { EChartsPluginOptions } from '@docxkit/plugin-echarts'
import type { FigureOptions } from '@docxkit/plugin-figure'
import type { GlossaryOptions } from '@docxkit/plugin-glossary'
import type { InvoiceOptions } from '@docxkit/plugin-invoice'
import type { LetterheadOptions } from '@docxkit/plugin-letterhead'
import type { MeetingMinutesOptions } from '@docxkit/plugin-meeting-minutes'
import type { MetricCardOptions } from '@docxkit/plugin-metric-card'
import type { PageNumberOptions } from '@docxkit/plugin-page-number'
import type { PropertyTableOptions } from '@docxkit/plugin-property-table'
import type { QRCodePluginOptions } from '@docxkit/plugin-qrcode'
import type { SignatureBlockOptions } from '@docxkit/plugin-signature-block'
import type { TimelineOptions } from '@docxkit/plugin-timeline'
import type { TocOptions } from '@docxkit/plugin-toc'
import type { WatermarkOptions } from '@docxkit/plugin-watermark'

declare module '@docxkit/core' {
  /**
   * Associate built-in plugin names with their invocation options for builder inference.
   */
  export interface BuiltinPluginMap {
    /**
     * Shaded status label.
     */
    badge: BadgeOptions
    /**
     * Linear barcode and optional caption.
     */
    barcode: BarcodeOptions
    /**
     * Reference list or numbered citation.
     */
    bibliography: BibliographyOptions
    /**
     * Highlighted callout paragraph.
     */
    callout: CalloutOptions
    /**
     * Release history table.
     */
    changelog: ChangelogOptions
    /**
     * Grouped tasks with checkboxes.
     */
    checklist: ChecklistOptions
    /**
     * Source code with optional syntax highlighting.
     */
    codeBlock: CodeBlockOptions
    /**
     * Document cover and metadata.
     */
    coverPage: CoverPageOptions
    /**
     * Word field referencing a bookmark.
     */
    crossReference: CrossReferenceOptions
    /**
     * Formatted table of data records.
     */
    dataTable: DataTableOptions
    /**
     * Horizontal paragraph rule.
     */
    divider: DividerOptions
    /**
     * ECharts figure.
     */
    echarts: EChartsPluginOptions
    /**
     * Image with caption and source.
     */
    figure: FigureOptions
    /**
     * Terminology and abbreviation table.
     */
    glossary: GlossaryOptions
    /**
     * Itemized invoice with tax.
     */
    invoice: InvoiceOptions
    /**
     * Company name and contact information.
     */
    letterhead: LetterheadOptions
    /**
     * Meeting agenda and decisions.
     */
    meetingMinutes: MeetingMinutesOptions
    /**
     * Grid of summary metrics.
     */
    metricCard: MetricCardOptions
    /**
     * Page numbering field.
     */
    pageNumber: PageNumberOptions
    /**
     * Key and value pairs.
     */
    propertyTable: PropertyTableOptions
    /**
     * QR code image.
     */
    qrcode: QRCodePluginOptions
    /**
     * Signature lines for one or more parties.
     */
    signatureBlock: SignatureBlockOptions
    /**
     * Dated sequence of events.
     */
    timeline: TimelineOptions
    /**
     * Word table of contents.
     */
    toc: TocOptions
    /**
     * Document watermark.
     */
    watermark: WatermarkOptions
  }
}
