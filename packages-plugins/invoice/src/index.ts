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
import { calculateInvoice } from '../../../packages-internal/invoice'
import type {
  CellStyleRule,
  ParagraphStyleRule,
  PluginStyleAdapter,
  TextStyleRule,
} from '@docxkit/core'

/**
 * Defaults shared by all calls using this plugin instance.
 */
export interface InvoiceConfig {
  /**
   * Default styles, overridden by invocation styles.
   */
  styles?: InvoiceStyles
}

/**
 * One billable item whose extended price is rounded to cents.
 */
export interface InvoiceLineItem {
  /**
   * Goods or services being billed.
   */
  description: string
  /**
   * Finite quantity greater than zero.
   */
  quantity: number
  /**
   * Finite, non-negative price per unit before tax.
   */
  unitPrice: number
}

/**
 * Billing details and amounts used to calculate the invoice total.
 */
export interface InvoiceOptions {
  /**
   * Issue date displayed as supplied.
   */
  date: string
  /**
   * Party issuing the invoice.
   */
  from: InvoiceParty
  /**
   * Identifier printed alongside the issue date.
   */
  invoiceNumber: string
  /**
   * Billable lines in display order.
   */
  items: InvoiceLineItem[]
  /**
   * Party receiving the invoice.
   */
  to: InvoiceParty
  /**
   * Currency label prefixed to monetary amounts.
   */
  currency?: string
  /**
   * Payment deadline as display text.
   */
  dueDate?: string
  /**
   * Additional terms or payment instructions.
   */
  notes?: string
  /**
   * Per-part styles for this invocation.
   */
  styles?: InvoiceStyles
  /**
   * Fraction of the subtotal charged as tax, from 0 to 1.
   * @default 0
   */
  taxRate?: number
}

/**
 * Contact information for the issuer or recipient.
 */
export interface InvoiceParty {
  /**
   * Person or organization shown on the invoice.
   */
  name: string
  /**
   * Billing or business address.
   */
  address?: string
  /**
   * Contact email displayed with the address.
   */
  email?: string
}

/**
 * Independently configurable Invoice parts.
 */
export interface InvoiceStyles {
  /**
   * Body cell shading, borders and padding.
   */
  bodyCell?: Omit<CellStyleRule, 'height'>
  /**
   * Body paragraph alignment, spacing and flow.
   */
  bodyParagraph?: ParagraphStyleRule
  /**
   * Body text run typography.
   */
  bodyText?: TextStyleRule
  /**
   * Header cell shading, borders and padding.
   */
  headerCell?: Omit<CellStyleRule, 'height'>
  /**
   * Header paragraph alignment, spacing and flow.
   */
  headerParagraph?: ParagraphStyleRule
  /**
   * Header text run typography.
   */
  headerText?: TextStyleRule
  /**
   * Meta text run typography.
   */
  metaText?: TextStyleRule
  /**
   * Notes run typography.
   */
  notes?: TextStyleRule
  /**
   * Notes label run typography.
   */
  notesLabel?: TextStyleRule
  /**
   * Notes paragraph alignment, spacing and flow.
   */
  notesParagraph?: ParagraphStyleRule
  /**
   * Party label run typography.
   */
  partyLabel?: TextStyleRule
  /**
   * Party paragraph alignment, spacing and flow.
   */
  partyParagraph?: ParagraphStyleRule
  /**
   * Party text run typography.
   */
  partyText?: TextStyleRule
  /**
   * Subtotal run typography.
   */
  subtotal?: TextStyleRule
  /**
   * Tax run typography.
   */
  tax?: TextStyleRule
  /**
   * Title run typography.
   */
  title?: TextStyleRule
  /**
   * Paragraph containing the invoice title and metadata.
   */
  titleParagraph?: ParagraphStyleRule
  /**
   * Total run typography.
   */
  total?: TextStyleRule
  /**
   * Totals paragraph alignment, spacing and flow.
   */
  totalsParagraph?: ParagraphStyleRule
}

/**
 * Create a plugin that renders invoice lines, subtotal, tax and total.
 *
 * @param pluginConfig - Default part styles shared by this plugin instance.
 * @returns A plugin for the runtime name "invoice".
 *
 * @example
 *
 * ```typescript
 * import { createDocx, invoicePlugin } from 'docx-kit'
 *
 * const doc = createDocx()
 *   .use(invoicePlugin())
 *   .plugin('invoice', {
 *     invoiceNumber: 'INV-1', date: '2026-03-01',
 *     from: { name: 'Studio' }, to: { name: 'Museum' },
 *     items: [{ description: 'Design', quantity: 2, unitPrice: 120 }],
 *     taxRate: 0.05,
 *   })
 * ```
 */
export function invoicePlugin(pluginConfig: InvoiceConfig = {}) {
  return definePlugin<'invoice', InvoiceOptions>({
    name: 'invoice',
    render(options, context) {
      const { config } = context
      const partStyle = (...parts: (keyof InvoiceStyles)[]) =>
        createPluginStyle(context.style, {
          defaults: parts.map(part => pluginConfig.styles?.[part]),
          overrides: parts.map(part => options.styles?.[part]),
          theme: context.config.theme,
        })
      const bodyCellStyle = partStyle('bodyCell')
      const bodyParagraphStyle = partStyle('bodyParagraph')
      const bodyTextStyle = partStyle('bodyText')
      const headerCellStyle = partStyle('headerCell')
      const headerParagraphStyle = partStyle('headerParagraph')
      const headerTextStyle = partStyle('headerText')
      const metaTextStyle = partStyle('metaText')
      const notesStyle = partStyle('notes')
      const notesLabelStyle = partStyle('notesLabel')
      const notesParagraphStyle = partStyle('notesParagraph')
      const partyLabelStyle = partStyle('partyLabel')
      const partyParagraphStyle = partStyle('partyParagraph')
      const partyTextStyle = partStyle('partyText')
      const subtotalStyle = partStyle('subtotal')
      const taxStyle = partStyle('tax')
      const titleStyle = partStyle('title')
      const titleParagraphStyle = partStyle('titleParagraph')
      const totalStyle = partStyle('total')
      const totalsParagraphStyle = partStyle('totalsParagraph')
      const colors = config.theme?.colors
      const border = {
        color: normalizeHexColor(colors?.border) ?? 'D5D9DF',
        size: 4,
        style: BorderStyle.SINGLE,
      }
      const borders = {
        bottom: border,
        left: border,
        right: border,
        top: border,
      }
      const surface = normalizeHexColor(colors?.surface) ?? 'F4F6F8'
      const primary = normalizeHexColor(colors?.primary) ?? '1B2A4A'
      validateInvoiceOptions(options)

      const invoice = calculateInvoice(
        options.items,
        options.taxRate ?? 0,
        options.currency ? `${options.currency} ` : '',
        true,
      )

      const header = new Paragraph(
        titleParagraphStyle.paragraph({
          spacing: { after: 180 },
          children: [
            new TextRun(
              titleStyle.text({
                bold: true,
                color: primary,
                size: 36,
                text: 'Invoice',
              }),
            ),
            new TextRun(
              metaTextStyle.text({
                break: 1,
                text: `Invoice #: ${options.invoiceNumber}`,
              }),
            ),
            new TextRun(
              metaTextStyle.text({ break: 1, text: `Date: ${options.date}` }),
            ),
            ...(options.dueDate
              ? [
                  new TextRun(
                    metaTextStyle.text({
                      break: 1,
                      text: `Due: ${options.dueDate}`,
                    }),
                  ),
                ]
              : []),
          ],
        }),
      )

      const itemRows = options.items.map((item, index) => {
        return new TableRow({
          cantSplit: true,
          children: [
            item.description,
            String(item.quantity),
            invoice.lines[index].unitPrice,
            invoice.lines[index].amount,
          ].map(
            (value, index) =>
              new TableCell(
                bodyCellStyle.cell({
                  borders,
                  children: [
                    new Paragraph(
                      bodyParagraphStyle.paragraph({
                        spacing: { after: 0, before: 0, line: 288 },
                        alignment:
                          index === 0
                            ? AlignmentType.LEFT
                            : AlignmentType.RIGHT,
                        children: [
                          new TextRun(bodyTextStyle.text({ text: value })),
                        ],
                      }),
                    ),
                  ],
                }),
              ),
          ),
        })
      })

      const table = new Table({
        margins: { bottom: 100, left: 140, right: 140, top: 100 },
        width: { size: 100, type: WidthType.PERCENTAGE },
        rows: [
          new TableRow({
            cantSplit: true,
            tableHeader: true,
            children: ['Description', 'Qty', 'Unit Price', 'Amount'].map(
              (label, index) =>
                new TableCell(
                  headerCellStyle.cell({
                    borders,
                    shading: { fill: surface, type: ShadingType.CLEAR },
                    children: [
                      new Paragraph(
                        headerParagraphStyle.paragraph({
                          spacing: { after: 0, before: 0, line: 288 },
                          alignment:
                            index === 0
                              ? AlignmentType.LEFT
                              : AlignmentType.RIGHT,
                          children: [
                            new TextRun(
                              headerTextStyle.text({
                                bold: true,
                                color: primary,
                                text: label,
                              }),
                            ),
                          ],
                        }),
                      ),
                    ],
                  }),
                ),
            ),
          }),
          ...itemRows,
        ],
      })

      const totals = new Paragraph(
        totalsParagraphStyle.paragraph({
          alignment: AlignmentType.RIGHT,
          spacing: { before: 180 },
          children: [
            new TextRun(
              subtotalStyle.text({
                text: `Subtotal: ${invoice.subtotal}`,
              }),
            ),
            new TextRun(
              taxStyle.text({
                break: 1,
                text: `${invoice.taxLabel}: ${invoice.tax}`,
              }),
            ),
            new TextRun(
              totalStyle.text({
                bold: true,
                break: 1,
                text: `Total: ${invoice.total}`,
              }),
            ),
          ],
        }),
      )

      return [
        header,
        partyLines(
          'From',
          options.from,
          partyParagraphStyle,
          partyLabelStyle,
          partyTextStyle,
        ),
        partyLines(
          'To',
          options.to,
          partyParagraphStyle,
          partyLabelStyle,
          partyTextStyle,
        ),
        table,
        totals,
        ...(options.notes
          ? [
              new Paragraph(
                notesParagraphStyle.paragraph({
                  spacing: { before: 180 },
                  children: [
                    new TextRun(
                      notesLabelStyle.text({ bold: true, text: 'Notes: ' }),
                    ),
                    new TextRun(notesStyle.text({ text: options.notes })),
                  ],
                }),
              ),
            ]
          : []),
      ]
    },
  })
}

/**
 * Combine the party label and available contact fields into one paragraph.
 */
function partyLines(
  label: string,
  party: InvoiceParty,
  paragraphStyle: PluginStyleAdapter,
  labelStyle: PluginStyleAdapter,
  textStyle: PluginStyleAdapter,
) {
  const values = [party.name, party.address, party.email].filter(Boolean)
  return new Paragraph(
    paragraphStyle.paragraph({
      spacing: { after: 120 },
      children: [
        new TextRun(labelStyle.text({ bold: true, text: `${label}: ` })),
        new TextRun(textStyle.text({ text: values.join(' · ') })),
      ],
    }),
  )
}

/**
 * Reject invalid quantities, prices and tax rates before computing amounts.
 */
function validateInvoiceOptions(options: InvoiceOptions) {
  for (const item of options.items) {
    if (!Number.isFinite(item.quantity) || item.quantity <= 0) {
      throw new Error('Invoice item quantity must be a positive number')
    }

    if (!Number.isFinite(item.unitPrice) || item.unitPrice < 0) {
      throw new Error('Invoice item unit price must be a non-negative number')
    }
  }

  if (
    options.taxRate != null
    && (!Number.isFinite(options.taxRate)
      || options.taxRate < 0
      || options.taxRate > 1)
  ) {
    throw new Error('Invoice tax rate must be between 0 and 1')
  }
}
