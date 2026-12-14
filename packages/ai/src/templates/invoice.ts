/**
 * Invoice template.
 *
 * Generates a professional invoice with company info,
 * client details, itemized charges, and totals.
 *
 * @module ai/templates/invoice
 */

import { calculateInvoice } from '../../../../packages-internal/invoice'
import { validateTemplateData } from '../templateSchema'
import type {
  BlockNode,
  DocxSchema,
  ParagraphNode,
  TableNode,
} from '@docxkit/core'
import type { AiTemplate, AiTemplateSchema } from '../types'

/**
 * Invoice template parameters.
 */
export interface InvoiceParams {
  /**
   * Client name.
   */
  clientName: string
  /**
   * Invoice number.
   */
  invoiceNumber: string
  /**
   * Issuer company name.
   */
  issuerName: string
  /**
   * Client address.
   */
  clientAddress?: string
  /**
   * Invoice due date.
   */
  dueDate?: string
  /**
   * Invoice issue date.
   */
  issueDate?: string
  /**
   * Issuer company address.
   */
  issuerAddress?: string
  /**
   * Tax as a fraction of the subtotal (e.g. 0.08 for 8%).
   * @default 0
   */
  taxRate?: number
  /**
   * Invoice items (line charges).
   */
  items: {
    /**
     * Item description.
     */
    description: string
    /**
     * Quantity.
     */
    quantity: number
    /**
     * Unit price.
     */
    unitPrice: number
  }[]
}

/**
 * Formatted values for one invoice table row.
 */
interface InvoiceTableRow extends Record<string, string> {
  /**
   * Line total rounded to cents.
   */
  amount: string
  /**
   * Product or service being billed.
   */
  description: string
  /**
   * Quantity converted to display text.
   */
  quantity: string
  /**
   * Formatted price per unit.
   */
  unitPrice: string
}

/**
 * Prompt describing the document structure for an itemized invoice.
 */
const systemPrompt = `You are a professional document generator. Generate a docx-kit JSON schema for an invoice document.

The invoice should include:
1. Company header with issuer name and address
2. Client information
3. Invoice number and dates
4. An itemized table of charges with quantities and prices
5. Subtotal, tax, and total amounts

Use the following docx-kit node types:
- { type: "heading", level: N, text: "..." } for headers
- { type: "paragraph", text: "..." } for info lines
- { type: "table", columns: [...], data: [...] } for the charges table
- { type: "table", columns: [...], data: [...] } for key-value info

Make sure all monetary values are formatted consistently.
`

/**
 * Input fields and validation rules for an itemized invoice.
 */
const schema: AiTemplateSchema = {
  description: 'Professional invoice with itemized charges, tax, and totals',
  title: 'InvoiceParams',
  type: 'object',
  properties: {
    clientAddress: {
      description: 'Client address',
      type: 'string',
    },
    clientName: {
      description: 'Client name',
      required: true,
      type: 'string',
    },
    dueDate: {
      description: 'Invoice due date',
      type: 'string',
    },
    invoiceNumber: {
      description: 'Invoice number',
      required: true,
      type: 'string',
    },
    issueDate: {
      description: 'Invoice issue date',
      type: 'string',
    },
    issuerAddress: {
      description: 'Issuer company address',
      type: 'string',
    },
    issuerName: {
      description: 'Issuer company name',
      required: true,
      type: 'string',
    },
    items: {
      description: 'Invoice line items',
      required: true,
      type: 'array',
      items: {
        type: 'object',
        properties: {
          description: {
            description: 'Item description',
            required: true,
            type: 'string',
          },
          quantity: {
            description: 'Quantity',
            exclusiveMinimum: 0,
            required: true,
            type: 'number',
          },
          unitPrice: {
            description: 'Unit price',
            minimum: 0,
            required: true,
            type: 'number',
          },
        },
      },
    },
    taxRate: {
      description: 'Tax rate percentage (e.g. 0.08 for 8%)',
      maximum: 1,
      minimum: 0,
      type: 'number',
    },
  },
}

/**
 * Generate an invoice DocxSchema from template parameters.
 *
 * Produces a document with company header, client info,
 * invoice metadata, itemized charges table, and totals.
 *
 * @param params - Invoice template parameters
 * @returns A DocxSchema ready for rendering
 *
 * @example
 *
 * ```typescript
 * import { invoiceTemplate } from '@docxkit/ai'
 *
 * const schema = invoiceTemplate.generate({
 *   issuerName: 'Studio', clientName: 'Museum', invoiceNumber: 'INV-1',
 *   items: [{ description: 'Prints', quantity: 2, unitPrice: 15 }],
 * })
 * console.log(schema.content.length > 0) // true
 * ```
 */
function generate(params: InvoiceParams): DocxSchema {
  const errors = validateTemplateData(schema, params)
  if (errors.length) {
    throw new TypeError(
      `Invalid invoice parameters:\n${errors.map(error => `${error.path}: ${error.message}`).join('\n')}`,
    )
  }
  // Company info
  const issuerLines: ParagraphNode[] = params.issuerAddress
    ? [{ text: params.issuerAddress, type: 'paragraph' }]
    : []

  // Invoice metadata
  const propItems: { key: string; value: string }[] = [
    { key: 'Invoice #', value: params.invoiceNumber },
    ...(params.issueDate
      ? [{ key: 'Issue Date', value: params.issueDate }]
      : []),
    ...(params.dueDate ? [{ key: 'Due Date', value: params.dueDate }] : []),
    { key: 'Client', value: params.clientName },
    ...(params.clientAddress
      ? [{ key: 'Address', value: params.clientAddress }]
      : []),
  ]

  // Items table
  const invoice = calculateInvoice(params.items, params.taxRate, '$')
  const tableData: InvoiceTableRow[] = params.items.map((item, index) => ({
    ...invoice.lines[index],
    description: item.description,
    quantity: String(item.quantity),
  }))

  const metadataTableNode: TableNode<Record<string, unknown>> = {
    data: propItems,
    header: false,
    type: 'table',
    columns: [
      { key: 'key', title: 'Field' },
      { key: 'value', title: 'Value' },
    ],
  }

  const columns: TableNode<Record<string, unknown>>['columns'] = [
    { key: 'description', title: 'Description' },
    { key: 'quantity', title: 'Qty' },
    { key: 'unitPrice', title: 'Unit Price' },
    { key: 'amount', title: 'Amount' },
  ]

  const itemsTableNode: TableNode<Record<string, unknown>> = {
    columns,
    data: tableData,
    header: true,
    type: 'table',
  }

  const subtotalNode: ParagraphNode = {
    text: `Subtotal: ${invoice.subtotal}`,
    type: 'paragraph',
  }
  const taxNode: ParagraphNode | undefined =
    (params.taxRate ?? 0) > 0
      ? {
          text: `${invoice.taxLabel}: ${invoice.tax}`,
          type: 'paragraph',
        }
      : undefined
  const totalNode: ParagraphNode = {
    text: `Total: ${invoice.total}`,
    type: 'paragraph',
  }

  const content: BlockNode[] = [
    { level: 1, text: 'INVOICE', type: 'heading' },
    { text: params.issuerName, type: 'paragraph' },
    ...issuerLines,
    metadataTableNode,
    itemsTableNode,
    subtotalNode,
    ...(taxNode ? [taxNode] : []),
    totalNode,
  ]

  return {
    content,
  }
}

/**
 * Generate an itemized invoice from structured template data.
 */
export const invoiceTemplate: AiTemplate<InvoiceParams> = {
  description: 'Professional invoice with itemized charges, tax, and totals',
  generate,
  name: 'invoice',
  schema,
  systemPrompt,
}
