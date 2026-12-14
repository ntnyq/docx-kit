/**
 * Formal letter template.
 *
 * Generates a professional letter with sender/recipient info,
 * date, subject, body, and closing.
 *
 * @module ai/templates/letter
 */

import type { BlockNode, DocxSchema } from '@docxkit/core'
import type { AiTemplate, AiTemplateSchema } from '../types'

/**
 * Letter template parameters.
 */
export interface LetterParams {
  /**
   * Letter body paragraphs.
   */
  body: string[]
  /**
   * Recipient name.
   */
  recipientName: string
  /**
   * Sender name.
   */
  senderName: string
  /**
   * Closing phrase before the sender’s signature.
   * @default "Sincerely"
   */
  closing?: string
  /**
   * Letter date.
   */
  date?: string
  /**
   * Recipient address.
   */
  recipientAddress?: string
  /**
   * Sender address.
   */
  senderAddress?: string
  /**
   * Letter subject line.
   */
  subject?: string
}

/**
 * Prompt describing the document structure for a formal letter.
 */
const systemPrompt = `You are a professional document generator. Generate a docx-kit JSON schema for a formal letter document.

The letter should include:
1. Sender and recipient information
2. Date
3. Subject line (optional)
4. Salutation
5. Body paragraphs
6. Closing and signature

Use the following docx-kit node types:
- { type: "paragraph", text: "..." } for body text
- { type: "paragraph", text: "..." } for address and signature information

Maintain a professional tone appropriate for the letter type.
`

/**
 * Input fields and validation rules for a formal letter.
 */
const schema: AiTemplateSchema = {
  title: 'LetterParams',
  type: 'object',
  description:
    'Formal letter with sender/recipient info, date, subject, body, and closing',
  properties: {
    closing: { description: 'Closing phrase', type: 'string' },
    date: { description: 'Letter date', type: 'string' },
    recipientAddress: { description: 'Recipient address', type: 'string' },
    senderAddress: { description: 'Sender address', type: 'string' },
    senderName: { description: 'Sender name', required: true, type: 'string' },
    subject: { description: 'Letter subject line', type: 'string' },
    body: {
      description: 'Letter body paragraphs',
      items: { type: 'string' },
      required: true,
      type: 'array',
    },
    recipientName: {
      description: 'Recipient name',
      required: true,
      type: 'string',
    },
  },
}

/**
 * Generate a formal letter DocxSchema from template parameters.
 *
 * Produces a document with sender/recipient info, date,
 * subject line, body paragraphs, and signature block.
 *
 * @param params - Letter template parameters
 * @returns A DocxSchema ready for rendering
 *
 * @example
 *
 * ```typescript
 * import { letterTemplate } from '@docxkit/ai'
 *
 * const schema = letterTemplate.generate({ senderName: 'Ada', recipientName: 'Sam', body: ['Thank you.'] })
 * console.log(schema.content.length > 0) // true
 * ```
 */
function generate(params: LetterParams): DocxSchema {
  const content: BlockNode[] = [{ text: params.senderName, type: 'paragraph' }]

  if (params.senderAddress) {
    content.push({ text: params.senderAddress, type: 'paragraph' })
  }
  if (params.date) {
    content.push({ text: params.date, type: 'paragraph' })
  }
  content.push({ text: params.recipientName, type: 'paragraph' })
  if (params.recipientAddress) {
    content.push({ text: params.recipientAddress, type: 'paragraph' })
  }
  if (params.subject) {
    content.push({
      level: 2,
      text: `Subject: ${params.subject}`,
      type: 'heading',
    })
  }
  content.push({ text: `Dear ${params.recipientName},`, type: 'paragraph' })
  for (const paragraph of params.body) {
    content.push({ text: paragraph, type: 'paragraph' })
  }
  content.push(
    { text: params.closing ?? 'Sincerely', type: 'paragraph' },
    { text: params.senderName, type: 'paragraph' },
  )

  return {
    content,
  }
}

/**
 * Generate a formal letter from structured template data.
 */
export const letterTemplate: AiTemplate<LetterParams> = {
  generate,
  name: 'letter',
  schema,
  systemPrompt,
  description:
    'Formal letter with sender/recipient info, date, subject, body, and closing',
}
