import { generateToolDefinitions } from '@docxkit/ai'
import { renderDocx } from '@docxkit/core'
import Ajv from 'ajv'
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { docxSchemaResource } from '../src/resources/schema'
import { applyTemplate } from '../src/tools/applyTemplate'
import { validateSchema } from '../src/tools/validateSchema'

/**
 * Compiled MCP resource schema for comparison with the AI tool contract.
 */
const validateResource = new Ajv({ strict: false }).compile(
  docxSchemaResource.schema,
)
/**
 * Validate style fixtures against the AI document creation tool.
 */
const validateTool = new Ajv({ strict: false }).compile(
  generateToolDefinitions().find(
    tool => tool.function.name === 'create_document',
  )!.function.parameters,
)

describe('MCP style contracts', () => {
  const badStyle = { fontSize: '100%' }
  const column = { key: 'a', title: 'A' }
  const table = {
    columns: [column],
    data: [{ a: 'A' }],
    type: 'table' as const,
  }
  it.each([
    { defaults: { paragraph: badStyle } },
    { theme: { fontSize: { base: '100%' } } },
    { theme: { spacing: { sm: '100%' } } },
    { page: { margin: '10pt 20%' } },
  ])('checks absolute lengths in document settings: %j', options => {
    const schema = { ...options, content: [] }
    expect(validateSchema(schema).valid).toBe(false)
    expect(validateResource(schema)).toBe(false)
    expect(validateTool(schema)).toBe(false)
  })

  it('allows custom theme tokens for percentage table widths', async () => {
    const schema = {
      content: [{ ...table, width: '$spacing.w' as const }],
      theme: { spacing: { w: '50%' as const } },
    }
    expect(validateSchema(schema).valid).toBe(true)
    expect(validateResource(schema)).toBe(true)
    expect(validateTool(schema)).toBe(true)
    const zip = await JSZip.loadAsync(
      await (await renderDocx(schema)).toBuffer(),
    )
    const xml = await zip.file('word/document.xml')!.async('string')
    // Word stores percentages in fiftieths of a percent.
    expect(xml).toContain('<w:tblW w:type="pct" w:w="2500"/>')
  })

  it.each([
    { style: badStyle, type: 'paragraph' },
    {
      children: [{ style: badStyle, text: 'T', type: 'text' }],
      type: 'paragraph',
    },
    {
      children: [{ data: 'test.png', type: 'image', width: '100%' }],
      type: 'paragraph',
    },
    { items: [{ style: badStyle, text: 'T' }], type: 'numberedList' },
    { ...table, borders: { top: { width: '50%' } } },
    { ...table, cellStyle: badStyle },
    { ...table, columns: [{ ...column, headerCellStyle: badStyle }] },
    { ...table, data: [{ _a_style: badStyle, a: 'A' }] },
    { style: { margin: '12pt 50%' }, type: 'paragraph' },
    { data: 'example.png', type: 'image', width: '100%' },
    { box: { width: '100%' }, type: 'textBox' },
    { config: { page: { margin: '100%' } }, type: 'sectionBreak' },
    { config: { columns: { spacing: '25%' } }, type: 'sectionBreak' },
  ])('rejects relative lengths without a reference in AI and MCP: %j', node => {
    const schema = { content: [node] }
    expect(validateSchema(schema).valid).toBe(false)
    expect(validateResource(schema)).toBe(false)
    expect(validateTool(schema)).toBe(false)
  })

  it.each(['plain', null, { marginTop: '100%' }])(
    'validates every row style hint with the shared contract: %j',
    value => {
      const schema = {
        content: [{ ...table, data: [{ '_b/c_style': value, a: 'A' }] }],
      }
      expect(validateTool(schema)).toBe(false)
      expect(validateResource(schema)).toBe(false)
      const result = validateSchema(schema)
      expect(result.valid).toBe(false)
      expect(result.errors[0].path).toMatch(
        /^\/content\/0\/data\/0\/_b~1c_style/,
      )
    },
  )

  it('validates named colors and emits their RGB values', async () => {
    const schema = {
      content: [
        {
          text: 'Named',
          type: 'paragraph' as const,
          style: {
            backgroundColor: 'white',
            border: { color: 'red', width: 1 },
            color: 'blue',
          },
        },
      ],
    }
    expect(validateTool(schema)).toBe(true)
    expect(validateResource(schema)).toBe(true)
    expect(validateSchema(schema).valid).toBe(true)
    const zip = await JSZip.loadAsync(
      await (await renderDocx(schema)).toBuffer(),
    )
    const xml = await zip.file('word/document.xml')!.async('string')
    expect(xml).toContain('w:val="0000FF"')
    expect(xml).toContain('w:fill="FFFFFF"')
    expect(xml).toContain('w:color="FF0000"')
  })

  it.each([
    { children: ['Link'], type: 'hyperlink', url: '' },
    { anchor: '', children: ['Link'], type: 'hyperlink' },
    { anchor: '', children: ['Link'], type: 'hyperlink', url: '' },
    { box: {}, text: 'Box', type: 'textBox' },
  ])('rejects missing nested requirements in both validators: %j', node => {
    const schema = { content: [node] }
    expect(validateSchema(schema).valid).toBe(false)
    expect(validateResource(schema)).toBe(false)
  })

  it('validates and compiles supported units, numeric weights and border objects', async () => {
    const schema = {
      content: [
        { className: 'body', text: 'Styled', type: 'paragraph' as const },
      ],
      page: {
        margin: 0,
        size: { height: '297mm' as const, width: '210mm' as const },
      },
      styles: {
        body: {
          fontSize: '12pt' as const,
          fontWeight: 600 as const,
          margin: '12pt 6pt' as const,
          borderBottom: {
            color: '#f00',
            style: 'dotted' as const,
            width: '1pt' as const,
          },
        },
      },
    }
    expect(validateResource(schema)).toBe(true)
    expect(validateSchema(schema)).toEqual({ errors: [], valid: true })
    const zip = await JSZip.loadAsync(
      await (await renderDocx(schema)).toBuffer(),
    )
    const xml = await zip.file('word/document.xml')!.async('string')
    expect(xml).toContain('<w:b/>')
    expect(xml).toContain('<w:sz w:val="24"/>')
    expect(xml).toContain('w:val="dotted" w:color="ff0000" w:sz="8"')
  })

  it.each([
    { borderBottom: '1pt dotted #ff0000' },
    { fontWeight: 'semibold' },
    { fontSize: 'broken' },
    { fontSize: '100%' },
    { marginTop: '12%' },
    { borderBottom: { width: '10%' } },
    { borderBottom: { width: true } },
  ])('rejects unsupported styles consistently: %j', style => {
    const schema = {
      content: [{ text: 'Body', type: 'paragraph' }],
      styles: { body: style },
    }
    expect(validateResource(schema)).toBe(false)
    expect(validateTool(schema)).toBe(false)
    const result = validateSchema(schema)
    expect(result.valid).toBe(false)
    expect(
      result.errors.every(error => error.path.startsWith('/styles/body')),
    ).toBe(true)
    expect(
      validateSchema({
        content: [
          {
            children: [{ style, text: 'Inline', type: 'text' }],
            type: 'paragraph',
          },
        ],
      }).valid,
    ).toBe(false)
  })

  it('reports escaped stylesheet paths and nested table cell styles', () => {
    const result = validateSchema({
      styles: { 'a/b~c': { fontWeight: 'semibold' } },
      content: [
        {
          data: [{ _a_style: { border: 'solid' }, a: 'Cell' }],
          type: 'table',
          columns: [
            { cellStyle: { fontWeight: 'semibold' }, key: 'a', title: 'A' },
          ],
        },
      ],
    })
    expect(result.errors.map(error => error.path)).toEqual(
      expect.arrayContaining([
        '/styles/a~1b~0c/fontWeight',
        '/content/0/columns/0/cellStyle/fontWeight',
        '/content/0/data/0/_a_style/border',
      ]),
    )
  })

  it('rejects negative tax before producing a template schema', () => {
    expect(() =>
      applyTemplate('invoice', {
        clientName: 'Client',
        invoiceNumber: 'INV',
        issuerName: 'Issuer',
        items: [{ description: 'Service', quantity: 1, unitPrice: 100 }],
        taxRate: -0.1,
      }),
    ).toThrow('/taxRate')
  })
})
