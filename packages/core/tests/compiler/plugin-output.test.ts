import { createRequire } from 'node:module'
import {
  Paragraph,
  Table,
  TableCell,
  TableOfContents,
  TableRow,
  TextRun,
} from 'docx'
import JSZip from 'jszip'
import { expect, it } from 'vitest'
import { createDocx } from '../../src/builder/createDocx'
import { definePlugin } from '../../src/builder/definePlugin'
import { span } from '../../src/dsl/helpers'

/**
 * CommonJS copy of docx for testing blocks created by a different module instance.
 */
const common: typeof import('docx') = createRequire(import.meta.url)('docx')

it.each([
  null,
  new TextRun('Inline'),
  new common.TextRun('Inline'),
  { ...new common.Paragraph('Missing serializer') },
  { fileChild: Symbol('fake'), rootKey: 'w:p', prepForXml() {} },
  undefined,
  'raw-string',
  span('DSL text'),
  [new Paragraph('Valid'), 'invalid'],
])('rejects unsupported plugin output %j during compilation', async output => {
  const document = createDocx()
    .use(definePlugin({ name: 'invalid', render: () => output }))
    .plugin('invalid', {})
  await expect(document.toDocument()).rejects.toMatchObject({
    cause: expect.any(TypeError),
    code: 'PLUGIN_RENDER_FAILED',
    message: expect.stringContaining('invalid'),
  })
})

it('packs valid blocks and nested compiled DSL content in order', async () => {
  const document = createDocx()
    .use(
      definePlugin({
        name: 'valid',
        async render(_options, context) {
          return [
            new Paragraph('First'),
            await context.compileNode({ text: 'Second', type: 'paragraph' }),
          ]
        },
      }),
    )
    .plugin('valid', {})
  const zip = await JSZip.loadAsync(await document.toBuffer())
  const xml = await zip.file('word/document.xml')?.async('string')
  expect(xml).toMatch(/<w:p>.*First.*<\/w:p><w:p>.*Second.*<\/w:p>/)
})

it('supports empty output and table-of-contents blocks', async () => {
  const document = createDocx()
    .use(definePlugin({ name: 'empty', render: () => [] }))
    .use(
      definePlugin({
        name: 'toc',
        render: () => new TableOfContents('Contents'),
      }),
    )
    .plugin('empty', {})
    .plugin('toc', {})
  await expect(document.toBuffer()).resolves.toBeInstanceOf(Uint8Array)
})

it.each([
  ['ESM', { Paragraph, Table, TableCell, TableRow }],
  ['CommonJS', common],
] as const)('packs %s blocks in body, header and footer', async (_, docx) => {
  const plugin = definePlugin({
    name: 'blocks',
    render({ label }: { label: string }) {
      if (label === 'body') {
        return new docx.Paragraph(label)
      }
      const cell = new docx.TableCell({
        children: [new docx.Paragraph('second')],
      })
      const row = new docx.TableRow({ children: [cell] })
      return [new docx.Paragraph(label), new docx.Table({ rows: [row] })]
    },
  })
  const content = (label: string) => ({
    default: {
      children: [
        { name: 'blocks', options: { label }, type: 'plugin' as const },
      ],
    },
  })
  const doc = createDocx()
    .use(plugin)
    .section({ footer: content('footer'), header: content('header') })
    .plugin('blocks', { label: 'body' })
  const archive = await JSZip.loadAsync(await doc.toBuffer())
  expect(await archive.file('word/document.xml')?.async('string')).toContain(
    '>body</w:t>',
  )
  for (const part of ['header', 'footer']) {
    const xml = await archive.file(`word/${part}1.xml`)?.async('string')
    expect(xml).toContain(`>${part}</w:t>`)
    expect(xml).toContain('<w:tbl>')
    expect(xml).toContain('>second</w:t>')
  }
})

it.each(['body', 'header'] as const)(
  'rejects sparse plugin arrays in the %s during compilation',
  async part => {
    const sparse: Paragraph[] = []
    sparse[1] = new Paragraph('Second')
    const builder = createDocx().use({ name: 'sparse', render: () => sparse })
    const node = { name: 'sparse', options: {}, type: 'plugin' as const }
    if (part === 'header') {
      builder.section({ header: { default: { children: [node] } } })
    } else {
      builder.add(node)
    }
    await expect(builder.toDocument()).rejects.toMatchObject({
      cause: expect.any(TypeError),
      code: 'PLUGIN_RENDER_FAILED',
    })
  },
)

it('keeps header content restricted to paragraphs and tables across copies', async () => {
  const builder = createDocx().use({
    name: 'box',
    render: () => new common.Textbox({}),
  })
  const node = { name: 'box', options: {}, type: 'plugin' as const }
  builder.section({ header: { default: { children: [node] } } })
  await expect(builder.toDocument()).rejects.toMatchObject({
    code: 'HEADER_FOOTER_INVALID_CONTENT',
  })
})
