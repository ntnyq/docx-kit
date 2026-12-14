import { createDocx, renderDocx } from '@docxkit/core'
import JSZip from 'jszip'
import { expect, it } from 'vitest'
import { invoicePlugin } from '../../packages-plugins/invoice/src'
import { invoiceTemplate } from '../../packages/ai/src/templates'

it.each([
  [1000, 0.004, '0.004', 0.0825, '8.25%', '4.00', '0.33', '4.33'],
  [1, 100, '100.00', 0.29, '29%', '100.00', '29.00', '129.00'],
  [1e7, 1e-7, '0.0000001', 1e-7, '0.00001%', '1.00', '0.00', '1.00'],
] as const)(
  'retains the unit price and tax rate for %s items at %s in both invoice outputs',
  async (
    quantity,
    unitPrice,
    priceText,
    taxRate,
    rateText,
    subtotal,
    tax,
    total,
  ) => {
    const invoice = {
      invoiceNumber: 'INV',
      items: [{ description: 'Service', quantity, unitPrice }],
      taxRate,
    }
    const template = await renderDocx(
      invoiceTemplate.generate({
        ...invoice,
        clientName: 'Client',
        issuerName: 'Issuer',
      }),
    )
    const plugin = createDocx()
      .use(invoicePlugin())
      .plugin('invoice', {
        ...invoice,
        date: '2026-10-30',
        from: { name: 'Issuer' },
        styles: { total: { docx: { break: 0, text: '0.00' } } },
        to: { name: 'Client' },
      })

    for (const [doc, prefix] of [
      [template, '$'],
      [plugin, ''],
    ] as const) {
      const zip = await JSZip.loadAsync(await doc.toBuffer())
      const xml = await zip.file('word/document.xml')!.async('string')
      const text = [...xml.matchAll(/<w:t\b[^>]*>(.*?)<\/w:t>/g)].map(
        match => match[1],
      )
      expect(text).toEqual(
        expect.arrayContaining([
          String(quantity),
          prefix + priceText,
          prefix + subtotal,
          `Subtotal: ${prefix}${subtotal}`,
          `Tax (${rateText}): ${prefix}${tax}`,
          `Total: ${prefix}${total}`,
        ]),
      )
    }
  },
)
