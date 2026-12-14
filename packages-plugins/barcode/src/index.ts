/**
 * Barcode plugin — embeds a linear barcode image in the document.
 *
 * Uses the optional `bwip-js` peer dependency and selects its Node.js or
 * browser PNG renderer at runtime.
 *
 * @module plugins/barcode
 */

import {
  createImageRun,
  createPluginStyle,
  dataUrlToUint8Array,
  definePlugin,
  normalizeHexColor,
} from '@docxkit/core'
import { AlignmentType, Paragraph, TextRun } from 'docx'
import type {
  LiteralUnion,
  ParagraphStyleRule,
  TextStyleRule,
} from '@docxkit/core'

/**
 * Defaults shared by all calls using this plugin instance.
 */
export interface BarcodeConfig {
  /**
   * Default styles, overridden by invocation styles.
   */
  styles?: BarcodeStyles
}

/**
 * Common linear barcode formats, while retaining the full bwip-js catalog.
 */
export type BarcodeFormat = LiteralUnion<
  | 'code128'
  | 'code39'
  | 'code93'
  | 'ean13'
  | 'ean8'
  | 'interleaved2of5'
  | 'isbn'
  | 'itf14'
  | 'upca'
  | 'upce'
>

/**
 * Options for the barcode plugin.
 */
export interface BarcodeOptions {
  /**
   * Value encoded by the barcode.
   */
  text: string
  /**
   * Paragraph alignment.
   * @default "center"
   */
  alignment?: 'center' | 'left' | 'right'
  /**
   * Background color as a hex string.
   * @default "#FFFFFF"
   */
  backgroundColor?: string
  /**
   * Bar color as a hex string.
   * @default "#000000"
   */
  barColor?: string
  /**
   * Bar height in millimeters.
   * @default 12
   */
  barHeight?: number
  /**
   * Optional caption below the barcode.
   */
  caption?: string
  /**
   * Barcode symbology.
   * @default "code128"
   */
  format?: BarcodeFormat
  /**
   * Include the human-readable value below the bars.
   * @default true
   */
  includeText?: boolean
  /**
   * Barcode rotation.
   * @default "N"
   */
  rotate?: 'I' | 'L' | 'N' | 'R'
  /**
   * Rasterization scale.
   * @default 3
   */
  scale?: number
  /**
   * Per-part styles for this invocation.
   */
  styles?: BarcodeStyles
  /**
   * Human-readable text color as a hex string.
   */
  textColor?: string
  /**
   * Display width in pixels. Defaults to the natural width, capped at 320.
   */
  width?: number
}

/**
 * Independently configurable Barcode parts.
 */
export interface BarcodeStyles {
  /**
   * Caption run typography.
   */
  caption?: TextStyleRule
  /**
   * Caption paragraph alignment, spacing and flow.
   */
  captionParagraph?: ParagraphStyleRule
  /**
   * Image paragraph alignment, spacing and flow.
   */
  imageParagraph?: ParagraphStyleRule
}

/**
 * Runtime-specific PNG output methods provided by bwip-js.
 */
interface BarcodeRenderer {
  /**
   * Render PNG bytes directly in Node.js.
   */
  toBuffer?: (options: BarcodeRenderOptions) => Promise<Uint8Array>
  /**
   * Draw the barcode on a browser canvas.
   */
  toCanvas?: (
    canvas: HTMLCanvasElement,
    options: BarcodeRenderOptions,
  ) => HTMLCanvasElement
}

/**
 * Normalized bwip-js options shared by both rendering paths.
 */
interface BarcodeRenderOptions {
  /**
   * PNG background color without a leading hash.
   */
  backgroundcolor: string
  /**
   * Bar color without a leading hash.
   */
  barcolor: string
  /**
   * Barcode symbology identifier understood by bwip-js.
   */
  bcid: string
  /**
   * Bar height in millimeters.
   */
  height: number
  /**
   * Include the human-readable value in the image.
   */
  includetext: boolean
  /**
   * Orientation code for normal, inverted, left or right rotation.
   */
  rotate: 'I' | 'L' | 'N' | 'R'
  /**
   * Raster scaling factor applied before document sizing.
   */
  scale: number
  /**
   * Value to encode in the selected symbology.
   */
  text: string
  /**
   * Center the human-readable value under the bars.
   */
  textxalign: 'center'
  /**
   * Vertical text offset in points, negative below the bars.
   */
  textyoffset: number
  /**
   * Optional color of the human-readable value.
   */
  textcolor?: string
}

/**
 * PNG bytes and intrinsic dimensions before scaling for Word.
 */
interface RenderedBarcode {
  /**
   * Encoded PNG file.
   */
  data: Uint8Array
  /**
   * Natural image height in pixels.
   */
  height: number
  /**
   * Natural image width in pixels.
   */
  width: number
}

/**
 * Create a barcode plugin instance.
 *
 * @param pluginConfig - Default part styles shared by this plugin instance.
 * @returns A configured plugin for the `barcode` node name
 *
 * @example
 *
 * ```typescript
 * import { createDocx, barcodePlugin } from 'docx-kit'
 *
 * const doc = createDocx()
 *   .use(barcodePlugin())
 *   .plugin('barcode', { text: 'ORD-1042', format: 'code128' })
 * ```
 */
export function barcodePlugin(pluginConfig: BarcodeConfig = {}) {
  return definePlugin<'barcode', BarcodeOptions>({
    name: 'barcode',
    async render(options, context) {
      const partStyle = (...parts: (keyof BarcodeStyles)[]) =>
        createPluginStyle(context.style, {
          defaults: parts.map(part => pluginConfig.styles?.[part]),
          overrides: parts.map(part => options.styles?.[part]),
          theme: context.config.theme,
        })
      const captionStyle = partStyle('caption')
      const captionParagraphStyle = partStyle('captionParagraph')
      const imageParagraphStyle = partStyle('imageParagraph')
      const rendered = await renderBarcode(options)
      const width = options.width ?? Math.min(rendered.width, 320)
      const height = Math.max(
        1,
        Math.round(rendered.height * (width / rendered.width)),
      )
      const alignment = toAlignment(options.alignment)
      const paragraphs = [
        new Paragraph(
          imageParagraphStyle.paragraph({
            alignment,
            children: [
              createImageRun({
                data: rendered.data,
                height,
                type: 'png',
                width,
              }),
            ],
          }),
        ),
      ]

      if (options.caption) {
        paragraphs.push(
          new Paragraph(
            captionParagraphStyle.paragraph({
              alignment,
              children: [
                new TextRun(captionStyle.text({ text: options.caption })),
              ],
            }),
          ),
        )
      }

      return paragraphs
    },
  })
}

/**
 * Load the optional renderer on demand, accepting default and namespace exports.
 */
async function loadBarcodeRenderer(): Promise<BarcodeRenderer> {
  try {
    const module = await import('bwip-js')
    return (module.default ?? module) as BarcodeRenderer
  } catch (error) {
    throw new Error(
      'The barcode plugin requires the optional "bwip-js" package. Install it before rendering barcodes.',
      { cause: error },
    )
  }
}

/**
 * Read pixel dimensions from the PNG header or reject an invalid result.
 */
function readPngDimensions(data: Uint8Array) {
  // The PNG signature and IHDR prefix place width and height at bytes 16–23.
  const isPng =
    data.length >= 24
    && data[0] === 0x89
    && data[1] === 0x50
    && data[2] === 0x4e
    && data[3] === 0x47

  if (!isPng) {
    throw new Error('bwip-js did not return a valid PNG barcode image.')
  }

  const view = new DataView(data.buffer, data.byteOffset, data.byteLength)
  return {
    height: view.getUint32(20),
    width: view.getUint32(16),
  }
}

/**
 * Encode a barcode using the available buffer or canvas renderer.
 * @returns PNG bytes and the intrinsic size used to preserve aspect ratio.
 */
async function renderBarcode(
  options: BarcodeOptions,
): Promise<RenderedBarcode> {
  const renderer = await loadBarcodeRenderer()
  const renderOptions: BarcodeRenderOptions = {
    backgroundcolor: normalizeHexColor(options.backgroundColor ?? '#FFFFFF'),
    barcolor: normalizeHexColor(options.barColor ?? '#000000'),
    bcid: options.format ?? 'code128',
    height: options.barHeight ?? 12,
    includetext: options.includeText ?? true,
    rotate: options.rotate ?? 'N',
    scale: options.scale ?? 3,
    text: options.text,
    textxalign: 'center',
    // BWIPP offsets are in points; negative values move text below the bars.
    textyoffset: -3,
    ...(options.textColor
      ? { textcolor: normalizeHexColor(options.textColor) }
      : {}),
  }

  if (renderer.toBuffer) {
    const data = new Uint8Array(await renderer.toBuffer(renderOptions))
    return {
      data,
      ...readPngDimensions(data),
    }
  }

  if (renderer.toCanvas && typeof document !== 'undefined') {
    const canvas = renderer.toCanvas(
      document.createElement('canvas'),
      renderOptions,
    )
    const data = await dataUrlToUint8Array(canvas.toDataURL('image/png'))
    return {
      data,
      height: canvas.height,
      width: canvas.width,
    }
  }

  throw new Error('No compatible bwip-js PNG renderer is available.')
}

/**
 * Map the requested alignment to Word paragraph alignment, defaulting to center.
 */
function toAlignment(alignment: BarcodeOptions['alignment']) {
  switch (alignment) {
    case 'left':
      return AlignmentType.LEFT
    case 'right':
      return AlignmentType.RIGHT
    default:
      return AlignmentType.CENTER
  }
}
