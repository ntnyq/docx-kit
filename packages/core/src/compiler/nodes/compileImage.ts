/**
 * Compile an image node into a `docx` Paragraph containing an `ImageRun`.
 *
 * @module compiler/nodes/compileImage
 */

import { createDocxKitError } from '@docxkit/errors'
import { Paragraph, TextWrappingSide, TextWrappingType } from 'docx'
import { resolveStyle } from '../../style/normalizeStyle'
import { resolveThemeTokens } from '../../style/theme'
import { dataUrlToUint8Array } from '../../utils/dataUrl'
import {
  createImageRun,
  readImageMetadata,
  resolveImageDimensions,
} from '../../utils/image'
import { compileParagraphStyle } from '../compileStyle'
import { toPx } from '../units'
import type { Buffer } from 'node:buffer'
import type {
  DocxKitConfig,
  DocxTheme,
  ImageNode,
  StyleSheet,
} from '@docxkit/types'
import type { IFloating } from 'docx'

/**
 * Resolve image data and dimensions, then apply the paragraph and floating layout.
 *
 * @template TStyles - Named styles available to this document.
 * @param node - Image source, dimensions and layout.
 * @param config - Document defaults, stylesheet and theme used for formatting.
 * @returns A paragraph containing the resolved image run.
 *
 * @example
 *
 * ```typescript
 * const data = await fetch('/logo.png').then(response => response.blob())
 * const logo = await compileImage({ type: 'image', data, width: 96 }, {})
 * ```
 */
export async function compileImage<TStyles extends StyleSheet>(
  node: ImageNode<TStyles>,
  config: DocxKitConfig<TStyles>,
) {
  if (
    node.data == null
    || (typeof node.data === 'string' && node.data.length === 0)
  ) {
    throw createDocxKitError('IMAGE_INVALID_DATA', {
      detail: 'Image data is empty or null',
    })
  }

  const data = await normalizeImageData(node.data, config.resolveImage)
  const metadata = readImageMetadata(data, node.imageType)
  if (!metadata) {
    throw createDocxKitError('IMAGE_INVALID_DATA', {
      detail:
        'Image format could not be detected; provide a supported imageType',
    })
  }
  const dimensions = resolveImageDimensions(
    toPx(resolveThemeTokens(node.width, config.theme)),
    toPx(resolveThemeTokens(node.height, config.theme)),
    metadata,
    { height: 180, width: 300 },
  )

  const style = resolveStyle({
    base: config.defaults?.image,
    className: node.className,
    inline: node.style,
    styles: config.styles,
    theme: config.theme,
  })

  return new Paragraph({
    ...compileParagraphStyle(style),
    children: [
      createImageRun({
        alt: node.alt,
        data,
        floating: compileImageFloating(node.floating, config.theme),
        height: dimensions.height,
        type: metadata.type,
        width: dimensions.width,
      }),
    ],
  })
}

/**
 * Resolve themed offsets and wrapping for floating images.
 *
 * @param floating - Placement flag or offsets and wrapping rules.
 * @param theme - Token values for resolving offsets.
 * @returns Undefined for inline placement, or zero offsets for a bare true flag.
 *
 * @example
 *
 * ```typescript
 * const position = compileImageFloating(true) // Both offsets start at zero
 * ```
 */
export function compileImageFloating(
  floating: ImageNode['floating'],
  theme?: DocxTheme,
): IFloating | undefined {
  if (!floating) {
    return undefined
  }
  if (floating === true) {
    return {
      horizontalPosition: { offset: 0 },
      verticalPosition: { offset: 0 },
    }
  }
  floating = resolveThemeTokens(floating, theme)
  return {
    horizontalPosition: { offset: toEmu(floating.x) ?? 0 },
    verticalPosition: { offset: toEmu(floating.y) ?? 0 },
    wrap: floating.wrap
      ? {
          side: TextWrappingSide.BOTH_SIDES,
          type: {
            square: TextWrappingType.SQUARE,
            tight: TextWrappingType.TIGHT,
            topAndBottom: TextWrappingType.TOP_AND_BOTTOM,
          }[floating.wrap],
        }
      : undefined,
  }
}

/**
 * Decode blobs and data URLs, recognizing raw base64 images before resolving paths.
 * @param data - Image source from the node.
 * @param resolveImage - Optional resolver for external image references.
 * @returns Decoded bytes or image data ready for metadata detection.
 *
 * @example
 *
 * ```typescript
 * const bytes = await normalizeImageData(new Blob(['abc'])) // Uint8Array of three bytes
 * ```
 */
export async function normalizeImageData(
  data: unknown,
  resolveImage?: DocxKitConfig['resolveImage'],
): Promise<string | ArrayBuffer | Buffer | Uint8Array> {
  if (typeof Blob !== 'undefined' && data instanceof Blob) {
    return new Uint8Array(await data.arrayBuffer())
  }
  if (typeof data === 'string' && data.startsWith('data:')) {
    return dataUrlToUint8Array(data)
  }
  if (typeof data === 'string') {
    const isBase64 = /^[\da-z+/]*={0,2}$/i.test(data) && data.length % 4 === 0
    if (isBase64) {
      const bytes = await dataUrlToUint8Array(`data:;base64,${data}`)
      // Recognize legacy raw base64 images before consulting a path resolver.
      // Ordinary names can also look like base64, so require an image signature.
      if (readImageMetadata(bytes)) {
        return bytes
      }
    }
    if (resolveImage) {
      try {
        return await normalizeImageData(await resolveImage(data))
      } catch (error) {
        throw createDocxKitError(
          'IMAGE_INVALID_DATA',
          { detail: `Could not resolve image: ${data}` },
          { cause: error },
        )
      }
    }
    // Preserve raw base64 support while rejecting paths before docx decodes them.
    if (!isBase64) {
      throw createDocxKitError('IMAGE_INVALID_DATA', {
        detail:
          'Image paths require docx-kit/node or config.resolveImage; otherwise supply bytes or a data URL',
      })
    }
  }
  return data as string | ArrayBuffer | Buffer | Uint8Array
}

/**
 * Convert to English Metric Units at 9,525 EMUs per 96 dpi pixel.
 */
function toEmu(value: ImageNode['width']): number | undefined {
  const pixels = toPx(value)
  return pixels === undefined ? undefined : Math.round(pixels * 9525)
}

export { dataUrlToUint8Array }
