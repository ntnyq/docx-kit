import namedColors from 'color-name'

/**
 * Resolve CSS named colors and expand shorthand hex for Word color,
 * shading and border options. Preserve native values such as "auto".
 *
 * @param color - CSS color name, hex value or native Word color.
 * @returns The color value for Word formatting options.
 *
 * @example
 *
 * ```typescript
 * import { normalizeHexColor } from '@docxkit/core'
 *
 * console.log(normalizeHexColor('#abc')) // 'aabbcc'
 * ```
 */
export function normalizeHexColor(color: string): string
/**
 * Normalize an optional color, preserving an absent value.
 *
 * @param color - CSS color name, hex value or native Word color.
 * @returns The normalized color, preserving undefined when omitted.
 *
 * @example
 *
 * ```typescript
 * import { normalizeHexColor } from '@docxkit/core'
 *
 * console.log(normalizeHexColor(undefined)) // undefined
 * ```
 */
export function normalizeHexColor(color?: string): string | undefined
/**
 * Convert names and shorthand hex to Word color values without a leading hash.
 *
 * @param color - CSS color name, hex value or native Word color.
 * @returns The normalized color, preserving undefined when omitted.
 *
 * @example
 *
 * ```typescript
 * import { normalizeHexColor } from '@docxkit/core'
 *
 * console.log(normalizeHexColor('red')) // 'FF0000'
 * ```
 */
export function normalizeHexColor(color?: string): string | undefined {
  if (color == null) {
    return undefined
  }
  const name = color.toLowerCase()
  if (Object.hasOwn(namedColors, name)) {
    return namedColors[name]
      .map(channel => channel.toString(16).padStart(2, '0'))
      .join('')
      .toUpperCase()
  }
  const hex = color.replace(/^#/, '')
  return /^[\da-f]{3}$/i.test(hex)
    ? [...hex].map(char => char.repeat(2)).join('')
    : hex
}
