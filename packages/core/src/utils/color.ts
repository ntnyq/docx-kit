import namedColors from 'color-name'

/**
 * Resolve CSS named colors and expand shorthand hex for Word color,
 * shading and border options. Preserve native values such as "auto".
 */
export function normalizeHexColor(color: string): string
export function normalizeHexColor(color?: string): string | undefined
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
