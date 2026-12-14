declare module 'color-name' {
  /**
   * CSS color names mapped to red, green and blue byte values.
   */
  const colors: Readonly<Record<string, readonly [number, number, number]>>
  export default colors
}
