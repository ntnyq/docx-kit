declare module 'highlight.js' {
  /**
   * Subset of highlight.js used to color code blocks.
   */
  interface HighlightAPI {
    /**
     * Look up a grammar by language name or alias.
     */
    getLanguage(name: string): unknown
    /**
     * Highlight source with the specified grammar.
     */
    highlight(code: string, options: { language: string }): HighlightResult
  }

  /**
   * Highlighted markup and language metadata.
   */
  interface HighlightResult {
    /**
     * HTML spans and escaped source text produced by the highlighter.
     */
    value: string
    /**
     * Language identified by the highlighter, when available.
     */
    language?: string
  }

  /**
   * Default highlighter exposed by the optional dependency.
   */
  const hljs: HighlightAPI
  export default hljs
}
