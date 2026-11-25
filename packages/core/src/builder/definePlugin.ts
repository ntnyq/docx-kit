import type { DocxPlugin as SharedDocxPlugin } from '@docxkit/types'

/** Keeps inferred plugin declarations tied to the public core entry point. */
export type DocxPlugin<
  TName extends string = string,
  TOptions = unknown,
  TRender = unknown,
> = SharedDocxPlugin<TName, TOptions, TRender>

/**
 * Define a type-safe plugin with full inference.
 *
 * @example
 * ```ts
 * const myPlugin = definePlugin<'badge', { text: string }>({
 *   name: 'badge',
 *   render: async (opts, ctx) => {
 *     // ... render logic
 *     return new Paragraph({ text: opts.text })
 *   },
 * })
 * ```
 */
export function definePlugin<
  const TName extends string,
  TOptions,
  TRender = unknown,
>(
  plugin: DocxPlugin<TName, TOptions, TRender>,
): DocxPlugin<TName, TOptions, TRender> {
  return plugin
}
