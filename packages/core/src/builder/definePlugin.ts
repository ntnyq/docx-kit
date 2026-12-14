import type { DocxPlugin as SharedDocxPlugin } from '@docxkit/types'

/**
 * Keeps inferred plugin declarations tied to the public core entry point.
 */
export type DocxPlugin<
  TName extends string = string,
  TOptions = unknown,
  TRender = unknown,
> = SharedDocxPlugin<TName, TOptions, TRender>

/**
 * Define a type-safe plugin with full inference.
 *
 * @template TName - Literal name used to register and invoke the plugin.
 * @template TOptions - Options accepted by its render hook.
 * @template TRender - Result before wrapping asynchronous renders in a promise.
 * @param plugin - Plugin definition with an optional setup hook.
 * @returns The original definition with its inferred types.
 *
 * @example
 * ```ts
 * import { definePlugin } from '@docxkit/core'
 * import { Paragraph } from 'docx'
 *
 * const myPlugin = definePlugin<'badge', { text: string }>({
 *   name: 'badge',
 *   render: (opts) => {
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
