/**
 * Plugin system type definitions for docx-kit.
 *
 * Plugins extend the document DSL with custom content types
 * (e.g. QR codes, charts, signatures).
 *
 * @module plugin
 */

import type { DocxKitConfig } from './document.js'
import type { BlockNode } from './dsl/nodes.js'
import type { DocxStyleRule } from './style.js'
import type { MaybePromise } from './utility.js'

/**
 * Built-in plugin type map.
 *
 * Users can extend this interface via module augmentation when they provide
 * their own builder wrapper that pre-registers the corresponding plugins.
 * The default builder starts with an empty registry and requires `.use()`.
 *
 * @example
 * ```ts
 * import type { BuiltinPluginMap } from '@docxkit/types'
 *
 * declare module '@docxkit/types' {
 *   interface BuiltinPluginMap {
 *     myCustomPlugin: { text: string }
 *   }
 * }
 *
 * const options: BuiltinPluginMap['myCustomPlugin'] = { text: 'Hello' }
 * ```
 */
export interface BuiltinPluginMap extends PluginRegistry {}

/**
 * A docx-kit plugin.
 *
 * Plugins have a unique `name`, an optional `setup` hook,
 * and a required `render` function that receives user options
 * and a rendering context.
 *
 * @template TName - The plugin name (string literal type)
 * @template TOptions - The shape of the user-provided options
 * @template TRender - The render output type produced by the plugin
 */
export interface DocxPlugin<
  TName extends string = string,
  TOptions = unknown,
  TRender = unknown,
> {
  /**
   * Unique plugin name, used as the node discriminator.
   */
  name: TName
  /**
   * One-time setup called when the plugin is registered.
   *
   * @returns Nothing, or a promise that resolves when setup completes
   * @throws If plugin initialization fails; asynchronous failures reject the returned promise
   *
   * @example
   *
   * ```typescript
   * import { definePlugin } from '@docxkit/core'
   *
   * const plugin = definePlugin({ name: 'demo', setup: () => console.log('Ready'), render: () => [] })
   * await plugin.setup?.() // Logs 'Ready'
   * ```
   */
  setup?: () => MaybePromise<void>
  /**
   * Render plugin content into one or more `docx` objects
   * (Paragraph, Table, etc.).
   * Document compilation accepts `docx` FileChild blocks or arrays of blocks.
   * Use `context.compileNode()` to convert DSL nodes; strings, inline runs,
   * null, and nested arrays are not document blocks.
   *
   * @param options - User-provided plugin options
   * @param context - Rendering context with helper utilities
   *
   * @example
   *
   * ```typescript
   * import { badgePlugin } from '@docxkit/plugin-badge'
   * import { createPluginTestContext } from '@docxkit/pdk'
   *
   * const block = await badgePlugin().render({ text: 'Ready' }, createPluginTestContext())
   * ```
   */
  render: (
    options: TOptions,
    context: PluginRenderContext,
  ) => MaybePromise<TRender>
}

/**
 * Type-level map of plugin name → options type.
 *
 * Constructed via `Builder.use()` chaining.
 */
export type PluginRegistry = Record<string, unknown>

/**
 * Rendering context passed to a plugin's `render()` function.
 *
 * Provides access to the document config, image utilities,
 * and the ability to compile child nodes.
 */
export interface PluginRenderContext {
  /**
   * The full document config.
   */
  config: DocxKitConfig
  /**
   * Invocation overrides after resolving stylesheet classes and theme tokens.
   * Use `createPluginStyle` to apply them to native docx constructor options.
   */
  style?: DocxStyleRule
  /**
   * Compile a child node (useful for nesting).
   *
   * @param node - Child block node to compile with the current document context
   * @returns A promise that resolves to the compiled child output
   * @throws If the child node, its styles, images, or nested plugins cannot be compiled
   *
   * @example
   *
   * ```typescript
   * import { definePlugin } from '@docxkit/core'
   *
   * const plugin = definePlugin({
   *   name: 'divider',
   *   render: (_, context) => context.compileNode({ type: 'thematicBreak' }),
   * })
   * ```
   */
  compileNode: (node: BlockNode) => Promise<unknown>
  /**
   * Utility helpers.
   */
  utils: {
    /**
     * Decode browser image inputs for use in docx image runs.
     */
    image: {
      /**
       * Convert a Blob to raw image bytes.
       *
       * @param blob - The image data as a Blob
       * @returns A promise that resolves to a Uint8Array of the image bytes
       */
      fromBlob: (blob: Blob) => Promise<Uint8Array>
      /**
       * Decode a base64 or percent-encoded data URL to raw image bytes.
       * Works in both browser and Node.js environments.
       */
      fromDataUrl: (dataUrl: string) => MaybePromise<Uint8Array>
    }
  }
}
