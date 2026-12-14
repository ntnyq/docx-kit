import { BUILTIN_PLUGIN_OPTION_SCHEMAS } from '@docxkit/ai'
/**
 * MCP tool: get usage help for a specific plugin.
 *
 * @module mcp-server/tools/getPluginHelp
 */

import { findBuiltinPlugin } from '../plugins/catalog'
import type { DocxPlugin } from '@docxkit/core'

/**
 * Plugin help info returned by get_plugin_help.
 */
export interface PluginHelpInfo {
  /**
   * Detailed description of the plugin.
   */
  description: string
  /**
   * Plugin name.
   */
  name: string
  /**
   * Example usage in JSON DSL.
   */
  usageExample: string
  /**
   * Whether the MCP server can render this built-in plugin.
   */
  available?: boolean
  /**
   * Serializable options contract when available for a built-in plugin.
   */
  optionsSchema?: Record<string, unknown>
}

/**
 * MCP tool definition for `get_plugin_help`.
 *
 * Returns usage help and option schema for a named plugin.
 */
export const getPluginHelpToolDefinition = {
  name: 'get_plugin_help',
  description:
    'Get usage help and option details for a specific docx-kit plugin.',
  inputSchema: {
    required: ['pluginName'],
    type: 'object',
    properties: {
      pluginName: {
        description: 'The name of the plugin to get help for',
        type: 'string',
      },
    },
  },
}

/**
 * Build help info for a plugin.
 *
 * Provides a usage example based on the plugin name,
 * referencing a built-in map of known plugins.
 *
 * @param plugin - The plugin or its name
 * @returns PluginHelpInfo with description, name, and usage example
 *
 * @example
 *
 * ```typescript
 * import { buildPluginHelp } from '@docxkit/mcp'
 *
 * const help = buildPluginHelp('badge')
 * console.log(help.usageExample)
 * ```
 */
export function buildPluginHelp(plugin: string | DocxPlugin): PluginHelpInfo {
  const name = typeof plugin === 'string' ? plugin : plugin.name
  const metadata = findBuiltinPlugin(name)

  return {
    available: metadata?.available,
    name,
    description:
      metadata?.description
      ?? `Plugin: ${name}. Renders ${name} content in the document.`,
    optionsSchema: Object.hasOwn(BUILTIN_PLUGIN_OPTION_SCHEMAS, name)
      ? BUILTIN_PLUGIN_OPTION_SCHEMAS[name]
      : undefined,
    usageExample:
      metadata?.usageExample
      ?? `{ type: "plugin", name: ${JSON.stringify(name)}, options: { ... } }`,
  }
}
