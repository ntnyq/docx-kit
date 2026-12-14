/**
 * MCP tool: list available docx-kit plugins.
 *
 * @module mcp-server/tools/listPlugins
 */

import { BUILTIN_PLUGIN_CATALOG } from '../plugins/catalog'
import type { DocxPlugin } from '@docxkit/core'

/**
 * Plugin info returned by the list_plugins tool.
 */
export interface PluginInfo {
  /**
   * Plugin description (derived from name and render signature).
   */
  description: string
  /**
   * Plugin name.
   */
  name: string
}

/**
 * Build plugin info for built-in plugins available in the Node.js MCP server.
 *
 * @param filter - Optional case-insensitive substring used to match plugin names
 * @returns Matching built-in plugin names and descriptions in catalog order
 *
 * @example
 *
 * ```typescript
 * import { buildBuiltinPluginInfoList } from '@docxkit/mcp'
 *
 * const badges = buildBuiltinPluginInfoList('BADGE')
 * console.log(badges[0].name) // 'badge'
 * ```
 */
export function buildBuiltinPluginInfoList(filter?: string): PluginInfo[] {
  const normalizedFilter = filter?.toLowerCase()
  return BUILTIN_PLUGIN_CATALOG.filter(
    plugin =>
      plugin.available
      && (!normalizedFilter
        || plugin.name.toLowerCase().includes(normalizedFilter)),
  ).map(plugin => ({
    description: plugin.description,
    name: plugin.name,
  }))
}

/**
 * MCP tool definition for `list_plugins`.
 *
 * Returns metadata for all registered plugins.
 */
export const listPluginsToolDefinition = {
  name: 'list_plugins',
  description:
    'List all available docx-kit plugins with their names and descriptions.',
  inputSchema: {
    type: 'object',
    properties: {
      filter: {
        description: 'Optional name filter pattern',
        type: 'string',
      },
    },
  },
}

/**
 * Build plugin info from a list of DocxPlugin instances.
 *
 * Optionally filters by a case-insensitive name substring.
 *
 * @param plugins - Registered plugins
 * @param filter - Optional name filter pattern (case-insensitive)
 * @returns Array of PluginInfo objects
 *
 * @example
 *
 * ```typescript
 * import { buildPluginInfoList } from '@docxkit/mcp'
 *
 * const plugins = [{ name: 'chart', render: () => [] }]
 * console.log(buildPluginInfoList(plugins, 'art')[0].name) // 'chart'
 * ```
 */
export function buildPluginInfoList(
  plugins: DocxPlugin[],
  filter?: string,
): PluginInfo[] {
  const allInfo: PluginInfo[] = plugins.map(p => ({
    description: `Built-in docx-kit plugin: ${p.name}`,
    name: p.name,
  }))

  if (filter) {
    return allInfo.filter(p =>
      p.name.toLowerCase().includes(filter.toLowerCase()),
    )
  }

  return allInfo
}
