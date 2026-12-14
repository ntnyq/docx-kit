/**
 * Generate LLM-friendly schema documentation and
 * OpenAI-compatible tool definitions.
 *
 * @module ai/schemaGuide
 */

import { DOCUMENT_LAYOUT_SCHEMA, NODE_LAYOUT_SCHEMAS } from './layoutSchema'
import { BUILTIN_PLUGIN_GUIDES } from './plugins'
import {
  BUILTIN_PLUGIN_OPTION_SCHEMAS,
  BUILTIN_PLUGIN_SCHEMA_CONDITIONS,
  SECTION_BREAK_SCHEMA_CONDITION,
} from './pluginSchema'
import {
  referenceStyleSchemas,
  STYLE_SCHEMA_DEFINITIONS,
} from './schemaDefinitions'
import { BUILTIN_TEMPLATES } from './templates'
import { toTemplateJsonSchema } from './templateSchema'
import type { BuiltinAiTemplate } from './templates'
import type { GenerateToolDefinitionsOptions } from './types'

/**
 * Generate a human-readable schema guide for LLMs.
 *
 * Produces a comprehensive reference document describing
 * all available node types, plugins, and their options.
 *
 * @returns Schema guide text
 *
 * @example
 *
 * ```typescript
 * import { generateSchemaGuide } from '@docxkit/ai'
 *
 * const instructions = generateSchemaGuide()
 * console.log(instructions) // Document format and supported node types
 * ```
 */
export function generateSchemaGuide(): string {
  const parts = [
    '# docx-kit Schema Reference for LLMs',
    '',
    '## Document Schema Structure',
    'A docx-kit document is defined by a `DocxSchema` object:',
    '',
    '```json',
    '{',
    '  "content": [ /* array of BlockNode objects */ ],',
    '  "styles": { /* optional: className → style rule map */ },',
    '  "page": { /* optional: page size, margins, orientation */ },',
    '  "plugins": [ /* optional: plugin sources to load */ ]',
    '}',
    '```',
    '',
    '## Block Node Types',
    '',
    '### heading',
    '```json',
    '{ "type": "heading", "level": 1, "text": "Title", "className": "h1", "style": { "fontSize": 24 } }',
    '```',
    '- `level`: 1–6 (required)',
    '- `text`: heading text (required)',
    '- `className`, `style`: optional overrides',
    '',
    '### paragraph',
    '```json',
    '{ "type": "paragraph", "text": "Body text", "className": "p" }',
    '```',
    '- `text`: plain text content',
    '- `children`: array of inline nodes (TextNode, ImageNode, HyperlinkNode)',
    '- Either `text` or `children` must be present',
    '',
    '### table',
    '```json',
    '{',
    '  "type": "table",',
    '  "columns": [{ "key": "name", "title": "Name" }, { "key": "value", "title": "Value" }],',
    '  "data": [{ "name": "Item", "value": "$10" }],',
    '  "header": true,',
    '  "bordered": true',
    '}',
    '```',
    '',
    '### bulletList',
    '```json',
    '{ "type": "bulletList", "items": ["Item 1", "Item 2"] }',
    '```',
    '',
    '### numberedList',
    '```json',
    '{ "type": "numberedList", "items": ["Step 1", "Step 2"], "start": 1 }',
    '```',
    '',
    '### image',
    '```json',
    '{ "type": "image", "data": "<raw base64 or data URL>", "width": 200, "height": 100, "alt": "Logo" }',
    '```',
    '',
    '### pageBreak',
    '```json',
    '{ "type": "pageBreak" }',
    '```',
    '',
    '### hyperlink',
    '```json',
    '{ "type": "hyperlink", "url": "https://example.com", "children": ["Click here"] }',
    '```',
    '',
    '### plugin (dynamic)',
    '```json',
    '{ "type": "plugin", "name": "pluginName", "options": { /* plugin-specific */ } }',
    '```',
    '',
    '## Plugin Part Styles',
    'All built-in plugins accept per-part styles. Paragraph parts accept background/borders/alignment/spacing/flow, text parts accept typography, and cell parts accept shading/borders/padding/width (not height).',
    'Callout styles: cell (cell style), paragraph (paragraph style), title/content (text styles).',
    'DataTable styles: headerCell/bodyCell/stripedCell (cell styles), headerParagraph/bodyParagraph/emptyParagraph (paragraph styles), headerText/bodyText/emptyText (text styles).',
    ...Object.entries(BUILTIN_PLUGIN_OPTION_SCHEMAS).map(
      ([name, schema]) =>
        `- ${name} style parts: ${Object.keys(schema.properties.styles.properties).join(', ')}`,
    ),
    'Set options.styles for one invocation or pass { styles } to the plugin factory for defaults.',
    'Precedence: built-in/theme defaults → initialization styles → common node style → invocation part styles.',
    'The same part contracts also apply inside section header/footer children (default, first and even variants).',
    'New partial borders use compiler defaults (single, 1/8 pt); changes to existing borders retain other attributes. East Asian font overrides retain the Latin font. Margin shorthand supports multiple theme tokens. docx typography, including bold/italics false, follows the same cascade.',
    'Nested fields merge, undefined retains defaults, false/0 override, arrays replace. Theme tokens such as $colors.primary and $spacing.md work in styles.',
    'PropertyTable stripedCell adds to valueCell only on every second row when striped is true. TOC parts style the explicit title; Word generates entries using its TOC document styles. Checklist common body sizes keep existing metadata proportions; explicit part sizes override scaling.',
    'stripedCell applies to every second data row only when striped is true, after bodyCell within each level. Explicit part styles can override bordered: false.',
    '',
    '## Built-in Plugins',
  ]

  for (const plugin of BUILTIN_PLUGIN_GUIDES) {
    parts.push(
      `- **${plugin.name}**: ${plugin.description}`,
      `  Example: \`${plugin.usageExample}\``,
    )
  }

  return parts.join('\n')
}

/**
 * Generate OpenAI-compatible function/tool definitions
 * for docx-kit document generation.
 *
 * Produces tool definitions that can be used with OpenAI,
 * Anthropic, or other LLM function calling APIs.
 *
 * @param options - Configuration for which tools to include
 * @returns Array of function/tool definition objects
 *
 * @example
 *
 * ```typescript
 * import { generateToolDefinitions } from '@docxkit/ai'
 *
 * const tools = generateToolDefinitions()
 * const create = tools.find(tool => tool.function.name === 'create_document')
 * ```
 */
export function generateToolDefinitions(
  options: GenerateToolDefinitionsOptions = {},
): Array<{
  type: 'function'
  function: {
    description: string
    name: string
    parameters: Record<string, unknown>
  }
}> {
  const nestedNodes = {
    items: { anyOf: [{ type: 'string' }, { $ref: '#/definitions/blockNode' }] },
    type: 'array',
  }
  const cellStyles = {
    cellStyle: { $ref: '#/definitions/styleRule' },
    headerCellStyle: { $ref: '#/definitions/styleRule' },
  }
  const tools: Array<{
    type: 'function'
    function: {
      description: string
      name: string
      parameters: Record<string, unknown>
    }
  }> = [
    {
      type: 'function',
      function: {
        name: 'create_document',
        description:
          'Create a new .docx document from a docx-kit JSON schema. The schema defines content nodes, styles, and page configuration.',
        parameters: {
          additionalProperties: true,
          required: ['content'],
          type: 'object',
          definitions: {
            ...STYLE_SCHEMA_DEFINITIONS,
            blockNode: referenceStyleSchemas({
              additionalProperties: true,
              type: 'object',
              allOf: [
                ...BUILTIN_PLUGIN_SCHEMA_CONDITIONS,
                SECTION_BREAK_SCHEMA_CONDITION,
                {
                  if: {
                    properties: { type: { const: 'table' } },
                    required: ['type'],
                  },
                  then: {
                    properties: {
                      data: {
                        items: { $ref: '#/definitions/tableRowNode' },
                        type: 'array',
                      },
                    },
                  },
                },
                ...Object.entries(NODE_LAYOUT_SCHEMAS).map(
                  ([type, layout]) => ({
                    then: layout,
                    if: {
                      properties: { type: { const: type } },
                      required: ['type'],
                    },
                  }),
                ),
              ],
              properties: {
                ...cellStyles,
                children: nestedNodes,
                comment: nestedNodes,
                content: nestedNodes,
                items: nestedNodes,
                style: { $ref: '#/definitions/styleRule' },
                type: { type: 'string' },
                columns: {
                  items: { properties: cellStyles, type: 'object' },
                  type: 'array',
                },
              },
            }),
          },
          description:
            'A docx-kit DocxSchema object defining the document content, styles, and configuration.',
          properties: {
            ...referenceStyleSchemas(DOCUMENT_LAYOUT_SCHEMA.properties),
            content: {
              items: { $ref: '#/definitions/blockNode' },
              type: 'array',
              description:
                'Ordered array of block nodes (headings, paragraphs, tables, etc.)',
            },
            styles: {
              additionalProperties: { $ref: '#/definitions/styleRule' },
              description: 'Named stylesheet entries (className → style rule)',
              type: 'object',
            },
          },
        },
      },
    },
    {
      type: 'function',
      function: {
        name: 'validate_schema',
        description:
          'Validate a docx-kit JSON schema. Checks node types, required fields, and plugin references.',
        parameters: {
          required: ['schema'],
          type: 'object',
          properties: {
            schema: {
              additionalProperties: true,
              description: 'The DocxSchema to validate',
              type: 'object',
            },
          },
        },
      },
    },
  ]

  // List plugins tool
  if (options.plugins && options.plugins.length > 0) {
    tools.push({
      type: 'function',
      function: {
        name: 'list_plugins',
        description:
          'List available docx-kit plugins and their option schemas.',
        parameters: {
          type: 'object',
          properties: {
            filter: {
              description: 'Optional filter by plugin name pattern',
              type: 'string',
            },
          },
        },
      },
    })
  }

  // Template-based tools
  if (options.template) {
    const template = BUILTIN_TEMPLATES.find(t => t.name === options.template)
    if (template) {
      tools.push(...generateTemplateTools(template))
    }
  }

  // Always include list_templates
  tools.push({
    type: 'function',
    function: {
      name: 'list_templates',
      description:
        'List all available docx-kit AI templates for document generation.',
      parameters: {
        properties: {},
        type: 'object',
      },
    },
  })

  return tools
}

/**
 * Generate tool definitions for a specific template.
 */
function generateTemplateTools(template: BuiltinAiTemplate): Array<{
  type: 'function'
  function: {
    description: string
    name: string
    parameters: Record<string, unknown>
  }
}> {
  return [
    {
      type: 'function',
      function: {
        description: `Generate a ${template.name} document using the docx-kit AI template. ${template.description}`,
        name: `apply_template_${template.name}`,
        parameters: toTemplateJsonSchema(template.schema),
      },
    },
  ]
}
