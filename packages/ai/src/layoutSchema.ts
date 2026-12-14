import {
  ABSOLUTE_LENGTH_SCHEMA,
  STYLE_RULE_SCHEMA,
  UNIT_VALUE_SCHEMA,
} from './styleSchema'

/**
 * Serializable page options shared by the resource and runtime validator.
 */
const PAGE_SCHEMA = {
  type: 'object',
  properties: {
    footerDistance: ABSOLUTE_LENGTH_SCHEMA,
    gutter: ABSOLUTE_LENGTH_SCHEMA,
    headerDistance: ABSOLUTE_LENGTH_SCHEMA,
    margin: STYLE_RULE_SCHEMA.properties.margin,
    orientation: { enum: ['landscape', 'portrait'], type: 'string' },
    borders: {
      type: 'object',
      properties: {
        bottom: STYLE_RULE_SCHEMA.properties.border,
        display: { enum: ['allPages', 'firstPage', 'notFirstPage'] },
        left: STYLE_RULE_SCHEMA.properties.border,
        offsetFrom: { enum: ['page', 'text'] },
        right: STYLE_RULE_SCHEMA.properties.border,
        top: STYLE_RULE_SCHEMA.properties.border,
        zOrder: { enum: ['back', 'front'] },
      },
    },
    pageNumber: {
      type: 'object',
      properties: {
        start: { minimum: 0, type: 'integer' },
        format: {
          enum: [
            'decimal',
            'lowerLetter',
            'lowerRoman',
            'upperLetter',
            'upperRoman',
          ],
        },
      },
    },
    size: {
      anyOf: [
        { enum: ['A3', 'A4', 'Legal', 'Letter'] },
        {
          required: ['height', 'width'],
          type: 'object',
          properties: {
            height: ABSOLUTE_LENGTH_SCHEMA,
            width: ABSOLUTE_LENGTH_SCHEMA,
          },
        },
      ],
    },
  },
}

/**
 * Object schema with addressable layout fields shared by document validators.
 */
interface LayoutSchema extends Record<string, unknown> {
  /**
   * Rules keyed by the document or node layout property.
   */
  properties: Record<string, object>
  /**
   * Restrict layout settings to an object.
   */
  type: 'object'
}

/**
 * Layout fields accepted at the root of an AI-generated document.
 */
export const DOCUMENT_LAYOUT_SCHEMA: LayoutSchema = {
  type: 'object',
  properties: {
    page: PAGE_SCHEMA,
    defaults: {
      type: 'object',
      properties: {
        cell: STYLE_RULE_SCHEMA,
        image: STYLE_RULE_SCHEMA,
        paragraph: STYLE_RULE_SCHEMA,
        table: STYLE_RULE_SCHEMA,
        text: STYLE_RULE_SCHEMA,
      },
    },
    theme: {
      type: 'object',
      properties: {
        fontSize: {
          additionalProperties: ABSOLUTE_LENGTH_SCHEMA,
          type: 'object',
        },
        spacing: {
          additionalProperties: UNIT_VALUE_SCHEMA,
          type: 'object',
          properties: {
            lg: ABSOLUTE_LENGTH_SCHEMA,
            md: ABSOLUTE_LENGTH_SCHEMA,
            sm: ABSOLUTE_LENGTH_SCHEMA,
            xl: ABSOLUTE_LENGTH_SCHEMA,
            xs: ABSOLUTE_LENGTH_SCHEMA,
          },
        },
      },
    },
  },
}

/**
 * Horizontal and vertical offsets expressed as absolute lengths.
 */
const offsets = { x: ABSOLUTE_LENGTH_SCHEMA, y: ABSOLUTE_LENGTH_SCHEMA }

/**
 * Layout fields used by AI tools, the MCP resource and the runtime validator.
 * Only table and cell widths have a percentage reference.
 */
export const NODE_LAYOUT_SCHEMAS: Record<
  'image' | 'sectionBreak' | 'table' | 'textBox',
  LayoutSchema
> = {
  image: {
    type: 'object',
    properties: {
      height: ABSOLUTE_LENGTH_SCHEMA,
      width: ABSOLUTE_LENGTH_SCHEMA,
      floating: {
        anyOf: [{ type: 'boolean' }, { properties: offsets, type: 'object' }],
      },
    },
  },
  sectionBreak: {
    type: 'object',
    properties: {
      config: {
        type: 'object',
        properties: {
          page: PAGE_SCHEMA,
          columns: {
            type: 'object',
            properties: {
              spacing: ABSOLUTE_LENGTH_SCHEMA,
              columns: {
                type: 'array',
                items: {
                  required: ['width'],
                  type: 'object',
                  properties: {
                    spacing: ABSOLUTE_LENGTH_SCHEMA,
                    width: ABSOLUTE_LENGTH_SCHEMA,
                  },
                },
              },
            },
          },
          lineNumbers: {
            properties: { distance: ABSOLUTE_LENGTH_SCHEMA },
            type: 'object',
          },
        },
      },
    },
  },
  table: {
    type: 'object',
    properties: {
      width: UNIT_VALUE_SCHEMA,
      borders: {
        type: 'object',
        properties: {
          bottom: STYLE_RULE_SCHEMA.properties.border,
          insideHorizontal: STYLE_RULE_SCHEMA.properties.border,
          insideVertical: STYLE_RULE_SCHEMA.properties.border,
          left: STYLE_RULE_SCHEMA.properties.border,
          right: STYLE_RULE_SCHEMA.properties.border,
          top: STYLE_RULE_SCHEMA.properties.border,
        },
      },
      columns: {
        items: { properties: { width: UNIT_VALUE_SCHEMA }, type: 'object' },
        type: 'array',
      },
      floating: {
        type: 'object',
        properties: {
          ...offsets,
          bottomFromText: ABSOLUTE_LENGTH_SCHEMA,
          leftFromText: ABSOLUTE_LENGTH_SCHEMA,
          rightFromText: ABSOLUTE_LENGTH_SCHEMA,
          topFromText: ABSOLUTE_LENGTH_SCHEMA,
        },
      },
    },
  },
  textBox: {
    type: 'object',
    properties: {
      box: {
        required: ['width'],
        type: 'object',
        properties: {
          height: ABSOLUTE_LENGTH_SCHEMA,
          left: ABSOLUTE_LENGTH_SCHEMA,
          top: ABSOLUTE_LENGTH_SCHEMA,
          width: ABSOLUTE_LENGTH_SCHEMA,
        },
      },
    },
  },
}
