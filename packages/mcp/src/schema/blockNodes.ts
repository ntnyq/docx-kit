import {
  BUILTIN_PLUGIN_SCHEMA_CONDITIONS,
  NODE_LAYOUT_SCHEMAS,
  SECTION_BREAK_SCHEMA_CONDITION,
  UNIT_VALUE_SCHEMA,
} from '@docxkit/ai'
import { referenceStyleSchemas, STYLE_RULE_SCHEMA } from './styles'

/**
 * Validation rules for one kind of document node.
 */
export interface BlockNodeDefinition {
  /**
   * Field constraints indexed by property name.
   */
  fields: Record<string, SchemaFieldRule>
  /**
   * Alternative fields of which at least one must contain a non-empty string.
   */
  requireOneOf?: readonly string[]
}

/**
 * Child collection shapes used when descending into nested nodes.
 */
export type NodeCollectionKind =
  'block' | 'inline' | 'listItem' | 'math' | 'paragraph' | 'tableRow' | 'text'

/**
 * Runtime value categories recognized by the schema validator.
 */
export type SchemaFieldKind =
  'array' | 'boolean' | 'number' | 'object' | 'string' | 'unknown'

/**
 * Constraints shared by runtime checks and generated JSON Schema.
 */
export interface SchemaFieldRule {
  /**
   * Expected value category, with unknown accepting arbitrary values.
   */
  kind: SchemaFieldKind
  /**
   * Permitted literal values.
   */
  enum?: readonly (number | string)[]
  /**
   * Require an integer for this numeric field.
   */
  integer?: boolean
  /**
   * Validation rules for the members of an array.
   */
  items?: NodeCollectionKind
  /**
   * Inclusive upper numeric bound.
   */
  maximum?: number
  /**
   * Inclusive lower numeric bound.
   */
  minimum?: number
  /**
   * Require at least one character or array element.
   */
  nonEmpty?: boolean
  /**
   * Require the property to be present on the node.
   */
  required?: boolean
}

/**
 * Describe an array with optional checks for nested items.
 */
const array = (
  required = false,
  items?: NodeCollectionKind,
): SchemaFieldRule => ({
  items,
  kind: 'array',
  required,
})
/**
 * Build a numeric rule with optional range and integer checks.
 */
const number = (
  options: Omit<SchemaFieldRule, 'kind'> = {},
): SchemaFieldRule => ({
  kind: 'number',
  ...options,
})
/**
 * Require an object value when the field is present.
 */
const object = (required = false): SchemaFieldRule => ({
  kind: 'object',
  required,
})
/**
 * Require non-empty text for mandatory string fields.
 */
const string = (required = false): SchemaFieldRule => ({
  kind: 'string',
  nonEmpty: required,
  required,
})
/**
 * Check presence without constraining the value type.
 */
const unknown = (required = false): SchemaFieldRule => ({
  kind: 'unknown',
  required,
})

/**
 * Canonical runtime metadata for every public block-node discriminator.
 *
 * MCP validation and the exposed JSON Schema are both generated from this map.
 */
export const BLOCK_NODE_DEFINITIONS = {
  /**
   * Break advancing to the next column.
   */
  columnBreak: { fields: {} },
  /**
   * Break advancing to a new page.
   */
  pageBreak: { fields: {} },
  /**
   * Horizontal divider.
   */
  thematicBreak: { fields: {} },
  /**
   * Named range for links and references.
   */
  bookmark: {
    fields: { children: array(true, 'text'), name: string(true) },
  },
  /**
   * Unordered list with a bullet marker.
   */
  bulletList: {
    fields: {
      bullet: string(),
      items: array(true, 'listItem'),
      level: number({ integer: true, maximum: 8, minimum: 0 }),
    },
  },
  /**
   * Word checkbox control.
   */
  checkbox: {
    fields: {
      alias: string(),
      checked: { kind: 'boolean' },
      checkedState: object(),
      label: string(),
      uncheckedState: object(),
    },
  },
  /**
   * Annotated range with a separate comment body.
   */
  comment: {
    fields: {
      author: string(true),
      children: array(true, 'inline'),
      comment: array(true, 'paragraph'),
      date: string(),
      initials: string(),
    },
  },
  /**
   * Text marked as deleted in tracked changes.
   */
  deletedText: {
    fields: {
      author: string(true),
      children: array(true, 'text'),
      date: string(true),
      revisionId: number({ integer: true, minimum: 0, required: true }),
    },
  },
  /**
   * Reference to a footnote body.
   */
  footnote: {
    fields: { content: array(true, 'paragraph') },
  },
  /**
   * Paragraph with a heading level.
   */
  heading: {
    fields: {
      text: string(true),
      level: number({
        enum: [1, 2, 3, 4, 5, 6],
        integer: true,
        required: true,
      }),
    },
  },
  /**
   * Link to a bookmark or external address.
   */
  hyperlink: {
    requireOneOf: ['anchor', 'url'],
    fields: {
      anchor: string(),
      children: array(true, 'text'),
      url: string(),
    },
  },
  /**
   * Embedded image.
   */
  image: {
    fields: {
      alt: string(),
      data: unknown(true),
      floating: unknown(),
      height: unknown(),
      width: unknown(),
      imageType: {
        enum: ['bmp', 'gif', 'jpeg', 'jpg', 'png'],
        kind: 'string',
      },
    },
  },
  /**
   * Text marked as inserted in tracked changes.
   */
  insertedText: {
    fields: {
      author: string(true),
      children: array(true, 'text'),
      date: string(true),
      revisionId: number({ integer: true, minimum: 0, required: true }),
    },
  },
  /**
   * Office Math expression.
   */
  math: {
    fields: { children: array(true, 'math') },
  },
  /**
   * Ordered list with numbering levels.
   */
  numberedList: {
    fields: {
      items: array(true, 'listItem'),
      level: number({ integer: true, maximum: 8, minimum: 0 }),
      start: number({ integer: true, minimum: 1 }),
      numberingFormat: {
        kind: 'string',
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
  /**
   * Paragraph containing text or inline content.
   */
  paragraph: {
    fields: { children: array(false, 'inline'), text: string() },
  },
  /**
   * Invocation of a registered plugin.
   */
  plugin: {
    fields: { name: string(true), options: unknown(true) },
  },
  /**
   * Boundary between document sections.
   */
  sectionBreak: {
    fields: { config: object() },
  },
  /**
   * Tabular data with column definitions.
   */
  table: {
    fields: {
      columns: { kind: 'array', nonEmpty: true, required: true },
      data: array(true, 'tableRow'),
      header: { kind: 'boolean' },
      striped: { kind: 'boolean' },
    },
  },
  /**
   * Positioned text container.
   */
  textBox: {
    fields: {
      box: object(true),
      children: array(false, 'inline'),
      text: string(),
    },
  },
} as const satisfies Record<string, BlockNodeDefinition>

/**
 * Discriminators shared by block validation and schema generation.
 */
export type BlockNodeType = keyof typeof BLOCK_NODE_DEFINITIONS

/**
 * Nested content contracts shared by validation and the exposed JSON Schema.
 */
export const TEXT_NODE_DEFINITION: BlockNodeDefinition = {
  fields: { text: { kind: 'string', required: true } },
}
/**
 * Rules for structured list items with inline children and nesting levels.
 */
export const LIST_ITEM_DEFINITION: BlockNodeDefinition = {
  fields: {
    children: array(false, 'inline'),
    level: number({ integer: true, maximum: 8, minimum: 0 }),
    text: string(),
  },
}
/**
 * Node types accepted inside inline content collections.
 */
export const INLINE_NODE_TYPES = [
  'bookmark',
  'checkbox',
  'comment',
  'deletedText',
  'footnote',
  'hyperlink',
  'image',
  'insertedText',
  'math',
] as const satisfies readonly BlockNodeType[]
/**
 * Recursive field definitions for Office Math expressions.
 */
export const MATH_NODE_DEFINITIONS: Record<string, BlockNodeDefinition> = {
  text: TEXT_NODE_DEFINITION,
  fraction: {
    fields: {
      denominator: array(true, 'math'),
      numerator: array(true, 'math'),
    },
  },
  function: {
    fields: { arguments: array(true, 'math'), name: array(true, 'math') },
  },
  integral: {
    fields: {
      children: array(true, 'math'),
      subScript: array(false, 'math'),
      superScript: array(false, 'math'),
    },
  },
  radical: {
    fields: { children: array(true, 'math'), degree: array(false, 'math') },
  },
  script: {
    fields: {
      children: array(true, 'math'),
      subScript: array(false, 'math'),
      superScript: array(false, 'math'),
    },
  },
  sum: {
    fields: {
      children: array(true, 'math'),
      subScript: array(false, 'math'),
      superScript: array(false, 'math'),
    },
  },
}

/**
 * Stable list of supported block discriminators.
 */
export const BLOCK_NODE_TYPES = Object.freeze(
  Object.keys(BLOCK_NODE_DEFINITIONS) as BlockNodeType[],
)

/**
 * Generate the schema alternatives for the document content array.
 *
 * @returns One schema alternative for each supported block type.
 *
 * @example
 *
 * ```typescript
 * const content = { type: 'array', items: { oneOf: buildBlockNodeJsonSchemas() } }
 * ```
 */
export function buildBlockNodeJsonSchemas(): Record<string, unknown>[] {
  return BLOCK_NODE_TYPES.map(type =>
    buildNodeJsonSchema(BLOCK_NODE_DEFINITIONS[type], type),
  )
}

/**
 * Build reusable definitions for inline nodes, lists and recursive expressions.
 *
 * @returns Named schemas for referencing child collections.
 *
 * @example
 *
 * ```typescript
 * const definitions = buildNestedNodeJsonSchemas()
 * console.log('inlineNode' in definitions) // true
 * ```
 */
export function buildNestedNodeJsonSchemas(): Record<string, unknown> {
  const text = buildNodeJsonSchema(TEXT_NODE_DEFINITION, 'text')
  return {
    textNode: { anyOf: [{ type: 'string' }, text] },
    inlineNode: {
      oneOf: [
        text,
        ...INLINE_NODE_TYPES.map(type =>
          buildNodeJsonSchema(BLOCK_NODE_DEFINITIONS[type], type),
        ),
      ],
    },
    listItemNode: {
      anyOf: [{ type: 'string' }, buildNodeJsonSchema(LIST_ITEM_DEFINITION)],
    },
    mathNode: {
      oneOf: Object.entries(MATH_NODE_DEFINITIONS).map(([type, definition]) =>
        buildNodeJsonSchema(definition, type),
      ),
    },
    paragraphNode: {
      anyOf: [
        { type: 'string' },
        buildNodeJsonSchema(BLOCK_NODE_DEFINITIONS.paragraph, 'paragraph'),
      ],
    },
  }
}

/**
 * Combine field constraints with type-specific style and layout rules.
 */
function buildNodeJsonSchema(
  definition: BlockNodeDefinition,
  type?: string,
): Record<string, unknown> {
  const required = type ? ['type'] : []
  const properties: Record<string, unknown> = type
    ? { style: { $ref: '#/definitions/styleRule' }, type: { const: type } }
    : { style: { $ref: '#/definitions/styleRule' } }

  for (const [field, rule] of Object.entries(definition.fields)) {
    properties[field] = fieldRuleToJsonSchema(rule)
    if (rule.required) {
      required.push(field)
    }
  }

  const schema: Record<string, unknown> = {
    additionalProperties: true,
    properties,
    required,
    type: 'object',
  }

  if (type === 'plugin') {
    schema.allOf = BUILTIN_PLUGIN_SCHEMA_CONDITIONS
  }

  if (type === 'sectionBreak') {
    schema.allOf = [SECTION_BREAK_SCHEMA_CONDITION]
  }

  if (type && Object.hasOwn(NODE_LAYOUT_SCHEMAS, type)) {
    const layout = NODE_LAYOUT_SCHEMAS[type as keyof typeof NODE_LAYOUT_SCHEMAS]
    Object.assign(properties, layout.properties)
  }

  if (type === 'table') {
    properties.cellStyle = STYLE_RULE_SCHEMA
    properties.headerCellStyle = STYLE_RULE_SCHEMA
    properties.columns = {
      minItems: 1,
      type: 'array',
      items: {
        required: ['key', 'title'],
        type: 'object',
        properties: {
          cellStyle: STYLE_RULE_SCHEMA,
          headerCellStyle: STYLE_RULE_SCHEMA,
          key: { minLength: 1, type: 'string' },
          title: { minLength: 1, type: 'string' },
          width: UNIT_VALUE_SCHEMA,
        },
      },
    }
  }

  if ('requireOneOf' in definition && definition.requireOneOf) {
    schema.anyOf = definition.requireOneOf.map(field => ({
      properties: { [field]: { minLength: 1, type: 'string' } },
      required: [field],
    }))
  }

  return referenceStyleSchemas(schema)
}

/**
 * Translate one field rule into its JSON Schema constraints.
 */
function fieldRuleToJsonSchema(rule: SchemaFieldRule): Record<string, unknown> {
  if (rule.kind === 'unknown') {
    return {}
  }

  const schema: Record<string, unknown> = { type: rule.kind }
  if (rule.enum) {
    schema.enum = rule.enum
  }
  if (rule.integer) {
    schema.type = 'integer'
  }
  if (rule.maximum !== undefined) {
    schema.maximum = rule.maximum
  }
  if (rule.minimum !== undefined) {
    schema.minimum = rule.minimum
  }
  if (rule.nonEmpty && rule.kind === 'array') {
    schema.minItems = 1
  }
  if (rule.nonEmpty && rule.kind === 'string') {
    schema.minLength = 1
  }
  if (rule.items) {
    schema.items = { $ref: `#/definitions/${rule.items}Node` }
  }
  return schema
}
