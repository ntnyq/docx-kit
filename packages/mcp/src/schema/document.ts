import {
  DOCUMENT_LAYOUT_SCHEMA,
  referenceStyleSchemas,
  STYLE_SCHEMA_DEFINITIONS,
} from '@docxkit/ai'

/**
 * Schema fragment for a string containing at least one character.
 */
const nonEmptyString = { minLength: 1, type: 'string' }

/**
 * External sources remain declarative; inline plugin instances are for
 * in-process callers and are not made executable by JSON validation.
 */
const PLUGIN_SOURCES_SCHEMA = {
  type: 'array',
  items: {
    oneOf: [
      ...Object.entries({ local: 'path', npm: 'package', url: 'url' }).map(
        ([type, field]) => ({
          properties: { [field]: nonEmptyString, type: { const: type } },
          required: ['type', field],
          type: 'object',
        }),
      ),
      {
        required: ['plugin', 'type'],
        type: 'object',
        properties: {
          type: { const: 'inline' },
          plugin: {
            properties: { name: nonEmptyString },
            required: ['name', 'render'],
            type: 'object',
          },
        },
      },
    ],
  },
}

/**
 * Validate these options independently of recursive content, whose depth is
 * bounded by the node validator before traversing in-process cyclic objects.
 */
export const DOCUMENT_OPTIONS_SCHEMA = {
  definitions: STYLE_SCHEMA_DEFINITIONS,
  type: 'object',
  properties: {
    ...referenceStyleSchemas(DOCUMENT_LAYOUT_SCHEMA.properties),
    plugins: PLUGIN_SOURCES_SCHEMA,
  },
}
