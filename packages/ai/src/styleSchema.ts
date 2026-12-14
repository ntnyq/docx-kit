import type {
  CellStyleRule,
  DocxStyleRule,
  ParagraphStyleRule,
  TextStyleRule,
} from '@docxkit/core'

/**
 * Signed decimal syntax including optional scientific notation.
 */
const numberPattern = '-?(?:\\d+(?:\\.\\d+)?|\\.\\d+)(?:[eE][+-]?\\d+)?'
/**
 * Theme token syntax for colors, fonts, font sizes and spacing.
 */
const tokenPattern = '\\$(?:colors|fonts|fontSize|spacing)\\.[^\\s]+'
/**
 * Absolute length with a unit or a reference to a theme value.
 */
const lengthPattern = `(?:${numberPattern}(?:cm|in|mm|pt|px)|${tokenPattern})`
/**
 * One shorthand component, also accepting a unitless number.
 */
const shorthandPartPattern = `(?:${numberPattern}|${lengthPattern})`

/**
 * Shared style contracts for the MCP resource and runtime validation.
 */
export const ABSOLUTE_LENGTH_SCHEMA = {
  anyOf: [
    { type: 'number' },
    { pattern: `^${lengthPattern}$`, type: 'string' },
  ],
}

/**
 * Lengths that also allow percentages, such as column widths.
 */
export const UNIT_VALUE_SCHEMA = {
  anyOf: [
    ...ABSOLUTE_LENGTH_SCHEMA.anyOf,
    { pattern: `^${numberPattern}%$`, type: 'string' },
  ],
}

/**
 * Schema for textual style values.
 */
const string = { type: 'string' }
/**
 * Schema for formatting switches.
 */
const boolean = { type: 'boolean' }
/**
 * Schema for numeric style values.
 */
const number = { type: 'number' }
/**
 * Single length or multi-value margin shorthand.
 */
const margin = {
  anyOf: [
    ABSOLUTE_LENGTH_SCHEMA,
    {
      pattern: `^${shorthandPartPattern}(?:\\s+${shorthandPartPattern})(?:(?:\\s+${shorthandPartPattern}){2})?$`,
      type: 'string',
    },
  ],
}
/**
 * Allowed stroke styles, widths and colors for one border.
 */
const border = {
  additionalProperties: false,
  type: 'object',
  properties: {
    color: string,
    style: { enum: ['dashed', 'dotted', 'double', 'none', 'single'] },
    width: ABSOLUTE_LENGTH_SCHEMA,
  },
}

/**
 * Shared property rules used to derive each part-specific schema.
 */
const properties = {
  allCaps: boolean,
  backgroundColor: string,
  bold: boolean,
  border,
  borderBottom: border,
  borderLeft: border,
  borderRight: border,
  borderTop: border,
  characterSpacing: number,
  color: string,
  docx: { additionalProperties: true, type: 'object' },
  doubleStrike: boolean,
  emboss: boolean,
  fontFamily: string,
  fontFamilyEastAsia: string,
  fontSize: ABSOLUTE_LENGTH_SCHEMA,
  fontStyle: { enum: ['italic', 'normal'] },
  height: ABSOLUTE_LENGTH_SCHEMA,
  imprint: boolean,
  italic: boolean,
  keepLines: boolean,
  keepNext: boolean,
  letterSpacing: ABSOLUTE_LENGTH_SCHEMA,
  lineHeight: ABSOLUTE_LENGTH_SCHEMA,
  margin,
  marginBottom: ABSOLUTE_LENGTH_SCHEMA,
  marginLeft: ABSOLUTE_LENGTH_SCHEMA,
  marginRight: ABSOLUTE_LENGTH_SCHEMA,
  marginTop: ABSOLUTE_LENGTH_SCHEMA,
  outlineLevel: number,
  pageBreakBefore: boolean,
  rightToLeft: boolean,
  smallCaps: boolean,
  strike: boolean,
  subScript: boolean,
  superScript: boolean,
  textAlign: { enum: ['center', 'justify', 'left', 'right'] },
  textIndent: ABSOLUTE_LENGTH_SCHEMA,
  underline: { anyOf: [boolean, { enum: ['double', 'single'] }] },
  verticalAlign: { enum: ['bottom', 'middle', 'top'] },
  widowControl: boolean,
  width: UNIT_VALUE_SCHEMA,
  fontWeight: {
    enum: ['bold', 'normal', 100, 200, 300, 400, 500, 600, 700, 800, 900],
  },
  highlight: {
    enum: [
      'black',
      'blue',
      'cyan',
      'darkBlue',
      'darkCyan',
      'darkGray',
      'darkGreen',
      'darkMagenta',
      'darkRed',
      'darkYellow',
      'green',
      'lightGray',
      'magenta',
      'none',
      'red',
      'white',
      'yellow',
    ],
  },
  tabStops: {
    type: 'array',
    items: {
      additionalProperties: false,
      required: ['position', 'type'],
      type: 'object',
      properties: {
        leader: { enum: ['dot', 'hyphen', 'middleDot', 'none', 'underscore'] },
        position: ABSOLUTE_LENGTH_SCHEMA,
        type: {
          enum: [
            'bar',
            'center',
            'clear',
            'decimal',
            'end',
            'left',
            'num',
            'right',
            'start',
          ],
        },
      },
    },
  },
} satisfies Record<keyof DocxStyleRule, Record<string, unknown>>

/**
 * Node style schema that also accepts additional properties.
 */
export const STYLE_RULE_SCHEMA = {
  additionalProperties: true,
  description: 'CSS-like style properties for a node',
  type: 'object',
  properties: {
    ...properties,
    extends: {
      anyOf: [string, { items: string, type: 'array' }],
    },
  },
}

/**
 * Select only the properties supported by each plugin part.
 */
function partSchema(keys: readonly (keyof DocxStyleRule)[]) {
  return {
    additionalProperties: false,
    properties: Object.fromEntries(keys.map(key => [key, properties[key]])),
    type: 'object',
  }
}

/**
 * Style keys applicable to table cells.
 */
const cellKeys = {
  backgroundColor: true,
  border: true,
  borderBottom: true,
  borderLeft: true,
  borderRight: true,
  borderTop: true,
  margin: true,
  marginBottom: true,
  marginLeft: true,
  marginRight: true,
  marginTop: true,
  verticalAlign: true,
  width: true,
} satisfies Record<keyof Omit<CellStyleRule, 'height'>, true>
/**
 * Style keys applicable to paragraph layout.
 */
const paragraphKeys = {
  backgroundColor: true,
  border: true,
  borderBottom: true,
  borderLeft: true,
  borderRight: true,
  borderTop: true,
  keepLines: true,
  keepNext: true,
  lineHeight: true,
  margin: true,
  marginBottom: true,
  marginLeft: true,
  marginRight: true,
  marginTop: true,
  outlineLevel: true,
  pageBreakBefore: true,
  tabStops: true,
  textAlign: true,
  textIndent: true,
  widowControl: true,
} satisfies Record<keyof ParagraphStyleRule, true>
/**
 * Style keys applicable to text runs.
 */
const textKeys = {
  allCaps: true,
  backgroundColor: true,
  bold: true,
  characterSpacing: true,
  color: true,
  docx: true,
  doubleStrike: true,
  emboss: true,
  fontFamily: true,
  fontFamilyEastAsia: true,
  fontSize: true,
  fontStyle: true,
  fontWeight: true,
  highlight: true,
  imprint: true,
  italic: true,
  letterSpacing: true,
  rightToLeft: true,
  smallCaps: true,
  strike: true,
  subScript: true,
  superScript: true,
  underline: true,
} satisfies Record<keyof TextStyleRule, true>

/**
 * Allowed cell styling for plugin parts.
 */
export const CELL_STYLE_SCHEMA = partSchema(
  Object.keys(cellKeys) as (keyof CellStyleRule)[],
)
/**
 * Allowed paragraph styling for plugin parts.
 */
export const PARAGRAPH_STYLE_SCHEMA = partSchema(
  Object.keys(paragraphKeys) as (keyof ParagraphStyleRule)[],
)
/**
 * Allowed run styling for plugin parts.
 */
export const TEXT_STYLE_SCHEMA = partSchema(
  Object.keys(textKeys) as (keyof TextStyleRule)[],
)
