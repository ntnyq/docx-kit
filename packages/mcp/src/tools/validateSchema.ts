/**
 * MCP tool: validate a docx-kit JSON schema.
 *
 * @module mcp-server/tools/validateSchema
 */

import {
  NODE_LAYOUT_SCHEMAS,
  referenceStyleSchemas,
  STYLE_SCHEMA_DEFINITIONS,
} from '@docxkit/ai'
import Ajv from 'ajv'
import {
  BLOCK_NODE_DEFINITIONS,
  INLINE_NODE_TYPES,
  LIST_ITEM_DEFINITION,
  MATH_NODE_DEFINITIONS,
  TEXT_NODE_DEFINITION,
} from '../schema/blockNodes'
import { DOCUMENT_OPTIONS_SCHEMA } from '../schema/document'
import { validatePluginOptions } from './validatePluginOptions'
import { validateStyle } from './validateStyle'
import type {
  BlockNodeDefinition,
  BlockNodeType,
  NodeCollectionKind,
  SchemaFieldRule,
} from '../schema/blockNodes'

/**
 * Collect all document constraint failures in a single pass.
 */
const ajv = new Ajv({ allErrors: true })
/**
 * Compiled validator for document-level options.
 */
const validateOptions = ajv.compile(DOCUMENT_OPTIONS_SCHEMA)
/**
 * Check per-cell style hints on a table row.
 */
const validateRow = ajv.compile({
  ...STYLE_SCHEMA_DEFINITIONS.tableRowNode,
  definitions: STYLE_SCHEMA_DEFINITIONS,
})
/**
 * Compiled layout checks indexed by the node discriminator.
 */
const layoutValidators = new Map(
  Object.entries(NODE_LAYOUT_SCHEMAS).map(([type, schema]) => [
    type,
    ajv.compile({
      ...referenceStyleSchemas(schema),
      definitions: STYLE_SCHEMA_DEFINITIONS,
    }),
  ]),
)

/**
 * Output from the validate_schema MCP tool.
 */
export interface ValidateSchemaOutput {
  /**
   * List of validation errors (empty if valid).
   */
  errors: ValidationError[]
  /**
   * Whether the schema is valid.
   */
  valid: boolean
}

/**
 * Validation error detail.
 */
export interface ValidationError {
  /**
   * Error description.
   */
  message: string
  /**
   * JSON path to the invalid field.
   */
  path: string
}

/**
 * MCP tool definition for `validate_schema`.
 *
 * Validates a docx-kit JSON schema and returns
 * detailed error information.
 */
export const validateSchemaToolDefinition = {
  name: 'validate_schema',
  description:
    'Validate a docx-kit JSON schema. Checks node types, required fields, and structural correctness.',
  inputSchema: {
    required: ['schema'],
    type: 'object',
    properties: {
      schema: {
        description: 'The DocxSchema JSON object to validate',
        type: 'object',
      },
    },
  },
}

/**
 * Validate a DocxSchema object.
 *
 * Checks for:
 * - Required `content` array
 * - Valid node types in content
 * - Required fields per node type
 *
 * @param schema - The schema to validate
 * @returns Validation result with errors
 *
 * @example
 *
 * ```typescript
 * import { validateSchema } from '@docxkit/mcp'
 *
 * const result = validateSchema({ content: [{ type: 'pageBreak' }] })
 * console.log(result.valid) // true
 * ```
 */
export function validateSchema(schema: unknown): ValidateSchemaOutput {
  const errors: ValidationError[] = []
  const doc = schema as Record<string, unknown> | undefined
  const content = doc?.content
  if (!validateOptions(schema)) {
    for (const error of validateOptions.errors ?? []) {
      const field =
        error.keyword === 'required' ? error.params.missingProperty : undefined
      errors.push({
        message: `Document options ${error.message ?? 'are invalid'}`,
        path: `${error.instancePath}${typeof field === 'string' ? `/${escapePointer(field)}` : ''}`,
      })
    }
  }
  if (doc?.styles !== undefined) {
    if (isRecord(doc.styles)) {
      for (const [name, style] of Object.entries(doc.styles)) {
        validateStyle(style, `/styles/${escapePointer(name)}`, errors)
      }
    } else {
      errors.push({ message: 'Styles must be an object', path: '/styles' })
    }
  }

  if (!content) {
    errors.push({
      message: 'Required field "content" is missing',
      path: '/content',
    })
  } else if (Array.isArray(content)) {
    for (const [i, element] of content.entries()) {
      const node = element as Record<string, unknown>
      if (typeof node !== 'object' || node === null) {
        errors.push({
          message: `Node at index ${i} must be an object`,
          path: `/content/${i}`,
        })
        continue
      }

      const nodeType = node.type
      if (typeof nodeType !== 'string' || nodeType.length === 0) {
        errors.push({
          message: `Node at index ${i} missing required "type" field`,
          path: `/content/${i}/type`,
        })
        continue
      }

      if (!Object.hasOwn(BLOCK_NODE_DEFINITIONS, nodeType)) {
        errors.push({
          message: `Invalid node type "${nodeType}" at index ${i}`,
          path: `/content/${i}/type`,
        })
        continue
      }

      validateNode(node, nodeType as BlockNodeType, `/content/${i}`, errors)
    }
  } else {
    errors.push({
      message: 'Field "content" must be an array',
      path: '/content',
    })
  }

  return {
    errors,
    valid: errors.length === 0,
  }
}

/**
 * Select the indefinite article for a field type in a validation message.
 */
function article(kind: string): string {
  return kind === 'array' || kind === 'object' ? 'an' : 'a'
}

/**
 * Escape a single JSON Pointer segment, encoding tildes before slashes.
 */
function escapePointer(value: string): string {
  return value.replaceAll('~', '~0').replaceAll('/', '~1')
}

/**
 * Check for at least one character, including whitespace.
 */
function isNonEmptyString(value: unknown): value is string {
  return typeof value === 'string' && value.length > 0
}

/**
 * Narrow a JSON value to a non-null object excluding arrays.
 */
function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === 'object' && value !== null && !Array.isArray(value)
}

/**
 * Check the runtime value against its declared field category.
 */
function matchesKind(value: unknown, kind: SchemaFieldRule['kind']): boolean {
  switch (kind) {
    case 'array':
      return Array.isArray(value)
    case 'boolean':
      return typeof value === 'boolean'
    case 'number':
      return typeof value === 'number' && Number.isFinite(value)
    case 'object':
      return (
        Boolean(value) && typeof value === 'object' && !Array.isArray(value)
      )
    case 'string':
      return typeof value === 'string'
    case 'unknown':
      return true
  }
}

/**
 * Validate nested elements according to their allowed collection kind and depth.
 */
function validateCollection(
  nodes: unknown[],
  kind: NodeCollectionKind,
  path: string,
  errors: ValidationError[],
  depth: number,
) {
  // Bound recursion for deeply nested document content before visiting children.
  if (depth > 64) {
    errors.push({ message: 'Content nesting exceeds 64 levels', path })
    return
  }
  for (const [index, node] of nodes.entries()) {
    const nodePath = `${path}/${index}`
    if (kind === 'tableRow') {
      if (!validateRow(node)) {
        for (const error of validateRow.errors ?? []) {
          errors.push({
            path: nodePath + error.instancePath,
            message: error.instancePath
              ? `Cell style ${error.message ?? 'is invalid'}`
              : 'Table data row must be an object',
          })
        }
      }
      continue
    }
    if (
      typeof node === 'string'
      && ['listItem', 'paragraph', 'text'].includes(kind)
    ) {
      continue
    }
    if (!isRecord(node)) {
      errors.push({ message: `Expected a ${kind} node`, path: nodePath })
      continue
    }
    if (kind === 'listItem') {
      validateDefinition(node, LIST_ITEM_DEFINITION, nodePath, errors, depth)
      continue
    }
    const type = node.type
    if (typeof type === 'string') {
      if (kind === 'math' && Object.hasOwn(MATH_NODE_DEFINITIONS, type)) {
        validateDefinition(
          node,
          MATH_NODE_DEFINITIONS[type],
          nodePath,
          errors,
          depth,
        )
        continue
      }
      if (type === 'text' && (kind === 'text' || kind === 'inline')) {
        validateDefinition(node, TEXT_NODE_DEFINITION, nodePath, errors, depth)
        continue
      }
      const isAllowed =
        kind === 'block'
        || (kind === 'paragraph' && type === 'paragraph')
        || (kind === 'inline'
          && (INLINE_NODE_TYPES as readonly string[]).includes(type))
      if (isAllowed && Object.hasOwn(BLOCK_NODE_DEFINITIONS, type)) {
        validateNode(node, type as BlockNodeType, nodePath, errors, depth)
        continue
      }
    }
    errors.push({
      message: `Invalid ${kind} node type: ${String(type)}`,
      path: `${nodePath}/type`,
    })
  }
}

/**
 * Check required fields, alternatives and constraints from a node definition.
 */
function validateDefinition(
  node: Record<string, unknown>,
  definition: BlockNodeDefinition,
  path: string,
  errors: ValidationError[],
  depth: number,
) {
  if (node.style !== undefined) {
    validateStyle(node.style, `${path}/style`, errors)
  }
  for (const [field, rule] of Object.entries(definition.fields)) {
    const hasField = Object.hasOwn(node, field)
    if (rule.required && !hasField) {
      errors.push({
        message: `${String(node.type ?? 'List item')} node missing required "${field}" field`,
        path: `${path}/${field}`,
      })
      continue
    }
    if (hasField) {
      validateField(node[field], field, rule, path, errors, depth)
    }
  }

  if (
    'requireOneOf' in definition
    && definition.requireOneOf
    && !definition.requireOneOf.some(field => isNonEmptyString(node[field]))
  ) {
    errors.push({
      message: `${String(node.type)} node requires one of: ${definition.requireOneOf.join(', ')}`,
      path,
    })
  }
}

/**
 * Apply scalar constraints and descend into typed array items.
 */
function validateField(
  value: unknown,
  field: string,
  rule: SchemaFieldRule,
  path: string,
  errors: ValidationError[],
  depth = 0,
) {
  if (rule.kind !== 'unknown' && !matchesKind(value, rule.kind)) {
    errors.push({
      message: `Field "${field}" must be ${article(rule.kind)} ${rule.kind}`,
      path: `${path}/${field}`,
    })
    return
  }

  if (rule.enum && !rule.enum.includes(value as never)) {
    errors.push({
      message: `Field "${field}" must be one of: ${rule.enum.join(', ')}`,
      path: `${path}/${field}`,
    })
  }

  if (typeof value === 'number') {
    if (rule.integer && !Number.isInteger(value)) {
      errors.push({
        message: `Field "${field}" must be an integer`,
        path: `${path}/${field}`,
      })
    }
    if (rule.minimum !== undefined && value < rule.minimum) {
      errors.push({
        message: `Field "${field}" must be at least ${rule.minimum}`,
        path: `${path}/${field}`,
      })
    }
    if (rule.maximum !== undefined && value > rule.maximum) {
      errors.push({
        message: `Field "${field}" must be at most ${rule.maximum}`,
        path: `${path}/${field}`,
      })
    }
  }

  if (rule.nonEmpty && Array.isArray(value) && value.length === 0) {
    errors.push({
      message: `Field "${field}" must not be empty`,
      path: `${path}/${field}`,
    })
  }
  if (rule.nonEmpty && typeof value === 'string' && value.length === 0) {
    errors.push({
      message: `Field "${field}" must not be empty`,
      path: `${path}/${field}`,
    })
  }
  if (rule.items && Array.isArray(value)) {
    validateCollection(value, rule.items, `${path}/${field}`, errors, depth + 1)
  }
}

/**
 * Validate nested content in each header and footer variant.
 */
function validateHeaderFooters(
  config: unknown,
  path: string,
  errors: ValidationError[],
  depth: number,
) {
  if (!isRecord(config)) {
    return
  }
  for (const field of ['header', 'footer']) {
    const variants = config[field]
    if (variants === undefined) {
      continue
    }
    if (!isRecord(variants)) {
      errors.push({
        message: `${field} must be an object`,
        path: `${path}/${field}`,
      })
      continue
    }
    for (const key of ['default', 'first', 'even']) {
      const content = variants[key]
      if (content === undefined) {
        continue
      }
      const contentPath = `${path}/${field}/${key}/children`
      if (!isRecord(content) || !Array.isArray(content.children)) {
        errors.push({
          message: 'Header/footer children must be an array',
          path: contentPath,
        })
        continue
      }
      // Header/footer strings are shorthand paragraphs, unlike ordinary blocks.
      validateCollection(
        content.children.map(child =>
          typeof child === 'string'
            ? { text: child, type: 'paragraph' }
            : child,
        ),
        'block',
        contentPath,
        errors,
        depth,
      )
    }
  }
}

/**
 * Apply shared and node-specific checks at the supplied JSON Pointer.
 */
function validateNode(
  node: Record<string, unknown>,
  nodeType: BlockNodeType,
  path: string,
  errors: ValidationError[],
  depth = 0,
) {
  const definition = BLOCK_NODE_DEFINITIONS[nodeType]

  const previousErrorCount = errors.length
  validateDefinition(node, definition, path, errors, depth)

  const validateLayout = layoutValidators.get(nodeType)
  if (validateLayout && !validateLayout(node)) {
    // A length's anyOf alternatives can fail at the same JSON Pointer.
    const reported = new Set(
      errors.slice(previousErrorCount).map(error => error.path),
    )
    for (const error of validateLayout.errors ?? []) {
      const field =
        error.keyword === 'required' ? error.params.missingProperty : undefined
      const pointer =
        path + error.instancePath + (field ? `/${escapePointer(field)}` : '')
      if (!reported.has(pointer)) {
        reported.add(pointer)
        errors.push({ message: 'Invalid document layout value', path: pointer })
      }
    }
  }

  if (nodeType === 'plugin') {
    validatePluginOptions(node.name, node.options, `${path}/options`, errors)
  }
  if (nodeType === 'sectionBreak') {
    validateHeaderFooters(node.config, `${path}/config`, errors, depth + 1)
  }
  if (nodeType === 'table') {
    validateTableColumns(node.columns, path, errors)
    for (const field of ['cellStyle', 'headerCellStyle']) {
      if (node[field] !== undefined && typeof node[field] !== 'function') {
        validateStyle(node[field], `${path}/${field}`, errors)
      }
    }
  }
}

/**
 * Check column objects and required text fields at their indexed paths.
 */
function validateTableColumns(
  value: unknown,
  path: string,
  errors: ValidationError[],
) {
  if (!Array.isArray(value)) {
    return
  }
  for (const [index, column] of value.entries()) {
    if (!column || typeof column !== 'object' || Array.isArray(column)) {
      errors.push({
        message: 'Table column must be an object',
        path: `${path}/columns/${index}`,
      })
      continue
    }
    const record = column as Record<string, unknown>
    for (const field of ['cellStyle', 'headerCellStyle']) {
      if (record[field] !== undefined && typeof record[field] !== 'function') {
        validateStyle(
          record[field],
          `${path}/columns/${index}/${field}`,
          errors,
        )
      }
    }
    for (const field of ['key', 'title']) {
      if (!isNonEmptyString(record[field])) {
        errors.push({
          message: `Table column missing required "${field}" string`,
          path: `${path}/columns/${index}/${field}`,
        })
      }
    }
  }
}
