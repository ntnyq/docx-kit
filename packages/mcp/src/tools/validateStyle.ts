import Ajv from 'ajv'
import {
  referenceStyleSchemas,
  STYLE_RULE_SCHEMA,
  STYLE_SCHEMA_DEFINITIONS,
} from '../schema/styles'
import type { ValidationError } from './validateSchema'

/**
 * Compiled node style validator with reusable style definitions.
 */
const validate = new Ajv({ allErrors: true }).compile({
  ...referenceStyleSchemas(STYLE_RULE_SCHEMA),
  definitions: STYLE_SCHEMA_DEFINITIONS,
})

/**
 * Validate the same style schema exposed to MCP clients without echoing values.
 *
 * @param value - Style object to check.
 * @param path - JSON Pointer to the style in the document.
 * @param errors - Collection to which style failures are appended.
 *
 * @example
 *
 * ```typescript
 * const errors: { message: string, path: string }[] = []
 * validateStyle({ bold: 1 }, '/style', errors)
 * console.log(errors[0].path) // '/style/bold'
 * ```
 */
export function validateStyle(
  value: unknown,
  path: string,
  errors: ValidationError[],
) {
  if (!validate(value)) {
    for (const error of validate.errors ?? []) {
      errors.push({
        message: `Style ${error.message ?? 'is invalid'}`,
        path: `${path}${error.instancePath}`,
      })
    }
  }
}
