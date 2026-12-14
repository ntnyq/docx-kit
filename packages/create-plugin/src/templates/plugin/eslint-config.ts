/**
 * ESLint config template for generated plugin projects.
 *
 * @returns The ESLint configuration source for a generated plugin project
 *
 * @example
 *
 * ```typescript
 * const eslintConfig = renderEslintConfig()
 * ```
 */
export function renderEslintConfig(): string {
  return `import { defineESLintConfig } from '@ntnyq/eslint-config'

export default defineESLintConfig()
`
}
