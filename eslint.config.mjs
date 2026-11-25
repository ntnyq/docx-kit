// @ts-check

import { defineESLintConfig } from '@ntnyq/eslint-config'

export default defineESLintConfig(
  {
    ntnyq: {
      overrides: {
        // Keep the repository's existing statement spacing.
        'ntnyq/padding-line-between-statements': 'off',
      },
    },
    perfectionist: {
      all: true,
    },
  },
  // Auto-generated artifacts — content is produced by build scripts, not humans.
  {
    ignores: ['apps/playground/src/utils/monacoTypes.generated.ts'],
  },
)
