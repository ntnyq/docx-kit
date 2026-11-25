// @ts-check

import { defineConfig } from '@ntnyq/prettier-config'

export default defineConfig({
  overrides: [
    {
      files: ['**/*.vue'],
      options: {
        htmlWhitespaceSensitivity: 'ignore',
      },
    },
    {
      files: ['**/*.html'],
      options: {
        singleAttributePerLine: false,
      },
    },
    {
      files: ['**/*.{css,scss}'],
      options: {
        singleQuote: false,
      },
    },
  ],
})
