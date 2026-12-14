import type { ErrorCode } from './catalog'

/**
 * Runtime ownership and documentation source, without translated prose.
 */
export interface ErrorMetadata {
  /**
   * Workspace package responsible for the diagnostic.
   */
  packageName: string
  /**
   * Repository-relative path used for source links.
   */
  source: string
  /**
   * Subsystem used to group errors in the documentation.
   */
  category:
    | 'export'
    | 'image'
    | 'manifest'
    | 'node'
    | 'plugin'
    | 'preview'
    | 'style'
    | 'table'
}

/**
 * Every catalog entry has an owner and a portable repository source link.
 */
export const ERROR_METADATA = {
  /**
   * Document packing failed for the requested output format.
   */
  EXPORT_FAILED: {
    category: 'export',
    packageName: '@docxkit/core',
    source: 'packages/core/src/renderer/pack.ts',
  },
  /**
   * A header or footer contains an unsupported block.
   */
  HEADER_FOOTER_INVALID_CONTENT: {
    category: 'node',
    packageName: '@docxkit/core',
    source: 'packages/core/src/compiler/compileDocument.ts',
  },
  /**
   * The image source could not be resolved or decoded.
   */
  IMAGE_INVALID_DATA: {
    category: 'image',
    packageName: '@docxkit/core',
    source: 'packages/core/src/compiler/nodes/compileImage.ts',
  },
  /**
   * Plugin manifest fields failed validation.
   */
  MANIFEST_INVALID: {
    category: 'manifest',
    packageName: '@docxkit/core',
    source: 'packages/core/src/loader/manifest.ts',
  },
  /**
   * The required plugin manifest could not be found.
   */
  MANIFEST_MISSING: {
    category: 'manifest',
    packageName: '@docxkit/loader',
    source: 'packages/loader/src/sources/npm.ts',
  },
  /**
   * The Microsoft viewer requires a document URL.
   */
  MICROSOFT_URL_REQUIRED: {
    category: 'preview',
    packageName: '@docxkit/renderer',
    source: 'packages/renderer/src/render.ts',
  },
  /**
   * A required plugin dependency is unavailable.
   */
  PLUGIN_DEPENDENCY_MISSING: {
    category: 'plugin',
    packageName: '@docxkit/errors',
    source: 'packages/errors/src/catalog.ts',
  },
  /**
   * A plugin source could not be loaded or authorized.
   */
  PLUGIN_LOAD_FAILED: {
    category: 'plugin',
    packageName: '@docxkit/loader',
    source: 'packages/loader/src/utils.ts',
  },
  /**
   * The document references an unregistered plugin name.
   */
  PLUGIN_NOT_REGISTERED: {
    category: 'plugin',
    packageName: '@docxkit/core',
    source: 'packages/core/src/compiler/nodes/compilePlugin.ts',
  },
  /**
   * Plugin rendering failed or returned invalid blocks.
   */
  PLUGIN_RENDER_FAILED: {
    category: 'plugin',
    packageName: '@docxkit/core',
    source: 'packages/core/src/compiler/nodes/compilePlugin.ts',
  },
  /**
   * The host version falls outside the plugin compatibility range.
   */
  PLUGIN_VERSION_MISMATCH: {
    category: 'plugin',
    packageName: '@docxkit/core',
    source: 'packages/core/src/loader/PluginLoader.ts',
  },
  /**
   * The preview could not retrieve the remote document.
   */
  PREVIEW_FETCH_FAILED: {
    category: 'preview',
    packageName: '@docxkit/renderer',
    source: 'packages/renderer/src/normalize.ts',
  },
  /**
   * The preview received an unsupported document input.
   */
  PREVIEW_INPUT_INVALID: {
    category: 'preview',
    packageName: '@docxkit/renderer',
    source: 'packages/renderer/src/normalize.ts',
  },
  /**
   * The preview engine failed to render the document.
   */
  PREVIEW_RENDER_FAILED: {
    category: 'preview',
    packageName: '@docxkit/renderer',
    source: 'packages/renderer/src/render.ts',
  },
  /**
   * Style inheritance contains a cycle.
   */
  STYLE_CIRCULAR_EXTENDS: {
    category: 'style',
    packageName: '@docxkit/core',
    source: 'packages/core/src/style/normalizeStyle.ts',
  },
  /**
   * A referenced style class was not defined.
   */
  STYLE_UNKNOWN_CLASS: {
    category: 'style',
    packageName: '@docxkit/core',
    source: 'packages/core/src/style/normalizeStyle.ts',
  },
  /**
   * The column definitions or cell spans form an invalid grid.
   */
  TABLE_INVALID_COLUMNS: {
    category: 'table',
    packageName: '@docxkit/core',
    source: 'packages/core/src/compiler/nodes/compileTable.ts',
  },
  /**
   * No compiler was registered for the node type.
   */
  UNKNOWN_NODE_TYPE: {
    category: 'node',
    packageName: '@docxkit/core',
    source: 'packages/core/src/compiler/registry.ts',
  },
} as const satisfies Record<ErrorCode, ErrorMetadata>
