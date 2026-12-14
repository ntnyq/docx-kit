import { DIAGNOSTIC_CODES, diagnosticDefinitions } from './catalog'
import type { DiagnosticCode, ErrorCode } from './catalog'

/**
 * Optional diagnostics attached without changing the legacy constructor.
 */
export interface DocxKitErrorDetails {
  /**
   * Link to the diagnostic documentation.
   */
  docs?: string
  /**
   * Suggested correction for this failure.
   */
  fix?: string
  /**
   * Source locations supplied with the diagnostic.
   */
  sources?: readonly string[]
}

/**
 * Shared error identity, legacy code and original cause are preserved.
 * Known codes gain a full diagnostic code and documentation URL.
 */
export class DocxKitError extends Error {
  /**
   * Original failure retained for inspection.
   */
  readonly cause: unknown
  /**
   * Short error code used by existing callers.
   */
  readonly code: string | ErrorCode
  /**
   * Prefixed catalog identifier for a recognized error.
   */
  readonly diagnosticCode?: DiagnosticCode
  /**
   * Link to the diagnostic documentation.
   */
  readonly docs?: string
  /**
   * Suggested correction for this failure.
   */
  readonly fix?: string
  /**
   * Source locations supplied with the diagnostic.
   */
  readonly sources?: readonly string[]

  /**
   * Preserve the supplied cause and apply explicit details over catalog defaults.
   *
   * @example
   *
   * ```typescript
   * import { DocxKitError } from '@docxkit/errors'
   *
   * const error = new DocxKitError('EXPORT_FAILED', 'Could not write report')
   * console.log(error.code) // 'EXPORT_FAILED'
   * ```
   */
  // eslint-disable-next-line unicorn/custom-error-definition -- Preserve the public code-first constructor.
  constructor(
    code: string | ErrorCode,
    message: string,
    cause?: unknown,
    details?: DocxKitErrorDetails,
  ) {
    super(message)
    this.name = 'DocxKitError'
    this.code = code
    this.cause = cause
    if (Object.hasOwn(DIAGNOSTIC_CODES, code)) {
      const diagnosticCode = DIAGNOSTIC_CODES[code as ErrorCode]
      this.diagnosticCode = diagnosticCode
      this.docs = `https://docx-kit.ntnyq.dev/errors/${diagnosticCode.toLowerCase()}/`
      const fix = diagnosticDefinitions[diagnosticCode].fix
      this.fix =
        typeof fix === 'string'
          ? fix
          : 'Check the plugin source, platform, module exports, and security policy.'
    }
    this.fix = details?.fix ?? this.fix
    this.docs = details?.docs ?? this.docs
    this.sources = details?.sources
  }
}
