/**
 * Compilation session — scoped numbering state for a single compilation.
 *
 * @module compiler/numbers
 */

import type { CommentNode, FootnoteNode } from '@docxkit/types'
import type { ILevelsOptions } from 'docx'

/**
 * Registered comment definition.
 */
export interface CommentDefinition {
  /**
   * Zero-based identifier linking the comment body to its range.
   */
  id: number
  /**
   * Source range, author and comment paragraphs.
   */
  node: CommentNode
}

/**
 * Registered footnote definition.
 */
export interface FootnoteDefinition {
  /**
   * One-based identifier shared by the reference and footnote body.
   */
  id: number
  /**
   * Footnote content awaiting document-level compilation.
   */
  node: FootnoteNode
}

/**
 * Numbering config entry shape — mirrors `INumberingOptions.config[number]`.
 */
export type NumberingConfigEntry = {
  /**
   * Numbering format and indentation for each nesting level.
   */
  levels: readonly ILevelsOptions[]
  /**
   * Session-local name used to attach paragraphs to this definition.
   */
  reference: string
}

/**
 * Per-compilation session holding mutable numbering state.
 *
 * Create one instance per `compileDocument()` call and pass it through
 * the compilation context.
 */
export class CompilationSession {
  /**
   * Get the number of registered numbering configurations.
   *
   * @returns The number of registered numbering configurations
   */
  get size(): number {
    return this._map.size
  }
  /**
   * Next zero-based comment identifier.
   */
  private _commentCounter = 0
  /**
   * Document comments registered while compiling inline content.
   */
  private readonly _comments: CommentDefinition[] = []
  /**
   * Last suffix assigned to a numbering reference.
   */
  private _counter = 0

  /**
   * Last footnote identifier assigned, with zero reserved.
   */
  private _footnoteCounter = 0
  /**
   * Document footnotes registered while compiling inline content.
   */
  private readonly _footnotes: FootnoteDefinition[] = []

  /**
   * Accumulated numbering configs keyed by reference string.
   */
  private readonly _map = new Map<string, NumberingConfigEntry>()

  /**
   * Return registered comment definitions.
   *
   * @returns The registered comment definitions in registration order
   *
   * @example
   *
   * ```typescript
   * const session = new CompilationSession()
   * session.registerComment({ type: 'comment', author: 'Ada', children: [], comment: ['Check total'] })
   * console.log(session.getComments()[0].id) // 0
   * ```
   */
  getComments(): readonly CommentDefinition[] {
    return this._comments
  }

  /**
   * Return registered footnote definitions.
   *
   * @returns The registered footnote definitions in registration order
   *
   * @example
   *
   * ```typescript
   * const session = new CompilationSession()
   * session.registerFootnote({ type: 'footnote', content: ['Source: annual report'] })
   * console.log(session.getFootnotes()[0].id) // 1
   * ```
   */
  getFootnotes(): readonly FootnoteDefinition[] {
    return this._footnotes
  }

  /**
   * Register a new numbering entry and return its unique reference.
   *
   * @param prefix - Prefix for the generated numbering reference
   * @param entry - Numbering levels and options without a reference
   * @returns A unique numbering reference for this compilation session
   *
   * @example
   *
   * ```typescript
   * const session = new CompilationSession()
   * const ref = session.register('list', { levels: [] })
   * console.log(ref) // 'list-1'
   * ```
   */
  register(
    prefix: string,
    entry: Omit<NumberingConfigEntry, 'reference'>,
  ): string {
    const ref = `${prefix}-${++this._counter}`
    this._map.set(ref, { ...entry, reference: ref })
    return ref
  }

  /**
   * Register a document comment and return its range ID.
   *
   * @param node - Comment range and document-level body to register
   * @returns The zero-based ID assigned to the comment range
   *
   * @example
   *
   * ```typescript
   * const session = new CompilationSession()
   * const id = session.registerComment({ type: 'comment', author: 'Ada', children: [], comment: ['Check total'] }) // 0
   * ```
   */
  registerComment(node: CommentNode): number {
    const id = this._commentCounter++
    this._comments.push({ id, node })
    return id
  }

  /**
   * Register a footnote and return its reference ID.
   *
   * @param node - Footnote content to register
   * @returns The one-based ID assigned to the footnote reference
   *
   * @example
   *
   * ```typescript
   * const session = new CompilationSession()
   * const id = session.registerFootnote({ type: 'footnote', content: ['Source: annual report'] }) // 1
   * ```
   */
  registerFootnote(node: FootnoteNode): number {
    const id = ++this._footnoteCounter
    this._footnotes.push({ id, node })
    return id
  }

  /**
   * Get the accumulated numbering configs for `Document({ numbering })`.
   *
   * @returns Registered numbering configurations, or `undefined` if none exist
   *
   * @example
   *
   * ```typescript
   * const session = new CompilationSession()
   * console.log(session.toArray()) // undefined
   * ```
   */
  toArray(): NumberingConfigEntry[] | undefined {
    return this._map.size > 0 ? Array.from(this._map.values()) : undefined
  }
}

// Compiler-only metadata follows session lifetime without extending the public
// CompilationSession type exposed to plugin authors.
/**
 * Sessions that emitted tracked changes and need revision settings.
 */
const revisionSessions = new WeakSet<CompilationSession>()

/**
 * Check revisions after body, header/footer and annotation compilation finish.
 *
 * @param session - Compilation to inspect.
 * @returns Whether a compiler emitted a tracked change in this session.
 *
 * @example
 *
 * ```typescript
 * const session = new CompilationSession()
 * console.log(hasSessionRevisions(session)) // false
 * ```
 */
export function hasSessionRevisions(session: CompilationSession): boolean {
  return revisionSessions.has(session)
}

/**
 * Record revisions emitted by any compiler, including nested plugin content.
 *
 * @param session - Compilation whose document needs revision settings.
 *
 * @example
 *
 * ```typescript
 * const session = new CompilationSession()
 * registerSessionRevision(session)
 * console.log(hasSessionRevisions(session)) // true
 * ```
 */
export function registerSessionRevision(session: CompilationSession) {
  revisionSessions.add(session)
}
