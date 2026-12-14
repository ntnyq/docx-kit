/**
 * Word fields for the current page and total page count.
 */
type PageField = 'NUMPAGES' | 'PAGE'

/**
 * Numbering settings carried across a rendered section boundary.
 */
interface SectionNumbering {
  /**
   * Word numbering format, with decimal fallback.
   */
  format?: string
  /**
   * Explicit first page number when the section restarts numbering.
   */
  start?: number
}

/**
 * Class prefix identifying placeholders for page fields.
 */
const FIELD_CLASS_PREFIX = 'docx-kit-page-field-'
/**
 * Class prefix marking section boundaries in the rendered DOM.
 */
const SECTION_END_PREFIX = 'docx-kit-section-end-'

/**
 * Adapt complex PAGE/NUMPAGES fields and cached REF/PAGEREF hyperlinks.
 * Only the parsed preview tree changes; exported DOCX fields stay dynamic.
 *
 * @param document - Parsed document tree to annotate before rendering.
 * @returns Numbering settings in section order.
 *
 * @example
 *
 * ```typescript
 * const sections = preparePageFields({ parts: [] }) // No section markers
 * ```
 */
export function preparePageFields(document: unknown): SectionNumbering[] {
  const sections: SectionNumbering[] = []
  if (!isRecord(document) || !Array.isArray(document.parts)) {
    return sections
  }
  for (const part of document.parts) {
    if (!isRecord(part)) {
      continue
    }
    const root = part.body ?? part.rootElement
    if (isRecord(root)) {
      if (part === document.documentPart) {
        // Section properties live on the last paragraph of each section,
        // except for the final section whose properties live on the body.
        for (const paragraph of getChildren(root)) {
          if (isRecord(paragraph.sectionProps)) {
            addClass(paragraph, SECTION_END_PREFIX + sections.length)
            sections.push(readNumbering(paragraph.sectionProps))
          }
        }
        sections.push(readNumbering(root.props))
      }
      prepareNode(root)
    }
  }
  return sections
}

/**
 * Resolve fields after pagination, including repeated header/footer instances.
 * Values describe preview pages, whose pagination can differ from Word.
 *
 * @param container - Rendered page container.
 * @param className - Page class supplied to the preview engine.
 * @param sections - Number formats and restarts in document order.
 *
 * @example
 *
 * ```typescript
 * const container = document.querySelector('main')!
 * resolvePageFields(container, 'docx-kit-preview', [{ start: 3 }]) // Renumber from page 3
 * ```
 */
export function resolvePageFields(
  container: HTMLElement,
  className: string,
  sections: SectionNumbering[],
) {
  const pages = [...container.querySelectorAll(':scope section')].filter(page =>
    page.classList.contains(className),
  )
  let section = 0
  let pageNumber = sections[0]?.start ?? 1
  let sectionEnded = false
  for (const page of pages) {
    // docx-preview may group several sections (articles) on a single page.
    // The header follows the first article and the footer follows the last.
    for (const block of page.children) {
      if (
        sectionEnded
        && (block.localName === 'article' || block.localName === 'header')
      ) {
        pageNumber = sections[++section]?.start ?? pageNumber
        sectionEnded = false
      }
      const values: Record<PageField, string> = {
        NUMPAGES: String(pages.length),
        PAGE: formatPageNumber(pageNumber, sections[section]?.format),
      }
      for (const field of ['PAGE', 'NUMPAGES'] as const) {
        for (const element of block.querySelectorAll(
          `.${FIELD_CLASS_PREFIX}${field}`,
        )) {
          element.textContent = values[field]
        }
      }
      if (
        block.localName === 'article'
        && block.querySelector(`.${SECTION_END_PREFIX}${section}`)
      ) {
        sectionEnded = true
      }
    }
    pageNumber++
  }
}

/**
 * Append a marker without discarding existing node classes.
 */
function addClass(node: Record<string, unknown>, name: string) {
  node.className =
    `${typeof node.className === 'string' ? node.className : ''} ${name}`.trim()
}

/**
 * Format alphabetic or Roman page numbers, falling back to decimal text.
 */
function formatPageNumber(value: number, format?: string) {
  // Bound the number of repeated characters for untrusted section metadata.
  if (value < 1 || value > 32_767) {
    return String(value)
  }
  if (format === 'upperLetter' || format === 'lowerLetter') {
    const alphabet =
      format === 'upperLetter'
        ? 'ABCDEFGHIJKLMNOPQRSTUVWXYZ'
        : 'abcdefghijklmnopqrstuvwxyz'
    return alphabet[(value - 1) % 26].repeat(Math.ceil(value / 26))
  }
  if (format === 'upperRoman' || format === 'lowerRoman') {
    let result = ''
    for (const [base, symbol] of [
      [1000, 'M'],
      [900, 'CM'],
      [500, 'D'],
      [400, 'CD'],
      [100, 'C'],
      [90, 'XC'],
      [50, 'L'],
      [40, 'XL'],
      [10, 'X'],
      [9, 'IX'],
      [5, 'V'],
      [4, 'IV'],
      [1, 'I'],
    ] as const) {
      result += symbol.repeat(Math.floor(value / base))
      value %= base
    }
    return format === 'upperRoman' ? result : result.toLowerCase()
  }
  return String(value)
}

/**
 * Return only object children from the parsed document tree.
 */
function getChildren(node: Record<string, unknown>): Record<string, unknown>[] {
  return Array.isArray(node.children) ? node.children.filter(isRecord) : []
}

/**
 * Narrow a parsed value to a non-null object before accessing adapter fields.
 */
function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === 'object' && value !== null
}

/**
 * Walk the parsed tree and prepare field runs for resolution after pagination.
 */
function prepareNode(node: Record<string, unknown>) {
  const children = getChildren(node)
  for (let index = 0; index < children.length; index++) {
    const run = children[index]
    if (
      !getChildren(run).some(
        child => child.type === 'complexField' && child.charType === 'begin',
      )
    ) {
      prepareNode(run)
      continue
    }

    let depth = 0
    let instruction = ''
    let end = index
    let separator = -1
    for (; end < children.length; end++) {
      for (const child of getChildren(children[end])) {
        if (child.type === 'complexField') {
          if (child.charType === 'begin') {
            depth++
          }
          if (child.charType === 'end') {
            depth--
          }
          if (child.charType === 'separate' && depth === 1) {
            separator = end
          }
        } else if (child.type === 'instruction' && depth === 1) {
          instruction += child.text
        }
      }
      if (depth === 0) {
        break
      }
    }
    const reference =
      /^\s*(?:REF|PAGEREF)\s+([A-Z]\w{0,39})(?:\s+\\[hw])*\s*$/i.exec(
        instruction,
      )
    if (
      reference
      && /\\h(?:\s|$)/i.test(instruction)
      && separator >= index
      && end < children.length
    ) {
      // Keep hyperlinks out of the exported field cache: some Word readers
      // retain them alongside refreshed results, duplicating the reference.
      // The preview alone wraps cached runs; Word uses the native \h switch.
      for (let cursor = separator + 1; cursor < end; cursor++) {
        const cachedRun = children[cursor]
        if (cachedRun.type !== 'run' || cachedRun.fieldRun) {
          continue
        }
        const run = { ...cachedRun, parent: cachedRun }
        Object.assign(cachedRun, {
          anchor: reference[1],
          children: [run],
          type: 'hyperlink',
        })
      }
      index = end
      continue
    }
    const field = /^\s*(PAGE|NUMPAGES)\s*(?:\\\*\s+MERGEFORMAT\s*)?$/i
      .exec(instruction)?.[1]
      ?.toUpperCase()
    if (!field || end === children.length) {
      continue
    }

    // Retain the instruction run's font/style and discard any stale cached value.
    const fieldRun =
      children
        .slice(index, end + 1)
        .find(child =>
          getChildren(child).some(item => item.type === 'instruction'),
        ) ?? run
    for (let cursor = index; cursor <= end; cursor++) {
      children[cursor].children = []
    }
    fieldRun.fieldRun = false
    addClass(fieldRun, FIELD_CLASS_PREFIX + field)
    fieldRun.children = [{ text: '', type: 'text' }]
    index = end
  }
}

/**
 * Extract the page format and restart value from section properties.
 */
function readNumbering(props: unknown): SectionNumbering {
  if (!isRecord(props) || !isRecord(props.pageNumber)) {
    return {}
  }
  const { format, start } = props.pageNumber
  return {
    format: typeof format === 'string' ? format : undefined,
    start:
      typeof start === 'number' && Number.isSafeInteger(start) && start >= 0
        ? start
        : undefined,
  }
}
