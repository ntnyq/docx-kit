/**
 * Data Table plugin — renders an array of objects as a styled table.
 *
 * Columns are auto-inferred from the first object’s keys.  Column headers
 * can be localised via `labels`, value formatting is controlled by `format`,
 * and per-column alignment is controlled by `align`.
 *
 * @module plugins/data-table
 *
 * @example
 * ```ts
 * import { createDocx, dataTablePlugin } from 'docx-kit/node'
 *
 * await createDocx()
 *   .use(dataTablePlugin())
 *   .plugin('dataTable', {
 *     data: [
 *       { name: 'Alice', age: 30, salary: 85000 },
 *       { name: 'Bob',   age: 25, salary: 62000 },
 *     ],
 *     labels: { name: '姓名', age: '年龄', salary: '薪资' },
 *     format: { salary: 'currency' },
 *     striped: true,
 *   })
 *   .save('table.docx')
 * ```
 */

import {
  createPluginStyle,
  definePlugin,
  normalizeHexColor,
} from '@docxkit/core'
import {
  AlignmentType,
  BorderStyle,
  Paragraph,
  ShadingType,
  Table,
  TableBorders,
  TableCell,
  TableRow,
  TextRun,
  WidthType,
} from 'docx'

import type {
  CellStyleRule,
  ParagraphStyleRule,
  TextStyleRule,
} from '@docxkit/core'

/**
 * Per-column alignment hint.
 */
export type ColAlign = 'center' | 'left' | 'right'

/**
 * Value formatter identifier.
 */
export type ColFormat = 'currency' | 'date' | 'number' | 'percent'

/**
 * Defaults shared by all calls using this plugin instance.
 */
export interface DataTableConfig {
  /**
   * Default styles, overridden by invocation styles.
   */
  styles?: DataTableStyles
}

/**
 * Options for the DataTable plugin.
 */
export interface DataTableOptions {
  /**
   * The data to render — each object is one row.
   *
   * Column keys are taken from the first object in the array.
   */
  data: Record<string, unknown>[]
  /**
   * Per-column alignment. Auto-detected from value types when omitted.
   */
  align?: Record<string, ColAlign>
  /**
   * Render visible table borders.
   * @default true
   */
  bordered?: boolean
  /**
   * Per-column value formatter.
   * Date-only strings keep their calendar date. Date objects and timestamps
   * use the local runtime timezone; invalid dates remain readable text.
   */
  format?: Record<string, ColFormat>
  /**
   * Human-readable column labels (e.g. `{ salary: '薪资' }`).
   */
  labels?: Record<string, string>
  /**
   * Alternate row background shading.
   * @default false
   */
  striped?: boolean
  /**
   * Per-part styles for this invocation.
   */
  styles?: DataTableStyles
}

/**
 * Independently configurable DataTable parts.
 */
export interface DataTableStyles {
  /**
   * All body cells, including striped cells.
   */
  bodyCell?: Omit<CellStyleRule, 'height'>
  /**
   * Body paragraph alignment, spacing and flow.
   */
  bodyParagraph?: ParagraphStyleRule
  /**
   * Body run typography.
   */
  bodyText?: TextStyleRule
  /**
   * Empty-state paragraph formatting.
   */
  emptyParagraph?: ParagraphStyleRule
  /**
   * Empty-state run typography.
   */
  emptyText?: TextStyleRule
  /**
   * Header cell shading, borders and padding.
   */
  headerCell?: Omit<CellStyleRule, 'height'>
  /**
   * Header paragraph alignment, spacing and flow.
   */
  headerParagraph?: ParagraphStyleRule
  /**
   * Header run typography.
   */
  headerText?: TextStyleRule
  /**
   * Additional cell styles for every second data row when striped is true.
   */
  stripedCell?: Omit<CellStyleRule, 'height'>
}

/**
 * Create a DataTable plugin instance.
 *
 * @param pluginConfig - Default part styles shared by this plugin instance.
 * @returns A configured DocxPlugin for `'dataTable'`
 *
 * @example
 *
 * ```typescript
 * import { createDocx, dataTablePlugin } from 'docx-kit'
 *
 * const doc = createDocx()
 *   .use(dataTablePlugin())
 *   .plugin('dataTable', { data: [{ city: 'Tokyo', orders: 12 }] })
 * ```
 */
export function dataTablePlugin(pluginConfig: DataTableConfig = {}) {
  return definePlugin<'dataTable', DataTableOptions>({
    name: 'dataTable',
    render(options, context) {
      const { config } = context
      const partStyle = (...parts: (keyof DataTableStyles)[]) =>
        createPluginStyle(context.style, {
          defaults: parts.map(part => pluginConfig.styles?.[part]),
          overrides: parts.map(part => options.styles?.[part]),
          theme: config.theme,
        })
      const headerCellStyle = partStyle('headerCell')
      const headerParagraphStyle = partStyle('headerParagraph')
      const headerTextStyle = partStyle('headerText')
      const bodyCellStyle = partStyle('bodyCell')
      const stripedCellStyle = partStyle('bodyCell', 'stripedCell')
      const bodyParagraphStyle = partStyle('bodyParagraph')
      const bodyTextStyle = partStyle('bodyText')
      const colors = config.theme?.colors
      const borderColor = normalizeHexColor(colors?.border) ?? 'D5D9DF'
      const surface = normalizeHexColor(colors?.surface) ?? 'F4F6F8'
      const headingColor = normalizeHexColor(colors?.primary) ?? '1B2A4A'
      const { align, bordered, data, format, labels, striped } = options
      if (!data.length) {
        return new Paragraph(
          partStyle('emptyParagraph').paragraph({
            alignment: AlignmentType.CENTER,
            children: [
              new TextRun(
                partStyle('emptyText').text({
                  color: '999999',
                  text: '(no data)',
                }),
              ),
            ],
          }),
        )
      }

      // Infer columns from first row
      const columns = Object.keys(data[0])
      const displayedBordered = bordered !== false
      const borderOptions = displayedBordered
        ? {
            bottom: { color: borderColor, size: 4, style: BorderStyle.SINGLE },
            left: { color: borderColor, size: 4, style: BorderStyle.SINGLE },
            right: { color: borderColor, size: 4, style: BorderStyle.SINGLE },
            top: { color: borderColor, size: 4, style: BorderStyle.SINGLE },
          }
        : {}

      // Header row
      const headerCells = columns.map(col => {
        const label = getOwnValue(labels, col) ?? col
        return new TableCell(
          headerCellStyle.cell({
            shading: { fill: surface, type: ShadingType.CLEAR },
            children: [
              new Paragraph(
                headerParagraphStyle.paragraph({
                  spacing: { after: 0, before: 0, line: 288 },
                  alignment: alignmentToDocx(
                    getOwnValue(align, col) ?? inferAlignment(col, data),
                  ),
                  children: [
                    new TextRun(
                      headerTextStyle.text({
                        bold: true,
                        color: headingColor,
                        text: label,
                      }),
                    ),
                  ],
                }),
              ),
            ],
            ...(displayedBordered ? { borders: borderOptions } : {}),
          }),
        )
      })
      const rows = [
        new TableRow({
          cantSplit: true,
          children: headerCells,
          tableHeader: true,
        }),
      ]
      const resolvedAlignments = new Map(
        columns.map(col => [
          col,
          getOwnValue(align, col) ?? inferAlignment(col, data),
        ]),
      )

      // Data rows
      for (const [i, row] of data.entries()) {
        const cells = columns.map(col => {
          const colAlign = resolvedAlignments.get(col) ?? 'left'
          const val = formatValue(
            getOwnValue(row, col),
            getOwnValue(format, col),
          )

          return new TableCell(
            (striped && i % 2 === 1 ? stripedCellStyle : bodyCellStyle).cell({
              children: [
                new Paragraph(
                  bodyParagraphStyle.paragraph({
                    alignment: alignmentToDocx(colAlign),
                    children: [new TextRun(bodyTextStyle.text({ text: val }))],
                    spacing: { after: 0, before: 0, line: 288 },
                  }),
                ),
              ],
              shading:
                striped && i % 2 === 1
                  ? { fill: surface, type: ShadingType.CLEAR }
                  : undefined,
              ...(displayedBordered ? { borders: borderOptions } : {}),
            }),
          )
        })
        rows.push(new TableRow({ cantSplit: true, children: cells }))
      }

      return new Table({
        borders: displayedBordered ? undefined : TableBorders.NONE,
        rows,
        width: { size: 100, type: WidthType.PERCENTAGE },
        margins: {
          bottom: 100,
          left: 140,
          right: 140,
          top: 100,
        },
      })
    },
  })
}

/**
 * Convert a ColAlign string to the corresponding AlignmentType enum value.
 *
 * @param a - Alignment direction
 * @returns Corresponding AlignmentType value
 */
function alignmentToDocx(
  a: ColAlign,
): (typeof AlignmentType)[keyof typeof AlignmentType] {
  return a === 'right'
    ? AlignmentType.RIGHT
    : a === 'center'
      ? AlignmentType.CENTER
      : AlignmentType.LEFT
}

/**
 * Format a cell value according to the specified formatter.
 *
 * Supports `currency` (¥-prefixed, 2 decimals), `number` (grouped),
 * `percent` (×100, 1 decimal + %), and `date` (YYYY-MM-DD).
 * Falls back to `String(value)` for unknown formatters.
 *
 * @param value - Raw cell value
 * @param fmt - Optional format hint
 * @returns Formatted string
 */
function formatValue(value: unknown, fmt?: ColFormat): string {
  if (value == null) {
    return ''
  }
  if (fmt && ['currency', 'number', 'percent'].includes(fmt)) {
    if (isBlank(value)) {
      return ''
    }
    const n = numericValue(value)
    if (n === undefined) {
      return String(value)
    }
    if (fmt === 'currency') {
      return `\u{A5}${n.toLocaleString('zh-CN', { maximumFractionDigits: 2, minimumFractionDigits: 2 })}`
    }
    return fmt === 'percent'
      ? `${(n * 100).toFixed(1)}%`
      : n.toLocaleString('zh-CN')
  }
  if (fmt === 'date') {
    // A calendar date is not an instant. Preserve date-only input literally,
    // including invalid dates rather than silently normalizing their fields.
    if (typeof value === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(value)) {
      return value
    }
    const d = value instanceof Date ? value : new Date(String(value))
    return Number.isNaN(d.getTime())
      ? String(value)
      : `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`
  }
  return String(value)
}

/**
 * Look up an own property so inherited keys cannot supply column data.
 */
function getOwnValue<T>(
  record: Record<string, T> | undefined,
  key: string,
): T | undefined {
  return record && Object.hasOwn(record, key) ? record[key] : undefined
}

/**
 * Infer column alignment from data types.
 *
 * Returns `'right'` when all non-null values in the column are numeric,
 * otherwise `'left'`.
 *
 * @param col - Column key
 * @param data - Data array to inspect
 * @returns Inferred alignment (`'left'` or `'right'`)
 */
function inferAlignment(
  col: string,
  data: Record<string, unknown>[],
): ColAlign {
  return isColumnNumeric(col, data) ? 'right' : 'left'
}

/**
 * Recognize empty or whitespace-only strings before numeric conversion.
 */
function isBlank(value: unknown) {
  return typeof value === 'string' && value.trim() === ''
}

/**
 * Check whether all non-null values in a column are numeric.
 *
 * @param col - Column key
 * @param data - Data array to inspect
 * @returns `true` if every non-null, non-empty value is a number or numeric string
 */
function isColumnNumeric(
  col: string,
  data: Record<string, unknown>[],
): boolean {
  let hasNumeric = false
  for (const row of data) {
    const v = getOwnValue(row, col)
    if (v == null || isBlank(v)) {
      continue
    }
    if (numericValue(v) === undefined) {
      return false
    }
    hasNumeric = true
  }
  return hasNumeric
}

/**
 * Convert a number or numeric string to a finite number.
 * @returns Undefined for unsupported values and non-finite results.
 */
function numericValue(value: unknown) {
  const number = typeof value === 'string' ? Number(value) : value
  return typeof number === 'number' && Number.isFinite(number)
    ? number
    : undefined
}
