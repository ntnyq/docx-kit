import { FileChild, Paragraph, Table } from 'docx'

/**
 * ESM and CommonJS expose distinct constructors. Across copies, require
 * docx's FileChild marker and an XML component with its serializer intact.
 */
export function isFileChild(value: unknown): value is FileChild {
  return (
    value instanceof FileChild
    || (typeof value === 'object'
      && value !== null
      && 'fileChild' in value
      && typeof value.fileChild === 'symbol'
      && 'prepForXml' in value
      && typeof value.prepForXml === 'function'
      && typeof Reflect.get(value, 'rootKey') === 'string'
      && Array.isArray(Reflect.get(value, 'root')))
  )
}

/**
 * A Textbox also serializes as w:p but lacks the paragraph API.
 */
export function isParagraph(value: unknown): value is Paragraph {
  return (
    value instanceof Paragraph
    || (isFileChild(value)
      && Reflect.get(value, 'rootKey') === 'w:p'
      && typeof Reflect.get(value, 'addRunToFront') === 'function')
  )
}

/**
 * Recognize tables from another docx module instance by their Word table element.
 */
export function isTable(value: unknown): value is Table {
  return (
    value instanceof Table
    || (isFileChild(value) && Reflect.get(value, 'rootKey') === 'w:tbl')
  )
}
