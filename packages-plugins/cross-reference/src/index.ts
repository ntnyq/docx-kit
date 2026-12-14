import { createPluginStyle, definePlugin } from '@docxkit/core'
import { BuilderElement, ImportedXmlComponent, Paragraph, TextRun } from 'docx'
import type { ParagraphStyleRule, TextStyleRule } from '@docxkit/core'

/**
 * Default part styles shared by this plugin instance.
 */
export interface CrossReferenceConfig {
  /**
   * Default part styles shared by invocations of this plugin.
   */
  styles?: CrossReferenceStyles
}

/**
 * A block reference to an existing Word bookmark.
 */
export interface CrossReferenceOptions {
  /**
   * Existing bookmark name: a letter followed by letters, digits or underscores,
   * with at most 40 characters. The plugin does not create the target.
   */
  target: string
  /**
   * Result displayed until Word updates the field.
   * @default options.target
   */
  fallback?: string
  /**
   * Make the field a hyperlink to the target.
   * @default true
   */
  hyperlink?: boolean
  /**
   * Text uses REF, page uses PAGEREF, number uses REF with full numbering context.
   * Field result to show. Number requires a bookmark in a numbered paragraph.
   * @default "text"
   */
  kind?: 'number' | 'page' | 'text'
  /**
   * Text placed before the Word field.
   * @default ""
   */
  prefix?: string
  /**
   * Part styles that override the plugin defaults for this invocation.
   */
  styles?: CrossReferenceStyles
  /**
   * Text placed after the Word field.
   * @default ""
   */
  suffix?: string
}

/**
 * Formatting for the reference and its surrounding text.
 */
export interface CrossReferenceStyles {
  /**
   * Layout of the paragraph containing the reference.
   */
  paragraph?: ParagraphStyleRule
  /**
   * Typography for the reference and surrounding text.
   */
  text?: TextStyleRule
}

/**
 * Create bookmark references whose results can be refreshed in Word.
 *
 * @param pluginConfig - Default part styles shared by this plugin instance.
 * @returns A plugin for the runtime name "crossReference".
 *
 * @example
 *
 * ```typescript
 * import { createDocx, crossReferencePlugin } from 'docx-kit'
 *
 * const doc = createDocx()
 *   .use(crossReferencePlugin())
 *   .bookmark('summary', ['Summary'])
 *   .plugin('crossReference', { target: 'summary', kind: 'page' })
 * ```
 */
export function crossReferencePlugin(pluginConfig: CrossReferenceConfig = {}) {
  return definePlugin<'crossReference', CrossReferenceOptions, Paragraph>({
    name: 'crossReference',
    render(options, context) {
      if (
        typeof options.target !== 'string'
        || !/^[A-Z]\w{0,39}$/i.test(options.target)
        || options.target.trim() !== options.target
      ) {
        throw new Error(
          'crossReference: target must be a valid Word bookmark name (1–40 characters)',
        )
      }
      const kind = options.kind ?? 'text'
      if (!['number', 'page', 'text'].includes(kind)) {
        throw new Error('crossReference: kind must be text, number or page')
      }
      const partStyle = (part: keyof CrossReferenceStyles) =>
        createPluginStyle(context.style, {
          defaults: [pluginConfig.styles?.[part]],
          overrides: [options.styles?.[part]],
          theme: context.config.theme,
        })
      const textStyle = partStyle('text')
      const instruction = [
        kind === 'page' ? 'PAGEREF' : 'REF',
        options.target,
        ...(kind === 'number' ? ['\\w'] : []),
        ...(options.hyperlink === false ? [] : ['\\h']),
      ].join(' ')
      const instructionNode = new ImportedXmlComponent('w:instrText', {
        'xml:space': 'preserve',
      })
      instructionNode.push(instruction)
      const cachedRun = new TextRun(
        textStyle.text({
          text: options.fallback ?? options.target,
        }),
      )

      // Complex fields expose the styled cached result to browser readers that
      // ignore fldSimple. Word still refreshes the REF/PAGEREF instruction.
      return new Paragraph(
        partStyle('paragraph').paragraph({
          children: [
            new TextRun(textStyle.text({ text: options.prefix ?? '' })),
            fieldMarker('begin'),
            new TextRun({ children: [instructionNode] }),
            fieldMarker('separate'),
            cachedRun,
            fieldMarker('end'),
            new TextRun(textStyle.text({ text: options.suffix ?? '' })),
          ],
        }),
      )
    },
  })
}

/**
 * Word's complex-field delimiters must be in separate runs from cached text.
 */
function fieldMarker(type: 'begin' | 'end' | 'separate'): TextRun {
  return new TextRun({
    children: [
      new BuilderElement({
        attributes: { type: { key: 'w:fldCharType', value: type } },
        name: 'w:fldChar',
      }),
    ],
  })
}
