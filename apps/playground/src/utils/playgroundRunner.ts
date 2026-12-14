import type { DocxKitConfig, DocxSchema, RenderDocxOptions } from 'docx-kit'

export interface PlaygroundRuntimeOverrides {
  transformConfig?: (config: DocxKitConfig) => DocxKitConfig
}

let runtimePromise:
  | Promise<{
      docx: typeof import('docx')
      docxKit: typeof import('docx-kit')
      prepareCode: typeof import('./prepareCode').prepareCode
    }>
  | undefined

/**
 * Execute playground source against the complete browser runtime exports.
 *
 * Keeping `docx-kit` as a namespace makes runtime availability match the
 * declarations exposed to Monaco, including every built-in plugin.
 *
 * Heavy runtime dependencies are loaded on the first Run action instead of
 * being included in the initial playground route chunk.
 */
export async function executePlaygroundCode(
  raw: string,
  overrides: PlaygroundRuntimeOverrides = {},
): Promise<unknown> {
  const { docx, docxKit, prepareCode } = await loadPlaygroundRuntime()
  const source = prepareCode(raw)
  const { transformConfig } = overrides
  const docxKitRuntime = transformConfig
    ? {
        ...docxKit,
        // Preserve instanceof for builders returned by either factory.
        DocxBuilder: new Proxy(docxKit.DocxBuilder, {
          construct(target, [config = {}], newTarget) {
            return Reflect.construct(
              target,
              [transformConfig(config)],
              newTarget,
            )
          },
        }),
        createDocx(config: DocxKitConfig = {}) {
          return docxKit.createDocx(transformConfig(config))
        },
        renderDocx(
          { content, plugins, ...config }: DocxSchema,
          options?: RenderDocxOptions,
        ) {
          return docxKit.renderDocx(
            { ...transformConfig(config), content, plugins },
            options,
          )
        },
      }
    : docxKit

  // eslint-disable-next-line no-new-func -- sandboxed evaluation is the point of a code playground
  const execute = new Function('docxKit', 'docx', source)

  return execute(docxKitRuntime, docx)
}

function loadPlaygroundRuntime() {
  runtimePromise ??= Promise.all([
    import('docx'),
    import('docx-kit'),
    import('./prepareCode'),
  ])
    .then(([docx, docxKit, { prepareCode }]) => ({
      docx,
      docxKit,
      prepareCode,
    }))
    .catch(error => {
      runtimePromise = undefined
      throw error
    })

  return runtimePromise
}
