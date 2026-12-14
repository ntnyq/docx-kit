# 创建插件

本指南介绍如何创建、测试与发布 docx-kit 插件。自定义图表渲染器、签名区或专用文档元素都遵循同样的流程。

## 快速开始

创建插件项目最快的方法是使用脚手架工具：

```bash
npx @docxkit/create-plugin my-chart-plugin
```

生成的完整项目包含：

```
my-chart-plugin/
├── docx-kit.plugin.json    — Plugin manifest
├── src/
│   └── index.ts            — Plugin source
├── tests/
│   └── index.test.ts       — Plugin tests
├── package.json            — npm package config
├── tsconfig.json           — TypeScript config
└── README.md               — Documentation
```

## 插件清单

每个插件都应在包根目录提供 `docx-kit.plugin.json` 清单，用于声明元数据与兼容性要求：

```json
{
  "name": "docx-kit-plugin-chart",
  "version": "1.0.0",
  "docxKit": "^0.8.0",
  "main": "./dist/index.js",
  "plugin": {
    "name": "chart",
    "description": "A chart plugin for docx-kit"
  },
  "types": "./dist/index.d.ts",
  "peerDependencies": {
    "docx": "^9.15.0",
    "docx-kit": "^0.8.0"
  }
}
```

必填字段：

| 字段 | 类型 | 说明 |
|----------------|--------|--------------------------------------------------|
| `name` | string | npm 包名 |
| `version` | string | 有效的 semver 版本 |
| `docxKit` | string | 与 docx-kit 兼容的 semver 版本范围 |
| `plugin.name` | string | 插件短名称（用于 DSL） |
| `main` | string | 入口文件路径 |

可选字段：`plugin.description`、`types`、`dependencies`、`peerDependencies`、`exports`。

从 npm、URL 或本地来源加载时，`PluginLoader` 会校验清单。有效清单可以确保兼容性，并为插件注册表提供元数据。

## definePlugin() API

`definePlugin()` 是恒等函数，为插件定义提供类型推断：

<<< @/../packages/docx-kit/tests/fixtures/chart-plugin.ts

### 类型参数

- **TName** 指定插件名称，对应 `.plugin('chart', options)` 的第一个参数和 JSON 节点的 `name` 字段。
- **TOptions** 指定 `render()` 接收的选项类型。

### setup() 钩子

每次调用 `builder.use(plugin)` 注册插件时，构建器都会调用一次可选的无参数钩子 `setup()`。插件可以返回 Promise 预加载资源。导出时，构建器会等待导出开始时已注册的插件完成初始化。

### render() 函数

编译器遇到 `{ type: 'plugin', name: 'chart', options }` 节点时调用 `render(options, context)`。上下文提供 `config`、`style`、`utils.image` 和 `compileNode`。

返回值应为 `Paragraph`、`Table` 等 `docx` 块级对象（`FileChild`）或由这些对象组成的一维数组。将 `ImageRun` 等行内对象放入 `Paragraph`。请将兼容版本的 `docx` 声明为对等依赖，并在打包时将它设为外部依赖。也可以使用以下方法，由宿主将 DSL 节点编译成块级对象。

```ts
render(options, context) {
  return context.compileNode({
    type: 'paragraph',
    text: options.title,
    style: { bold: true },
  })
}
```

## 插件渲染模式

不同插件采用不同渲染模式，常见方式如下：

### 基于段落（简单文本输出）

badge、watermark 等插件渲染单个 Paragraph：

```ts
render(options) {
  return new Paragraph({
    children: [
      new TextRun({ text: options.text, bold: true }),
    ],
  })
}
```

### 基于表格（结构化数据）

dataTable、propertyTable 和 callout 等插件渲染 Table。Callout 使用单个单元格，以便在 Word 和浏览器预览中保留内边距：

```ts
render(options) {
  const rows = options.data.map(item =>
    new TableRow({
      children: options.columns.map(col =>
        new TableCell({
          children: [new Paragraph({ children: [new TextRun({ text: String(item[col.key]) })] })],
        }),
      ),
    }),
  )

  return new Table({ rows })
}
```

### 基于图片（生成图形）

qrcode、echarts 等插件通过生成的数据渲染 ImageRun：

```ts
async render(options, context) {
  // Generate image data (e.g. QR code, chart)
  const imageData = await generateImage(options)

  return new Paragraph({
    children: [
      new ImageRun({
        data: imageData,
        type: 'png',
        transformation: { width: options.width, height: options.height },
      }),
    ],
  })
}
```

注意：图片类插件通常使用 `async render()`，并动态加载 echarts、qrcode 等对等依赖。

## 使用 PDK 测试

插件开发工具包（PDK）提供专为插件作者设计的测试工具：

```ts
import { renderPlugin, assertRendersParagraph, assertPluginDefined } from 'docx-kit/pdk'
import { chartPlugin } from '../src'

const plugin = chartPlugin()

// Verify the plugin structure
assertPluginDefined(plugin, 'chart')

// Test rendering in isolation
const result = await renderPlugin(plugin, { data: [1, 2, 3], title: 'Chart', type: 'bar' })
assertRendersParagraph(result)
```

### PDK 函数

| 函数 | 说明 |
|---------------------------------|------------------------------------------------------|
| `renderPlugin(plugin, options)` | 独立渲染插件，返回 docx 子节点 |
| `createPluginTestContext()` | 创建用于测试的模拟 PluginRenderContext |
| `assertRendersParagraph(result)` | 断言输出为 Paragraph |
| `assertRendersParagraph(result, text)` | 断言输出为包含预期文本的 Paragraph |
| `assertRendersChildType(result, constructor)` | 断言输出包含指定 docx 类型 |
| `assertRendersChildType(result, constructor, count)` | 断言输出包含某类型的 N 个实例 |
| `assertPluginDefined(plugin)` | 断言插件结构有效（name + render） |
| `assertPluginDefined(plugin, name)` | 断言插件名称匹配 |

## 发布到 npm

1. **构建插件：**

   ```bash
   pnpm run build
   ```

2. **添加发现关键字：**

   在 `package.json` 的 keywords 中添加 `docx-kit-plugin`：

   ```json
   {
     "keywords": ["docx-kit-plugin", "chart"]
   }
   ```

3. **发布：**

   ```bash
   npm publish --access public
   ```

4. **验证插件发现：**

   发布后，插件应出现在注册表搜索中：

   ```ts
   import { createPluginRegistry } from 'docx-kit/registry'
   const registry = createPluginRegistry()
   const results = await registry.search('chart')
   ```

## 集成：在文档中使用插件

使用者通过 `builder.use()` 注册插件：

```ts
import { createDocx } from 'docx-kit'
import { chartPlugin } from 'docx-kit-plugin-chart'

const doc = createDocx()
  .use(chartPlugin())
  .plugin('chart', {
    data: [10, 20, 30],
    title: 'Revenue Chart',
    type: 'bar',
  })
```

也可以通过 JSON schema 注册：

```ts
import { renderDocx } from 'docx-kit'
import { chartPlugin } from 'docx-kit-plugin-chart'

const builder = await renderDocx({
  plugins: [{ plugin: chartPlugin(), type: 'inline' }],
  content: [
    { type: 'plugin', name: 'chart', options: { data: [10, 20, 30], title: 'Chart', type: 'bar' } },
  ],
})
```

## 插件加载

请按运行环境选择加载器和一个可信来源。Node.js 加载器支持 npm 包和本地目录，浏览器加载器支持同源本地路径和显式 URL。

```ts
import { createDocx } from 'docx-kit'
import { createPluginLoader } from 'docx-kit/loader/node'

const loader = createPluginLoader()
const { plugin } = await loader.load({
  type: 'npm',
  package: 'docx-kit-plugin-chart',
  // Local alternative: { type: 'local', path: './my-plugins/chart' }
})
const doc = createDocx().use(plugin)
```

```ts
import { createDocx } from 'docx-kit'
import { createPluginLoader } from 'docx-kit/loader/browser'

const loader = createPluginLoader()
const { plugin } = await loader.load({
  type: 'url',
  url: 'https://cdn.example.com/docx-kit-plugin-chart/docx-kit.plugin.json',
})
const doc = createDocx().use(plugin)
```
