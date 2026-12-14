# 建立外掛

本指南介紹如何建立、測試與發佈 docx-kit 外掛。自訂圖表呈現器、簽名區或專用文件元素都遵循同樣的流程。

## 快速開始

建立外掛項目最快的方法是使用鷹架工具：

```bash
npx @docxkit/create-plugin my-chart-plugin
```

產生的完整項目包含：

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

## 外掛清單

每個外掛都應在套件根目錄提供 `docx-kit.plugin.json` 清單，用於聲明中繼資料與兼容性要求：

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

必填欄位：

| 欄位 | 型別 | 說明 |
|----------------|--------|--------------------------------------------------|
| `name` | string | npm 套件名 |
| `version` | string | 有效的 semver 版本 |
| `docxKit` | string | 與 docx-kit 兼容的 semver 版本範圍 |
| `plugin.name` | string | 外掛短名稱（用於 DSL） |
| `main` | string | 入口檔案路徑 |

可選欄位：`plugin.description`、`types`、`dependencies`、`peerDependencies`、`exports`。

從 npm、URL 或本地來源載入時，`PluginLoader` 會驗證清單。有效清單可以確保兼容性，併為外掛登錄服務提供中繼資料。

## definePlugin() API

`definePlugin()` 是恆等函式，為外掛定義提供型別推斷：

<<< @/../packages/docx-kit/tests/fixtures/chart-plugin.ts

### 型別參數

- **TName** 指定外掛名稱，對應 `.plugin('chart', options)` 的第一個參數和 JSON 節點的 `name` 欄位。
- **TOptions** 指定 `render()` 接收的選項型別。

### setup() 鉤子

每次呼叫 `builder.use(plugin)` 註冊外掛時，建構器都會呼叫一次選用的無參數鉤子 `setup()`。外掛可以回傳 Promise 預先載入資源。匯出時，建構器會等待匯出開始時已註冊的外掛完成初始化。

### render() 函式

編譯器遇到 `{ type: 'plugin', name: 'chart', options }` 節點時呼叫 `render(options, context)`。情境物件提供 `config`、`style`、`utils.image` 和 `compileNode`。

回傳值應為 `Paragraph`、`Table` 等 `docx` 區塊物件（`FileChild`）或由這些物件組成的一維陣列。將 `ImageRun` 等行內物件放入 `Paragraph`。請將相容版本的 `docx` 宣告為同儕相依套件，並在打包時將它設為外部相依套件。也可以使用以下方法，由主程式將 DSL 節點編譯成區塊物件。

```ts
render(options, context) {
  return context.compileNode({
    type: 'paragraph',
    text: options.title,
    style: { bold: true },
  })
}
```

## 外掛呈現模式

不同外掛採用不同呈現模式，常見方式如下：

### 基於段落（簡單文字輸出）

badge、watermark 等外掛呈現單個 Paragraph：

```ts
render(options) {
  return new Paragraph({
    children: [
      new TextRun({ text: options.text, bold: true }),
    ],
  })
}
```

### 基於表格（結構化資料）

dataTable、propertyTable 和 callout 等外掛呈現 Table。Callout 使用單個儲存格，以便在 Word 和瀏覽器預覽中保留內邊距：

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

### 基於圖片（產生圖形）

qrcode、echarts 等外掛透過產生的資料呈現 ImageRun：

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

注意：圖片類外掛通常使用 `async render()`，並動態載入 echarts、qrcode 等同儕相依套件。

## 使用 PDK 測試

外掛開發工具套件（PDK）提供專為外掛作者設計的測試工具：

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

### PDK 函式

| 函式 | 說明 |
|---------------------------------|------------------------------------------------------|
| `renderPlugin(plugin, options)` | 獨立呈現外掛，回傳 docx 子節點 |
| `createPluginTestContext()` | 建立用於測試的模擬 PluginRenderContext |
| `assertRendersParagraph(result)` | 斷言輸出為 Paragraph |
| `assertRendersParagraph(result, text)` | 斷言輸出為包含預期文字的 Paragraph |
| `assertRendersChildType(result, constructor)` | 斷言輸出包含指定 docx 型別 |
| `assertRendersChildType(result, constructor, count)` | 斷言輸出包含某型別的 N 個實例 |
| `assertPluginDefined(plugin)` | 斷言外掛結構有效（name + render） |
| `assertPluginDefined(plugin, name)` | 斷言外掛名稱匹配 |

## 發佈到 npm

1. **建置外掛：**

   ```bash
   pnpm run build
   ```

2. **添加發現關鍵字：**

   在 `package.json` 的 keywords 中添加 `docx-kit-plugin`：

   ```json
   {
     "keywords": ["docx-kit-plugin", "chart"]
   }
   ```

3. **發佈：**

   ```bash
   npm publish --access public
   ```

4. **驗證外掛發現：**

   發佈後，外掛應出現在登錄服務搜尋中：

   ```ts
   import { createPluginRegistry } from 'docx-kit/registry'
   const registry = createPluginRegistry()
   const results = await registry.search('chart')
   ```

## 整合：在文件中使用外掛

使用者透過 `builder.use()` 註冊外掛：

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

也可以透過 JSON schema 註冊：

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

## 外掛載入

請依執行環境選擇載入器和一個可信來源。Node.js 載入器支援 npm 套件和本機目錄，瀏覽器載入器支援同源本機路徑和明確指定的 URL。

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
