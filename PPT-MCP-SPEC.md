# PPT MCP 工具規格書（草案）

> **用途**：本文件供 AI 或開發者依此實作 PowerPoint MCP Server。  
> **狀態**：草案 — 請依實際需求修改、細化各章節。  
> **參考**：設計風格對齊既有 Excel MCP（`source` 唯讀、`result` 可寫、工具描述以繁體中文為主）。

---

## 1. 專案概述

### 1.1 目標

建立一個 **MCP（Model Context Protocol）Server**，讓 Cursor / AI Agent 能透過標準化工具呼叫：

- 讀取 `.pptx` 簡報結構與內容
- 建立、修改、匯出 PowerPoint 簡報
- 管理投影片、文字、圖片、形狀、表格、圖表等常見元素
- 以範本為基礎產出簡報，避免從零排版

### 1.2 非目標（第一版可不做）

- [ ] 即時協作編輯（多人同時改同一份檔）
- [ ] 完整支援 PowerPoint 所有動畫與轉場效果
- [ ] 直接操作 Microsoft PowerPoint 桌面應用程式 UI
- [ ] 讀寫 `.ppt`（97-2003 舊格式）
- [ ] 雲端 OneDrive / SharePoint 線上檔案（可列為 v2）

### 1.3 目標使用者

- 在 Cursor 中使用 Agent 自動產生簡報的開發者 / 分析師
- 需要以程式化方式批次產出報告簡報的團隊

---

## 2. 設計原則

| 原則 | 說明 |
|------|------|
| **AI 友善** | 工具輸入/輸出以 JSON 為主；回傳結構化、可預測 |
| **範本優先** | 優先從 `sourcePresentations` 讀取範本，寫入 `resultPresentations` |
| **不破壞來源** | 來源檔唯讀；所有修改寫入結果目錄 |
| **冪等與可追蹤** | 寫入操作應回傳變更摘要（改了哪些 slide、哪些 shape） |
| **漸進式能力** | v1 先做核心 CRUD；進階排版、母片、圖表留 v2 |
| **錯誤可讀** | 錯誤訊息含檔名、slide 索引、shape 名稱等定位資訊 |

---

## 3. 系統架構

### 3.1 元件

```
┌─────────────────┐      MCP (stdio / SSE)      ┌──────────────────┐
│  Cursor / Agent │ ◄──────────────────────────► │  PPT MCP Server  │
└─────────────────┘                             └────────┬─────────┘
                                                           │
                         ┌─────────────────────────────────┼─────────────────────────┐
                         ▼                                 ▼                         ▼
                 sourcePresentations/            resultPresentations/          assets/（可選）
                 （唯讀範本）                    （輸出檔）                      （圖片等）
```

### 3.2 傳輸方式

- **首選**：`stdio`（與 Cursor MCP 設定相容）
- **可選**：`SSE` / `HTTP`（供遠端或獨立服務）

### 3.3 技術棧（Node.js）

本專案 **固定使用 Node.js 實作**，不考慮其他語言 runtime。

| 層級 | 選型 | 說明 |
|------|------|------|
| Runtime | **Node.js ≥ 20 LTS** | 與 Cursor MCP 設定相容；建議使用 LTS |
| 語言 | **TypeScript** | 型別安全、工具 schema 與 MCP SDK 整合佳 |
| MCP | **`@modelcontextprotocol/sdk`** | 官方 MCP Server SDK（stdio transport） |
| 新建簡報 | **`pptxgenjs`** | 從零建立 `.pptx`、插入文字/圖片/表格 |
| 範本讀寫 | **`pptx-automizer`** | 載入既有 `.pptx` 範本並修改 placeholder / shape |
| OOXML 底層 | **`jszip`** + **`fast-xml-parser`** | 解壓 `.pptx`、必要時直接讀寫 XML part |
| 檔案操作 | **`fs/promises`** | 複製 source → result、目錄列舉 |
| 驗證 | **`zod`** | 工具參數與回傳結構驗證 |
| 測試 | **`vitest`** | 單元與整合測試 |
| 開發 | **`tsx`** | 開發時直接執行 TypeScript |
| 建置 | **`tsc`** | 輸出至 `dist/` 供 MCP 啟動 |

**職責分工**：

- **讀取**（`readPresentation` / `getSlide`）：以 `pptx-automizer` 或 `jszip` + XML 解析取得 slide、shape、文字
- **範本修改**（`setShapeText`、`addPicture` 等）：以 `pptx-automizer` 載入範本後修改
- **全新建立**（無範本時）：以 `pptxgenjs` 建立空白或結構化簡報

**已知限制**（Node 開源方案共通）：

- v1 不支援動畫、轉場、複雜圖表編輯
- 部分特殊 shape / 嵌入物件可能標記為 `unknown`
- 圖表資料更新（`setChartData`）列為 v2，需評估 OOXML 層級操作

### 3.4 目錄結構

```
ppt-mcp/
├── src/
│   ├── index.ts            # MCP Server 進入點（stdio）
│   ├── tools/              # 各 MCP tool handler
│   ├── ppt/                # pptx 讀寫封裝（automizer / genjs 適配層）
│   ├── fs/                 # 路徑解析、source/result 邏輯
│   └── errors.ts           # 錯誤碼與格式
├── dist/                   # tsc 建置輸出（MCP 啟動用）
├── sourcePresentations/    # 唯讀範本 .pptx
├── resultPresentations/    # 輸出 .pptx
├── assets/                 # 圖片等資源
├── tests/
├── package.json
├── tsconfig.json
└── README.md
```

### 3.5 建議 `package.json` 依賴（草案）

```json
{
  "name": "ppt-mcp",
  "type": "module",
  "main": "dist/index.js",
  "scripts": {
    "build": "tsc",
    "start": "node dist/index.js",
    "dev": "tsx src/index.ts",
    "test": "vitest run"
  },
  "dependencies": {
    "@modelcontextprotocol/sdk": "^1.0.0",
    "pptxgenjs": "^3.12.0",
    "pptx-automizer": "^1.0.0",
    "jszip": "^3.10.1",
    "fast-xml-parser": "^4.5.0",
    "zod": "^3.23.0"
  },
  "devDependencies": {
    "@types/node": "^20.0.0",
    "typescript": "^5.0.0",
    "tsx": "^4.0.0",
    "vitest": "^2.0.0"
  },
  "engines": {
    "node": ">=20"
  }
}
```

> 版本號以實作時 npm 最新穩定版為準；上表僅為規格參考。

---

## 4. 檔案與命名規剄

### 4.1 檔名規則

- `fileName` 參數：**僅檔名**，例如 `quarterly-report.pptx`
- 不允許路徑穿越（`../`、絕對路徑）
- 副檔名限定：`.pptx`

### 4.2 讀寫優先順序

1. **讀取**：若 `resultPresentations/{fileName}` 存在 → 讀結果檔；否則讀 `sourcePresentations/{fileName}`
2. **寫入**：一律寫入 `resultPresentations/{fileName}`
3. **新建**：若結果檔不存在且來源檔存在 → 先複製來源到結果再修改；若都不存在 → 建立空白簡報

### 4.3 Slide 與 Shape 識別

- **slideIndex**：0-based 整數（第 1 頁 = 0）
- **slideId**：可選，若底層支援穩定 ID 則回傳（v2）
- **shapeId / shapeName**：讀取時回傳；寫入時可用 index 或 name 定位

---

## 5. MCP Server 元資料

```json
{
  "serverIdentifier": "user-PPT MCP",
  "serverName": "PPT MCP"
}
```

### 5.1 Server Instructions（給 Agent 的系統提示，建議）

```markdown
PPT MCP 用於讀寫 PowerPoint (.pptx) 簡報。

核心流程：
1. listSourcePresentations — 查看可用範本
2. readPresentation — 讀取簡報結構與內容
3. writePresentation / 細粒度工具 — 修改或建立簡報
4. 輸出檔一律在 resultPresentations；sourcePresentations 唯讀

注意：
- slideIndex 從 0 開始
- 大量文字請分批寫入，避免單次 payload 過大
- 圖片請先放到 assets/ 再以檔名引用
```

---

## 6. 工具清單（Tools）

以下為建議工具集。可依複雜度選擇 **粗粒度** 或 **細粒度** API。

### 6.1 檔案管理

#### `listSourcePresentations`

列出 `sourcePresentations/` 內可用的 `.pptx` 檔名（唯讀範本）。

| 參數 | 類型 | 必填 | 說明 |
|------|------|------|------|
| （無） | — | — | — |

**回傳範例**：

```json
{
  "files": ["template-corporate.pptx", "template-pitch.pptx"]
}
```

---

#### `listResultPresentations`

列出 `resultPresentations/` 內已產出的 `.pptx` 檔名。

---

#### `manageResultPresentations`

管理結果檔（刪除、複製、重新命名）。

| 參數 | 類型 | 必填 | 說明 |
|------|------|------|------|
| action | string | ✓ | `delete` \| `copy` \| `rename` |
| fileName | string | ✓ | 目標檔名 |
| newFileName | string | | `copy` / `rename` 時使用 |

---

### 6.2 讀取

#### `readPresentation`

讀取整份簡報的結構化 JSON。

| 參數 | 類型 | 必填 | 說明 |
|------|------|------|------|
| fileName | string | ✓ | 僅檔名 |
| slideIndexes | number[] | | 省略時讀全部投影片 |
| includeNotes | boolean | | 是否含備忘稿（預設 false） |
| includeLayout | boolean | | 是否含版面配置名稱（預設 true） |

**回傳結構（建議）**：

```json
{
  "fileName": "report.pptx",
  "slideCount": 3,
  "slides": [
    {
      "index": 0,
      "layout": "Title Slide",
      "shapes": [
        {
          "index": 0,
          "name": "Title 1",
          "type": "text",
          "text": "Q1 業績報告",
          "placeholder": "title"
        },
        {
          "index": 1,
          "name": "Picture 2",
          "type": "picture",
          "imageFile": null
        }
      ],
      "notes": ""
    }
  ]
}
```

---

#### `getSlide`

讀取單一投影片（`readPresentation` 的子集，減少 token）。

| 參數 | 類型 | 必填 | 說明 |
|------|------|------|------|
| fileName | string | ✓ | |
| slideIndex | number | ✓ | 0-based |

---

### 6.3 寫入 — 粗粒度

#### `writePresentation`

依 JSON 結構寫入整份或部分簡報（適合 AI 一次生成多頁）。

| 參數 | 類型 | 必填 | 說明 |
|------|------|------|------|
| fileName | string | ✓ | |
| slides | object[] | ✓ | 投影片陣列 |
| mode | string | | `replace_all`（預設）\| `append` \| `merge` |

**slides[] 建議結構**：

```json
{
  "layout": "Title and Content",
  "shapes": [
  {
    "placeholder": "title",
    "text": "章節標題"
  },
  {
    "placeholder": "body",
    "text": "• 重點一\n• 重點二"
  }
  ],
  "notes": "講者備註"
}
```

---

### 6.4 寫入 — 細粒度

#### `addSlide`

新增一張投影片。

| 參數 | 類型 | 必填 | 說明 |
|------|------|------|------|
| fileName | string | ✓ | |
| layout | string | ✓ | 版面配置名稱 |
| position | number | | 插入位置；省略則加在最後 |

---

#### `deleteSlide`

刪除投影片。

| 參數 | 類型 | 必填 | 說明 |
|------|------|------|------|
| fileName | string | ✓ | |
| slideIndex | number | ✓ | |

---

#### `setShapeText`

設定文字方塊內容。

| 參數 | 類型 | 必填 | 說明 |
|------|------|------|------|
| fileName | string | ✓ | |
| slideIndex | number | ✓ | |
| shapeIndex | number | | 與 shapeName 二擇一 |
| shapeName | string | | |
| text | string | ✓ | 支援 `\n` 換行 |
| placeholder | string | | 可選：`title` \| `body` \| `subtitle` 等 |

---

#### `addPicture`

插入圖片。

| 參數 | 類型 | 必填 | 說明 |
|------|------|------|------|
| fileName | string | ✓ | |
| slideIndex | number | ✓ | |
| imageFileName | string | ✓ | `assets/` 內檔名 |
| position | object | | `{ left, top, width, height }` 單位 EMU 或 cm（待統一） |
| shapeName | string | | 可選 |

---

#### `addTable`

插入或更新表格。

| 參數 | 類型 | 必填 | 說明 |
|------|------|------|------|
| fileName | string | ✓ | |
| slideIndex | number | ✓ | |
| rows | string[][] | ✓ | 二維字串陣列 |
| position | object | | 可選 |

---

#### `deleteShape`

刪除形狀。

---

### 6.5 圖表（v2 可選）

#### `setChartData`

更新既有圖表資料（需範本內預先放好圖表 placeholder）。

| 參數 | 類型 | 必填 | 說明 |
|------|------|------|------|
| fileName | string | ✓ | |
| slideIndex | number | ✓ | |
| shapeIndex | number | ✓ | |
| chartType | string | | `bar` \| `line` \| `pie` 等 |
| categories | string[] | ✓ | |
| series | object[] | ✓ | `[{ name, values }]` |

---

### 6.6 匯出（可選）

#### `exportSlideImage`

將指定投影片匯出為 PNG（需渲染引擎，v2）。

---

## 7. 資料模型

### 7.1 Shape 類型（v1）

| type | 說明 |
|------|------|
| `text` | 文字方塊 / 占位符 |
| `picture` | 圖片 |
| `table` | 表格 |
| `chart` | 圖表（v2） |
| `group` | 群組（v2） |
| `unknown` | 無法解析的形狀 |

### 7.2 Placeholder 對照（常見）

| placeholder | 用途 |
|-------------|------|
| `title` | 標題 |
| `body` | 內文 |
| `subtitle` | 副標題 |
| `date` | 日期 |
| `footer` | 頁尾 |
| `slide_number` | 頁碼 |

> **待補充**：對應各範本的實際 placeholder 命名對照表。

---

## 8. 錯誤處理

### 8.1 錯誤回傳格式

```json
{
  "error": true,
  "code": "SLIDE_NOT_FOUND",
  "message": "找不到 slideIndex=5（共 3 張）",
  "context": {
    "fileName": "report.pptx",
    "slideIndex": 5
  }
}
```

### 8.2 錯誤碼建議

| code | 說明 |
|------|------|
| `FILE_NOT_FOUND` | 來源與結果都不存在 |
| `INVALID_FILE_NAME` | 檔名不合法 |
| `SLIDE_NOT_FOUND` | slide 索引超出範圍 |
| `SHAPE_NOT_FOUND` | 找不到形狀 |
| `LAYOUT_NOT_FOUND` | 版面配置不存在 |
| `ASSET_NOT_FOUND` | 圖片資源不存在 |
| `UNSUPPORTED_OPERATION` | 目前版本不支援 |
| `WRITE_FAILED` | 寫入失敗 |

---

## 9. 安全性

- 禁止任意路徑讀寫（僅限 `sourcePresentations`、`resultPresentations`、`assets`）
- 檔名白名單：英數、`-`、`_`、`.`；長度上限（建議 128）
- 單檔大小上限（建議 50MB，可設定）
- 單次 `readPresentation` 回傳大小限制（過大時要求分頁讀取 `getSlide`）

---

## 10. 效能與限制

| 項目 | 建議值 |
|------|--------|
| 單次最大 slide 數 | 200 |
| 單 shape 最大文字長度 | 32,000 字元 |
| 單次 read 最大 token 友好 | 超過 N 張投影片時強制用 `getSlide` |

---

## 11. 典型 Agent 工作流程

### 11.1 從範本產生簡報

```
1. listSourcePresentations
2. readPresentation(fileName: "template-corporate.pptx")  # 了解版面與 placeholder
3. writePresentation(fileName: "q1-report.pptx", slides: [...])
4. （可選）setShapeText / addPicture 微調
```

### 11.2 修改既有結果檔

```
1. readPresentation(fileName: "q1-report.pptx")
2. setShapeText(slideIndex: 2, placeholder: "title", text: "更新標題")
```

### 11.3 批次產出

```
對每份資料：
  writePresentation(fileName: "report-{id}.pptx", ...)
```

---

## 12. 測試計畫

### 12.1 單元測試（Vitest）

- [ ] 檔名驗證與路徑穿越防護
- [ ] source → result 複製邏輯
- [ ] 讀取空白簡報 / 多頁簡報
- [ ] 文字寫入與換行
- [ ] 圖片插入
- [ ] `ppt/` 適配層：automizer 與 pptxgenjs 切換邏輯

### 12.2 整合測試

- [ ] Cursor MCP 連線與工具列表
- [ ] 端到端：範本 → 產出 → 人工用 PowerPoint 開啟驗證

### 12.3 測試資產

- `sourcePresentations/template-minimal.pptx`（1 張標題頁）
- `sourcePresentations/template-corporate.pptx`（標題 + 內容 + 結尾頁）
- `assets/logo.png`

---

## 13. Cursor MCP 設定範例

建置後以 Node 啟動編譯產物：

```json
{
  "mcpServers": {
    "PPT MCP": {
      "command": "node",
      "args": ["D:/Oscar/Projects/cursor-work-space/ppt-mcp/dist/index.js"],
      "cwd": "D:/Oscar/Projects/cursor-work-space/ppt-mcp",
      "env": {
        "PPT_MCP_ROOT": "D:/Oscar/Projects/cursor-work-space/ppt-mcp"
      }
    }
  }
}
```

開發時可改用 `tsx` 免建置：

```json
{
  "mcpServers": {
    "PPT MCP": {
      "command": "npx",
      "args": ["tsx", "src/index.ts"],
      "cwd": "D:/Oscar/Projects/cursor-work-space/ppt-mcp"
    }
  }
}
```

**啟動前**：執行 `npm install` 與 `npm run build`（正式環境）。

---

## 14. 版本規劃

### v1.0（MVP）

- [ ] listSourcePresentations / listResultPresentations
- [ ] readPresentation / getSlide
- [ ] writePresentation
- [ ] addSlide / deleteSlide / setShapeText
- [ ] addPicture
- [ ] source / result 目錄分離

### v1.1

- [ ] addTable
- [ ] manageResultPresentations
- [ ] 更完整的 placeholder 對照

### v2.0

- [ ] setChartData
- [ ] 母片 / 主題讀取
- [ ] exportSlideImage
- [ ] 投影片複製、重排序

---

## 15. 待決策事項（TODO）

請在實作前確認：

- [x] 技術棧：**Node.js + TypeScript**（已決定）
- [ ] API 風格：粗粒度 only / 細粒度 only / 兩者並存？
- [ ] 座標單位：EMU、cm、或比例（0–1）？（`pptxgenjs` 預設為 inch，需在適配層統一）
- [ ] 讀取路徑：`pptx-automizer` 為主，或部分場景改走 `jszip` 直解析？
- [ ] 是否需支援 Markdown → 投影片（例如 `## 標題` → 新 slide）？
- [ ] 與 Excel MCP 共用根目錄或獨立專案？
- [ ] 是否需要 Skill 檔（`.cursor/skills/ppt-mcp/SKILL.md`）引導 Agent？

---

## 16. 附錄：工具 JSON Schema 範例

以下供 MCP 工具註冊參考（與 Excel MCP 風格一致）。

### readPresentation.json

```json
{
  "name": "readPresentation",
  "description": "讀取 .pptx 為 JSON：含投影片清單、版面、形狀文字與類型；可選 slideIndexes、includeNotes。fileName 僅檔名；優先讀 resultPresentations，否則讀 sourcePresentations（不修改來源）",
  "arguments": {
    "type": "object",
    "properties": {
      "fileName": {
        "type": "string",
        "description": "僅檔名，如 report.pptx"
      },
      "slideIndexes": {
        "type": "array",
        "items": { "type": "integer" },
        "description": "要讀取的投影片索引（0-based）；省略時讀全部"
      },
      "includeNotes": {
        "type": "boolean",
        "description": "是否含備忘稿"
      }
    },
    "required": ["fileName"]
  }
}
```

### writePresentation.json

```json
{
  "name": "writePresentation",
  "description": "依 JSON 寫入投影片。一律寫入 resultPresentations；無結果檔時從 source 複製或新建。mode 預設 replace_all",
  "arguments": {
    "type": "object",
    "properties": {
      "fileName": { "type": "string" },
      "slides": {
        "type": "array",
        "items": { "type": "object" }
      },
      "mode": {
        "type": "string",
        "enum": ["replace_all", "append", "merge"]
      }
    },
    "required": ["fileName", "slides"]
  }
}
```

---

## 17. 修訂紀錄

| 版本 | 日期 | 說明 |
|------|------|------|
| 0.1.0 | 2026-06-12 | 初稿 |
| 0.2.0 | 2026-06-12 | 鎖定 Node.js + TypeScript 技術棧 |
