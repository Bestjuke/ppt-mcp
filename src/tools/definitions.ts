import type { Tool } from "@modelcontextprotocol/sdk/types.js";

const textStyleProps = {
  color: { type: "string", description: "文字色（hex，不含 #）" },
  fontSize: { type: "number" },
  fontFace: { type: "string", description: "字型名稱" },
  bold: { type: "boolean" },
  italic: { type: "boolean" },
  align: { type: "string", enum: ["left", "center", "right"] },
  bulletColor: { type: "string", description: "項目符號色（hex）" },
};

const slideShapeSchema = {
  type: "object",
  properties: {
    type: {
      type: "string",
      enum: ["text", "image", "shape", "chart", "table"],
      description: "元素類型，預設 text",
    },
    placeholder: {
      type: "string",
      description: "title | subtitle | body",
    },
    text: { type: "string" },
    style: { type: "object", properties: textStyleProps },
    position: {
      type: "object",
      properties: {
        x: { type: "number", description: "inch" },
        y: { type: "number" },
        w: { type: "number" },
        h: { type: "number" },
      },
    },
    shapeType: {
      type: "string",
      description: "rect | ellipse | roundRect | line 等",
    },
    fill: { type: "string", description: "形狀填色 hex" },
    line: { type: "string" },
    lineWidth: { type: "number" },
    transparency: { type: "number", description: "0-100" },
    image: { type: "string", description: "assets/ 內圖片檔名" },
    chart: {
      type: "object",
      properties: {
        chartType: {
          type: "string",
          enum: ["bar", "line", "pie", "doughnut", "area"],
        },
        categories: { type: "array", items: { type: "string" } },
        series: {
          type: "array",
          items: {
            type: "object",
            properties: {
              name: { type: "string" },
              values: { type: "array", items: { type: "number" } },
            },
          },
        },
        x: { type: "number" },
        y: { type: "number" },
        w: { type: "number" },
        h: { type: "number" },
        colors: { type: "array", items: { type: "string" } },
        showLegend: { type: "boolean" },
        title: { type: "string" },
      },
    },
    table: {
      type: "object",
      properties: {
        rows: {
          type: "array",
          items: { type: "array", items: { type: "string" } },
        },
        headerFill: { type: "string" },
        headerColor: { type: "string" },
        borderColor: { type: "string" },
      },
    },
  },
};

const slideSchema = {
  type: "object",
  properties: {
    layout: { type: "string" },
    slideType: {
      type: "string",
      enum: ["cover", "content", "section", "ending"],
      description: "頁型，影響預設背景與裝飾",
    },
    background: {
      type: "object",
      properties: {
        color: { type: "string", description: "純色背景 hex" },
        gradient: {
          type: "object",
          properties: {
            angle: { type: "number", description: "角度 0-360" },
            stops: {
              type: "array",
              items: {
                type: "object",
                properties: {
                  color: { type: "string" },
                  position: { type: "number", description: "0-100" },
                },
              },
            },
          },
        },
        image: { type: "string", description: "assets/ 背景圖" },
      },
    },
    decorations: {
      type: "array",
      items: {
        type: "object",
        properties: {
          type: { type: "string", enum: ["rect", "line", "ellipse", "roundRect"] },
          x: { type: "number" },
          y: { type: "number" },
          w: { type: "number" },
          h: { type: "number" },
          fill: { type: "string" },
          line: { type: "string" },
          transparency: { type: "number" },
        },
      },
      description: "裝飾形狀；省略時依 slideType + theme 自動產生",
    },
    shapes: { type: "array", items: slideShapeSchema },
    notes: { type: "string" },
  },
};

const themeSchema = {
  oneOf: [
    {
      type: "string",
      description: "主題預設名：graphite | electric | navy | coral | academic",
    },
    {
      type: "object",
      properties: {
        name: { type: "string" },
        primary: { type: "string" },
        secondary: { type: "string" },
        accent: { type: "string" },
        background: { type: "string" },
        titleColor: { type: "string" },
        bodyColor: { type: "string" },
        subtitleColor: { type: "string" },
        fontFace: { type: "string" },
      },
    },
  ],
};

export const TOOLS: Tool[] = [
  {
    name: "listSourcePresentations",
    description:
      "列出 sourcePresentations 資料夾內可當範本讀取的 .pptx 檔名（唯讀來源；編輯會寫入 resultPresentations）。無參數",
    inputSchema: { type: "object", properties: {} },
  },
  {
    name: "listResultPresentations",
    description: "列出 resultPresentations 資料夾內已產出的 .pptx 檔名。無參數",
    inputSchema: { type: "object", properties: {} },
  },
  {
    name: "manageResultPresentations",
    description: "管理 resultPresentations 內的簡報檔（delete / copy / rename）",
    inputSchema: {
      type: "object",
      properties: {
        action: { type: "string", enum: ["delete", "copy", "rename"] },
        fileName: { type: "string" },
        newFileName: { type: "string" },
      },
      required: ["action", "fileName"],
    },
  },
  {
    name: "readPresentation",
    description:
      "讀取 .pptx 為 JSON：含投影片清單、版面、形狀文字與類型；可選 slideIndexes、includeNotes。fileName 僅檔名；優先讀 resultPresentations，否則讀 sourcePresentations（不修改來源）",
    inputSchema: {
      type: "object",
      properties: {
        fileName: { type: "string" },
        slideIndexes: { type: "array", items: { type: "integer" } },
        includeNotes: { type: "boolean" },
        includeLayout: { type: "boolean" },
      },
      required: ["fileName"],
    },
  },
  {
    name: "getSlide",
    description:
      "讀取單一投影片（readPresentation 子集，減少 token）。slideIndex 為 0-based",
    inputSchema: {
      type: "object",
      properties: {
        fileName: { type: "string" },
        slideIndex: { type: "integer" },
      },
      required: ["fileName", "slideIndex"],
    },
  },
  {
    name: "writePresentation",
    description:
      "依 JSON 寫入投影片，支援主題配色、漸層背景、裝飾形狀、圖表、表格、文字樣式。一律寫入 resultPresentations。建議傳入 theme（如 graphite）與 slideType（cover/content/ending）",
    inputSchema: {
      type: "object",
      properties: {
        fileName: { type: "string" },
        theme: themeSchema,
        slides: {
          type: "array",
          items: slideSchema,
          description: "投影片陣列，含 layout、slideType、background、shapes、notes",
        },
        mode: {
          type: "string",
          enum: ["replace_all", "append", "merge"],
        },
      },
      required: ["fileName", "slides"],
    },
  },
  {
    name: "addSlide",
    description: "新增一張投影片；position 為插入位置（0-based），省略則加在最後",
    inputSchema: {
      type: "object",
      properties: {
        fileName: { type: "string" },
        layout: { type: "string" },
        position: { type: "integer" },
      },
      required: ["fileName", "layout"],
    },
  },
  {
    name: "deleteSlide",
    description: "刪除指定投影片（slideIndex 0-based）",
    inputSchema: {
      type: "object",
      properties: {
        fileName: { type: "string" },
        slideIndex: { type: "integer" },
      },
      required: ["fileName", "slideIndex"],
    },
  },
  {
    name: "setShapeText",
    description:
      "設定文字方塊內容。以 shapeIndex、shapeName 或 placeholder 定位；支援 \\n 換行",
    inputSchema: {
      type: "object",
      properties: {
        fileName: { type: "string" },
        slideIndex: { type: "integer" },
        shapeIndex: { type: "integer" },
        shapeName: { type: "string" },
        placeholder: { type: "string" },
        text: { type: "string" },
      },
      required: ["fileName", "slideIndex", "text"],
    },
  },
  {
    name: "addPicture",
    description:
      "插入圖片。imageFileName 為 assets/ 內檔名；position 單位為 cm（left, top, width, height）",
    inputSchema: {
      type: "object",
      properties: {
        fileName: { type: "string" },
        slideIndex: { type: "integer" },
        imageFileName: { type: "string" },
        position: {
          type: "object",
          properties: {
            left: { type: "number" },
            top: { type: "number" },
            width: { type: "number" },
            height: { type: "number" },
          },
        },
      },
      required: ["fileName", "slideIndex", "imageFileName"],
    },
  },
  {
    name: "addChart",
    description:
      "於指定投影片插入圖表（bar / line / pie / doughnut / area）。注意：會重建簡報，建議優先用 writePresentation 內嵌 chart",
    inputSchema: {
      type: "object",
      properties: {
        fileName: { type: "string" },
        slideIndex: { type: "integer" },
        chart: {
          type: "object",
          properties: {
            chartType: {
              type: "string",
              enum: ["bar", "line", "pie", "doughnut", "area"],
            },
            categories: { type: "array", items: { type: "string" } },
            series: {
              type: "array",
              items: {
                type: "object",
                properties: {
                  name: { type: "string" },
                  values: { type: "array", items: { type: "number" } },
                },
                required: ["name", "values"],
              },
            },
            x: { type: "number" },
            y: { type: "number" },
            w: { type: "number" },
            h: { type: "number" },
            colors: { type: "array", items: { type: "string" } },
            title: { type: "string" },
          },
          required: ["chartType", "categories", "series"],
        },
      },
      required: ["fileName", "slideIndex", "chart"],
    },
  },
  {
    name: "addShape",
    description:
      "於指定投影片插入裝飾形狀（rect / ellipse / roundRect / line）。位置單位 inch",
    inputSchema: {
      type: "object",
      properties: {
        fileName: { type: "string" },
        slideIndex: { type: "integer" },
        shape: {
          type: "object",
          properties: {
            shapeType: { type: "string" },
            fill: { type: "string" },
            line: { type: "string" },
            lineWidth: { type: "number" },
            transparency: { type: "number" },
            position: {
              type: "object",
              properties: {
                x: { type: "number" },
                y: { type: "number" },
                w: { type: "number" },
                h: { type: "number" },
              },
            },
          },
          required: ["shapeType"],
        },
      },
      required: ["fileName", "slideIndex", "shape"],
    },
  },
  {
    name: "addTable",
    description: "於指定投影片插入表格。rows 為二維字串陣列，第一列預設為表頭",
    inputSchema: {
      type: "object",
      properties: {
        fileName: { type: "string" },
        slideIndex: { type: "integer" },
        table: {
          type: "object",
          properties: {
            rows: {
              type: "array",
              items: { type: "array", items: { type: "string" } },
            },
            headerFill: { type: "string" },
            headerColor: { type: "string" },
            borderColor: { type: "string" },
            x: { type: "number" },
            y: { type: "number" },
            w: { type: "number" },
          },
          required: ["rows"],
        },
      },
      required: ["fileName", "slideIndex", "table"],
    },
  },
];
