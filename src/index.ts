#!/usr/bin/env node
import { Server } from "@modelcontextprotocol/sdk/server/index.js";
import { StdioServerTransport } from "@modelcontextprotocol/sdk/server/stdio.js";
import {
  CallToolRequestSchema,
  ListToolsRequestSchema,
} from "@modelcontextprotocol/sdk/types.js";
import { formatToolError } from "./errors.js";
import { ensureDirs } from "./fs/paths.js";
import { TOOLS } from "./tools/definitions.js";
import {
  handleAddChart,
  handleAddPicture,
  handleAddShape,
  handleAddSlide,
  handleAddTable,
  handleDeleteSlide,
  handleGetSlide,
  handleListResultPresentations,
  handleListSourcePresentations,
  handleManageResultPresentations,
  handleReadPresentation,
  handleSetShapeText,
  handleWritePresentation,
} from "./tools/handlers.js";

const SERVER_INSTRUCTIONS = `PPT MCP 用於讀寫 PowerPoint (.pptx) 簡報。

核心流程：
1. listSourcePresentations — 查看可用範本
2. readPresentation — 讀取簡報結構與內容
3. writePresentation（含 theme / 漸層 / 圖表 / 樣式）— 建立或覆寫簡報
4. 細粒度工具 addChart / addShape / addTable / setShapeText / addPicture — 微調
5. 輸出檔一律在 resultPresentations；sourcePresentations 唯讀

設計能力（writePresentation）：
- theme: graphite | electric | navy | coral | academic 或自訂配色物件
- slideType: cover | content | section | ending（自動套用背景與裝飾）
- background: 純色 / 漸層 gradient / 背景圖
- shapes: 文字樣式（color, fontSize, fontFace）、圖表 chart、表格 table、形狀 shape、圖片 image

注意：
- slideIndex 從 0 開始
- 大量文字請分批寫入，避免單次 payload 過大
- 圖片請先放到 assets/ 再以檔名引用
- 位置單位為 inch（addPicture 的 position 為 cm）`;

async function main(): Promise<void> {
  await ensureDirs();

  const server = new Server(
    {
      name: "PPT MCP",
      version: "1.0.0",
    },
    {
      capabilities: {
        tools: {},
      },
      instructions: SERVER_INSTRUCTIONS,
    }
  );

  server.setRequestHandler(ListToolsRequestSchema, async () => ({
    tools: TOOLS,
  }));

  server.setRequestHandler(CallToolRequestSchema, async (request) => {
    const { name, arguments: args } = request.params;
    const a = (args ?? {}) as Record<string, unknown>;

    try {
      let result: unknown;

      switch (name) {
        case "listSourcePresentations":
          result = await handleListSourcePresentations();
          break;
        case "listResultPresentations":
          result = await handleListResultPresentations();
          break;
        case "manageResultPresentations":
          result = await handleManageResultPresentations(a as never);
          break;
        case "readPresentation":
          result = await handleReadPresentation(a as never);
          break;
        case "getSlide":
          result = await handleGetSlide(a as never);
          break;
        case "writePresentation":
          result = await handleWritePresentation(a as never);
          break;
        case "addSlide":
          result = await handleAddSlide(a as never);
          break;
        case "deleteSlide":
          result = await handleDeleteSlide(a as never);
          break;
        case "setShapeText":
          result = await handleSetShapeText(a as never);
          break;
        case "addPicture":
          result = await handleAddPicture(a as never);
          break;
        case "addChart":
          result = await handleAddChart(a as never);
          break;
        case "addShape":
          result = await handleAddShape(a as never);
          break;
        case "addTable":
          result = await handleAddTable(a as never);
          break;
        default:
          return {
            content: [
              {
                type: "text" as const,
                text: formatToolError(
                  new Error(`未知工具：${name}`)
                ),
              },
            ],
            isError: true,
          };
      }

      return {
        content: [
          {
            type: "text" as const,
            text: JSON.stringify(result, null, 2),
          },
        ],
      };
    } catch (err) {
      return {
        content: [{ type: "text" as const, text: formatToolError(err) }],
        isError: true,
      };
    }
  });

  const transport = new StdioServerTransport();
  await server.connect(transport);
}

main().catch((err) => {
  console.error(err);
  process.exit(1);
});
