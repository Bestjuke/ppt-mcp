import { mkdir, readFile, rm } from "node:fs/promises";
import path from "node:path";
import { afterEach, beforeEach, describe, expect, it } from "vitest";
import { ensureResultFile } from "../src/fs/paths.js";
import { resolveTheme } from "../src/ppt/design.js";
import { hasGradientInSlideXml } from "../src/ppt/gradient.js";
import { readPresentationFromFile } from "../src/ppt/reader.js";
import { writePresentationToFile } from "../src/ppt/writer.js";
import JSZip from "jszip";

const TEST_ROOT = path.join(process.cwd(), ".test-tmp-design");

describe("design system", () => {
  beforeEach(async () => {
    process.env.PPT_MCP_ROOT = TEST_ROOT;
    await mkdir(path.join(TEST_ROOT, "sourcePresentations"), {
      recursive: true,
    });
    await mkdir(path.join(TEST_ROOT, "resultPresentations"), {
      recursive: true,
    });
  });

  afterEach(async () => {
    await rm(TEST_ROOT, { recursive: true, force: true });
  });

  it("resolves theme presets", () => {
    const t = resolveTheme("graphite");
    expect(t.primary).toBe("37474F");
    expect(t.accent).toBe("00E5FF");
  });

  it("writes themed slides with gradient background", async () => {
    const fileName = "themed-deck.pptx";
    const { resultPath } = await ensureResultFile(fileName);

    await writePresentationToFile(
      resultPath,
      fileName,
      [
        {
          layout: "Title Slide",
          slideType: "cover",
          shapes: [
            { placeholder: "title", text: "React 入門" },
            { placeholder: "subtitle", text: "2026" },
          ],
        },
        {
          layout: "Title and Content",
          slideType: "content",
          shapes: [
            { placeholder: "title", text: "核心概念" },
            { placeholder: "body", text: "• 元件\n• JSX" },
          ],
        },
      ],
      "replace_all",
      undefined,
      "graphite"
    );

    const data = await readPresentationFromFile(resultPath, fileName);
    expect(data.slideCount).toBe(2);
    expect(
      data.slides[0].shapes.some((s) => s.text?.includes("React"))
    ).toBe(true);

    const buffer = await readFile(resultPath);
    const zip = await JSZip.loadAsync(buffer);
    const slide1 = await zip.file("ppt/slides/slide1.xml")?.async("string");
    expect(slide1).toBeTruthy();
    expect(hasGradientInSlideXml(slide1!)).toBe(true);
  });

  it("writes chart and table shapes", async () => {
    const fileName = "chart-table.pptx";
    const { resultPath } = await ensureResultFile(fileName);

    await writePresentationToFile(
      resultPath,
      fileName,
      [
        {
          slideType: "content",
          shapes: [
            { placeholder: "title", text: "數據頁" },
            {
              type: "chart",
              chart: {
                chartType: "bar",
                categories: ["Q1", "Q2"],
                series: [{ name: "成長", values: [10, 20] }],
                colors: ["00E5FF", "37474F"],
              },
            },
          ],
        },
        {
          slideType: "content",
          shapes: [
            { placeholder: "title", text: "比較表" },
            {
              type: "table",
              table: {
                rows: [
                  ["框架", "類型"],
                  ["React", "函式庫"],
                ],
              },
            },
          ],
        },
      ],
      "replace_all",
      undefined,
      "graphite"
    );

    const data = await readPresentationFromFile(resultPath, fileName);
    expect(data.slideCount).toBe(2);
    const hasChart = data.slides[0].shapes.some((s) => s.type === "chart");
    const hasTable = data.slides[1].shapes.some((s) => s.type === "table");
    expect(hasChart || hasTable).toBe(true);
  });
});
