import { mkdir, rm } from "node:fs/promises";
import path from "node:path";
import { afterEach, beforeEach, describe, expect, it } from "vitest";
import {
  ensureResultFile,
  getResultPath,
  getSourceDir,
} from "../src/fs/paths.js";
import { readPresentationFromFile } from "../src/ppt/reader.js";
import { writePresentationToFile } from "../src/ppt/writer.js";

const TEST_ROOT = path.join(process.cwd(), ".test-tmp");

describe("ppt read/write", () => {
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

  it("writes and reads a new presentation", async () => {
    const fileName = "test-deck.pptx";
    const { resultPath, createdNew } = await ensureResultFile(fileName);
    expect(createdNew).toBe(true);

    await writePresentationToFile(resultPath, fileName, [
      {
        layout: "Title Slide",
        shapes: [
          { placeholder: "title", text: "測試標題" },
          { placeholder: "body", text: "• 項目一\n• 項目二" },
        ],
        notes: "備註",
      },
    ]);

    const data = await readPresentationFromFile(resultPath, fileName, {
      includeNotes: true,
    });

    expect(data.slideCount).toBe(1);
    expect(data.slides[0].shapes.some((s) => s.text?.includes("測試"))).toBe(
      true
    );
  });

  it("copies from source when writing", async () => {
    const fileName = "from-source.pptx";
    const sourcePath = path.join(getSourceDir(), fileName);
    const { resultPath: emptyResult } = await ensureResultFile("seed.pptx");
    await writePresentationToFile(emptyResult, "seed.pptx", [
      { shapes: [{ placeholder: "title", text: "範本" }] },
    ]);
    const { copyFile } = await import("node:fs/promises");
    await copyFile(emptyResult, sourcePath);

    const { resultPath, copiedFromSource } = await ensureResultFile(fileName);
    expect(copiedFromSource).toBe(true);
    expect(resultPath).toBe(getResultPath(fileName));
  });
});
