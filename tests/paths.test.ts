import { describe, expect, it, beforeEach } from "vitest";
import { PptMcpError } from "../src/errors.js";
import {
  getRoot,
  validateFileName,
  validateAssetName,
} from "../src/fs/paths.js";

describe("paths", () => {
  beforeEach(() => {
    process.env.PPT_MCP_ROOT = process.cwd();
  });

  it("getRoot uses PPT_MCP_ROOT", () => {
    expect(getRoot()).toBe(process.cwd());
  });

  it("validateFileName accepts valid pptx name", () => {
    expect(() => validateFileName("report.pptx")).not.toThrow();
  });

  it("validateFileName rejects path traversal", () => {
    expect(() => validateFileName("../evil.pptx")).toThrow(PptMcpError);
  });

  it("validateFileName rejects non-pptx", () => {
    expect(() => validateFileName("report.xlsx")).toThrow(PptMcpError);
  });

  it("validateAssetName accepts image names", () => {
    expect(() => validateAssetName("logo.png")).not.toThrow();
  });
});
