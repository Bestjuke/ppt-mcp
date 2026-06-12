import { access, constants, copyFile, mkdir } from "node:fs/promises";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { PptMcpError } from "../errors.js";

const FILE_NAME_RE = /^[a-zA-Z0-9._-]+\.pptx$/;
const ASSET_NAME_RE = /^[a-zA-Z0-9._-]+$/;
const MAX_FILE_NAME_LENGTH = 128;

let cachedRoot: string | null = null;

export function getRoot(): string {
  if (cachedRoot) return cachedRoot;
  if (process.env.PPT_MCP_ROOT) {
    cachedRoot = path.resolve(process.env.PPT_MCP_ROOT);
    return cachedRoot;
  }
  const moduleDir = path.dirname(fileURLToPath(import.meta.url));
  cachedRoot = path.resolve(moduleDir, "..", "..");
  return cachedRoot;
}

export function getSourceDir(): string {
  return path.join(getRoot(), "sourcePresentations");
}

export function getResultDir(): string {
  return path.join(getRoot(), "resultPresentations");
}

export function getAssetsDir(): string {
  return path.join(getRoot(), "assets");
}

export function validateFileName(fileName: string): void {
  if (!fileName || fileName.length > MAX_FILE_NAME_LENGTH) {
    throw new PptMcpError(
      "INVALID_FILE_NAME",
      `檔名不合法：${fileName}`,
      { fileName }
    );
  }
  if (fileName.includes("/") || fileName.includes("\\") || fileName.includes("..")) {
    throw new PptMcpError(
      "INVALID_FILE_NAME",
      `檔名不可含路徑：${fileName}`,
      { fileName }
    );
  }
  if (!FILE_NAME_RE.test(fileName)) {
    throw new PptMcpError(
      "INVALID_FILE_NAME",
      `檔名須為 .pptx 且僅含英數、-、_、.：${fileName}`,
      { fileName }
    );
  }
}

export function validateAssetName(fileName: string): void {
  if (!fileName || fileName.length > MAX_FILE_NAME_LENGTH) {
    throw new PptMcpError(
      "INVALID_FILE_NAME",
      `資源檔名不合法：${fileName}`,
      { fileName }
    );
  }
  if (fileName.includes("/") || fileName.includes("\\") || fileName.includes("..")) {
    throw new PptMcpError(
      "INVALID_FILE_NAME",
      `資源檔名不可含路徑：${fileName}`,
      { fileName }
    );
  }
  if (!ASSET_NAME_RE.test(fileName)) {
    throw new PptMcpError(
      "INVALID_FILE_NAME",
      `資源檔名僅允許英數、-、_、.：${fileName}`,
      { fileName }
    );
  }
}

export function getSourcePath(fileName: string): string {
  validateFileName(fileName);
  return path.join(getSourceDir(), fileName);
}

export function getResultPath(fileName: string): string {
  validateFileName(fileName);
  return path.join(getResultDir(), fileName);
}

export function getAssetPath(fileName: string): string {
  validateAssetName(fileName);
  return path.join(getAssetsDir(), fileName);
}

async function exists(filePath: string): Promise<boolean> {
  try {
    await access(filePath, constants.F_OK);
    return true;
  } catch {
    return false;
  }
}

export async function ensureDirs(): Promise<void> {
  await mkdir(getSourceDir(), { recursive: true });
  await mkdir(getResultDir(), { recursive: true });
  await mkdir(getAssetsDir(), { recursive: true });
}

export async function resolveReadPath(
  fileName: string
): Promise<{ path: string; source: "result" | "source" }> {
  validateFileName(fileName);
  const resultPath = getResultPath(fileName);
  if (await exists(resultPath)) {
    return { path: resultPath, source: "result" };
  }
  const sourcePath = getSourcePath(fileName);
  if (await exists(sourcePath)) {
    return { path: sourcePath, source: "source" };
  }
  throw new PptMcpError(
    "FILE_NOT_FOUND",
    `找不到簡報：${fileName}`,
    { fileName }
  );
}

/** 寫入前確保 result 檔存在；有 source 則複製，否則回傳 false 表示需新建 */
export async function ensureResultFile(fileName: string): Promise<{
  resultPath: string;
  copiedFromSource: boolean;
  createdNew: boolean;
}> {
  validateFileName(fileName);
  await ensureDirs();
  const resultPath = getResultPath(fileName);
  if (await exists(resultPath)) {
    return { resultPath, copiedFromSource: false, createdNew: false };
  }
  const sourcePath = getSourcePath(fileName);
  if (await exists(sourcePath)) {
    await copyFile(sourcePath, resultPath);
    return { resultPath, copiedFromSource: true, createdNew: false };
  }
  return { resultPath, copiedFromSource: false, createdNew: true };
}

export async function listPptxInDir(dir: string): Promise<string[]> {
  await mkdir(dir, { recursive: true });
  const { readdir } = await import("node:fs/promises");
  const entries = await readdir(dir, { withFileTypes: true });
  return entries
    .filter((e) => e.isFile() && e.name.toLowerCase().endsWith(".pptx"))
    .map((e) => e.name)
    .sort();
}
