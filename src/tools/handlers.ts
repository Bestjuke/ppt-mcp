import { copyFile, unlink } from "node:fs/promises";
import { z } from "zod";
import { PptMcpError } from "../errors.js";
import {
  ensureDirs,
  ensureResultFile,
  getAssetPath,
  getResultPath,
  listPptxInDir,
  resolveReadPath,
  validateFileName,
  getSourceDir,
  getResultDir,
} from "../fs/paths.js";
import { readPresentationFromFile } from "../ppt/reader.js";
import {
  addChartToFile,
  addPictureToFile,
  addShapeToFile,
  addSlideToFile,
  addTableToFile,
  deleteSlideFromFile,
  setShapeTextInFile,
  writePresentationToFile,
} from "../ppt/writer.js";
import type { ChartInput, SlideInput, SlideShapeInput, TableInput } from "../ppt/types.js";
import { access, constants } from "node:fs/promises";

const textStyleSchema = z.object({
  color: z.string().optional(),
  fontSize: z.number().optional(),
  fontFace: z.string().optional(),
  bold: z.boolean().optional(),
  italic: z.boolean().optional(),
  align: z.enum(["left", "center", "right"]).optional(),
  bulletColor: z.string().optional(),
});

const backgroundSchema = z.object({
  color: z.string().optional(),
  gradient: z
    .object({
      type: z.literal("linear").optional(),
      angle: z.number().optional(),
      stops: z.array(
        z.object({
          color: z.string(),
          position: z.number(),
        })
      ),
    })
    .optional(),
  image: z.string().optional(),
});

const decorationSchema = z.object({
  type: z.enum(["rect", "line", "ellipse", "roundRect"]),
  role: z.enum(["accentBar", "headerBand", "footerBand", "custom"]).optional(),
  x: z.number().optional(),
  y: z.number().optional(),
  w: z.number().optional(),
  h: z.number().optional(),
  fill: z.string().optional(),
  line: z.string().optional(),
  lineWidth: z.number().optional(),
  transparency: z.number().optional(),
});

const chartSchema = z.object({
  chartType: z.enum(["bar", "line", "pie", "doughnut", "area"]),
  categories: z.array(z.string()),
  series: z.array(
    z.object({
      name: z.string(),
      values: z.array(z.number()),
    })
  ),
  x: z.number().optional(),
  y: z.number().optional(),
  w: z.number().optional(),
  h: z.number().optional(),
  colors: z.array(z.string()).optional(),
  showLegend: z.boolean().optional(),
  showTitle: z.boolean().optional(),
  title: z.string().optional(),
});

const tableSchema = z.object({
  rows: z.array(z.array(z.string())),
  x: z.number().optional(),
  y: z.number().optional(),
  w: z.number().optional(),
  h: z.number().optional(),
  colW: z.array(z.number()).optional(),
  headerFill: z.string().optional(),
  headerColor: z.string().optional(),
  borderColor: z.string().optional(),
});

const shapeInputSchema = z.object({
  type: z.enum(["text", "image", "shape", "chart", "table"]).optional(),
  placeholder: z.string().optional(),
  shapeName: z.string().optional(),
  shapeIndex: z.number().optional(),
  text: z.string().optional(),
  style: textStyleSchema.optional(),
  position: z
    .object({
      x: z.number().optional(),
      y: z.number().optional(),
      w: z.number().optional(),
      h: z.number().optional(),
    })
    .optional(),
  shapeType: z.string().optional(),
  fill: z.string().optional(),
  line: z.string().optional(),
  lineWidth: z.number().optional(),
  transparency: z.number().optional(),
  image: z.string().optional(),
  chart: chartSchema.optional(),
  table: tableSchema.optional(),
});

const slideInputSchema = z.object({
  layout: z.string().optional(),
  slideType: z.enum(["cover", "content", "section", "ending"]).optional(),
  background: backgroundSchema.optional(),
  decorations: z.array(decorationSchema).optional(),
  shapes: z.array(shapeInputSchema).optional(),
  notes: z.string().optional(),
  index: z.number().optional(),
});

const themeSchema = z.union([
  z.string(),
  z.object({
    name: z.string().optional(),
    primary: z.string().optional(),
    secondary: z.string().optional(),
    accent: z.string().optional(),
    background: z.string().optional(),
    titleColor: z.string().optional(),
    bodyColor: z.string().optional(),
    subtitleColor: z.string().optional(),
    fontFace: z.string().optional(),
    titleFontFace: z.string().optional(),
  }),
]);

async function fileExists(p: string): Promise<boolean> {
  try {
    await access(p, constants.F_OK);
    return true;
  } catch {
    return false;
  }
}

async function resolveAsset(name: string): Promise<string> {
  const assetPath = getAssetPath(name);
  if (!(await fileExists(assetPath))) {
    throw new PptMcpError(
      "ASSET_NOT_FOUND",
      `找不到圖片資源：${name}`,
      { imageFileName: name }
    );
  }
  return assetPath;
}

export async function handleListSourcePresentations(): Promise<{ files: string[] }> {
  await ensureDirs();
  const files = await listPptxInDir(getSourceDir());
  return { files };
}

export async function handleListResultPresentations(): Promise<{ files: string[] }> {
  await ensureDirs();
  const files = await listPptxInDir(getResultDir());
  return { files };
}

export async function handleManageResultPresentations(args: {
  action: "delete" | "copy" | "rename";
  fileName: string;
  newFileName?: string;
}): Promise<Record<string, unknown>> {
  validateFileName(args.fileName);
  const resultPath = getResultPath(args.fileName);

  if (args.action === "delete") {
    if (!(await fileExists(resultPath))) {
      throw new PptMcpError("FILE_NOT_FOUND", `結果檔不存在：${args.fileName}`, {
        fileName: args.fileName,
      });
    }
    await unlink(resultPath);
    return { action: "delete", fileName: args.fileName, deleted: true };
  }

  if (!args.newFileName) {
    throw new PptMcpError(
      "INVALID_FILE_NAME",
      "copy / rename 需要 newFileName",
      { fileName: args.fileName }
    );
  }
  validateFileName(args.newFileName);
  const newPath = getResultPath(args.newFileName);

  if (!(await fileExists(resultPath))) {
    throw new PptMcpError("FILE_NOT_FOUND", `結果檔不存在：${args.fileName}`, {
      fileName: args.fileName,
    });
  }

  if (args.action === "copy" || args.action === "rename") {
    await copyFile(resultPath, newPath);
    if (args.action === "rename") {
      await unlink(resultPath);
    }
    return {
      action: args.action,
      fileName: args.fileName,
      newFileName: args.newFileName,
    };
  }

  throw new PptMcpError("UNSUPPORTED_OPERATION", `不支援的 action：${args.action}`);
}

export async function handleReadPresentation(args: {
  fileName: string;
  slideIndexes?: number[];
  includeNotes?: boolean;
  includeLayout?: boolean;
}) {
  const { path: readPath } = await resolveReadPath(args.fileName);
  return readPresentationFromFile(readPath, args.fileName, {
    slideIndexes: args.slideIndexes,
    includeNotes: args.includeNotes,
    includeLayout: args.includeLayout,
  });
}

export async function handleGetSlide(args: {
  fileName: string;
  slideIndex: number;
}) {
  const data = await handleReadPresentation({
    fileName: args.fileName,
    slideIndexes: [args.slideIndex],
    includeNotes: true,
    includeLayout: true,
  });
  const slide = data.slides[0];
  if (!slide) {
    throw new PptMcpError(
      "SLIDE_NOT_FOUND",
      `找不到 slideIndex=${args.slideIndex}（共 ${data.slideCount} 張）`,
      { fileName: args.fileName, slideIndex: args.slideIndex }
    );
  }
  return { fileName: data.fileName, slideCount: data.slideCount, slide };
}

export async function handleWritePresentation(args: {
  fileName: string;
  slides: SlideInput[];
  mode?: "replace_all" | "append" | "merge";
  theme?: string | Record<string, string | undefined>;
}) {
  const parsed = z.array(slideInputSchema).parse(args.slides);
  const theme = args.theme ? themeSchema.parse(args.theme) : undefined;
  const mode = args.mode ?? "replace_all";
  const { resultPath, copiedFromSource, createdNew } = await ensureResultFile(
    args.fileName
  );

  let sourcePath: string | undefined;
  if (mode !== "replace_all" && !createdNew) {
    const resolved = await resolveReadPath(args.fileName);
    sourcePath = resolved.path;
  }

  const summary = await writePresentationToFile(
    resultPath,
    args.fileName,
    parsed,
    mode,
    sourcePath,
    theme,
    resolveAsset
  );

  return {
    ...summary,
    copiedFromSource,
    createdNew,
    theme: typeof theme === "string" ? theme : theme?.name ?? "graphite",
  };
}

export async function handleAddSlide(args: {
  fileName: string;
  layout: string;
  position?: number;
}) {
  const { resultPath } = await ensureResultFile(args.fileName);
  if (!(await fileExists(resultPath))) {
    await writePresentationToFile(
      resultPath,
      args.fileName,
      [],
      "replace_all",
      undefined,
      undefined,
      resolveAsset
    );
  }
  return addSlideToFile(resultPath, args.fileName, args.layout, args.position);
}

export async function handleDeleteSlide(args: {
  fileName: string;
  slideIndex: number;
}) {
  const { resultPath } = await ensureResultFile(args.fileName);
  return deleteSlideFromFile(resultPath, args.fileName, args.slideIndex);
}

export async function handleSetShapeText(args: {
  fileName: string;
  slideIndex: number;
  shapeIndex?: number;
  shapeName?: string;
  placeholder?: string;
  text: string;
}) {
  if (
    args.shapeIndex === undefined &&
    !args.shapeName &&
    !args.placeholder
  ) {
    throw new PptMcpError(
      "SHAPE_NOT_FOUND",
      "請提供 shapeIndex、shapeName 或 placeholder 其中之一",
      { fileName: args.fileName }
    );
  }

  const { resultPath } = await ensureResultFile(args.fileName);
  const result = await setShapeTextInFile(resultPath, args.fileName, args.slideIndex, {
    shapeIndex: args.shapeIndex,
    shapeName: args.shapeName,
    placeholder: args.placeholder,
    text: args.text,
  });

  return {
    fileName: args.fileName,
    slideIndex: args.slideIndex,
    ...result,
    message: `已更新 slideIndex=${args.slideIndex} 的文字`,
  };
}

export async function handleAddPicture(args: {
  fileName: string;
  slideIndex: number;
  imageFileName: string;
  position?: { left: number; top: number; width: number; height: number };
  shapeName?: string;
}) {
  const assetPath = await resolveAsset(args.imageFileName);
  const { resultPath } = await ensureResultFile(args.fileName);
  return addPictureToFile(
    resultPath,
    args.fileName,
    args.slideIndex,
    assetPath,
    args.imageFileName,
    args.position
  );
}

export async function handleAddChart(args: {
  fileName: string;
  slideIndex: number;
  chart: ChartInput;
}) {
  const chart = chartSchema.parse(args.chart);
  const { resultPath } = await ensureResultFile(args.fileName);
  return addChartToFile(resultPath, args.fileName, args.slideIndex, chart);
}

export async function handleAddShape(args: {
  fileName: string;
  slideIndex: number;
  shape: SlideShapeInput;
}) {
  const shape = shapeInputSchema.parse(args.shape);
  const { resultPath } = await ensureResultFile(args.fileName);
  return addShapeToFile(resultPath, args.fileName, args.slideIndex, shape);
}

export async function handleAddTable(args: {
  fileName: string;
  slideIndex: number;
  table: TableInput;
}) {
  const table = tableSchema.parse(args.table);
  const { resultPath } = await ensureResultFile(args.fileName);
  return addTableToFile(resultPath, args.fileName, args.slideIndex, table);
}
