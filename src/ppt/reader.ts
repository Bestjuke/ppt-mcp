import { readFile } from "node:fs/promises";
import JSZip from "jszip";
import type { PresentationInfo, ShapeInfo, ShapeType, SlideInfo } from "./types.js";
import {
  asArray,
  collectText,
  listSlidePaths,
  mapPlaceholderType,
  parseRels,
  resolveTarget,
  xmlParser,
} from "./xml.js";

export interface ReadOptions {
  slideIndexes?: number[];
  includeNotes?: boolean;
  includeLayout?: boolean;
}

function getShapeName(node: Record<string, unknown>): string {
  const nvSpPr = node.nvSpPr as Record<string, unknown> | undefined;
  const cNvPr = nvSpPr?.cNvPr as Record<string, unknown> | undefined;
  const nvPicPr = node.nvPicPr as Record<string, unknown> | undefined;
  const picNv = nvPicPr?.cNvPr as Record<string, unknown> | undefined;
  const nvGraphic = node.nvGraphicFramePr as Record<string, unknown> | undefined;
  const gNv = nvGraphic?.cNvPr as Record<string, unknown> | undefined;
  return (
    (cNvPr?.["@_name"] as string) ||
    (picNv?.["@_name"] as string) ||
    (gNv?.["@_name"] as string) ||
    "Shape"
  );
}

function getPlaceholder(node: Record<string, unknown>): string | undefined {
  const nvSpPr = node.nvSpPr as Record<string, unknown> | undefined;
  const nvPr = nvSpPr?.nvPr as Record<string, unknown> | undefined;
  const ph = nvPr?.ph as Record<string, unknown> | undefined;
  return mapPlaceholderType(ph?.["@_type"] as string | undefined);
}

function parseShapes(spTree: Record<string, unknown> | undefined): ShapeInfo[] {
  if (!spTree) return [];
  const shapes: ShapeInfo[] = [];
  let index = 0;

  for (const sp of asArray(spTree.sp) as Record<string, unknown>[]) {
    const text = collectText(sp.txBody).trim();
    shapes.push({
      index: index++,
      name: getShapeName(sp),
      type: "text",
      text,
      placeholder: getPlaceholder(sp),
    });
  }

  for (const pic of asArray(spTree.pic) as Record<string, unknown>[]) {
    shapes.push({
      index: index++,
      name: getShapeName(pic),
      type: "picture",
      imageFile: null,
    });
  }

  for (const frame of asArray(spTree.graphicFrame) as Record<string, unknown>[]) {
    const graphic = frame.graphic as Record<string, unknown> | undefined;
    const graphicData = graphic?.graphicData as Record<string, unknown> | undefined;
    const hasTable = graphicData?.tbl !== undefined;
    const hasChart = graphicData?.chart !== undefined;
    shapes.push({
      index: index++,
      name: getShapeName(frame),
      type: hasTable ? "table" : hasChart ? "chart" : "unknown",
      text: hasTable ? collectText(graphicData?.tbl).trim() : undefined,
    });
  }

  return shapes;
}

async function readNotes(
  zip: JSZip,
  slidePath: string,
  includeNotes: boolean
): Promise<string> {
  if (!includeNotes) return "";
  const baseDir = slidePath.includes("/")
    ? slidePath.slice(0, slidePath.lastIndexOf("/"))
    : "ppt/slides";
  const rels = await parseRels(zip, `${baseDir}/_rels/${slidePath.split("/").pop()}.rels`);
  for (const [, target] of rels) {
    if (!target.includes("notesSlide")) continue;
    const notesPath = resolveTarget(baseDir, target);
    const file = zip.file(notesPath) ?? zip.file(`ppt/${notesPath}`);
    if (!file) continue;
    const xml = await file.async("string");
    const doc = xmlParser.parse(xml);
    return collectText(doc.notes?.cSld?.spTree).trim();
  }
  return "";
}

async function readLayoutName(
  zip: JSZip,
  slidePath: string,
  includeLayout: boolean
): Promise<string> {
  if (!includeLayout) return "";
  const baseDir = slidePath.includes("/")
    ? slidePath.slice(0, slidePath.lastIndexOf("/"))
    : "ppt/slides";
  const rels = await parseRels(zip, `${baseDir}/_rels/${slidePath.split("/").pop()}.rels`);
  for (const [, target] of rels) {
    if (!target.includes("slideLayout")) continue;
    const layoutPath = resolveTarget(baseDir, target);
    const file = zip.file(layoutPath) ?? zip.file(`ppt/${layoutPath}`);
    if (!file) continue;
    const xml = await file.async("string");
    const doc = xmlParser.parse(xml);
    const name = doc.sldLayout?.cSld?.["@_name"] as string | undefined;
    if (name) return name;
    const fileName = layoutPath.split("/").pop() ?? "layout";
    return fileName.replace(/\.xml$/i, "");
  }
  return "Unknown";
}

async function readSlide(
  zip: JSZip,
  slidePath: string,
  index: number,
  options: ReadOptions
): Promise<SlideInfo> {
  const file = zip.file(slidePath) ?? zip.file(`ppt/${slidePath}`);
  if (!file) {
    return { index, layout: "Unknown", shapes: [], notes: "" };
  }
  const xml = await file.async("string");
  const doc = xmlParser.parse(xml);
  const spTree = doc.sld?.cSld?.spTree as Record<string, unknown> | undefined;
  const [layout, notes] = await Promise.all([
    readLayoutName(zip, slidePath, options.includeLayout !== false),
    readNotes(zip, slidePath, options.includeNotes === true),
  ]);
  return {
    index,
    layout,
    shapes: parseShapes(spTree),
    notes,
  };
}

export async function readPresentationFromFile(
  filePath: string,
  fileName: string,
  options: ReadOptions = {}
): Promise<PresentationInfo> {
  const buffer = await readFile(filePath);
  const zip = await JSZip.loadAsync(buffer);

  const slidePaths = listSlidePaths(zip);

  const indexes =
    options.slideIndexes && options.slideIndexes.length > 0
      ? options.slideIndexes
      : slidePaths.map((_, i) => i);

  const slides: SlideInfo[] = [];
  for (const idx of indexes) {
    if (idx < 0 || idx >= slidePaths.length) continue;
    slides.push(await readSlide(zip, slidePaths[idx], idx, options));
  }

  return {
    fileName,
    slideCount: slidePaths.length,
    slides,
  };
}
