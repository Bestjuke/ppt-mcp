import { readFile, writeFile } from "node:fs/promises";
import path from "node:path";
import JSZip from "jszip";
import PptxGenJSImport from "pptxgenjs";
import { PptMcpError } from "../errors.js";
import {
  bodyStyleFor,
  defaultTextPosition,
  inferSlideType,
  resolveSlideBackground,
  resolveSlideDecorations,
  resolveTheme,
  stripHash,
  subtitleStyleFor,
  titleStyleFor,
} from "./design.js";
import { applyGradientsToFile, type SlideGradientMeta } from "./gradient.js";
import type {
  ChartInput,
  DecorationInput,
  PositionCm,
  SlideInput,
  SlideShapeInput,
  TableInput,
  TextStyle,
  ThemeConfig,
  WriteSummary,
} from "./types.js";
import { readPresentationFromFile } from "./reader.js";
import {
  asArray,
  listSlidePaths,
  mapPlaceholderType,
  xmlBuilder,
  xmlParser,
} from "./xml.js";

const PptxGenJS = PptxGenJSImport as unknown as new () => PptxGenInstance;

interface PptxGenInstance {
  layout: string;
  addSlide(): PptxSlide;
  writeFile(opts: { fileName: string }): Promise<void>;
}

interface PptxSlide {
  background?: Record<string, unknown>;
  addText(
    text: string | { text: string; options?: Record<string, unknown> }[],
    opts?: Record<string, unknown>
  ): void;
  addImage(opts: Record<string, unknown>): void;
  addShape(shapeName: string, opts?: Record<string, unknown>): void;
  addChart(
    type: string,
    data: Record<string, unknown>[],
    opts?: Record<string, unknown>
  ): void;
  addTable(
    rows: Record<string, unknown>[][],
    opts?: Record<string, unknown>
  ): void;
  addNotes(notes: string): void;
}

const MAX_SLIDES = 200;

function buildTxBody(text: string): Record<string, unknown> {
  const lines = text.split("\n");
  return {
    bodyPr: {},
    lstStyle: {},
    p: lines.map((line) => ({
      r: [{ rPr: { "@_lang": "zh-TW" }, t: line }],
    })),
  };
}

function shapeMatches(
  sp: Record<string, unknown>,
  opts: {
    shapeIndex?: number;
    shapeName?: string;
    placeholder?: string;
    currentIndex: number;
  }
): boolean {
  if (opts.shapeIndex !== undefined && opts.currentIndex !== opts.shapeIndex) {
    return false;
  }
  const name = (
    (sp.nvSpPr as Record<string, unknown>)?.cNvPr as Record<string, unknown>
  )?.["@_name"] as string;
  if (opts.shapeName && name !== opts.shapeName) return false;
  if (opts.placeholder) {
    const nvPr = (sp.nvSpPr as Record<string, unknown>)?.nvPr as Record<
      string,
      unknown
    >;
    const ph = nvPr?.ph as Record<string, unknown> | undefined;
    const phType = mapPlaceholderType(ph?.["@_type"] as string | undefined);
    if (phType !== opts.placeholder) return false;
  }
  return (
    opts.shapeIndex !== undefined ||
    opts.shapeName !== undefined ||
    opts.placeholder !== undefined
  );
}

function textOptsFromStyle(
  style: TextStyle,
  pos: { x: number; y: number; w: number; h: number }
): Record<string, unknown> {
  const opts: Record<string, unknown> = {
    x: pos.x,
    y: pos.y,
    w: pos.w,
    h: pos.h,
    fontSize: style.fontSize ?? 16,
    bold: style.bold ?? false,
    italic: style.italic ?? false,
    align: style.align ?? "left",
    valign: "top",
  };
  if (style.color) opts.color = stripHash(style.color);
  if (style.fontFace) opts.fontFace = style.fontFace;
  return opts;
}

function applySolidBackground(
  slide: PptxSlide,
  color: string,
  transparency?: number
): void {
  slide.background = {
    color: stripHash(color),
    ...(transparency !== undefined ? { transparency } : {}),
  };
}

async function applyBackgroundImage(
  slide: PptxSlide,
  imagePath: string,
  assetResolver: (name: string) => Promise<string>
): Promise<void> {
  const resolved = await assetResolver(imagePath);
  const imageData = await readFile(resolved);
  const ext = path.extname(imagePath).toLowerCase() || ".png";
  const mime = ext.replace(".", "") === "jpg" ? "jpeg" : ext.replace(".", "");
  slide.background = {
    data: `image/${mime};base64,${imageData.toString("base64")}`,
  };
}

function addDecoration(slide: PptxSlide, dec: DecorationInput): void {
  const shapeType = dec.type === "roundRect" ? "roundRect" : dec.type;
  const opts: Record<string, unknown> = {
    x: dec.x ?? 0,
    y: dec.y ?? 0,
    w: dec.w ?? 1,
    h: dec.h ?? 0.1,
    line: { type: "none" },
  };
  if (dec.fill) {
    opts.fill = {
      color: stripHash(dec.fill),
      ...(dec.transparency !== undefined ? { transparency: dec.transparency } : {}),
    };
  }
  if (dec.line && dec.lineWidth) {
    opts.line = { color: stripHash(dec.line), width: dec.lineWidth };
  }
  slide.addShape(shapeType, opts);
}

function renderTextShape(
  slide: PptxSlide,
  shape: SlideShapeInput,
  style: TextStyle,
  slideType: string
): void {
  const ph = shape.placeholder?.toLowerCase();
  const text = shape.text ?? "";
  const pos = shape.position ?? defaultTextPosition(ph ?? "body", slideType);
  const merged = { ...style, ...shape.style };

  if (ph === "body") {
    const lines = text.split("\n").filter(Boolean);
    const bulletColor = stripHash(merged.bulletColor ?? merged.color);
    slide.addText(
      lines.map((line) => ({
        text: line.replace(/^[•\-]\s*/, ""),
        options: {
          bullet: true,
          breakLine: true,
          color: stripHash(merged.color),
          fontSize: merged.fontSize,
          fontFace: merged.fontFace,
        },
      })),
      {
        ...textOptsFromStyle(merged, pos),
        bullet: { code: "2022", color: bulletColor },
      }
    );
    return;
  }

  slide.addText(text, textOptsFromStyle(merged, pos));
}

function renderChartShape(slide: PptxSlide, chart: ChartInput): void {
  const data = chart.series.map((s) => ({
    name: s.name,
    labels: chart.categories,
    values: s.values,
  }));

  const colors = chart.colors?.map((c) => stripHash(c)!).filter(Boolean);

  slide.addChart(chart.chartType, data, {
    x: chart.x ?? 1,
    y: chart.y ?? 1.8,
    w: chart.w ?? 8,
    h: chart.h ?? 3.5,
    showLegend: chart.showLegend ?? true,
    showTitle: chart.showTitle ?? false,
    title: chart.title,
    ...(colors?.length
      ? {
          chartColors: colors,
          chartColorsOpacity: colors.map(() => 100),
        }
      : {}),
  });
}

function renderTableShape(
  slide: PptxSlide,
  table: TableInput,
  theme: ThemeConfig
): void {
  const rows = table.rows.map((row, rowIdx) =>
    row.map((cell) => {
      const isHeader = rowIdx === 0;
      return {
        text: cell,
        options: {
          bold: isHeader,
          color: isHeader
            ? stripHash(table.headerColor ?? "FFFFFF")
            : stripHash(theme.bodyColor),
          fill: isHeader
            ? { color: stripHash(table.headerFill ?? theme.primary) }
            : undefined,
          fontFace: theme.fontFace,
          fontSize: isHeader ? 14 : 12,
          align: "center",
          valign: "middle",
        },
      };
    })
  );

  slide.addTable(rows, {
    x: table.x ?? 0.7,
    y: table.y ?? 1.8,
    w: table.w ?? 8.5,
    h: table.h,
    colW: table.colW,
    border: {
      type: "solid",
      color: stripHash(table.borderColor ?? theme.secondary),
      pt: 0.5,
    },
    fontFace: theme.fontFace,
  });
}

async function renderImageShape(
  slide: PptxSlide,
  shape: SlideShapeInput,
  assetResolver: (name: string) => Promise<string>
): Promise<void> {
  if (!shape.image) return;
  const resolved = await assetResolver(shape.image);
  const imageData = await readFile(resolved);
  const ext = path.extname(shape.image).toLowerCase() || ".png";
  const mime = ext.replace(".", "") === "jpg" ? "jpeg" : ext.replace(".", "");
  const pos = shape.position ?? { x: 6, y: 1.5, w: 3, h: 3 };

  slide.addImage({
    data: `image/${mime};base64,${imageData.toString("base64")}`,
    x: pos.x ?? 6,
    y: pos.y ?? 1.5,
    w: pos.w ?? 3,
    h: pos.h ?? 3,
  });
}

function renderShapeElement(slide: PptxSlide, shape: SlideShapeInput): void {
  const shapeType = shape.shapeType ?? "rect";
  const pos = shape.position ?? { x: 1, y: 1, w: 2, h: 1 };
  const opts: Record<string, unknown> = {
    x: pos.x ?? 1,
    y: pos.y ?? 1,
    w: pos.w ?? 2,
    h: pos.h ?? 1,
  };
  if (shape.fill) {
    opts.fill = {
      color: stripHash(shape.fill),
      ...(shape.transparency !== undefined
        ? { transparency: shape.transparency }
        : {}),
    };
  }
  if (shape.line) {
    opts.line = {
      color: stripHash(shape.line),
      width: shape.lineWidth ?? 1,
    };
  } else {
    opts.line = { type: "none" };
  }
  slide.addShape(shapeType, opts);
}

interface RenderContext {
  theme: ThemeConfig;
  assetResolver: (name: string) => Promise<string>;
  gradientMetas: SlideGradientMeta[];
  slideIndex: number;
}

async function addSlideContent(
  pptx: PptxGenInstance,
  slide: SlideInput,
  ctx: RenderContext
): Promise<void> {
  const s = pptx.addSlide();
  const slideType = inferSlideType(slide);
  const theme = ctx.theme;
  const background = resolveSlideBackground(slide, slideType, theme);

  // 背景
  if (background?.gradient?.stops?.length) {
    ctx.gradientMetas.push({
      slideIndex: ctx.slideIndex,
      gradient: background.gradient,
    });
    // 先設底色為漸層第一個 stop，漸層由 post-process 注入
    applySolidBackground(s, background.gradient.stops[0].color);
  } else if (background?.color) {
    applySolidBackground(s, background.color);
  } else if (background?.image) {
    await applyBackgroundImage(s, background.image, ctx.assetResolver);
  }

  // 裝飾形狀（在文字之下）
  const decorations = resolveSlideDecorations(slide, slideType, theme);
  for (const dec of decorations) {
    addDecoration(s, dec);
  }

  const shapes = slide.shapes ?? [];

  for (const shape of shapes) {
    const type = shape.type ?? (shape.chart ? "chart" : shape.table ? "table" : shape.image ? "image" : shape.shapeType ? "shape" : "text");

    switch (type) {
      case "chart":
        if (shape.chart) renderChartShape(s, shape.chart);
        break;
      case "table":
        if (shape.table) renderTableShape(s, shape.table, theme);
        break;
      case "image":
        await renderImageShape(s, shape, ctx.assetResolver);
        break;
      case "shape":
        renderShapeElement(s, shape);
        break;
      default: {
        const ph = shape.placeholder?.toLowerCase();
        let style: TextStyle;
        if (ph === "title") {
          style = titleStyleFor(slideType, theme, shape.style);
        } else if (ph === "subtitle") {
          style = subtitleStyleFor(slideType, theme, shape.style);
        } else {
          style = bodyStyleFor(theme, shape.style);
        }
        renderTextShape(s, shape, style, slideType);
      }
    }
  }

  if (slide.notes) {
    s.addNotes(slide.notes);
  }
}

export async function writePresentationToFile(
  resultPath: string,
  fileName: string,
  slides: SlideInput[],
  mode: "replace_all" | "append" | "merge" = "replace_all",
  sourcePathForMerge?: string,
  themeInput?: ThemeConfig | string,
  assetResolverFn?: (name: string) => Promise<string>
): Promise<WriteSummary> {
  if (slides.length > MAX_SLIDES) {
    throw new PptMcpError(
      "UNSUPPORTED_OPERATION",
      `單次最多 ${MAX_SLIDES} 張投影片`,
      { fileName, count: slides.length }
    );
  }

  const theme = resolveTheme(themeInput);
  const pptx = new PptxGenJS();
  pptx.layout = "LAYOUT_16x9";
  const written: number[] = [];
  const gradientMetas: SlideGradientMeta[] = [];

  const assetResolver =
    assetResolverFn ?? (async (name: string) => name);

  const renderSlides = async (slideList: SlideInput[], startIndex = 0) => {
    for (let i = 0; i < slideList.length; i++) {
      await addSlideContent(pptx, slideList[i], {
        theme,
        assetResolver,
        gradientMetas,
        slideIndex: startIndex + i,
      });
      written.push(startIndex + i);
    }
  };

  if (mode === "append" || mode === "merge") {
    const readPath = sourcePathForMerge ?? resultPath;
    try {
      const existing = await readPresentationFromFile(readPath, fileName, {
        includeNotes: true,
      });
      const existingSlides: SlideInput[] = existing.slides.map((sl) => ({
        layout: sl.layout,
        notes: sl.notes,
        shapes: sl.shapes
          .filter((sh) => sh.type === "text")
          .map((sh) => ({
            placeholder: sh.placeholder,
            shapeName: sh.name,
            text: sh.text ?? "",
          })),
      }));

      if (mode === "append") {
        await renderSlides(existingSlides, 0);
        await renderSlides(slides, existingSlides.length);
      } else {
        const merged = [...existingSlides];
        for (const slide of slides) {
          const idx = (slide as SlideInput & { index?: number }).index;
          if (typeof idx === "number" && idx >= 0 && idx < merged.length) {
            merged[idx] = { ...merged[idx], ...slide };
          } else {
            merged.push(slide);
          }
        }
        await renderSlides(merged, 0);
      }
    } catch {
      await renderSlides(slides, 0);
    }
  } else {
    await renderSlides(slides, 0);
  }

  await pptx.writeFile({ fileName: resultPath });
  await applyGradientsToFile(resultPath, gradientMetas);

  return {
    fileName,
    mode,
    slidesWritten: written,
    message: `已寫入 ${written.length} 張投影片至 resultPresentations/${fileName}`,
  };
}

export async function setShapeTextInFile(
  resultPath: string,
  fileName: string,
  slideIndex: number,
  opts: {
    shapeIndex?: number;
    shapeName?: string;
    placeholder?: string;
    text: string;
  }
): Promise<{ modified: boolean; shapeName?: string }> {
  const buffer = await readFile(resultPath);
  const zip = await JSZip.loadAsync(buffer);
  const slidePaths = listSlidePaths(zip);

  if (slideIndex < 0 || slideIndex >= slidePaths.length) {
    throw new PptMcpError(
      "SLIDE_NOT_FOUND",
      `找不到 slideIndex=${slideIndex}（共 ${slidePaths.length} 張）`,
      { fileName, slideIndex }
    );
  }

  const modified = await modifySlideShapeText(zip, slidePaths[slideIndex], opts);
  if (!modified) {
    throw new PptMcpError(
      "SHAPE_NOT_FOUND",
      `找不到符合條件的 shape（slideIndex=${slideIndex}）`,
      { fileName, slideIndex, ...opts }
    );
  }

  const out = await zip.generateAsync({ type: "nodebuffer" });
  await writeFile(resultPath, out);
  return { modified: true, shapeName: opts.shapeName };
}

async function modifySlideShapeText(
  zip: JSZip,
  slidePath: string,
  opts: {
    shapeIndex?: number;
    shapeName?: string;
    placeholder?: string;
    text: string;
  }
): Promise<boolean> {
  const file = zip.file(slidePath);
  if (!file) return false;
  const xml = await file.async("string");
  const doc = xmlParser.parse(xml);
  const spTree = doc.sld?.cSld?.spTree as Record<string, unknown> | undefined;
  if (!spTree) return false;

  const shapes = asArray(spTree.sp) as Record<string, unknown>[];
  let spIndex = 0;
  let modified = false;

  for (const sp of shapes) {
    if (
      shapeMatches(sp, {
        shapeIndex: opts.shapeIndex,
        shapeName: opts.shapeName,
        placeholder: opts.placeholder,
        currentIndex: spIndex,
      })
    ) {
      sp.txBody = buildTxBody(opts.text);
      modified = true;
      break;
    }
    spIndex++;
  }

  if (!modified) return false;
  const newXml = xmlBuilder.build(doc);
  zip.file(slidePath, newXml);
  return true;
}

export async function addPictureToFile(
  resultPath: string,
  fileName: string,
  slideIndex: number,
  imagePath: string,
  imageFileName: string,
  position?: PositionCm
): Promise<WriteSummary> {
  const pptx = new PptxGenJS();
  const existing = await readPresentationFromFile(resultPath, fileName, {
    includeNotes: true,
  });

  const imageData = await readFile(imagePath);
  const ext = path.extname(imageFileName).toLowerCase() || ".png";
  const mime = ext.replace(".", "") === "jpg" ? "jpeg" : ext.replace(".", "");
  const dataUri = `image/${mime};base64,${imageData.toString("base64")}`;

  for (const sl of existing.slides) {
    const s = pptx.addSlide();
    for (const shape of sl.shapes) {
      if (shape.type === "text" && shape.text) {
        s.addText(shape.text, { x: 0.5, y: 0.8, w: 9, h: 1, fontSize: 18 });
      }
    }
    if (sl.index === slideIndex) {
      s.addImage({
        data: dataUri,
        x: (position?.left ?? 1) / 2.54,
        y: (position?.top ?? 2) / 2.54,
        w: (position?.width ?? 8) / 2.54,
        h: (position?.height ?? 4) / 2.54,
      });
    }
    if (sl.notes) s.addNotes(sl.notes);
  }

  await pptx.writeFile({ fileName: resultPath });
  return {
    fileName,
    mode: "addPicture",
    slidesWritten: [slideIndex],
    message: `已於 slideIndex=${slideIndex} 插入圖片 ${imageFileName}`,
  };
}

export async function addChartToFile(
  resultPath: string,
  fileName: string,
  slideIndex: number,
  chart: ChartInput
): Promise<WriteSummary> {
  const existing = await readPresentationFromFile(resultPath, fileName, {
    includeNotes: true,
  });

  const slides: SlideInput[] = existing.slides.map((sl, idx) => {
    const base: SlideInput = {
      layout: sl.layout,
      notes: sl.notes,
      shapes: sl.shapes
        .filter((sh) => sh.type === "text")
        .map((sh) => ({
          placeholder: sh.placeholder,
          text: sh.text ?? "",
        })),
    };
    if (idx === slideIndex) {
      base.shapes = [...(base.shapes ?? []), { type: "chart", chart }];
    }
    return base;
  });

  return writePresentationToFile(resultPath, fileName, slides, "replace_all");
}

export async function addShapeToFile(
  resultPath: string,
  fileName: string,
  slideIndex: number,
  shape: SlideShapeInput
): Promise<WriteSummary> {
  const existing = await readPresentationFromFile(resultPath, fileName, {
    includeNotes: true,
  });

  const slides: SlideInput[] = existing.slides.map((sl, idx) => {
    const base: SlideInput = {
      layout: sl.layout,
      notes: sl.notes,
      shapes: sl.shapes
        .filter((sh) => sh.type === "text")
        .map((sh) => ({
          placeholder: sh.placeholder,
          text: sh.text ?? "",
        })),
    };
    if (idx === slideIndex) {
      base.shapes = [...(base.shapes ?? []), { type: "shape", ...shape }];
    }
    return base;
  });

  return writePresentationToFile(resultPath, fileName, slides, "replace_all");
}

export async function addTableToFile(
  resultPath: string,
  fileName: string,
  slideIndex: number,
  table: TableInput
): Promise<WriteSummary> {
  const existing = await readPresentationFromFile(resultPath, fileName, {
    includeNotes: true,
  });

  const slides: SlideInput[] = existing.slides.map((sl, idx) => {
    const base: SlideInput = {
      layout: sl.layout,
      notes: sl.notes,
      shapes: sl.shapes
        .filter((sh) => sh.type === "text")
        .map((sh) => ({
          placeholder: sh.placeholder,
          text: sh.text ?? "",
        })),
    };
    if (idx === slideIndex) {
      base.shapes = [...(base.shapes ?? []), { type: "table", table }];
    }
    return base;
  });

  return writePresentationToFile(resultPath, fileName, slides, "replace_all");
}

export async function addSlideToFile(
  resultPath: string,
  fileName: string,
  layout: string,
  position?: number
): Promise<WriteSummary> {
  const existing = await readPresentationFromFile(resultPath, fileName);
  const slides: SlideInput[] = existing.slides.map((sl) => ({
    layout: sl.layout,
    notes: sl.notes,
    shapes: sl.shapes
      .filter((sh) => sh.type === "text")
      .map((sh) => ({
        placeholder: sh.placeholder,
        text: sh.text ?? "",
      })),
  }));

  const newSlide: SlideInput = { layout, shapes: [] };
  if (position !== undefined && position >= 0 && position <= slides.length) {
    slides.splice(position, 0, newSlide);
  } else {
    slides.push(newSlide);
  }

  return writePresentationToFile(resultPath, fileName, slides, "replace_all");
}

export async function deleteSlideFromFile(
  resultPath: string,
  fileName: string,
  slideIndex: number
): Promise<WriteSummary> {
  const existing = await readPresentationFromFile(resultPath, fileName);
  if (slideIndex < 0 || slideIndex >= existing.slideCount) {
    throw new PptMcpError(
      "SLIDE_NOT_FOUND",
      `找不到 slideIndex=${slideIndex}（共 ${existing.slideCount} 張）`,
      { fileName, slideIndex }
    );
  }

  const slides: SlideInput[] = existing.slides
    .filter((sl) => sl.index !== slideIndex)
    .map((sl) => ({
      layout: sl.layout,
      notes: sl.notes,
      shapes: sl.shapes
        .filter((sh) => sh.type === "text")
        .map((sh) => ({
          placeholder: sh.placeholder,
          text: sh.text ?? "",
        })),
    }));

  return writePresentationToFile(resultPath, fileName, slides, "replace_all");
}

export function findShapeInput(
  shapes: SlideShapeInput[],
  opts: { shapeIndex?: number; shapeName?: string; placeholder?: string }
): SlideShapeInput | undefined {
  if (opts.shapeIndex !== undefined) return shapes[opts.shapeIndex];
  return shapes.find(
    (s) =>
      (opts.shapeName && s.shapeName === opts.shapeName) ||
      (opts.placeholder && s.placeholder === opts.placeholder)
  );
}

