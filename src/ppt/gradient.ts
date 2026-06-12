import { readFile, writeFile } from "node:fs/promises";
import JSZip from "jszip";
import { stripHash } from "./design.js";
import type { BackgroundInput } from "./types.js";
import { listSlidePaths, xmlParser } from "./xml.js";

export interface SlideGradientMeta {
  slideIndex: number;
  gradient: NonNullable<BackgroundInput["gradient"]>;
}

function buildGradientXml(
  gradient: NonNullable<BackgroundInput["gradient"]>
): string {
  const angle = (gradient.angle ?? 135) * 60000;
  const stops = gradient.stops
    .map((s) => {
      const color = stripHash(s.color) ?? "000000";
      const pos = Math.round(Math.min(100, Math.max(0, s.position)) * 1000);
      return `<a:gs pos="${pos}"><a:srgbClr val="${color}"/></a:gs>`;
    })
    .join("");

  return `<p:bg><p:bgPr><a:gradFill flip="none" rotWithShape="1"><a:gsLst>${stops}</a:gsLst><a:lin ang="${angle}" scaled="1"/></a:gradFill><a:effectLst/></p:bgPr></p:bg>`;
}

/**
 * pptxgenjs 不支援漸層背景，寫檔後以 OOXML 注入
 */
export async function applyGradientsToFile(
  filePath: string,
  metas: SlideGradientMeta[]
): Promise<void> {
  const withGradient = metas.filter((m) => m.gradient?.stops?.length);
  if (!withGradient.length) return;

  const buffer = await readFile(filePath);
  const zip = await JSZip.loadAsync(buffer);
  const slidePaths = listSlidePaths(zip);

  for (const meta of withGradient) {
    const slidePath = slidePaths[meta.slideIndex];
    if (!slidePath) continue;

    const file = zip.file(slidePath);
    if (!file) continue;

    let xml = await file.async("string");
    const gradientXml = buildGradientXml(meta.gradient);

    // 移除既有背景
    xml = xml.replace(/<p:bg>[\s\S]*?<\/p:bg>/g, "");
    xml = xml.replace(/<p:bgRef[^/]*\/>/g, "");

    // 插入到 cSld 開頭
    if (xml.includes("<p:cSld")) {
      xml = xml.replace(/<p:cSld([^>]*)>/, `<p:cSld$1>${gradientXml}`);
    }

    zip.file(slidePath, xml);
  }

  const out = await zip.generateAsync({ type: "nodebuffer" });
  await writeFile(filePath, out);
}

/** 從已寫入的 pptx 讀取 slide 是否有漸層（供 readPresentation 擴充用） */
export function hasGradientInSlideXml(xml: string): boolean {
  const doc = xmlParser.parse(xml);
  const bgPr = doc.sld?.cSld?.bg?.bgPr;
  return Boolean(bgPr?.gradFill);
}
