import { XMLParser, XMLBuilder } from "fast-xml-parser";

export const xmlParser = new XMLParser({
  ignoreAttributes: false,
  attributeNamePrefix: "@_",
  removeNSPrefix: true,
  trimValues: true,
  isArray: (name) =>
    ["sldId", "Relationship", "sp", "pic", "graphicFrame", "p", "r", "row"].includes(
      name
    ),
});

export const xmlBuilder = new XMLBuilder({
  ignoreAttributes: false,
  attributeNamePrefix: "@_",
  suppressEmptyNode: true,
  format: false,
});

export function asArray<T>(value: T | T[] | undefined): T[] {
  if (value === undefined) return [];
  return Array.isArray(value) ? value : [value];
}

export function collectText(node: unknown): string {
  if (node === null || node === undefined) return "";
  if (typeof node === "string" || typeof node === "number") return String(node);
  if (Array.isArray(node)) return node.map(collectText).join("");
  if (typeof node === "object") {
    const obj = node as Record<string, unknown>;
    if ("t" in obj) return collectText(obj.t);
    return Object.values(obj).map(collectText).join("");
  }
  return "";
}

export function mapPlaceholderType(type?: string): string | undefined {
  if (!type) return undefined;
  const map: Record<string, string> = {
    title: "title",
    ctrTitle: "title",
    body: "body",
    subTitle: "subtitle",
    dt: "date",
    ftr: "footer",
    sldNum: "slide_number",
  };
  return map[type] ?? type;
}

export async function parseRels(
  zip: import("jszip"),
  relsPath: string
): Promise<Map<string, string>> {
  const file = zip.file(relsPath);
  const map = new Map<string, string>();
  if (!file) return map;
  const xml = await file.async("string");
  const doc = xmlParser.parse(xml);
  const rels = asArray(doc.Relationships?.Relationship);
  for (const rel of rels) {
    const id = rel["@_Id"] as string;
    const target = rel["@_Target"] as string;
    if (id && target) map.set(id, target);
  }
  return map;
}

export function listSlidePaths(zip: import("jszip")): string[] {
  return Object.keys(zip.files)
    .filter((name) => /^ppt\/slides\/slide\d+\.xml$/i.test(name))
    .sort((a, b) => {
      const na = Number(a.match(/slide(\d+)\.xml/i)?.[1] ?? 0);
      const nb = Number(b.match(/slide(\d+)\.xml/i)?.[1] ?? 0);
      return na - nb;
    });
}

export function resolveTarget(baseDir: string, target: string): string {
  const normalized = target.replace(/^\//, "");
  if (normalized.startsWith("../")) {
    const parts = baseDir.split("/").filter(Boolean);
    const targetParts = normalized.split("/");
    for (const part of targetParts) {
      if (part === "..") parts.pop();
      else parts.push(part);
    }
    return parts.join("/");
  }
  if (baseDir) {
    return `${baseDir}/${normalized}`.replace(/\/+/g, "/");
  }
  return normalized;
}
