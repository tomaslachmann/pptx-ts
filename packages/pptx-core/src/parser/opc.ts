import { asArray, extname, getAttr, getChildByLocalName, resolveRelativePath } from "../utils.js";
import type { XmlParserAdapter, ZipArchive } from "../types.js";

export interface Relationship {
  id: string;
  type: string;
  target: string;
}

export interface ContentTypesIndex {
  defaultByExtension: Record<string, string>;
  overrideByPartName: Record<string, string>;
  resolveMime(path: string): string | undefined;
}

function findRelationshipNodes(xmlObj: unknown): unknown[] {
  const root = getChildByLocalName<Record<string, unknown>>(xmlObj, "Relationships")
    ?? (typeof xmlObj === "object" && xmlObj ? xmlObj as Record<string, unknown> : undefined);

  if (!root) return [];
  const rel = getChildByLocalName<unknown>(root, "Relationship");
  return asArray(rel);
}

export async function parseRelationships(
  archive: ZipArchive,
  xml: XmlParserAdapter,
  partPath: string
): Promise<Relationship[]> {
  const relsPath = (() => {
    const i = partPath.lastIndexOf("/");
    const dir = i >= 0 ? partPath.slice(0, i + 1) : "";
    const file = i >= 0 ? partPath.slice(i + 1) : partPath;
    return `${dir}_rels/${file}.rels`;
  })();

  if (!archive.exists(relsPath)) return [];

  const raw = await archive.readText(relsPath);
  const obj = xml.parse<Record<string, unknown>>(raw);

  const nodes = findRelationshipNodes(obj);

  return nodes
    .map((node) => {
      const id = getAttr(node, "Id");
      const type = getAttr(node, "Type");
      const target = getAttr(node, "Target");
      if (!id || !type || !target) return null;
      return {
        id,
        type,
        target: resolveRelativePath(partPath, target),
      } as Relationship;
    })
    .filter((x): x is Relationship => Boolean(x));
}

export async function parseContentTypes(
  archive: ZipArchive,
  xml: XmlParserAdapter
): Promise<ContentTypesIndex> {
  const path = "[Content_Types].xml";
  const defaultByExtension: Record<string, string> = {};
  const overrideByPartName: Record<string, string> = {};

  if (!archive.exists(path)) {
    return {
      defaultByExtension,
      overrideByPartName,
      resolveMime(filePath: string) {
        return defaultByExtension[extname(filePath)];
      },
    };
  }

  const raw = await archive.readText(path);
  const obj = xml.parse<Record<string, unknown>>(raw);
  const typesRoot = getChildByLocalName<Record<string, unknown>>(obj, "Types") ?? obj;

  const defaults = asArray(getChildByLocalName<unknown>(typesRoot, "Default"));
  const overrides = asArray(getChildByLocalName<unknown>(typesRoot, "Override"));

  for (const node of defaults) {
    const extension = getAttr(node, "Extension")?.toLowerCase();
    const contentType = getAttr(node, "ContentType");
    if (extension && contentType) defaultByExtension[extension] = contentType;
  }

  for (const node of overrides) {
    const partName = getAttr(node, "PartName");
    const contentType = getAttr(node, "ContentType");
    if (partName && contentType) {
      overrideByPartName[partName.replace(/^\//, "")] = contentType;
    }
  }

  return {
    defaultByExtension,
    overrideByPartName,
    resolveMime(filePath: string) {
      return overrideByPartName[filePath] ?? defaultByExtension[extname(filePath)];
    },
  };
}
