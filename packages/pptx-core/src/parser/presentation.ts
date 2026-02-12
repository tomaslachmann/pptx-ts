import { PptxParseError } from "../errors.js";
import type {
  ParseOptions,
  PresentationModel,
  SlideElement,
  SlideImageElement,
  SlideModel,
  SlideTextElement,
  XmlParserAdapter,
  ZipArchive,
} from "../types.js";
import {
  asArray,
  dataUrlFromBytes,
  emuToPx,
  getAttr,
  getChildByLocalName,
  localName,
} from "../utils.js";
import { parseContentTypes, parseRelationships } from "./opc.js";

const REL_TYPE_SLIDE =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide";
const REL_TYPE_IMAGE =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image";

interface SlideRef {
  relId: string;
  id: string;
}

function getNode(obj: unknown, path: string[]): unknown {
  let current: unknown = obj;
  for (const part of path) {
    current = getChildByLocalName(current, part);
    if (!current) return undefined;
  }
  return current;
}

function extractSlideRefs(presentationDoc: unknown): SlideRef[] {
  const sldIdLst = getNode(presentationDoc, ["presentation", "sldIdLst"])
    ?? getNode(presentationDoc, ["sldIdLst"]);
  const rawIds = asArray(getChildByLocalName<unknown>(sldIdLst, "sldId"));
  return rawIds
    .map((item, idx) => {
      const relId = getAttr(item, "r:id") ?? getAttr(item, "id");
      const id = getAttr(item, "id") ?? `${idx + 1}`;
      if (!relId) return null;
      return { relId, id };
    })
    .filter((x): x is SlideRef => Boolean(x));
}

function extractPresentationSize(presentationDoc: unknown): { width: number; height: number } {
  const sldSz =
    getNode(presentationDoc, ["presentation", "sldSz"]) ??
    getNode(presentationDoc, ["sldSz"]);

  const cx = getAttr(sldSz, "cx");
  const cy = getAttr(sldSz, "cy");
  return {
    width: emuToPx(cx ?? 9144000),  // default approx 10in
    height: emuToPx(cy ?? 5143500), // default approx 5.625in
  };
}

function extractTransform(node: unknown): { x: number; y: number; width: number; height: number } {
  const xfrm =
    getChildByLocalName(node, "xfrm") ??
    getChildByLocalName(getChildByLocalName(node, "spPr"), "xfrm");

  const off = getChildByLocalName(xfrm, "off");
  const ext = getChildByLocalName(xfrm, "ext");

  return {
    x: emuToPx(getAttr(off, "x") ?? 0),
    y: emuToPx(getAttr(off, "y") ?? 0),
    width: emuToPx(getAttr(ext, "cx") ?? 0),
    height: emuToPx(getAttr(ext, "cy") ?? 0),
  };
}

function concatTextFromParagraph(paragraphNode: unknown): string {
  const runs = asArray(getChildByLocalName<unknown>(paragraphNode, "r"));
  const fields = asArray(getChildByLocalName<unknown>(paragraphNode, "fld"));

  const runTexts = runs
    .map((r) => getChildByLocalName(r, "t"))
    .filter((t): t is string => typeof t === "string");

  const fieldTexts = fields
    .map((f) => getChildByLocalName(f, "t"))
    .filter((t): t is string => typeof t === "string");

  const hasBreak = asArray(getChildByLocalName<unknown>(paragraphNode, "br")).length > 0;
  const line = [...runTexts, ...fieldTexts].join("");

  if (line) return line;
  return hasBreak ? "\n" : "";
}

function extractText(node: unknown): string {
  const txBody = getChildByLocalName(node, "txBody");
  if (!txBody) return "";

  const paragraphs = asArray(getChildByLocalName<unknown>(txBody, "p"));
  const lines = paragraphs.map(concatTextFromParagraph).filter((line) => line.length > 0);
  return lines.join("\n");
}

function collectByLocalName(node: unknown, expected: string, out: unknown[] = []): unknown[] {
  if (!node || typeof node !== "object") return out;
  const rec = node as Record<string, unknown>;

  for (const [k, value] of Object.entries(rec)) {
    if (localName(k) === expected) {
      const arr = asArray(value);
      out.push(...arr);
    }
    if (value && typeof value === "object") {
      if (Array.isArray(value)) {
        for (const item of value) collectByLocalName(item, expected, out);
      } else {
        collectByLocalName(value, expected, out);
      }
    }
  }

  return out;
}

function extractShapeIdAndName(node: unknown): { id?: string; name?: string } {
  const cNvPr =
    getNode(node, ["nvSpPr", "cNvPr"]) ??
    getNode(node, ["nvPicPr", "cNvPr"]) ??
    getNode(node, ["nvPr", "cNvPr"]);

  return {
    id: getAttr(cNvPr, "id"),
    name: getAttr(cNvPr, "name"),
  };
}

async function parseSlide(
  archive: ZipArchive,
  xmlParser: XmlParserAdapter,
  slidePath: string,
  index: number,
  options: Required<Pick<ParseOptions, "embedImagesAsDataUrl">>,
  mimeForPart: (path: string) => string | undefined
): Promise<SlideModel> {
  if (!archive.exists(slidePath)) {
    throw new PptxParseError(`Slide file not found: ${slidePath}`);
  }

  const slideXmlRaw = await archive.readText(slidePath);
  const slideDoc = xmlParser.parse<Record<string, unknown>>(slideXmlRaw);
  const slideRels = await parseRelationships(archive, xmlParser, slidePath);

  const cSld = getNode(slideDoc, ["sld", "cSld"]) ?? getNode(slideDoc, ["cSld"]);
  const spTree = getChildByLocalName(cSld, "spTree");

  const shapeNodes = collectByLocalName(spTree, "sp");
  const pictureNodes = collectByLocalName(spTree, "pic");

  const elements: SlideElement[] = [];

  for (const shapeNode of shapeNodes) {
    const text = extractText(shapeNode).trim();
    if (!text) continue;

    const box = extractTransform(shapeNode);
    const meta = extractShapeIdAndName(shapeNode);

    const textElement: SlideTextElement = {
      kind: "text",
      ...meta,
      ...box,
      text,
    };
    elements.push(textElement);
  }

  for (const picNode of pictureNodes) {
    const box = extractTransform(picNode);
    const meta = extractShapeIdAndName(picNode);

    const blipFill = getChildByLocalName(picNode, "blipFill");
    const blip = getChildByLocalName(blipFill, "blip");
    const embedRelId = getAttr(blip, "embed") ?? getAttr(blip, "r:embed");

    let sourcePath: string | null = null;
    let mimeType: string | undefined;
    let dataUrl: string | undefined;

    if (embedRelId) {
      const rel = slideRels.find((r) => r.id === embedRelId && r.type === REL_TYPE_IMAGE);
      if (rel) {
        sourcePath = rel.target;
        mimeType = mimeForPart(sourcePath);

        if (options.embedImagesAsDataUrl && archive.exists(sourcePath)) {
          const data = await archive.readBinary(sourcePath);
          const safeMime = mimeType ?? "application/octet-stream";
          dataUrl = dataUrlFromBytes(safeMime, data);
        }
      }
    }

    const imageElement: SlideImageElement = {
      kind: "image",
      ...meta,
      ...box,
      sourcePath,
      mimeType,
      dataUrl,
    };
    elements.push(imageElement);
  }

  return {
    id: `slide-${index + 1}`,
    sourcePath: slidePath,
    index,
    elements,
  };
}

export async function parsePresentation(
  archive: ZipArchive,
  xmlParser: XmlParserAdapter,
  options: ParseOptions = {}
): Promise<PresentationModel> {
  const safeOptions = {
    embedImagesAsDataUrl: options.embedImagesAsDataUrl ?? true,
  };

  const presentationPath = "ppt/presentation.xml";
  if (!archive.exists(presentationPath)) {
    throw new PptxParseError("Invalid PPTX: missing ppt/presentation.xml");
  }

  const [contentTypes, relationships, presentationXmlRaw] = await Promise.all([
    parseContentTypes(archive, xmlParser),
    parseRelationships(archive, xmlParser, presentationPath),
    archive.readText(presentationPath),
  ]);

  const presentationDoc = xmlParser.parse<Record<string, unknown>>(presentationXmlRaw);

  const size = extractPresentationSize(presentationDoc);
  const slideRefs = extractSlideRefs(presentationDoc);

  const slidePaths = slideRefs
    .map((ref) => relationships.find((r) => r.id === ref.relId && r.type === REL_TYPE_SLIDE))
    .filter((rel): rel is { id: string; type: string; target: string } => Boolean(rel))
    .map((rel) => rel.target);

  const slides: SlideModel[] = [];
  for (let i = 0; i < slidePaths.length; i += 1) {
    const slide = await parseSlide(
      archive,
      xmlParser,
      slidePaths[i],
      i,
      safeOptions,
      (path) => contentTypes.resolveMime(path)
    );
    slides.push(slide);
  }

  return {
    size,
    slides,
  };
}
