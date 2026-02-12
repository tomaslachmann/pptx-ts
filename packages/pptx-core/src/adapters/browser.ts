import JSZip from "jszip";
import { XMLParser } from "fast-xml-parser";
import { PptxParseError } from "../errors.js";
import type { PptxInput, PptxParserDeps, XmlParserAdapter, ZipArchive, ZipLoader } from "../types.js";

function toUint8Array(input: PptxInput): Uint8Array {
  return input instanceof Uint8Array ? input : new Uint8Array(input);
}

export function createJsZipLoader(): ZipLoader {
  return {
    async load(input: PptxInput): Promise<ZipArchive> {
      try {
        const zip = await JSZip.loadAsync(toUint8Array(input));

        return {
          exists(path: string): boolean {
            return Boolean(zip.file(path));
          },

          async readText(path: string): Promise<string> {
            const file = zip.file(path);
            if (!file) throw new PptxParseError(`Missing file in archive: ${path}`);
            return file.async("text");
          },

          async readBinary(path: string): Promise<Uint8Array> {
            const file = zip.file(path);
            if (!file) throw new PptxParseError(`Missing file in archive: ${path}`);
            return file.async("uint8array");
          },

          list(): string[] {
            return Object.keys(zip.files);
          },
        };
      } catch (error) {
        throw new PptxParseError("Failed to load ZIP archive.", error);
      }
    },
  };
}

export function createFastXmlParser(): XmlParserAdapter {
  const parser = new XMLParser({
    ignoreAttributes: false,
    attributeNamePrefix: "@_",
    parseTagValue: false,
    trimValues: false,
  });

  return {
    parse<T = unknown>(xml: string): T {
      return parser.parse(xml) as T;
    },
  };
}

export function createBrowserParserDeps(): PptxParserDeps {
  return {
    zipLoader: createJsZipLoader(),
    xmlParser: createFastXmlParser(),
  };
}
