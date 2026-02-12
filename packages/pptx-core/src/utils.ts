export const EMU_PER_PIXEL = 9525;

export function emuToPx(emu: number | string | undefined | null): number {
  const raw = typeof emu === "string" ? Number(emu) : emu ?? 0;
  if (!Number.isFinite(raw)) return 0;
  return raw / EMU_PER_PIXEL;
}

export function asArray<T>(value: T | T[] | undefined | null): T[] {
  if (value == null) return [];
  return Array.isArray(value) ? value : [value];
}

export function localName(key: string): string {
  const idx = key.indexOf(":");
  return idx >= 0 ? key.slice(idx + 1) : key;
}

export function getChildByLocalName<T = unknown>(obj: unknown, name: string): T | undefined {
  if (!obj || typeof obj !== "object") return undefined;
  for (const [key, value] of Object.entries(obj as Record<string, unknown>)) {
    if (localName(key) === name) {
      return value as T;
    }
  }
  return undefined;
}

export function getAttr(obj: unknown, attrName: string): string | undefined {
  if (!obj || typeof obj !== "object") return undefined;
  const rec = obj as Record<string, unknown>;
  if (typeof rec[`@_${attrName}`] === "string") return rec[`@_${attrName}`] as string;
  for (const key of Object.keys(rec)) {
    if (key.startsWith("@_") && localName(key.slice(2)) === attrName) {
      const value = rec[key];
      return typeof value === "string" ? value : undefined;
    }
  }
  return undefined;
}

export function dirname(path: string): string {
  const i = path.lastIndexOf("/");
  return i >= 0 ? path.slice(0, i) : "";
}

export function basename(path: string): string {
  const i = path.lastIndexOf("/");
  return i >= 0 ? path.slice(i + 1) : path;
}

export function normalizePath(path: string): string {
  const out: string[] = [];
  const parts = path.replace(/\\/g, "/").split("/");
  for (const part of parts) {
    if (!part || part === ".") continue;
    if (part === "..") {
      out.pop();
      continue;
    }
    out.push(part);
  }
  return out.join("/");
}

export function resolveRelativePath(basePartPath: string, target: string): string {
  if (target.startsWith("/")) return normalizePath(target.slice(1));
  const baseDir = dirname(basePartPath);
  return normalizePath(`${baseDir}/${target}`);
}

export function extname(path: string): string {
  const i = path.lastIndexOf(".");
  return i >= 0 ? path.slice(i + 1).toLowerCase() : "";
}

export function escapeHtml(text: string): string {
  return text
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;")
    .replaceAll("'", "&#39;");
}

export function uint8ToBase64(data: Uint8Array): string {
  let binary = "";
  const chunkSize = 0x8000;
  for (let i = 0; i < data.length; i += chunkSize) {
    const chunk = data.subarray(i, i + chunkSize);
    binary += String.fromCharCode(...chunk);
  }
  if (typeof btoa === "function") return btoa(binary);
  // Node fallback
  // eslint-disable-next-line @typescript-eslint/no-explicit-any
  const bufCtor = (globalThis as any).Buffer;
  if (bufCtor) return bufCtor.from(data).toString("base64");
  throw new Error("No base64 encoder available in this runtime.");
}

export function dataUrlFromBytes(mimeType: string, data: Uint8Array): string {
  const base64 = uint8ToBase64(data);
  return `data:${mimeType};base64,${base64}`;
}
