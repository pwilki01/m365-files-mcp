import { readFile, stat } from "node:fs/promises";
import { extname, basename } from "node:path";
import type { OfficeKind } from "../types.js";
import { safeResolvePath } from "../util/limits.js";

export function detectKindFromName(name: string): OfficeKind {
  const ext = extname(name).toLowerCase();
  if (ext === ".docx") return "docx";
  if (ext === ".xlsx" || ext === ".xlsm") return "xlsx";
  if (ext === ".pdf") return "pdf";
  if (ext === ".pptx") return "pptx";
  return "unknown";
}

export function detectKindFromBuffer(buf: Buffer, nameHint?: string): OfficeKind {
  if (nameHint) {
    const fromName = detectKindFromName(nameHint);
    if (fromName !== "unknown") return fromName;
  }
  if (buf.length >= 5 && buf.subarray(0, 5).toString("ascii") === "%PDF-") {
    return "pdf";
  }
  // OOXML zip magic
  if (buf.length >= 4 && buf[0] === 0x50 && buf[1] === 0x4b) {
    const asText = buf.subarray(0, Math.min(buf.length, 4096)).toString("binary");
    if (asText.includes("word/")) return "docx";
    if (asText.includes("xl/")) return "xlsx";
    if (asText.includes("ppt/")) return "pptx";
  }
  return "unknown";
}

export async function loadLocalFile(pathInput: string): Promise<{
  path: string;
  name: string;
  size: number;
  buffer: Buffer;
  kind: OfficeKind;
}> {
  const path = safeResolvePath(pathInput);
  const meta = await stat(path);
  if (!meta.isFile()) {
    throw new Error(`Not a file: ${path}`);
  }
  const buffer = await readFile(path);
  const name = basename(path);
  const kind = detectKindFromBuffer(buffer, name);
  return { path, name, size: meta.size, buffer, kind };
}
