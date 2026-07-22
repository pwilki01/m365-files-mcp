import { extname } from "node:path";
import type { OfficeKind } from "../types.js";

export function detectKind(name: string, buffer?: Buffer): OfficeKind {
  const ext = extname(name).toLowerCase();
  if (ext === ".docx") return "docx";
  if (ext === ".xlsx" || ext === ".xlsm") return "xlsx";
  if (ext === ".pdf") return "pdf";
  if (ext === ".pptx") return "pptx";
  if (buffer && buffer.length >= 5) {
    // PDF magic
    if (buffer.subarray(0, 5).toString("ascii") === "%PDF-") return "pdf";
    // OOXML zip
    if (buffer[0] === 0x50 && buffer[1] === 0x4b) {
      const head = buffer.subarray(0, Math.min(buffer.length, 8192)).toString("binary");
      if (head.includes("word/")) return "docx";
      if (head.includes("xl/")) return "xlsx";
      if (head.includes("ppt/")) return "pptx";
    }
  }
  return "unknown";
}
