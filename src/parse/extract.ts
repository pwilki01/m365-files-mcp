import { DEFAULT_MAX_CHARS, DEFAULT_MAX_COLS, DEFAULT_MAX_ROWS } from "../config.js";
import { inspectDocx, readDocxMarkdown } from "./docx.js";
import { inspectPdf, readPdfText } from "./pdf.js";
import { inspectPptx, readPptxText } from "./pptx.js";
import { inspectXlsx, readSheet } from "./xlsx.js";
import type { OfficeKind } from "../types.js";

/** Unified extract for local or Graph-downloaded buffers. */
export async function extractDocument(
  buffer: Buffer,
  kind: OfficeKind,
  options: {
    maxChars?: number;
    sheet?: string;
    range?: string;
    maxRows?: number;
    maxCols?: number;
  } = {},
): Promise<Record<string, unknown>> {
  const maxChars = options.maxChars ?? DEFAULT_MAX_CHARS;
  if (kind === "docx") {
    return { kind, ...(await readDocxMarkdown(buffer, maxChars)) };
  }
  if (kind === "pdf") {
    return { kind, ...(await readPdfText(buffer, maxChars)) };
  }
  if (kind === "pptx") {
    return { kind, ...(await readPptxText(buffer, maxChars)) };
  }
  if (kind === "xlsx") {
    return {
      kind,
      ...(await readSheet(buffer, {
        sheet: options.sheet,
        range: options.range,
        maxRows: options.maxRows ?? DEFAULT_MAX_ROWS,
        maxCols: options.maxCols ?? DEFAULT_MAX_COLS,
      })),
    };
  }
  throw new Error(`Unsupported file type: ${kind}. Supported: docx, xlsx, pdf, pptx.`);
}

export async function inspectDocument(
  buffer: Buffer,
  kind: OfficeKind,
): Promise<Record<string, unknown>> {
  if (kind === "docx") return inspectDocx(buffer);
  if (kind === "xlsx") return inspectXlsx(buffer);
  if (kind === "pdf") return inspectPdf(buffer);
  if (kind === "pptx") return inspectPptx(buffer);
  return {
    kind: "unknown",
    message: "Unsupported type. Supported: .docx, .xlsx, .pdf, .pptx.",
  };
}
