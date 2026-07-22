import { extractText } from "unpdf";
import { DEFAULT_MAX_CHARS } from "../config.js";
import { truncateText } from "../util/limits.js";

export async function readPdfText(
  buffer: Buffer,
  maxChars: number = DEFAULT_MAX_CHARS,
): Promise<{
  text: string;
  truncated: boolean;
  pageCount?: number;
}> {
  const extracted = await extractText(new Uint8Array(buffer), {
    mergePages: true,
  });
  const pages = extracted.text as string | string[];
  const raw =
    typeof pages === "string"
      ? pages
      : Array.isArray(pages)
        ? pages.join("\n\n")
        : String(pages ?? "");
  const { text, truncated } = truncateText(raw.trim(), maxChars);
  return {
    text,
    truncated,
    pageCount: extracted.totalPages,
  };
}

export async function inspectPdf(buffer: Buffer): Promise<{
  kind: "pdf";
  pageCount?: number;
  charCount: number;
  preview: string;
}> {
  const result = await readPdfText(buffer, 2000);
  return {
    kind: "pdf",
    pageCount: result.pageCount,
    charCount: result.text.length,
    preview: result.text.slice(0, 500),
  };
}
