import mammoth from "mammoth";
import { DEFAULT_MAX_CHARS } from "../config.js";
import { truncateText } from "../util/limits.js";
import type { SearchHit } from "../types.js";

// mammoth ships convertToMarkdown at runtime; @types omit it
const mammothMd = mammoth as typeof mammoth & {
  convertToMarkdown: (
    input: { buffer: Buffer },
  ) => Promise<{ value: string; messages: Array<{ message: string }> }>;
};

export async function readDocxMarkdown(
  buffer: Buffer,
  maxChars: number = DEFAULT_MAX_CHARS,
): Promise<{ markdown: string; truncated: boolean; messages: string[] }> {
  const result = await mammothMd.convertToMarkdown({ buffer });
  const { text, truncated } = truncateText(result.value, maxChars);
  return {
    markdown: text,
    truncated,
    messages: result.messages.map((m) => m.message),
  };
}

export async function searchDocx(
  buffer: Buffer,
  query: string,
  maxHits: number,
): Promise<SearchHit[]> {
  const result = await mammoth.extractRawText({ buffer });
  const paragraphs = result.value.split(/\r?\n/).map((p) => p.trim()).filter(Boolean);
  const q = query.toLowerCase();
  const hits: SearchHit[] = [];
  for (let i = 0; i < paragraphs.length; i++) {
    if (paragraphs[i].toLowerCase().includes(q)) {
      hits.push({
        location: `paragraph ${i + 1}`,
        text: paragraphs[i].slice(0, 500),
      });
      if (hits.length >= maxHits) break;
    }
  }
  return hits;
}

export async function inspectDocx(buffer: Buffer): Promise<{
  kind: "docx";
  paragraphCount: number;
  charCount: number;
  preview: string;
}> {
  const result = await mammoth.extractRawText({ buffer });
  const paragraphs = result.value.split(/\r?\n/).map((p) => p.trim()).filter(Boolean);
  return {
    kind: "docx",
    paragraphCount: paragraphs.length,
    charCount: result.value.length,
    preview: paragraphs.slice(0, 3).join("\n").slice(0, 500),
  };
}
