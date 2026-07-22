import JSZip from "jszip";
import { DEFAULT_MAX_CHARS } from "../config.js";
import { truncateText } from "../util/limits.js";

function stripXml(text: string): string {
  return text
    .replace(/<a:t[^>]*>/g, "")
    .replace(/<\/a:t>/g, "")
    .replace(/<[^>]+>/g, " ")
    .replace(/&amp;/g, "&")
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/\s+/g, " ")
    .trim();
}

export async function inspectPptx(buffer: Buffer): Promise<{
  kind: "pptx";
  slideCount: number;
  preview: string;
}> {
  const zip = await JSZip.loadAsync(buffer);
  const slides = Object.keys(zip.files).filter((n) =>
    /^ppt\/slides\/slide\d+\.xml$/i.test(n),
  );
  const first = slides.sort((a, b) => a.localeCompare(b, undefined, { numeric: true }))[0];
  let preview = "";
  if (first) {
    const xml = await zip.file(first)!.async("string");
    preview = stripXml(xml).slice(0, 500);
  }
  return { kind: "pptx", slideCount: slides.length, preview };
}

export async function readPptxText(
  buffer: Buffer,
  maxChars: number = DEFAULT_MAX_CHARS,
): Promise<{
  text: string;
  truncated: boolean;
  slideCount: number;
  slides: Array<{ index: number; text: string }>;
}> {
  const zip = await JSZip.loadAsync(buffer);
  const slideFiles = Object.keys(zip.files)
    .filter((n) => /^ppt\/slides\/slide\d+\.xml$/i.test(n))
    .sort((a, b) => a.localeCompare(b, undefined, { numeric: true }));

  const slides: Array<{ index: number; text: string }> = [];
  for (let i = 0; i < slideFiles.length; i++) {
    const xml = await zip.file(slideFiles[i])!.async("string");
    const text = stripXml(xml);
    if (text) slides.push({ index: i + 1, text });
  }

  const joined = slides.map((s) => `## Slide ${s.index}\n${s.text}`).join("\n\n");
  const { text, truncated } = truncateText(joined, maxChars);
  return { text, truncated, slideCount: slideFiles.length, slides };
}

export async function searchPptx(
  buffer: Buffer,
  query: string,
  maxHits: number,
): Promise<Array<{ location: string; text: string }>> {
  const { slides } = await readPptxText(buffer, Number.MAX_SAFE_INTEGER);
  const q = query.toLowerCase();
  const hits: Array<{ location: string; text: string }> = [];
  for (const s of slides) {
    if (s.text.toLowerCase().includes(q)) {
      hits.push({ location: `slide ${s.index}`, text: s.text.slice(0, 500) });
      if (hits.length >= maxHits) break;
    }
  }
  return hits;
}
