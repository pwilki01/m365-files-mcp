import {
  Document,
  Packer,
  Paragraph,
  TextRun,
  HeadingLevel,
} from "docx";
import JSZip from "jszip";
import { writeFile, readFile } from "node:fs/promises";
import { resolve } from "node:path";

export type ContentBlock =
  | { type: "title"; text: string }
  | { type: "subtitle"; text: string }
  | { type: "heading"; level: 1 | 2; text: string }
  | { type: "paragraph"; text: string }
  | { type: "bullets"; items: string[] };

export async function createFormattedDocx(options: {
  path: string;
  blocks: ContentBlock[];
  title?: string;
}): Promise<{ path: string; bytes: number }> {
  const children: Paragraph[] = [];
  for (const block of options.blocks) {
    switch (block.type) {
      case "title":
        children.push(
          new Paragraph({
            heading: HeadingLevel.TITLE,
            children: [new TextRun({ text: block.text, bold: true, size: 48 })],
          }),
        );
        break;
      case "subtitle":
        children.push(
          new Paragraph({
            children: [new TextRun({ text: block.text, italics: true, size: 28 })],
            spacing: { after: 200 },
          }),
        );
        break;
      case "heading":
        children.push(
          new Paragraph({
            heading: block.level === 1 ? HeadingLevel.HEADING_1 : HeadingLevel.HEADING_2,
            children: [new TextRun(block.text)],
          }),
        );
        break;
      case "paragraph":
        children.push(new Paragraph({ children: [new TextRun(block.text)] }));
        break;
      case "bullets":
        for (const item of block.items) {
          children.push(
            new Paragraph({
              bullet: { level: 0 },
              children: [new TextRun(item)],
            }),
          );
        }
        break;
      default: {
        const unexpected: never = block;
        throw new Error(`Unsupported content block: ${JSON.stringify(unexpected)}`);
      }
    }
  }

  const doc = new Document({
    title: options.title,
    sections: [{ children }],
  });
  const buffer = await Packer.toBuffer(doc);
  const path = resolve(options.path);
  await writeFile(path, buffer);
  return { path, bytes: buffer.length };
}

/** Replace {{placeholders}} in a .docx (document.xml) — simple template fill. */
export async function fillDocxTemplate(options: {
  templatePath: string;
  outputPath: string;
  data: Record<string, string>;
}): Promise<{ path: string; replacements: number }> {
  const raw = await readFile(resolve(options.templatePath));
  const zip = await JSZip.loadAsync(raw);
  const docXml = zip.file("word/document.xml");
  if (!docXml) throw new Error("Invalid docx: missing word/document.xml");
  let xml = await docXml.async("string");
  let replacements = 0;
  for (const [key, value] of Object.entries(options.data)) {
    const token = `{{${key}}}`;
    const safe = value
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;");
    const count = xml.split(token).length - 1;
    if (count > 0) {
      xml = xml.split(token).join(safe);
      replacements += count;
    }
  }
  zip.file("word/document.xml", xml);
  const out = await zip.generateAsync({ type: "nodebuffer" });
  const path = resolve(options.outputPath);
  await writeFile(path, out);
  return { path, replacements };
}
