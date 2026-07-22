/**
 * Generate tiny fixtures/sample.docx and fixtures/sample.xlsx for smoke tests.
 */
import { mkdir, writeFile } from "node:fs/promises";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";
import ExcelJS from "exceljs";
import { deflateRawSync } from "node:zlib";

const root = join(dirname(fileURLToPath(import.meta.url)), "..");
const fixtures = join(root, "fixtures");

function crc32(buf: Buffer): number {
  let c = ~0;
  for (let i = 0; i < buf.length; i++) {
    c ^= buf[i];
    for (let k = 0; k < 8; k++) {
      c = c & 1 ? (c >>> 1) ^ 0xedb88320 : c >>> 1;
    }
  }
  return ~c >>> 0;
}

/** Minimal ZIP writer (store or deflate) for building a tiny docx. */
function zip(entries: Array<{ name: string; data: Buffer }>): Buffer {
  const parts: Buffer[] = [];
  const central: Buffer[] = [];
  let offset = 0;

  for (const entry of entries) {
    const nameBuf = Buffer.from(entry.name, "utf8");
    const compressed = deflateRawSync(entry.data);
    const useDeflate = compressed.length < entry.data.length;
    const payload = useDeflate ? compressed : entry.data;
    const method = useDeflate ? 8 : 0;
    const crc = crc32(entry.data);

    const local = Buffer.alloc(30 + nameBuf.length);
    local.writeUInt32LE(0x04034b50, 0);
    local.writeUInt16LE(20, 4);
    local.writeUInt16LE(0, 6);
    local.writeUInt16LE(method, 8);
    local.writeUInt16LE(0, 10);
    local.writeUInt16LE(0, 12);
    local.writeUInt32LE(crc, 14);
    local.writeUInt32LE(payload.length, 18);
    local.writeUInt32LE(entry.data.length, 22);
    local.writeUInt16LE(nameBuf.length, 26);
    local.writeUInt16LE(0, 28);
    nameBuf.copy(local, 30);

    parts.push(local, payload);

    const cen = Buffer.alloc(46 + nameBuf.length);
    cen.writeUInt32LE(0x02014b50, 0);
    cen.writeUInt16LE(20, 4);
    cen.writeUInt16LE(20, 6);
    cen.writeUInt16LE(0, 8);
    cen.writeUInt16LE(method, 10);
    cen.writeUInt16LE(0, 12);
    cen.writeUInt16LE(0, 14);
    cen.writeUInt32LE(crc, 16);
    cen.writeUInt32LE(payload.length, 20);
    cen.writeUInt32LE(entry.data.length, 24);
    cen.writeUInt16LE(nameBuf.length, 28);
    cen.writeUInt16LE(0, 30);
    cen.writeUInt16LE(0, 32);
    cen.writeUInt16LE(0, 34);
    cen.writeUInt16LE(0, 36);
    cen.writeUInt32LE(0, 38);
    cen.writeUInt32LE(offset, 42);
    nameBuf.copy(cen, 46);
    central.push(cen);

    offset += local.length + payload.length;
  }

  const centralBuf = Buffer.concat(central);
  const end = Buffer.alloc(22);
  end.writeUInt32LE(0x06054b50, 0);
  end.writeUInt16LE(0, 4);
  end.writeUInt16LE(0, 6);
  end.writeUInt16LE(entries.length, 8);
  end.writeUInt16LE(entries.length, 10);
  end.writeUInt32LE(centralBuf.length, 12);
  end.writeUInt32LE(offset, 16);
  end.writeUInt16LE(0, 20);

  return Buffer.concat([...parts, centralBuf, end]);
}

async function writeDocx() {
  const contentTypes = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>`;

  const rels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`;

  const document = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p><w:r><w:t>M365 Files MCP sample document.</w:t></w:r></w:p>
    <w:p><w:r><w:t>Keyword: Contoso budget Q3.</w:t></w:r></w:p>
  </w:body>
</w:document>`;

  const buf = zip([
    { name: "[Content_Types].xml", data: Buffer.from(contentTypes, "utf8") },
    { name: "_rels/.rels", data: Buffer.from(rels, "utf8") },
    { name: "word/document.xml", data: Buffer.from(document, "utf8") },
  ]);
  await writeFile(join(fixtures, "sample.docx"), buf);
}

async function writeXlsx() {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet("Summary");
  ws.addRow(["Item", "Amount", "Owner"]);
  ws.addRow(["Laptops", 12000, "Ada"]);
  ws.addRow(["Cloud", 4500, "Bob"]);
  ws.addRow(["Contoso budget", 99, "Q3"]);
  ws.getCell("B5").value = { formula: "SUM(B2:B4)", result: 16599 };
  ws.getCell("A5").value = "Total";
  try {
    wb.definedNames.add("BudgetTotal", "Summary!$B$5");
  } catch {
    // older exceljs API variants
  }
  const out = join(fixtures, "sample.xlsx");
  await wb.xlsx.writeFile(out);
}

/** Minimal one-page PDF with extractable text. */
async function writePdf() {
  // Hand-rolled minimal PDF; unpdf/pdf.js can extract the text string.
  const content = `BT /F1 12 Tf 72 720 Td (M365 Files MCP sample PDF. Contoso budget Q3.) Tj ET`;
  const contentLen = Buffer.byteLength(content, "utf8");
  const objects = [
    `1 0 obj<< /Type /Catalog /Pages 2 0 R >>endobj`,
    `2 0 obj<< /Type /Pages /Kids [3 0 R] /Count 1 >>endobj`,
    `3 0 obj<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources<< /Font<< /F1 5 0 R >> >> >>endobj`,
    `4 0 obj<< /Length ${contentLen} >>stream\n${content}\nendstream endobj`,
    `5 0 obj<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>endobj`,
  ];
  let pdf = "%PDF-1.4\n";
  const offsets: number[] = [0];
  for (const obj of objects) {
    offsets.push(Buffer.byteLength(pdf, "utf8"));
    pdf += obj + "\n";
  }
  const xrefStart = Buffer.byteLength(pdf, "utf8");
  pdf += `xref\n0 ${objects.length + 1}\n`;
  pdf += "0000000000 65535 f \n";
  for (let i = 1; i <= objects.length; i++) {
    pdf += `${String(offsets[i]).padStart(10, "0")} 00000 n \n`;
  }
  pdf += `trailer<< /Size ${objects.length + 1} /Root 1 0 R >>\nstartxref\n${xrefStart}\n%%EOF\n`;
  await writeFile(join(fixtures, "sample.pdf"), pdf, "utf8");
}

async function writePptx() {
  const PptxGenJS = (await import("pptxgenjs")).default as unknown as new () => {
    title: string;
    addSlide: () => {
      addText: (text: unknown, opts: Record<string, unknown>) => void;
    };
    writeFile: (opts: { fileName: string }) => Promise<unknown>;
  };
  const pptx = new PptxGenJS();
  pptx.title = "M365 sample";
  const s1 = pptx.addSlide();
  s1.addText("M365 Files MCP", { x: 0.5, y: 2.2, w: 9, h: 1, fontSize: 36, bold: true });
  s1.addText("Contoso budget Q3", { x: 0.5, y: 3.3, w: 9, h: 0.6, fontSize: 18 });
  const s2 = pptx.addSlide();
  s2.addText("Agenda", { x: 0.5, y: 0.4, w: 9, h: 0.6, fontSize: 28, bold: true });
  s2.addText(
    ["Read Office files", "Graph upload", "Charts"].map((t) => ({
      text: t,
      options: { bullet: true },
    })),
    { x: 0.7, y: 1.2, w: 8.5, h: 4, fontSize: 18 },
  );
  await pptx.writeFile({ fileName: join(fixtures, "sample.pptx") });
}

await mkdir(fixtures, { recursive: true });
await writeDocx();
await writeXlsx();
await writePdf();
await writePptx();
console.error("Wrote fixtures/sample.docx, sample.xlsx, sample.pdf, sample.pptx");
