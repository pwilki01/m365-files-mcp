/**
 * End-to-end smoke: fixtures + unconfigured Graph status.
 * Run via `npm run smoke` (asserting script) or vitest.
 */
import { describe, expect, it } from "vitest";
import { fixturePath } from "../helpers.js";
import { loadLocalFile } from "../../src/local/resolve.js";
import { inspectDocx, readDocxMarkdown, searchDocx } from "../../src/parse/docx.js";
import { listSheets, readSheet, searchXlsx } from "../../src/parse/xlsx.js";
import { analyzeExcelStructure } from "../../src/parse/xlsx-structure.js";
import { getAuthStatus } from "../../src/graph/auth.js";

describe("smoke e2e", () => {
  it("docx → inspect, read, search", async () => {
    const docx = await loadLocalFile(fixturePath("sample.docx"));
    expect(docx.kind).toBe("docx");
    const info = await inspectDocx(docx.buffer);
    expect(info.paragraphCount).toBeGreaterThan(0);
    const md = await readDocxMarkdown(docx.buffer);
    expect(md.markdown.length).toBeGreaterThan(0);
    const hits = await searchDocx(docx.buffer, "Contoso", 5);
    expect(hits.length).toBeGreaterThan(0);
  });

  it("xlsx → list, read range, search, structure", async () => {
    const xlsx = await loadLocalFile(fixturePath("sample.xlsx"));
    expect(xlsx.kind).toBe("xlsx");
    const sheets = await listSheets(xlsx.buffer);
    expect(sheets[0]?.name).toBe("Summary");
    const grid = await readSheet(xlsx.buffer, { range: "A1:C2" });
    expect(grid.rows).toHaveLength(2);
    const hits = await searchXlsx(xlsx.buffer, "Laptops", 5);
    expect(hits[0]?.location).toBe("Summary!A2");
    const structure = await analyzeExcelStructure(xlsx.buffer);
    expect(structure.formulas.length).toBeGreaterThan(0);
  });

  it("pdf fixture loads", async () => {
    const pdf = await loadLocalFile(fixturePath("sample.pdf"));
    expect(pdf.kind).toBe("pdf");
  });

  it("graph reports unconfigured without M365_CLIENT_ID", async () => {
    const prev = process.env.M365_CLIENT_ID;
    delete process.env.M365_CLIENT_ID;
    try {
      const status = await getAuthStatus();
      expect(status.configured).toBe(false);
      expect(status.setupHint).toBeTruthy();
    } finally {
      if (prev !== undefined) process.env.M365_CLIENT_ID = prev;
    }
  });
});
