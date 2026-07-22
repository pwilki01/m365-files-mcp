/**
 * CLI smoke runner — prints human-readable output, exits non-zero on failure.
 * Prefer `npm test` / vitest for CI; use this for a quick manual check.
 */
import { existsSync } from "node:fs";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";
import { loadLocalFile } from "../src/local/resolve.js";
import { inspectDocx, readDocxMarkdown, searchDocx } from "../src/parse/docx.js";
import { listSheets, readSheet, searchXlsx } from "../src/parse/xlsx.js";
import { getAuthStatus } from "../src/graph/auth.js";

function projectRoot(): string {
  let dir = dirname(fileURLToPath(import.meta.url));
  for (let i = 0; i < 5; i++) {
    if (existsSync(join(dir, "package.json")) && existsSync(join(dir, "fixtures"))) {
      return dir;
    }
    dir = join(dir, "..");
  }
  throw new Error("Could not locate project root (package.json + fixtures)");
}

function assert(cond: unknown, msg: string): asserts cond {
  if (!cond) throw new Error(`Smoke assertion failed: ${msg}`);
}

const root = projectRoot();
const docxPath = join(root, "fixtures", "sample.docx");
const xlsxPath = join(root, "fixtures", "sample.xlsx");

async function main() {
  console.log("=== local docx ===");
  const docx = await loadLocalFile(docxPath);
  assert(docx.kind === "docx", "docx kind");
  const docxInfo = await inspectDocx(docx.buffer);
  console.log(docxInfo);
  assert(docxInfo.paragraphCount >= 2, "docx paragraphs");
  const md = await readDocxMarkdown(docx.buffer, 2000);
  console.log(md);
  assert(md.markdown.toLowerCase().includes("contoso"), "docx markdown contains Contoso");
  const docHits = await searchDocx(docx.buffer, "Contoso", 10);
  console.log("search Contoso:", docHits);
  assert(docHits.length >= 1, "docx search hits");

  console.log("\n=== local xlsx ===");
  const xlsx = await loadLocalFile(xlsxPath);
  assert(xlsx.kind === "xlsx", "xlsx kind");
  const sheets = await listSheets(xlsx.buffer);
  console.log(sheets);
  assert(sheets[0]?.name === "Summary", "sheet name");
  const grid = await readSheet(xlsx.buffer, { sheet: "Summary", range: "A1:C4" });
  console.log(grid);
  assert(grid.rows.length === 4, "xlsx row count");
  const xHits = await searchXlsx(xlsx.buffer, "Contoso", 10);
  console.log("search Contoso:", xHits);
  assert(xHits.some((h) => h.location === "Summary!A4"), "xlsx search hit");
  const { analyzeExcelStructure } = await import("../src/parse/xlsx-structure.js");
  const structure = await analyzeExcelStructure(xlsx.buffer);
  console.log("formulas:", structure.formulas.length);
  assert(structure.formulas.length >= 1, "xlsx has formulas");

  console.log("\n=== local pdf ===");
  const pdf = await loadLocalFile(join(root, "fixtures", "sample.pdf"));
  assert(pdf.kind === "pdf", "pdf kind");

  console.log("\n=== graph auth status ===");
  const prev = process.env.M365_CLIENT_ID;
  delete process.env.M365_CLIENT_ID;
  try {
    const status = await getAuthStatus();
    console.log(status);
    assert(status.configured === false, "graph unconfigured without client id");
  } finally {
    if (prev !== undefined) process.env.M365_CLIENT_ID = prev;
  }

  console.log("\nSmoke OK");
}

main().catch((e) => {
  console.error(e);
  process.exit(1);
});
