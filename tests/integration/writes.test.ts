import { mkdtemp, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { describe, expect, it } from "vitest";
import { createFormattedDocx, fillDocxTemplate } from "../../src/write/docx-create.js";
import { createWorkbook, writeSheetValues } from "../../src/write/xlsx-write.js";
import { loadLocalFile } from "../../src/local/resolve.js";
import { readDocxMarkdown } from "../../src/parse/docx.js";
import { readSheet } from "../../src/parse/xlsx.js";

describe("local write tools", () => {
  it("creates and reads a formatted docx", async () => {
    const dir = await mkdtemp(join(tmpdir(), "m365-docx-"));
    const path = join(dir, "out.docx");
    try {
      await createFormattedDocx({
        path,
        title: "Test",
        blocks: [
          { type: "title", text: "Phase 2 Doc" },
          { type: "paragraph", text: "Hello Contoso" },
          { type: "bullets", items: ["One", "Two"] },
        ],
      });
      const f = await loadLocalFile(path);
      expect(f.kind).toBe("docx");
      const md = await readDocxMarkdown(f.buffer);
      expect(md.markdown).toMatch(/Phase 2 Doc/);
      expect(md.markdown).toMatch(/Contoso/);
    } finally {
      await rm(dir, { recursive: true, force: true });
    }
  });

  it("fills {{placeholders}} in a template", async () => {
    const dir = await mkdtemp(join(tmpdir(), "m365-tmpl-"));
    const template = join(dir, "tmpl.docx");
    const output = join(dir, "filled.docx");
    try {
      await createFormattedDocx({
        path: template,
        blocks: [{ type: "paragraph", text: "Hello {{name}} from {{org}}" }],
      });
      const result = await fillDocxTemplate({
        templatePath: template,
        outputPath: output,
        data: { name: "Ada", org: "Contoso" },
      });
      expect(result.replacements).toBeGreaterThanOrEqual(1);
      const md = await readDocxMarkdown((await loadLocalFile(output)).buffer);
      expect(md.markdown).toMatch(/Ada/);
      expect(md.markdown).toMatch(/Contoso/);
    } finally {
      await rm(dir, { recursive: true, force: true });
    }
  });

  it("creates and writes xlsx cells", async () => {
    const dir = await mkdtemp(join(tmpdir(), "m365-xlsx-"));
    const path = join(dir, "book.xlsx");
    try {
      await createWorkbook({
        path,
        headers: ["A", "B"],
        rows: [[1, 2]],
      });
      await writeSheetValues({
        path,
        startCell: "A3",
        values: [["x", "y"]],
      });
      const grid = await readSheet((await loadLocalFile(path)).buffer, {
        range: "A1:B3",
      });
      expect(grid.rows[0]).toEqual(["A", "B"]);
      expect(grid.rows[2]).toEqual(["x", "y"]);
    } finally {
      await rm(dir, { recursive: true, force: true });
    }
  });
});
