import { mkdtemp, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { describe, expect, it } from "vitest";
import { fixturePath } from "../helpers.js";
import { loadLocalFile } from "../../src/local/resolve.js";
import { inspectPptx, readPptxText, searchPptx } from "../../src/parse/pptx.js";
import { createPptx } from "../../src/write/pptx-create.js";
import { createWorkbook } from "../../src/write/xlsx-write.js";
import { addChartToWorkbook } from "../../src/write/xlsx-chart.js";

describe("pptx integration", () => {
  it("reads fixture pptx", async () => {
    const f = await loadLocalFile(fixturePath("sample.pptx"));
    expect(f.kind).toBe("pptx");
    const info = await inspectPptx(f.buffer);
    expect(info.slideCount).toBeGreaterThanOrEqual(1);
    const text = await readPptxText(f.buffer);
    expect(text.text.toLowerCase()).toMatch(/m365|contoso|agenda/);
    const hits = await searchPptx(f.buffer, "Contoso", 5);
    expect(hits.length).toBeGreaterThan(0);
  });

  it("creates a pptx", async () => {
    const dir = await mkdtemp(join(tmpdir(), "m365-pptx-"));
    const path = join(dir, "deck.pptx");
    try {
      await createPptx({
        path,
        slides: [{ type: "title", title: "Hello", subtitle: "World" }],
      });
      const f = await loadLocalFile(path);
      expect(f.kind).toBe("pptx");
    } finally {
      await rm(dir, { recursive: true, force: true });
    }
  });
});

describe("chart intent", () => {
  it("records chart metadata sheet", async () => {
    const dir = await mkdtemp(join(tmpdir(), "m365-chart-"));
    const path = join(dir, "data.xlsx");
    try {
      await createWorkbook({
        path,
        headers: ["Item", "Amt"],
        rows: [
          ["A", 1],
          ["B", 2],
        ],
      });
      const result = await addChartToWorkbook({
        path,
        chartType: "bar",
        title: "Amt",
        categoriesRange: "A2:A3",
        valuesRange: "B2:B3",
      });
      expect(result.embedded).toBe(false);
      const f = await loadLocalFile(path);
      expect(f.kind).toBe("xlsx");
    } finally {
      await rm(dir, { recursive: true, force: true });
    }
  });
});
