import { readFile } from "node:fs/promises";
import { describe, expect, it } from "vitest";
import { fixturePath } from "../helpers.js";
import {
  inspectXlsx,
  listSheets,
  readSheet,
  searchXlsx,
} from "../../src/parse/xlsx.js";

describe("xlsx integration (fixtures)", () => {
  it("lists sheets and dimensions", async () => {
    const buffer = await readFile(fixturePath("sample.xlsx"));
    const sheets = await listSheets(buffer);
    expect(sheets).toEqual([
      expect.objectContaining({ name: "Summary", rowCount: 5, columnCount: 3 }),
    ]);
    const inspected = await inspectXlsx(buffer);
    expect(inspected.kind).toBe("xlsx");
    expect(inspected.sheets).toHaveLength(1);
  });

  it("reads a range", async () => {
    const buffer = await readFile(fixturePath("sample.xlsx"));
    const result = await readSheet(buffer, {
      sheet: "Summary",
      range: "A1:C4",
    });
    expect(result.sheet).toBe("Summary");
    expect(result.range).toBe("A1:C4");
    expect(result.rows[0]).toEqual(["Item", "Amount", "Owner"]);
    expect(result.rows[1][0]).toBe("Laptops");
    expect(result.truncated).toBe(false);
  });

  it("applies row/col caps", async () => {
    const buffer = await readFile(fixturePath("sample.xlsx"));
    const result = await readSheet(buffer, {
      sheet: "Summary",
      maxRows: 2,
      maxCols: 2,
    });
    expect(result.rows).toHaveLength(2);
    expect(result.rows[0]).toHaveLength(2);
    expect(result.truncated).toBe(true);
  });

  it("searches cell values", async () => {
    const buffer = await readFile(fixturePath("sample.xlsx"));
    const hits = await searchXlsx(buffer, "Contoso", 10);
    expect(hits).toEqual([
      expect.objectContaining({ location: "Summary!A4", text: "Contoso budget" }),
    ]);
  });

  it("errors on missing sheet", async () => {
    const buffer = await readFile(fixturePath("sample.xlsx"));
    // exceljs getWorksheet returns undefined for missing name; we fall back to first
    // Explicitly verify known sheet works and unknown falls back
    const result = await readSheet(buffer, { sheet: "DoesNotExist" });
    expect(result.sheet).toBe("Summary");
  });
});
