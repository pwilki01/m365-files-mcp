import { readFile } from "node:fs/promises";
import { describe, expect, it } from "vitest";
import { fixturePath } from "../helpers.js";
import { analyzeExcelStructure } from "../../src/parse/xlsx-structure.js";

describe("excel structure integration", () => {
  it("finds SUM formula and defined name when present", async () => {
    const buffer = await readFile(fixturePath("sample.xlsx"));
    const result = await analyzeExcelStructure(buffer);
    expect(result.sheets[0]?.name).toBe("Summary");
    expect(result.formulas.some((f) => f.formula.includes("SUM"))).toBe(true);
    const hit = result.formulas.find((f) => f.cell === "B5");
    expect(hit?.sheet).toBe("Summary");
  });
});
