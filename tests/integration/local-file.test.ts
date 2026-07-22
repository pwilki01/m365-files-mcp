import { join } from "node:path";
import { describe, expect, it } from "vitest";
import { fixturePath, projectRoot } from "../helpers.js";
import { loadLocalFile } from "../../src/local/resolve.js";

describe("loadLocalFile integration", () => {
  it("loads sample.docx", async () => {
    const f = await loadLocalFile(fixturePath("sample.docx"));
    expect(f.kind).toBe("docx");
    expect(f.name).toBe("sample.docx");
    expect(f.size).toBeGreaterThan(0);
    expect(f.buffer.length).toBe(f.size);
  });

  it("loads sample.xlsx", async () => {
    const f = await loadLocalFile(fixturePath("sample.xlsx"));
    expect(f.kind).toBe("xlsx");
    expect(f.name).toBe("sample.xlsx");
  });

  it("rejects missing files", async () => {
    await expect(
      loadLocalFile(join(projectRoot(), "fixtures", "missing.docx")),
    ).rejects.toThrow();
  });

  it("rejects directories", async () => {
    await expect(loadLocalFile(projectRoot())).rejects.toThrow(/Not a file/);
  });
});
