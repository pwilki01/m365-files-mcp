import { readFile } from "node:fs/promises";
import { describe, expect, it } from "vitest";
import { fixturePath } from "../helpers.js";
import {
  inspectDocx,
  readDocxMarkdown,
  searchDocx,
} from "../../src/parse/docx.js";

describe("docx integration (fixtures)", () => {
  it("inspects sample.docx", async () => {
    const buffer = await readFile(fixturePath("sample.docx"));
    const info = await inspectDocx(buffer);
    expect(info.kind).toBe("docx");
    expect(info.paragraphCount).toBeGreaterThanOrEqual(2);
    expect(info.preview).toMatch(/M365 Files MCP/);
  });

  it("extracts markdown", async () => {
    const buffer = await readFile(fixturePath("sample.docx"));
    const result = await readDocxMarkdown(buffer, 5000);
    expect(result.truncated).toBe(false);
    expect(result.markdown).toMatch(/Contoso/i);
  });

  it("respects maxChars truncation", async () => {
    const buffer = await readFile(fixturePath("sample.docx"));
    const result = await readDocxMarkdown(buffer, 10);
    expect(result.truncated).toBe(true);
    expect(result.markdown).toContain("…[truncated]");
  });

  it("searches paragraphs", async () => {
    const buffer = await readFile(fixturePath("sample.docx"));
    const hits = await searchDocx(buffer, "contoso", 10);
    expect(hits.length).toBeGreaterThanOrEqual(1);
    expect(hits[0].location).toMatch(/paragraph/);
  });
});
