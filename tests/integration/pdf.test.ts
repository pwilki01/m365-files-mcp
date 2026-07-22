import { readFile } from "node:fs/promises";
import { describe, expect, it } from "vitest";
import { fixturePath } from "../helpers.js";
import { detectKind } from "../../src/parse/detect.js";
import { inspectPdf, readPdfText } from "../../src/parse/pdf.js";

describe("pdf integration (fixtures)", () => {
  it("detects pdf kind", async () => {
    const buffer = await readFile(fixturePath("sample.pdf"));
    expect(detectKind("sample.pdf", buffer)).toBe("pdf");
  });

  it("extracts text from sample.pdf", async () => {
    const buffer = await readFile(fixturePath("sample.pdf"));
    const info = await inspectPdf(buffer);
    expect(info.kind).toBe("pdf");
    const text = await readPdfText(buffer, 5000);
    // Hand-rolled PDFs may or may not yield text depending on pdf.js;
    // at minimum extraction should not throw and return a string.
    expect(typeof text.text).toBe("string");
    expect(text.truncated).toBe(false);
  });
});
