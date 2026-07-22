import { describe, expect, it } from "vitest";
import { detectKind } from "../../src/parse/detect.js";

describe("detectKind", () => {
  it("uses file extension", () => {
    expect(detectKind("report.docx")).toBe("docx");
    expect(detectKind("book.XLSX")).toBe("xlsx");
    expect(detectKind("deck.pdf")).toBe("pdf");
    expect(detectKind("slides.pptx")).toBe("pptx");
    expect(detectKind("notes.txt")).toBe("unknown");
  });

  it("sniffs magic bytes when extension missing", () => {
    const docxish = Buffer.from("PK\x03\x04....word/document.xml....");
    const xlsxish = Buffer.from("PK\x03\x04....xl/workbook.xml....");
    const pptxish = Buffer.from("PK\x03\x04....ppt/slides/slide1.xml....");
    const pdfish = Buffer.from("%PDF-1.4....");
    expect(detectKind("blob", docxish)).toBe("docx");
    expect(detectKind("blob", xlsxish)).toBe("xlsx");
    expect(detectKind("blob", pptxish)).toBe("pptx");
    expect(detectKind("blob", pdfish)).toBe("pdf");
  });
});
