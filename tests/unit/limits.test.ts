import { describe, expect, it } from "vitest";
import {
  colLettersToNumber,
  colNumberToLetters,
  jsonResult,
  parseA1Range,
  safeResolvePath,
  truncateText,
} from "../../src/util/limits.js";

describe("truncateText", () => {
  it("returns original when under limit", () => {
    expect(truncateText("hello", 10)).toEqual({ text: "hello", truncated: false });
  });

  it("truncates and marks when over limit", () => {
    const result = truncateText("abcdefghij", 5);
    expect(result.truncated).toBe(true);
    expect(result.text.startsWith("abcde")).toBe(true);
    expect(result.text).toContain("…[truncated]");
  });
});

describe("safeResolvePath", () => {
  it("rejects empty path", () => {
    expect(() => safeResolvePath("")).toThrow(/empty/i);
    expect(() => safeResolvePath("   ")).toThrow(/empty/i);
  });

  it("resolves relative paths", () => {
    const p = safeResolvePath("./fixtures/sample.xlsx");
    expect(p).toContain("sample.xlsx");
    expect(p.startsWith("/")).toBe(true);
  });
});

describe("A1 helpers", () => {
  it("converts columns both ways", () => {
    expect(colLettersToNumber("A")).toBe(1);
    expect(colLettersToNumber("Z")).toBe(26);
    expect(colLettersToNumber("AA")).toBe(27);
    expect(colNumberToLetters(1)).toBe("A");
    expect(colNumberToLetters(26)).toBe("Z");
    expect(colNumberToLetters(27)).toBe("AA");
  });

  it("parses single cell and ranges", () => {
    expect(parseA1Range("B2")).toEqual({
      startRow: 2,
      endRow: 2,
      startCol: 2,
      endCol: 2,
    });
    expect(parseA1Range("A1:C10")).toEqual({
      startRow: 1,
      endRow: 10,
      startCol: 1,
      endCol: 3,
    });
    expect(parseA1Range("$a$1:$b$2")).toEqual({
      startRow: 1,
      endRow: 2,
      startCol: 1,
      endCol: 2,
    });
  });

  it("rejects invalid ranges", () => {
    expect(() => parseA1Range("not-a-range")).toThrow(/Invalid A1/);
    expect(() => parseA1Range("C10:A1")).toThrow(/bounds/);
  });
});

describe("jsonResult", () => {
  it("pretty-prints JSON", () => {
    expect(jsonResult({ a: 1 })).toContain('"a": 1');
  });
});
