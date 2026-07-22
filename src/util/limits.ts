import { resolve, normalize } from "node:path";

export function truncateText(text: string, maxChars: number): {
  text: string;
  truncated: boolean;
} {
  if (text.length <= maxChars) {
    return { text, truncated: false };
  }
  return {
    text: text.slice(0, maxChars) + "\n\n…[truncated]",
    truncated: true,
  };
}

/** Resolve and normalize a local path; reject empty strings. */
export function safeResolvePath(input: string): string {
  const trimmed = input.trim();
  if (!trimmed) {
    throw new Error("Path must not be empty");
  }
  return resolve(normalize(trimmed));
}

/** Parse A1 range like "A1:C10" or single cell "B2". Returns 1-based inclusive indices. */
export function parseA1Range(range: string): {
  startRow: number;
  endRow: number;
  startCol: number;
  endCol: number;
} {
  const cleaned = range.trim().toUpperCase().replace(/\$/g, "");
  const m = cleaned.match(
    /^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/,
  );
  if (!m) {
    throw new Error(`Invalid A1 range: ${range}`);
  }
  const startCol = colLettersToNumber(m[1]);
  const startRow = Number(m[2]);
  const endCol = m[3] ? colLettersToNumber(m[3]) : startCol;
  const endRow = m[4] ? Number(m[4]) : startRow;
  if (startRow < 1 || endRow < startRow || endCol < startCol) {
    throw new Error(`Invalid A1 range bounds: ${range}`);
  }
  return { startRow, endRow, startCol, endCol };
}

export function colLettersToNumber(letters: string): number {
  let n = 0;
  for (const ch of letters.toUpperCase()) {
    n = n * 26 + (ch.charCodeAt(0) - 64);
  }
  return n;
}

export function colNumberToLetters(n: number): string {
  let s = "";
  let x = n;
  while (x > 0) {
    const rem = (x - 1) % 26;
    s = String.fromCharCode(65 + rem) + s;
    x = Math.floor((x - 1) / 26);
  }
  return s;
}

export function jsonResult(data: unknown): string {
  return JSON.stringify(data, null, 2);
}
