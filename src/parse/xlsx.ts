import ExcelJS from "exceljs";
import type { SearchHit, SheetInfo } from "../types.js";
import {
  DEFAULT_MAX_COLS,
  DEFAULT_MAX_ROWS,
  DEFAULT_SEARCH_HITS,
} from "../config.js";
import { colNumberToLetters, parseA1Range } from "../util/limits.js";

async function loadWorkbook(buffer: Buffer): Promise<ExcelJS.Workbook> {
  const wb = new ExcelJS.Workbook();
  // exceljs typings expect Buffer/ArrayBuffer differently across versions
  await wb.xlsx.load(buffer as unknown as ExcelJS.Buffer);
  return wb;
}

function cellDisplay(cell: ExcelJS.Cell): string {
  const v = cell.value;
  if (v == null) return "";
  if (typeof v === "object" && v !== null && "text" in v) {
    return String((v as { text: string }).text ?? "");
  }
  if (typeof v === "object" && v !== null && "result" in v) {
    const r = (v as { result?: unknown }).result;
    return r == null ? "" : String(r);
  }
  if (typeof v === "object" && v !== null && "richText" in v) {
    const rt = (v as { richText: Array<{ text: string }> }).richText;
    return rt.map((t) => t.text).join("");
  }
  return String(v);
}

export async function listSheets(buffer: Buffer): Promise<SheetInfo[]> {
  const wb = await loadWorkbook(buffer);
  return wb.worksheets.map((ws) => ({
    name: ws.name,
    rowCount: ws.rowCount,
    columnCount: ws.columnCount,
  }));
}

export async function inspectXlsx(buffer: Buffer): Promise<{
  kind: "xlsx";
  sheets: SheetInfo[];
}> {
  return { kind: "xlsx", sheets: await listSheets(buffer) };
}

export async function readSheet(
  buffer: Buffer,
  options: {
    sheet?: string;
    range?: string;
    maxRows?: number;
    maxCols?: number;
  } = {},
): Promise<{
  sheet: string;
  range: string;
  headers: string[];
  rows: string[][];
  truncated: boolean;
  totalRowsInSheet: number;
  totalColsInSheet: number;
}> {
  const maxRows = options.maxRows ?? DEFAULT_MAX_ROWS;
  const maxCols = options.maxCols ?? DEFAULT_MAX_COLS;
  const wb = await loadWorkbook(buffer);
  const ws =
    (options.sheet ? wb.getWorksheet(options.sheet) : undefined) ??
    wb.worksheets[0];
  if (!ws) {
    throw new Error("Workbook has no worksheets");
  }

  let startRow = 1;
  let endRow = Math.max(ws.rowCount, 1);
  let startCol = 1;
  let endCol = Math.max(ws.columnCount, 1);

  if (options.range) {
    const r = parseA1Range(options.range);
    startRow = r.startRow;
    endRow = r.endRow;
    startCol = r.startCol;
    endCol = r.endCol;
  }

  let truncated = false;
  if (endRow - startRow + 1 > maxRows) {
    endRow = startRow + maxRows - 1;
    truncated = true;
  }
  if (endCol - startCol + 1 > maxCols) {
    endCol = startCol + maxCols - 1;
    truncated = true;
  }

  const rows: string[][] = [];
  for (let r = startRow; r <= endRow; r++) {
    const row = ws.getRow(r);
    const cells: string[] = [];
    for (let c = startCol; c <= endCol; c++) {
      cells.push(cellDisplay(row.getCell(c)));
    }
    rows.push(cells);
  }

  const headers = rows[0] ?? [];
  const rangeLabel = `${colNumberToLetters(startCol)}${startRow}:${colNumberToLetters(endCol)}${endRow}`;

  return {
    sheet: ws.name,
    range: rangeLabel,
    headers,
    rows,
    truncated,
    totalRowsInSheet: ws.rowCount,
    totalColsInSheet: ws.columnCount,
  };
}

export async function searchXlsx(
  buffer: Buffer,
  query: string,
  maxHits: number = DEFAULT_SEARCH_HITS,
): Promise<SearchHit[]> {
  const wb = await loadWorkbook(buffer);
  const q = query.toLowerCase();
  const hits: SearchHit[] = [];

  for (const ws of wb.worksheets) {
    ws.eachRow({ includeEmpty: false }, (row, rowNumber) => {
      if (hits.length >= maxHits) return;
      row.eachCell({ includeEmpty: false }, (cell, colNumber) => {
        if (hits.length >= maxHits) return;
        const text = cellDisplay(cell);
        if (text.toLowerCase().includes(q)) {
          hits.push({
            location: `${ws.name}!${colNumberToLetters(colNumber)}${rowNumber}`,
            text: text.slice(0, 500),
          });
        }
      });
    });
    if (hits.length >= maxHits) break;
  }

  return hits;
}
