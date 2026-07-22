import ExcelJS from "exceljs";
import { resolve } from "node:path";

export async function writeSheetValues(options: {
  path: string;
  sheet?: string;
  /** Top-left A1 cell for the values grid */
  startCell?: string;
  values: unknown[][];
  createIfMissing?: boolean;
}): Promise<{ path: string; sheet: string; rowsWritten: number }> {
  const path = resolve(options.path);
  const wb = new ExcelJS.Workbook();
  let exists = true;
  try {
    await wb.xlsx.readFile(path);
  } catch {
    exists = false;
    if (!options.createIfMissing) {
      throw new Error(`File not found: ${path}. Pass createIfMissing=true to create.`);
    }
  }

  const sheetName = options.sheet ?? wb.worksheets[0]?.name ?? "Sheet1";
  let ws = wb.getWorksheet(sheetName);
  if (!ws) {
    ws = wb.addWorksheet(sheetName);
  }

  const start = options.startCell?.toUpperCase() ?? "A1";
  const m = start.match(/^([A-Z]+)(\d+)$/);
  if (!m) throw new Error(`Invalid startCell: ${options.startCell}`);
  let startCol = 0;
  for (const ch of m[1]) startCol = startCol * 26 + (ch.charCodeAt(0) - 64);
  const startRow = Number(m[2]);

  let rowsWritten = 0;
  for (let r = 0; r < options.values.length; r++) {
    const rowVals = options.values[r] ?? [];
    for (let c = 0; c < rowVals.length; c++) {
      ws.getCell(startRow + r, startCol + c).value = rowVals[c] as ExcelJS.CellValue;
    }
    rowsWritten++;
  }

  await wb.xlsx.writeFile(path);
  return { path, sheet: ws.name, rowsWritten };
}

export async function createWorkbook(options: {
  path: string;
  sheet?: string;
  headers?: string[];
  rows?: unknown[][];
}): Promise<{ path: string; sheet: string }> {
  const path = resolve(options.path);
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet(options.sheet ?? "Sheet1");
  if (options.headers?.length) {
    ws.addRow(options.headers);
  }
  for (const row of options.rows ?? []) {
    ws.addRow(row);
  }
  await wb.xlsx.writeFile(path);
  return { path, sheet: ws.name };
}
