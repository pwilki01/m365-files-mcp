import ExcelJS from "exceljs";
import type { DefinedNameInfo, FormulaHit, SheetInfo } from "../types.js";
import { colNumberToLetters } from "../util/limits.js";

async function loadWorkbook(buffer: Buffer): Promise<ExcelJS.Workbook> {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(buffer as unknown as ExcelJS.Buffer);
  return wb;
}

function cellResult(cell: ExcelJS.Cell): string | undefined {
  const v = cell.value;
  if (v == null) return undefined;
  if (typeof v === "object" && v !== null && "result" in v) {
    const r = (v as { result?: unknown }).result;
    return r == null ? undefined : String(r);
  }
  if (typeof v === "object" && v !== null && "formula" in v) {
    return undefined;
  }
  return String(v);
}

function cellFormula(cell: ExcelJS.Cell): string | undefined {
  const v = cell.value;
  if (v && typeof v === "object" && "formula" in v) {
    const f = (v as { formula?: string }).formula;
    return f ? `=${f}` : undefined;
  }
  if (typeof cell.formula === "string" && cell.formula) {
    return cell.formula.startsWith("=") ? cell.formula : `=${cell.formula}`;
  }
  return undefined;
}

/**
 * Excel structure analysis inspired by mcpOffice:
 * sheet dimensions, formulas, and defined names.
 */
export async function analyzeExcelStructure(
  buffer: Buffer,
  options: { maxFormulas?: number; sheet?: string } = {},
): Promise<{
  sheets: SheetInfo[];
  formulas: FormulaHit[];
  definedNames: DefinedNameInfo[];
  formulaTruncated: boolean;
}> {
  const maxFormulas = options.maxFormulas ?? 200;
  const wb = await loadWorkbook(buffer);

  const sheets: SheetInfo[] = wb.worksheets.map((ws) => ({
    name: ws.name,
    rowCount: ws.rowCount,
    columnCount: ws.columnCount,
  }));

  const formulas: FormulaHit[] = [];
  let formulaTruncated = false;
  const worksheets = options.sheet
    ? wb.worksheets.filter((w) => w.name === options.sheet)
    : wb.worksheets;

  for (const ws of worksheets) {
    ws.eachRow({ includeEmpty: false }, (row, rowNumber) => {
      row.eachCell({ includeEmpty: false }, (cell, colNumber) => {
        if (formulas.length >= maxFormulas) {
          formulaTruncated = true;
          return;
        }
        const formula = cellFormula(cell);
        if (!formula) return;
        formulas.push({
          sheet: ws.name,
          cell: `${colNumberToLetters(colNumber)}${rowNumber}`,
          formula,
          result: cellResult(cell),
        });
      });
    });
  }

  const definedNames: DefinedNameInfo[] = [];
  try {
    const model = wb.definedNames.model as
      | Array<{ name?: string; ranges?: string[] }>
      | undefined;
    if (Array.isArray(model)) {
      for (const entry of model) {
        if (!entry?.name) continue;
        definedNames.push({
          name: entry.name,
          refersTo: (entry.ranges ?? []).join(", "),
        });
      }
    }
  } catch {
    // exceljs versions differ on definedNames shape
  }

  return { sheets, formulas, definedNames, formulaTruncated };
}
