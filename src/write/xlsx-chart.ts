import ExcelJS from "exceljs";
import { resolve } from "node:path";

export type ChartType = "bar" | "line" | "pie";

/**
 * Prepare chart data in-workbook. ExcelJS cannot reliably embed native charts,
 * so we materialize a `_charts` intent sheet + ensure category/value ranges exist.
 * Agents can open in Excel or use Graph workbook UI for a native chart.
 */
export async function addChartToWorkbook(options: {
  path: string;
  sheet?: string;
  chartType?: ChartType;
  title?: string;
  categoriesRange: string;
  valuesRange: string;
  anchor?: string;
}): Promise<{
  path: string;
  sheet: string;
  chartType: ChartType;
  embedded: false;
  note: string;
}> {
  const path = resolve(options.path);
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.readFile(path);
  const ws =
    (options.sheet ? wb.getWorksheet(options.sheet) : undefined) ?? wb.worksheets[0];
  if (!ws) throw new Error("Workbook has no worksheets");

  const chartType = options.chartType ?? "bar";
  let note = wb.getWorksheet("_charts");
  if (!note) {
    note = wb.addWorksheet("_charts");
    note.addRow([
      "chartType",
      "title",
      "categories",
      "values",
      "anchor",
      "sheet",
      "createdAt",
    ]);
  }
  note.addRow([
    chartType,
    options.title ?? "",
    options.categoriesRange,
    options.valuesRange,
    options.anchor ?? "E2",
    ws.name,
    new Date().toISOString(),
  ]);
  await wb.xlsx.writeFile(path);
  return {
    path,
    sheet: ws.name,
    chartType,
    embedded: false,
    note: "Recorded chart intent on _charts sheet. Open in Excel Insert→Chart using the listed ranges, or use Graph Excel online.",
  };
}
