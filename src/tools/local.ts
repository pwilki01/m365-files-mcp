import type { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { z } from "zod";
import {
  DEFAULT_MAX_CHARS,
  DEFAULT_MAX_COLS,
  DEFAULT_MAX_ROWS,
  DEFAULT_SEARCH_HITS,
} from "../config.js";
import { downloadDriveItem } from "../graph/client.js";
import { loadLocalFile } from "../local/resolve.js";
import { readDocxMarkdown, searchDocx } from "../parse/docx.js";
import { extractDocument, inspectDocument } from "../parse/extract.js";
import { readPdfText } from "../parse/pdf.js";
import { readPptxText, searchPptx } from "../parse/pptx.js";
import { analyzeVbaModules } from "../parse/vba/analyze.js";
import { extractVbaModules } from "../parse/vba/extract.js";
import { listSheets, readSheet, searchXlsx } from "../parse/xlsx.js";
import { analyzeExcelStructure } from "../parse/xlsx-structure.js";
import { err, text } from "./result.js";

export function registerLocalTools(server: McpServer): void {
  server.registerTool(
    "office_inspect",
    {
      title: "Inspect Office file",
      description:
        "Inspect a local or Graph .docx/.xlsx/.pdf. Returns type, size, and structure summary. Read-only.",
      inputSchema: {
        path: z.string().optional().describe("Local filesystem path"),
        graphPath: z.string().optional().describe("OneDrive path e.g. Documents/report.xlsx"),
        driveId: z.string().optional(),
        itemId: z.string().optional(),
      },
    },
    async ({ path, graphPath, driveId, itemId }) => {
      try {
        let name: string;
        let size: number;
        let buffer: Buffer;
        let source: string;
        let kind;

        if (path) {
          const f = await loadLocalFile(path);
          name = f.name;
          size = f.size;
          buffer = f.buffer;
          kind = f.kind;
          source = `local:${f.path}`;
        } else if (graphPath || (driveId && itemId)) {
          const f = await downloadDriveItem({ path: graphPath, driveId, itemId });
          name = f.name;
          size = f.size;
          buffer = f.buffer;
          kind = f.kind;
          source = `graph:${f.driveId}/${f.itemId}`;
        } else {
          throw new Error("Provide path, or graphPath, or driveId+itemId");
        }

        return text({
          source,
          name,
          size,
          ...(await inspectDocument(buffer, kind)),
        });
      } catch (e) {
        return err(e);
      }
    },
  );

  server.registerTool(
    "office_read_docx",
    {
      title: "Read Word document",
      description:
        "Extract markdown/text from a local .docx. Optional maxChars (default 50000). Read-only.",
      inputSchema: {
        path: z.string().describe("Local path to .docx"),
        maxChars: z.number().int().positive().optional(),
      },
    },
    async ({ path, maxChars }) => {
      try {
        const f = await loadLocalFile(path);
        if (f.kind !== "docx") throw new Error(`Expected .docx, got ${f.kind} (${f.name})`);
        return text({
          path: f.path,
          name: f.name,
          ...(await readDocxMarkdown(f.buffer, maxChars ?? DEFAULT_MAX_CHARS)),
        });
      } catch (e) {
        return err(e);
      }
    },
  );

  server.registerTool(
    "office_read_pdf",
    {
      title: "Read PDF",
      description:
        "Extract text from a local .pdf. Optional maxChars (default 50000). Read-only.",
      inputSchema: {
        path: z.string().describe("Local path to .pdf"),
        maxChars: z.number().int().positive().optional(),
      },
    },
    async ({ path, maxChars }) => {
      try {
        const f = await loadLocalFile(path);
        if (f.kind !== "pdf") throw new Error(`Expected .pdf, got ${f.kind} (${f.name})`);
        return text({
          path: f.path,
          name: f.name,
          ...(await readPdfText(f.buffer, maxChars ?? DEFAULT_MAX_CHARS)),
        });
      } catch (e) {
        return err(e);
      }
    },
  );

  server.registerTool(
    "office_list_sheets",
    {
      title: "List Excel sheets",
      description: "List worksheet names and dimensions for a local .xlsx. Read-only.",
      inputSchema: {
        path: z.string().describe("Local path to .xlsx"),
      },
    },
    async ({ path }) => {
      try {
        const f = await loadLocalFile(path);
        if (f.kind !== "xlsx") throw new Error(`Expected .xlsx, got ${f.kind} (${f.name})`);
        return text({ path: f.path, name: f.name, sheets: await listSheets(f.buffer) });
      } catch (e) {
        return err(e);
      }
    },
  );

  server.registerTool(
    "office_read_sheet",
    {
      title: "Read Excel sheet",
      description:
        "Read cells from a local .xlsx sheet. Optional A1 range. Caps default 500 rows / 50 cols. Read-only.",
      inputSchema: {
        path: z.string().describe("Local path to .xlsx"),
        sheet: z.string().optional(),
        range: z.string().optional().describe("A1 range e.g. A1:C10"),
        maxRows: z.number().int().positive().optional(),
        maxCols: z.number().int().positive().optional(),
      },
    },
    async ({ path, sheet, range, maxRows, maxCols }) => {
      try {
        const f = await loadLocalFile(path);
        if (f.kind !== "xlsx") throw new Error(`Expected .xlsx, got ${f.kind} (${f.name})`);
        return text({
          path: f.path,
          name: f.name,
          ...(await readSheet(f.buffer, {
            sheet,
            range,
            maxRows: maxRows ?? DEFAULT_MAX_ROWS,
            maxCols: maxCols ?? DEFAULT_MAX_COLS,
          })),
        });
      } catch (e) {
        return err(e);
      }
    },
  );

  server.registerTool(
    "office_excel_structure",
    {
      title: "Excel structure (formulas + names)",
      description:
        "Analyze a local .xlsx for sheet dimensions, cell formulas, and defined names (mcpOffice-inspired). Read-only. For macros, use office_vba_extract.",
      inputSchema: {
        path: z.string().describe("Local path to .xlsx"),
        sheet: z.string().optional().describe("Limit formula scan to one sheet"),
        maxFormulas: z.number().int().positive().optional().describe("Default 200"),
      },
    },
    async ({ path, sheet, maxFormulas }) => {
      try {
        const f = await loadLocalFile(path);
        if (f.kind !== "xlsx") throw new Error(`Expected .xlsx, got ${f.kind} (${f.name})`);
        return text({
          path: f.path,
          name: f.name,
          ...(await analyzeExcelStructure(f.buffer, { sheet, maxFormulas })),
        });
      } catch (e) {
        return err(e);
      }
    },
  );

  server.registerTool(
    "office_search",
    {
      title: "Search Office file",
      description:
        "Case-insensitive search in a local .docx, .xlsx, or .pptx. Returns hits with locations. Read-only.",
      inputSchema: {
        path: z.string().describe("Local path to .docx, .xlsx, or .pptx"),
        query: z.string().min(1),
        maxHits: z.number().int().positive().optional(),
      },
    },
    async ({ path, query, maxHits }) => {
      try {
        const f = await loadLocalFile(path);
        const limit = maxHits ?? DEFAULT_SEARCH_HITS;
        if (f.kind === "docx") {
          return text({
            path: f.path,
            name: f.name,
            kind: "docx",
            query,
            hits: await searchDocx(f.buffer, query, limit),
          });
        }
        if (f.kind === "xlsx") {
          return text({
            path: f.path,
            name: f.name,
            kind: "xlsx",
            query,
            hits: await searchXlsx(f.buffer, query, limit),
          });
        }
        if (f.kind === "pptx") {
          return text({
            path: f.path,
            name: f.name,
            kind: "pptx",
            query,
            hits: await searchPptx(f.buffer, query, limit),
          });
        }
        throw new Error(`Unsupported kind: ${f.kind}`);
      } catch (e) {
        return err(e);
      }
    },
  );

  server.registerTool(
    "office_read_document",
    {
      title: "Read document (local or Graph)",
      description:
        "Unified read for .docx/.xlsx/.pdf from a local path or Graph item. Prefer this over unzipping manually. Read-only.",
      inputSchema: {
        path: z.string().optional().describe("Local filesystem path"),
        graphPath: z.string().optional().describe("OneDrive path"),
        driveId: z.string().optional(),
        itemId: z.string().optional(),
        sheet: z.string().optional(),
        range: z.string().optional(),
        maxChars: z.number().int().positive().optional(),
        maxRows: z.number().int().positive().optional(),
        maxCols: z.number().int().positive().optional(),
      },
    },
    async (args) => {
      try {
        let name: string;
        let size: number;
        let buffer: Buffer;
        let kind;
        let meta: Record<string, unknown> = {};

        if (args.path) {
          const f = await loadLocalFile(args.path);
          name = f.name;
          size = f.size;
          buffer = f.buffer;
          kind = f.kind;
          meta = { source: `local:${f.path}` };
        } else if (args.graphPath || (args.driveId && args.itemId)) {
          const f = await downloadDriveItem({
            path: args.graphPath,
            driveId: args.driveId,
            itemId: args.itemId,
          });
          name = f.name;
          size = f.size;
          buffer = f.buffer;
          kind = f.kind;
          meta = {
            source: "graph",
            driveId: f.driveId,
            itemId: f.itemId,
            webUrl: f.webUrl,
          };
        } else {
          throw new Error("Provide path, or graphPath, or driveId+itemId");
        }

        return text({
          name,
          size,
          ...meta,
          ...(await extractDocument(buffer, kind, args)),
        });
      } catch (e) {
        return err(e);
      }
    },
  );

  server.registerTool(
    "office_vba_extract",
    {
      title: "Extract VBA from xlsm",
      description:
        "Extract VBA module source from a local .xlsm (vba-extractor + CFB/OVBA fallback). Read-only.",
      inputSchema: {
        path: z.string().describe("Local path to .xlsm"),
      },
    },
    async ({ path }) => {
      try {
        const result = await extractVbaModules({ path });
        return text({
          path,
          method: result.method,
          moduleCount: result.modules.length,
          modules: result.modules.map((m) => ({
            name: m.name,
            filename: m.filename,
            chars: m.source.length,
            preview: m.source.slice(0, 500),
          })),
          sources: result.modules,
        });
      } catch (e) {
        return err(e);
      }
    },
  );

  server.registerTool(
    "office_vba_analyze",
    {
      title: "Analyze VBA modules",
      description:
        "Analyze VBA: procedures, event handlers, call graph, Excel object-model and external deps (Shell/ADODB/etc).",
      inputSchema: {
        path: z.string().describe("Local path to .xlsm"),
        moduleName: z.string().optional(),
        includeCallGraph: z.boolean().optional(),
      },
    },
    async ({ path, moduleName, includeCallGraph }) => {
      try {
        const { modules, method } = await extractVbaModules({ path });
        const analysis = analyzeVbaModules(modules, { moduleName, includeCallGraph });
        return text({ path, method, ...analysis });
      } catch (e) {
        return err(e);
      }
    },
  );

  server.registerTool(
    "office_read_pptx",
    {
      title: "Read PowerPoint",
      description: "Extract text from a local .pptx by slide. Read-only.",
      inputSchema: {
        path: z.string(),
        maxChars: z.number().int().positive().optional(),
      },
    },
    async ({ path, maxChars }) => {
      try {
        const f = await loadLocalFile(path);
        if (f.kind !== "pptx") throw new Error(`Expected .pptx, got ${f.kind}`);
        return text({
          path: f.path,
          name: f.name,
          ...(await readPptxText(f.buffer, maxChars ?? DEFAULT_MAX_CHARS)),
        });
      } catch (e) {
        return err(e);
      }
    },
  );
}
