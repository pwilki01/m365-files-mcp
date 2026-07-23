import { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { StdioServerTransport } from "@modelcontextprotocol/sdk/server/stdio.js";
import { z } from "zod";
import {
  DEFAULT_MAX_CHARS,
  DEFAULT_MAX_COLS,
  DEFAULT_MAX_ROWS,
  DEFAULT_SEARCH_HITS,
} from "./config.js";
import { loadLocalFile } from "./local/resolve.js";
import { readDocxMarkdown, searchDocx } from "./parse/docx.js";
import { extractDocument, inspectDocument } from "./parse/extract.js";
import { readPdfText } from "./parse/pdf.js";
import { listSheets, readSheet, searchXlsx } from "./parse/xlsx.js";
import { analyzeExcelStructure } from "./parse/xlsx-structure.js";
import { getAuthStatus, loginDeviceCode, logout } from "./graph/auth.js";
import {
  downloadDriveItem,
  listFolder,
  searchOfficeFiles,
  sharePointSearch,
} from "./graph/client.js";
import { graphBatch, graphRequest } from "./graph/passthrough.js";
import {
  closeWorkbookSession,
  createWorkbookSession,
  getWorkbookRange,
  listWorkbookWorksheets,
  updateWorkbookRange,
} from "./graph/workbook.js";
import { extractVbaModules } from "./parse/vba/extract.js";
import { analyzeVbaModules } from "./parse/vba/analyze.js";
import { createFormattedDocx, fillDocxTemplate } from "./write/docx-create.js";
import { createWorkbook, writeSheetValues } from "./write/xlsx-write.js";
import { addChartToWorkbook } from "./write/xlsx-chart.js";
import { createPptx } from "./write/pptx-create.js";
import { uploadDriveFile } from "./graph/upload.js";
import { readPptxText } from "./parse/pptx.js";
import {
  confirmSchema,
  isMutatingHttpMethod,
  requireUserConfirm,
} from "./util/confirm.js";
import { jsonResult } from "./util/limits.js";

function text(data: unknown) {
  return {
    content: [
      {
        type: "text" as const,
        text: typeof data === "string" ? data : jsonResult(data),
      },
    ],
  };
}

function err(e: unknown) {
  const message = e instanceof Error ? e.message : String(e);
  return {
    content: [{ type: "text" as const, text: jsonResult({ error: message }) }],
    isError: true as const,
  };
}

const server = new McpServer({
  name: "m365-files",
  version: "3.0.0",
});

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
      "Analyze a local .xlsx for sheet dimensions, cell formulas, and defined names (mcpOffice-inspired). Read-only. VBA is Phase 2.",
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
        const { searchPptx } = await import("./parse/pptx.js");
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
  "graph_auth_status",
  {
    title: "Graph auth status",
    description: "Check M365_CLIENT_ID config and whether the user is signed in.",
    inputSchema: {},
  },
  async () => {
    try {
      return text(await getAuthStatus());
    } catch (e) {
      return err(e);
    }
  },
);

server.registerTool(
  "graph_login",
  {
    title: "Graph device-code login",
    description:
      "Start device-code login. Show userCode + verificationUri to the user. Requires M365_CLIENT_ID.",
    inputSchema: {},
  },
  async () => {
    try {
      return text(await loginDeviceCode());
    } catch (e) {
      return err(e);
    }
  },
);

server.registerTool(
  "graph_logout",
  {
    title: "Graph logout",
    description: "Clear cached Microsoft Graph tokens.",
    inputSchema: {},
  },
  async () => {
    try {
      return text(await logout());
    } catch (e) {
      return err(e);
    }
  },
);

server.registerTool(
  "graph_search",
  {
    title: "Search OneDrive Office files",
    description:
      "Search the signed-in user's drive for .docx/.xlsx/.pdf. Requires graph_login.",
    inputSchema: {
      query: z.string().min(1),
      top: z.number().int().positive().max(50).optional(),
    },
  },
  async ({ query, top }) => {
    try {
      const items = await searchOfficeFiles(query, top ?? 25);
      return text({ query, count: items.length, items });
    } catch (e) {
      return err(e);
    }
  },
);

server.registerTool(
  "graph_sharepoint_search",
  {
    title: "SharePoint KQL search",
    description:
      "Search driveItem content via Microsoft Graph Search API (KQL). Stronger than drive search for SharePoint. Requires graph_login.",
    inputSchema: {
      query: z.string().min(1).describe("KQL / free-text query"),
      top: z.number().int().positive().max(50).optional(),
      region: z.string().optional().describe("Optional search region e.g. NAM"),
    },
  },
  async ({ query, top, region }) => {
    try {
      const items = await sharePointSearch(query, { top, region });
      return text({ query, count: items.length, items });
    } catch (e) {
      return err(e);
    }
  },
);

server.registerTool(
  "graph_list_folder",
  {
    title: "List OneDrive folder",
    description: "List children under a OneDrive path or driveId+itemId. Requires graph_login.",
    inputSchema: {
      path: z.string().optional().describe("Folder path under drive root"),
      driveId: z.string().optional(),
      itemId: z.string().optional(),
    },
  },
  async ({ path, driveId, itemId }) => {
    try {
      const items = await listFolder({ path, driveId, itemId });
      return text({ count: items.length, items });
    } catch (e) {
      return err(e);
    }
  },
);

server.registerTool(
  "graph_read",
  {
    title: "Read Office/PDF from Graph",
    description:
      "Download .docx/.xlsx/.pdf from OneDrive/SharePoint and extract content. Read-only.",
    inputSchema: {
      path: z.string().optional().describe("OneDrive file path"),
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
      const f = await downloadDriveItem({
        path: args.path,
        driveId: args.driveId,
        itemId: args.itemId,
      });
      return text({
        name: f.name,
        size: f.size,
        driveId: f.driveId,
        itemId: f.itemId,
        webUrl: f.webUrl,
        ...(await extractDocument(f.buffer, f.kind, args)),
      });
    } catch (e) {
      return err(e);
    }
  },
);

server.registerTool(
  "microsoft_graph",
  {
    title: "Graph API passthrough",
    description:
      "Call any Microsoft Graph endpoint (GET/POST/PUT/PATCH/DELETE). Escape hatch when a dedicated tool is missing. Requires graph_login. GET is allowed freely; POST/PUT/PATCH/DELETE require user confirmation (confirm=true).",
    inputSchema: {
      method: z.enum(["GET", "POST", "PUT", "PATCH", "DELETE"]).optional(),
      path: z
        .string()
        .describe("Relative path e.g. /me/drive/root/children or absolute Graph URL"),
      body: z.unknown().optional(),
      apiVersion: z.enum(["v1.0", "beta"]).optional(),
      confirm: confirmSchema,
    },
  },
  async ({ method, path, body, apiVersion, confirm }) => {
    try {
      if (isMutatingHttpMethod(method)) {
        requireUserConfirm(
          confirm,
          `Graph ${method ?? "POST"} ${path}`,
        );
      }
      return text(await graphRequest({ method, path, body, apiVersion }));
    } catch (e) {
      return err(e);
    }
  },
);

server.registerTool(
  "microsoft_graph_batch",
  {
    title: "Graph $batch",
    description:
      "Execute up to 20 Graph requests in one $batch call. Requires graph_login. If any request is POST/PUT/PATCH/DELETE, confirm=true is required after user approval.",
    inputSchema: {
      requests: z
        .array(
          z.object({
            id: z.string(),
            method: z.enum(["GET", "POST", "PUT", "PATCH", "DELETE"]),
            url: z.string().describe("Relative URL e.g. /me"),
            body: z.unknown().optional(),
          }),
        )
        .min(1)
        .max(20),
      apiVersion: z.enum(["v1.0", "beta"]).optional(),
      confirm: confirmSchema,
    },
  },
  async ({ requests, apiVersion, confirm }) => {
    try {
      const mutating = requests.filter((r) => isMutatingHttpMethod(r.method));
      if (mutating.length > 0) {
        requireUserConfirm(
          confirm,
          `Graph $batch with ${mutating.length} write/edit/delete request(s)`,
        );
      }
      return text(await graphBatch(requests, apiVersion ?? "v1.0"));
    } catch (e) {
      return err(e);
    }
  },
);

// --- Phase 2: Graph Excel workbook API ---

server.registerTool(
  "graph_excel_create_session",
  {
    title: "Excel workbook createSession",
    description:
      "Open a Microsoft Graph Excel workbook session for a drive item. Use persistChanges=true to commit edits (requires confirm=true after user approval). Requires graph_login.",
    inputSchema: {
      path: z.string().optional().describe("OneDrive path to .xlsx"),
      driveId: z.string().optional(),
      itemId: z.string().optional(),
      persistChanges: z.boolean().optional().describe("Default false (read scratch)"),
      confirm: confirmSchema,
    },
  },
  async ({ path, driveId, itemId, persistChanges, confirm }) => {
    try {
      if (persistChanges) {
        requireUserConfirm(
          confirm,
          "opening an Excel session with persistChanges=true (edits will be saved)",
        );
      }
      return text(await createWorkbookSession({ path, driveId, itemId, persistChanges }));
    } catch (e) {
      return err(e);
    }
  },
);

server.registerTool(
  "graph_excel_close_session",
  {
    title: "Excel workbook closeSession",
    description: "Close a Graph Excel workbook session.",
    inputSchema: {
      sessionId: z.string(),
      path: z.string().optional(),
      driveId: z.string().optional(),
      itemId: z.string().optional(),
    },
  },
  async ({ sessionId, path, driveId, itemId }) => {
    try {
      await closeWorkbookSession({ sessionId, path, driveId, itemId });
      return text({ closed: true, sessionId });
    } catch (e) {
      return err(e);
    }
  },
);

server.registerTool(
  "graph_excel_list_worksheets",
  {
    title: "List cloud Excel worksheets",
    description: "List worksheets via Graph workbook API (cloud file, no download).",
    inputSchema: {
      path: z.string().optional(),
      driveId: z.string().optional(),
      itemId: z.string().optional(),
      sessionId: z.string().optional(),
    },
  },
  async (args) => {
    try {
      const worksheets = await listWorkbookWorksheets(args);
      return text({ count: worksheets.length, worksheets });
    } catch (e) {
      return err(e);
    }
  },
);

server.registerTool(
  "graph_excel_get_range",
  {
    title: "Get cloud Excel range",
    description:
      "Read a worksheet range via Graph workbook API. Prefer over downloading large workbooks.",
    inputSchema: {
      sheet: z.string(),
      address: z.string().describe("A1 address e.g. A1:D20"),
      path: z.string().optional(),
      driveId: z.string().optional(),
      itemId: z.string().optional(),
      sessionId: z.string().optional(),
    },
  },
  async (args) => {
    try {
      return text(await getWorkbookRange(args));
    } catch (e) {
      return err(e);
    }
  },
);

server.registerTool(
  "graph_excel_update_range",
  {
    title: "Update cloud Excel range",
    description:
      "Write values to a worksheet range via Graph workbook API. Requires confirm=true after user approval. Use a session with persistChanges=true to save.",
    inputSchema: {
      sheet: z.string(),
      address: z.string().describe("Top-left or full A1 address matching values shape"),
      values: z.array(z.array(z.unknown())),
      path: z.string().optional(),
      driveId: z.string().optional(),
      itemId: z.string().optional(),
      sessionId: z.string().optional(),
      confirm: confirmSchema,
    },
  },
  async ({ confirm, ...args }) => {
    try {
      requireUserConfirm(
        confirm,
        `updating Excel range ${args.sheet}!${args.address}`,
      );
      return text(await updateWorkbookRange(args));
    } catch (e) {
      return err(e);
    }
  },
);

// --- Phase 2: VBA ---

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

// --- Phase 2: local writes ---

server.registerTool(
  "office_create_docx",
  {
    title: "Create formatted Word doc",
    description:
      "Create a local .docx from structured blocks (title, subtitle, heading, paragraph, bullets). Requires confirm=true after user approval.",
    inputSchema: {
      path: z.string().describe("Output .docx path"),
      title: z.string().optional(),
      blocks: z.array(
        z.discriminatedUnion("type", [
          z.object({ type: z.literal("title"), text: z.string() }),
          z.object({ type: z.literal("subtitle"), text: z.string() }),
          z.object({ type: z.literal("heading"), level: z.union([z.literal(1), z.literal(2)]), text: z.string() }),
          z.object({ type: z.literal("paragraph"), text: z.string() }),
          z.object({ type: z.literal("bullets"), items: z.array(z.string()) }),
        ]),
      ),
      confirm: confirmSchema,
    },
  },
  async ({ path, title, blocks, confirm }) => {
    try {
      requireUserConfirm(confirm, `creating Word file at ${path}`);
      return text(await createFormattedDocx({ path, title, blocks }));
    } catch (e) {
      return err(e);
    }
  },
);

server.registerTool(
  "office_fill_docx_template",
  {
    title: "Fill Word template placeholders",
    description:
      "Replace {{placeholders}} in a .docx template and write a new file. Requires confirm=true after user approval.",
    inputSchema: {
      templatePath: z.string(),
      outputPath: z.string(),
      data: z.record(z.string(), z.string()),
      confirm: confirmSchema,
    },
  },
  async ({ confirm, ...args }) => {
    try {
      requireUserConfirm(confirm, `writing filled template to ${args.outputPath}`);
      return text(await fillDocxTemplate(args));
    } catch (e) {
      return err(e);
    }
  },
);

server.registerTool(
  "office_create_xlsx",
  {
    title: "Create Excel workbook",
    description:
      "Create a local .xlsx with optional headers and rows. Requires confirm=true after user approval.",
    inputSchema: {
      path: z.string(),
      sheet: z.string().optional(),
      headers: z.array(z.string()).optional(),
      rows: z.array(z.array(z.unknown())).optional(),
      confirm: confirmSchema,
    },
  },
  async ({ confirm, ...args }) => {
    try {
      requireUserConfirm(confirm, `creating Excel file at ${args.path}`);
      return text(await createWorkbook(args));
    } catch (e) {
      return err(e);
    }
  },
);

server.registerTool(
  "office_write_sheet",
  {
    title: "Write Excel cells",
    description:
      "Write a values grid into a local .xlsx starting at startCell (default A1). Requires confirm=true after user approval.",
    inputSchema: {
      path: z.string(),
      sheet: z.string().optional(),
      startCell: z.string().optional(),
      values: z.array(z.array(z.unknown())),
      createIfMissing: z.boolean().optional(),
      confirm: confirmSchema,
    },
  },
  async ({ confirm, ...args }) => {
    try {
      requireUserConfirm(confirm, `writing cells in ${args.path}`);
      return text(await writeSheetValues(args));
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

server.registerTool(
  "office_create_pptx",
  {
    title: "Create PowerPoint",
    description:
      "Create a local .pptx from slides: title | bullets | content blocks. Requires confirm=true after user approval.",
    inputSchema: {
      path: z.string(),
      title: z.string().optional(),
      slides: z.array(
        z.discriminatedUnion("type", [
          z.object({
            type: z.literal("title"),
            title: z.string(),
            subtitle: z.string().optional(),
          }),
          z.object({
            type: z.literal("bullets"),
            title: z.string(),
            items: z.array(z.string()),
          }),
          z.object({
            type: z.literal("content"),
            title: z.string(),
            body: z.string(),
          }),
        ]),
      ),
      confirm: confirmSchema,
    },
  },
  async ({ confirm, ...args }) => {
    try {
      requireUserConfirm(confirm, `creating PowerPoint at ${args.path}`);
      return text(await createPptx(args));
    } catch (e) {
      return err(e);
    }
  },
);

server.registerTool(
  "office_add_chart",
  {
    title: "Add Excel chart intent",
    description:
      "Record a chart (bar/line/pie) against category/value ranges on a local .xlsx (_charts sheet). Native embed requires Excel UI. Requires confirm=true after user approval.",
    inputSchema: {
      path: z.string(),
      sheet: z.string().optional(),
      chartType: z.enum(["bar", "line", "pie"]).optional(),
      title: z.string().optional(),
      categoriesRange: z.string(),
      valuesRange: z.string(),
      anchor: z.string().optional(),
      confirm: confirmSchema,
    },
  },
  async ({ confirm, ...args }) => {
    try {
      requireUserConfirm(confirm, `adding chart metadata to ${args.path}`);
      return text(await addChartToWorkbook(args));
    } catch (e) {
      return err(e);
    }
  },
);

server.registerTool(
  "graph_upload",
  {
    title: "Upload file to OneDrive",
    description:
      "Upload a local file to OneDrive/SharePoint (small files via simple upload). Requires graph_login with write scopes and confirm=true after user approval.",
    inputSchema: {
      localPath: z.string(),
      folderPath: z.string().optional().describe("e.g. Documents"),
      driveId: z.string().optional(),
      parentItemId: z.string().optional(),
      fileName: z.string().optional(),
      confirm: confirmSchema,
    },
  },
  async ({ confirm, ...args }) => {
    try {
      requireUserConfirm(
        confirm,
        `uploading ${args.localPath} to OneDrive/SharePoint`,
      );
      return text(await uploadDriveFile(args));
    } catch (e) {
      return err(e);
    }
  },
);

async function main() {
  const transport = new StdioServerTransport();
  await server.connect(transport);
  console.error("m365-files MCP server running on stdio (v3.0 Phase 3)");
}

main().catch((e) => {
  console.error(e);
  process.exit(1);
});
