import type { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { z } from "zod";
import { getAuthStatus, loginDeviceCode, logout } from "../graph/auth.js";
import {
  downloadDriveItem,
  listFolder,
  searchOfficeFiles,
  sharePointSearch,
} from "../graph/client.js";
import { graphBatch, graphRequest } from "../graph/passthrough.js";
import { uploadDriveFile } from "../graph/upload.js";
import {
  closeWorkbookSession,
  createWorkbookSession,
  getWorkbookRange,
  listWorkbookWorksheets,
  updateWorkbookRange,
} from "../graph/workbook.js";
import { extractDocument } from "../parse/extract.js";
import {
  confirmSchema,
  isMutatingHttpMethod,
  requireUserConfirm,
} from "../util/confirm.js";
import { err, text } from "./result.js";

export function registerGraphTools(server: McpServer): void {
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
        "Call a Microsoft Graph endpoint (GET/POST/PUT/PATCH/DELETE) on graph.microsoft.com. Relative paths such as /me/drive/root/children, or an absolute https://graph.microsoft.com URL. Other hosts are rejected. Requires graph_login. GET is allowed freely; POST/PUT/PATCH/DELETE require user confirmation (confirm=true).",
      inputSchema: {
        method: z.enum(["GET", "POST", "PUT", "PATCH", "DELETE"]).optional(),
        path: z
          .string()
          .describe("Relative path e.g. /me/drive/root/children, or an absolute https://graph.microsoft.com URL"),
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
}
