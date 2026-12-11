import type { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { z } from "zod";
import { confirmSchema, requireUserConfirm } from "../util/confirm.js";
import { createFormattedDocx, fillDocxTemplate } from "../write/docx-create.js";
import { createPptx } from "../write/pptx-create.js";
import { addChartToWorkbook } from "../write/xlsx-chart.js";
import { createWorkbook, writeSheetValues } from "../write/xlsx-write.js";
import { err, text } from "./result.js";

export function registerWriteTools(server: McpServer): void {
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
}
