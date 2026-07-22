#!/usr/bin/env npx tsx
/**
 * Interactive device-code login helper for delegated Graph auth.
 * Run: npm run login
 *
 * Cursor puts M365_* in ~/.cursor/mcp.json for the MCP process only.
 * This script copies those into process.env before auth runs.
 */
import { readFileSync, existsSync } from "node:fs";
import { homedir } from "node:os";
import { join } from "node:path";

function applyMcpJsonEnv() {
  const mcpPath = join(homedir(), ".cursor", "mcp.json");
  if (!existsSync(mcpPath)) return;
  try {
    const parsed = JSON.parse(readFileSync(mcpPath, "utf8")) as {
      mcpServers?: Record<string, { env?: Record<string, string> }>;
    };
    const env = parsed.mcpServers?.["m365-files"]?.env ?? {};
    for (const [key, value] of Object.entries(env)) {
      if (!key.startsWith("M365_")) continue;
      if (!(process.env[key] ?? "").trim() && String(value).trim()) {
        process.env[key] = String(value);
      }
    }
  } catch (e) {
    console.error("Warning: could not read ~/.cursor/mcp.json", e);
  }
}

applyMcpJsonEnv();

const { getAuthStatus, loginDeviceCode } = await import("../src/graph/auth.js");
const { getConfig } = await import("../src/config.js");

const cfg = getConfig();
console.log("Using client:", cfg.clientId || "(missing)", "tenant:", cfg.tenantId);

const status = await getAuthStatus();
console.log("Auth status:", status);
if (!status.configured) {
  console.error(
    "Set M365_CLIENT_ID in ~/.cursor/mcp.json under mcpServers[\"m365-files\"].env",
  );
  process.exit(1);
}

console.log("\nStarting device-code login… complete the prompt in your browser.\n");
const result = await loginDeviceCode();
console.log(JSON.stringify(result, null, 2));
if (!result.success) process.exit(1);
