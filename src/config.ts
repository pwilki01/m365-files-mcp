import { homedir } from "node:os";
import { join } from "node:path";

export const DEFAULT_MAX_CHARS = 50_000;
export const DEFAULT_MAX_ROWS = 500;
export const DEFAULT_MAX_COLS = 50;
export const DEFAULT_SEARCH_HITS = 50;

/** Delegated scopes — include write for Phase 2 workbook/local Graph writes. */
export const GRAPH_SCOPES = [
  "User.Read",
  "Files.Read",
  "Files.Read.All",
  "Files.ReadWrite",
  "Files.ReadWrite.All",
  "Sites.Read.All",
];

/**
 * Delegated scopes requested at login and silent refresh.
 * `M365_EXTRA_SCOPES` appends optional scopes (space or comma separated)
 * without changing the default file set. Sign in again after changing it.
 */
export function getGraphScopes(): string[] {
  const extras = (process.env.M365_EXTRA_SCOPES ?? "")
    .split(/[\s,]+/)
    .map((scope) => scope.trim())
    .filter((scope) => scope.length > 0 && !GRAPH_SCOPES.includes(scope));
  return [...GRAPH_SCOPES, ...new Set(extras)];
}

/** App-only default scopes (must be granted as Application permissions). */
export const GRAPH_APP_SCOPES = ["https://graph.microsoft.com/.default"];

export function getConfig() {
  const clientId = (process.env.M365_CLIENT_ID ?? "").trim();
  const clientSecret = (process.env.M365_CLIENT_SECRET ?? "").trim();
  const tenantId = (process.env.M365_TENANT_ID ?? "common").trim() || "common";
  const authModeEnv = (process.env.M365_AUTH_MODE ?? "").trim().toLowerCase();
  const configDir =
    process.env.M365_FILES_CONFIG_DIR?.trim() ||
    join(homedir(), ".config", "m365-files-mcp");
  const tokenCachePath = join(configDir, "token-cache.json");

  const appOnlyConfigured = Boolean(
    clientId && clientSecret && tenantId && tenantId !== "common",
  );
  const authMode: "delegated" | "app-only" =
    authModeEnv === "app-only" || authModeEnv === "apponly"
      ? "app-only"
      : "delegated";

  return {
    clientId,
    clientSecret,
    tenantId,
    configDir,
    tokenCachePath,
    graphConfigured: Boolean(clientId),
    appOnlyConfigured,
    authMode,
  };
}
