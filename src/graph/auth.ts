import { chmod, mkdir, readFile, writeFile, unlink } from "node:fs/promises";
import { dirname } from "node:path";
import {
  PublicClientApplication,
  ConfidentialClientApplication,
  type DeviceCodeRequest,
  type ICachePlugin,
  type TokenCacheContext,
} from "@azure/msal-node";
import { getConfig, getGraphScopes, GRAPH_APP_SCOPES } from "../config.js";

class FileCachePlugin implements ICachePlugin {
  constructor(private readonly cachePath: string) {}

  async beforeCacheAccess(cacheContext: TokenCacheContext): Promise<void> {
    try {
      const data = await readFile(this.cachePath, "utf8");
      cacheContext.tokenCache.deserialize(data);
    } catch {
      // no cache yet
    }
  }

  async afterCacheAccess(cacheContext: TokenCacheContext): Promise<void> {
    if (!cacheContext.cacheHasChanged) return;
    await writeRestrictedFile(this.cachePath, cacheContext.tokenCache.serialize());
  }
}

/** Write a secret file so only the owner can read it. Directory is 0700, file is 0600. */
export async function writeRestrictedFile(filePath: string, contents: string): Promise<void> {
  const dir = dirname(filePath);
  await mkdir(dir, { recursive: true, mode: 0o700 });
  await writeFile(filePath, contents, { encoding: "utf8", mode: 0o600 });
  try {
    await chmod(dir, 0o700);
    await chmod(filePath, 0o600);
  } catch (err) {
    await unlink(filePath).catch(() => {});
    throw err;
  }
}

let pca: PublicClientApplication | null = null;
let cca: ConfidentialClientApplication | null = null;
let appOnlyToken: { token: string; expiresOn: number } | null = null;

function requireClientId(): string {
  const { clientId, graphConfigured } = getConfig();
  if (!graphConfigured) {
    throw new Error(
      "Graph is not configured. Set M365_CLIENT_ID. See README.md for setup.",
    );
  }
  return clientId;
}

function getPca(): PublicClientApplication {
  if (pca) return pca;
  const { clientId, tenantId, tokenCachePath } = getConfig();
  requireClientId();
  pca = new PublicClientApplication({
    auth: {
      clientId,
      authority: `https://login.microsoftonline.com/${tenantId}`,
    },
    cache: {
      cachePlugin: new FileCachePlugin(tokenCachePath),
    },
  });
  return pca;
}

function getCca(): ConfidentialClientApplication {
  if (cca) return cca;
  const { clientId, clientSecret, tenantId } = getConfig();
  if (!clientId || !clientSecret) {
    throw new Error(
      "App-only auth requires M365_CLIENT_ID and M365_CLIENT_SECRET (and a real tenant id, not 'common').",
    );
  }
  if (!tenantId || tenantId === "common") {
    throw new Error(
      "App-only auth requires M365_TENANT_ID set to your directory (GUID or domain), not 'common'.",
    );
  }
  cca = new ConfidentialClientApplication({
    auth: {
      clientId,
      authority: `https://login.microsoftonline.com/${tenantId}`,
      clientSecret,
    },
  });
  return cca;
}

export async function getAuthStatus(): Promise<{
  configured: boolean;
  clientIdSet: boolean;
  clientSecretSet: boolean;
  tenantId: string;
  authMode: "delegated" | "app-only";
  loggedIn: boolean;
  account?: string;
  tokenCachePath: string;
  setupHint?: string;
}> {
  const cfg = getConfig();
  const base = {
    configured: cfg.graphConfigured,
    clientIdSet: Boolean(cfg.clientId),
    clientSecretSet: Boolean(cfg.clientSecret),
    tenantId: cfg.tenantId,
    authMode: cfg.authMode,
    loggedIn: false,
    tokenCachePath: cfg.tokenCachePath,
    setupHint: cfg.graphConfigured
      ? undefined
      : "Set M365_CLIENT_ID in ~/.cursor/mcp.json env, then call graph_login (delegated) or set M365_CLIENT_SECRET + M365_AUTH_MODE=app-only.",
  };

  if (!cfg.graphConfigured) return base;

  if (cfg.authMode === "app-only") {
    if (!cfg.appOnlyConfigured) {
      return {
        ...base,
        setupHint:
          "App-only mode needs M365_CLIENT_ID, M365_CLIENT_SECRET, and M365_TENANT_ID (directory GUID).",
      };
    }
    try {
      await getAccessToken();
      return { ...base, loggedIn: true, account: "app-only client credentials" };
    } catch {
      return base;
    }
  }

  try {
    const app = getPca();
    const accounts = await app.getTokenCache().getAllAccounts();
    if (accounts.length === 0) return base;
    return {
      ...base,
      loggedIn: true,
      account: accounts[0].username,
    };
  } catch {
    return base;
  }
}

export type DeviceCodePrompt = {
  userCode: string;
  verificationUri: string;
  message: string;
  expiresIn: number;
};

export async function loginDeviceCode(): Promise<{
  success: boolean;
  account?: string;
  prompt: DeviceCodePrompt | null;
  message: string;
}> {
  const cfg = getConfig();
  if (cfg.authMode === "app-only") {
    try {
      await getAccessToken();
      return {
        success: true,
        account: "app-only",
        prompt: null,
        message: "App-only mode: acquired client-credentials token (no device login needed).",
      };
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err);
      return { success: false, prompt: null, message: msg };
    }
  }

  requireClientId();
  const app = getPca();
  let prompt: DeviceCodePrompt | null = null;

  const deviceCodeRequest: DeviceCodeRequest = {
    scopes: getGraphScopes(),
    deviceCodeCallback: (response) => {
      prompt = {
        userCode: response.userCode,
        verificationUri: response.verificationUri,
        message: response.message,
        expiresIn: response.expiresIn,
      };
      console.error(`[m365-files] ${response.message}`);
    },
  };

  try {
    const result = await app.acquireTokenByDeviceCode(deviceCodeRequest);
    if (!result) {
      return { success: false, prompt, message: "Login failed: no token returned." };
    }
    return {
      success: true,
      account: result.account?.username,
      prompt,
      message: `Signed in as ${result.account?.username ?? "unknown"}.`,
    };
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    return { success: false, prompt, message: `Login failed: ${msg}` };
  }
}

export async function logout(): Promise<{ cleared: boolean; message: string }> {
  const { tokenCachePath, graphConfigured, authMode } = getConfig();
  appOnlyToken = null;
  cca = null;
  if (!graphConfigured) {
    return { cleared: false, message: "Graph not configured; nothing to clear." };
  }
  if (authMode === "app-only") {
    return { cleared: true, message: "Cleared app-only token cache (in-memory)." };
  }
  try {
    const app = getPca();
    const accounts = await app.getTokenCache().getAllAccounts();
    for (const account of accounts) {
      await app.getTokenCache().removeAccount(account);
    }
  } catch {
    // ignore
  }
  pca = null;
  try {
    await unlink(tokenCachePath);
  } catch {
    // ignore
  }
  return { cleared: true, message: "Logged out and cleared delegated token cache." };
}

export async function getAccessToken(): Promise<string> {
  const cfg = getConfig();
  requireClientId();

  if (cfg.authMode === "app-only") {
    const now = Date.now();
    if (appOnlyToken && appOnlyToken.expiresOn > now + 60_000) {
      return appOnlyToken.token;
    }
    const app = getCca();
    const result = await app.acquireTokenByClientCredential({
      scopes: GRAPH_APP_SCOPES,
    });
    if (!result?.accessToken) {
      throw new Error("Failed to acquire app-only Graph token. Check secret and app permissions.");
    }
    appOnlyToken = {
      token: result.accessToken,
      expiresOn: result.expiresOn?.getTime() ?? now + 3_500_000,
    };
    return result.accessToken;
  }

  const app = getPca();
  const accounts = await app.getTokenCache().getAllAccounts();
  if (accounts.length === 0) {
    throw new Error(
      "Not signed in. Call graph_login and complete the device-code flow, or set M365_AUTH_MODE=app-only with a client secret.",
    );
  }
  const result = await app.acquireTokenSilent({
    account: accounts[0],
    scopes: getGraphScopes(),
  });
  if (!result?.accessToken) {
    throw new Error("Failed to acquire Graph access token. Try graph_login again.");
  }
  return result.accessToken;
}
