import { afterEach, describe, expect, it } from "vitest";
import { getConfig, GRAPH_SCOPES } from "../../src/config.js";

describe("getConfig", () => {
  const keys = ["M365_CLIENT_ID", "M365_TENANT_ID", "M365_FILES_CONFIG_DIR", "M365_AUTH_MODE"] as const;
  const previous: Record<string, string | undefined> = {};

  afterEach(() => {
    for (const key of keys) {
      if (previous[key] === undefined) {
        delete process.env[key];
      } else {
        process.env[key] = previous[key];
      }
      delete previous[key];
    }
  });

  function stash(key: (typeof keys)[number]) {
    previous[key] = process.env[key];
  }

  it("reports graph unconfigured without client id", () => {
    stash("M365_CLIENT_ID");
    stash("M365_TENANT_ID");
    stash("M365_AUTH_MODE");
    delete process.env.M365_CLIENT_ID;
    delete process.env.M365_TENANT_ID;
    delete process.env.M365_AUTH_MODE;
    const cfg = getConfig();
    expect(cfg.graphConfigured).toBe(false);
    expect(cfg.authMode).toBe("delegated");
    expect(cfg.tenantId).toBe("common");
    expect(cfg.tokenCachePath).toContain("m365-files-mcp");
  });

  it("reads client id and custom tenant/config dir", () => {
    stash("M365_CLIENT_ID");
    stash("M365_TENANT_ID");
    stash("M365_FILES_CONFIG_DIR");
    stash("M365_AUTH_MODE");
    process.env.M365_CLIENT_ID = "  abc-123  ";
    process.env.M365_TENANT_ID = "contoso.onmicrosoft.com";
    process.env.M365_FILES_CONFIG_DIR = "/tmp/m365-test-cache";
    process.env.M365_AUTH_MODE = "app-only";
    const cfg = getConfig();
    expect(cfg.clientId).toBe("abc-123");
    expect(cfg.graphConfigured).toBe(true);
    expect(cfg.tenantId).toBe("contoso.onmicrosoft.com");
    expect(cfg.authMode).toBe("app-only");
    expect(cfg.tokenCachePath).toBe("/tmp/m365-test-cache/token-cache.json");
  });

  it("exposes Graph scopes", () => {
    expect(GRAPH_SCOPES).toContain("Files.Read");
    expect(GRAPH_SCOPES).toContain("Sites.Read.All");
  });
});
