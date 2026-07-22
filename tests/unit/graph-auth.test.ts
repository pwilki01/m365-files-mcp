import { afterEach, describe, expect, it, vi } from "vitest";
import { getAuthStatus, logout } from "../../src/graph/auth.js";

describe("graph auth (no credentials)", () => {
  const prevClient = process.env.M365_CLIENT_ID;

  afterEach(() => {
    if (prevClient === undefined) delete process.env.M365_CLIENT_ID;
    else process.env.M365_CLIENT_ID = prevClient;
    vi.restoreAllMocks();
  });

  it("getAuthStatus explains missing client id", async () => {
    delete process.env.M365_CLIENT_ID;
    const status = await getAuthStatus();
    expect(status.configured).toBe(false);
    expect(status.loggedIn).toBe(false);
    expect(status.setupHint).toMatch(/M365_CLIENT_ID/);
  });

  it("logout is a no-op when not configured", async () => {
    delete process.env.M365_CLIENT_ID;
    const result = await logout();
    expect(result.cleared).toBe(false);
    expect(result.message).toMatch(/not configured/i);
  });
});
