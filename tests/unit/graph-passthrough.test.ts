import { afterEach, describe, expect, it, vi } from "vitest";

vi.mock("../../src/graph/auth.js", () => ({
  getAccessToken: vi.fn(async () => "fake-token"),
}));

import { graphBatch, graphRequest } from "../../src/graph/passthrough.js";
import { sharePointSearch } from "../../src/graph/client.js";

describe("graph passthrough + sharepoint search (mocked)", () => {
  afterEach(() => {
    vi.unstubAllGlobals();
    vi.clearAllMocks();
  });

  it("graphRequest returns JSON body", async () => {
    const fetchMock = vi.fn(async () =>
      new Response(JSON.stringify({ displayName: "Ada" }), {
        status: 200,
        headers: { "Content-Type": "application/json" },
      }),
    );
    vi.stubGlobal("fetch", fetchMock);
    const result = await graphRequest({ path: "/me" });
    expect(result.status).toBe(200);
    expect(result.body).toEqual({ displayName: "Ada" });
    const [url, init] = fetchMock.mock.calls[0] as [string, RequestInit];
    expect(url).toBe("https://graph.microsoft.com/v1.0/me");
    expect(new Headers(init.headers).get("Authorization")).toBe("Bearer fake-token");
  });

  it("refuses to send the token to another host", async () => {
    const fetchMock = vi.fn();
    vi.stubGlobal("fetch", fetchMock);
    await expect(graphRequest({ path: "https://attacker.example/steal" })).rejects.toThrow(
      /graph\.microsoft\.com/,
    );
    await expect(
      graphRequest({ path: "https://graph.microsoft.com.evil.example/me" }),
    ).rejects.toThrow(/graph\.microsoft\.com/);
    expect(fetchMock).not.toHaveBeenCalled();
  });

  it("graphBatch rejects absolute request URLs", async () => {
    const fetchMock = vi.fn();
    vi.stubGlobal("fetch", fetchMock);
    await expect(
      graphBatch([{ id: "1", method: "GET", url: "https://attacker.example/me" }]),
    ).rejects.toThrow(/relative/i);
    expect(fetchMock).not.toHaveBeenCalled();
  });

  it("graphBatch posts to /$batch", async () => {
    const fetchMock = vi.fn(async () =>
      new Response(JSON.stringify({ responses: [{ id: "1", status: 200 }] }), {
        status: 200,
        headers: { "Content-Type": "application/json" },
      }),
    );
    vi.stubGlobal("fetch", fetchMock);
    const body = await graphBatch([{ id: "1", method: "GET", url: "/me" }]);
    expect(body).toEqual({ responses: [{ id: "1", status: 200 }] });
    expect(String(fetchMock.mock.calls[0]?.[0])).toContain("/$batch");
  });

  it("sharePointSearch maps hits", async () => {
    vi.stubGlobal(
      "fetch",
      vi.fn(async () =>
        new Response(
          JSON.stringify({
            value: [
              {
                hitsContainers: [
                  {
                    hits: [
                      {
                        summary: "budget",
                        resource: {
                          id: "i1",
                          name: "plan.xlsx",
                          file: {},
                          parentReference: { driveId: "d1" },
                        },
                      },
                    ],
                  },
                ],
              },
            ],
          }),
          { status: 200, headers: { "Content-Type": "application/json" } },
        ),
      ),
    );
    const items = await sharePointSearch("budget");
    expect(items).toHaveLength(1);
    expect(items[0].name).toBe("plan.xlsx");
    expect(items[0].summary).toBe("budget");
  });
});
