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
    vi.stubGlobal(
      "fetch",
      vi.fn(async () =>
        new Response(JSON.stringify({ displayName: "Ada" }), {
          status: 200,
          headers: { "Content-Type": "application/json" },
        }),
      ),
    );
    const result = await graphRequest({ path: "/me" });
    expect(result.status).toBe(200);
    expect(result.body).toEqual({ displayName: "Ada" });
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
