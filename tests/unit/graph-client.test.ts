import { afterEach, describe, expect, it, vi } from "vitest";

vi.mock("../../src/graph/auth.js", () => ({
  getAccessToken: vi.fn(async () => "fake-token"),
}));

import { listFolder, searchOfficeFiles } from "../../src/graph/client.js";

describe("graph client (mocked fetch)", () => {
  afterEach(() => {
    vi.unstubAllGlobals();
    vi.clearAllMocks();
  });

  it("searchOfficeFiles filters to docx/xlsx", async () => {
    vi.stubGlobal(
      "fetch",
      vi.fn(async () =>
        new Response(
          JSON.stringify({
            value: [
              {
                id: "1",
                name: "a.docx",
                size: 10,
                file: { mimeType: "application/vnd..." },
                parentReference: { driveId: "d1" },
              },
              {
                id: "2",
                name: "readme.txt",
                size: 5,
                file: { mimeType: "text/plain" },
                parentReference: { driveId: "d1" },
              },
              {
                id: "3",
                name: "b.xlsx",
                size: 20,
                file: { mimeType: "application/vnd..." },
                parentReference: { driveId: "d1" },
              },
              {
                id: "4",
                name: "folder",
                folder: {},
                parentReference: { driveId: "d1" },
              },
            ],
          }),
          { status: 200, headers: { "Content-Type": "application/json" } },
        ),
      ),
    );

    const items = await searchOfficeFiles("budget");
    expect(items).toHaveLength(2);
    expect(items.map((i) => i.name).sort()).toEqual(["a.docx", "b.xlsx"]);
    expect(items[0].kind).toBe("docx");
  });

  it("listFolder maps children", async () => {
    vi.stubGlobal(
      "fetch",
      vi.fn(async () =>
        new Response(
          JSON.stringify({
            value: [
              {
                id: "f1",
                name: "Docs",
                folder: {},
                parentReference: { driveId: "drive" },
              },
            ],
          }),
          { status: 200 },
        ),
      ),
    );

    const items = await listFolder({ path: "" });
    expect(items).toHaveLength(1);
    expect(items[0].folder).toBe(true);
    expect(items[0].name).toBe("Docs");
  });

  it("surfaces Graph HTTP errors", async () => {
    vi.stubGlobal(
      "fetch",
      vi.fn(async () => new Response("denied", { status: 403, statusText: "Forbidden" })),
    );
    await expect(searchOfficeFiles("x")).rejects.toThrow(/Graph 403/);
  });
});
