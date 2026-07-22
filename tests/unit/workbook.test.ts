import { afterEach, describe, expect, it, vi } from "vitest";

vi.mock("../../src/graph/auth.js", () => ({
  getAccessToken: vi.fn(async () => "fake-token"),
}));

import {
  createWorkbookSession,
  getWorkbookRange,
  listWorkbookWorksheets,
} from "../../src/graph/workbook.js";

describe("graph workbook API (mocked)", () => {
  afterEach(() => {
    vi.unstubAllGlobals();
    vi.clearAllMocks();
  });

  it("createWorkbookSession posts createSession", async () => {
    const fetchMock = vi.fn(async () =>
      new Response(JSON.stringify({ id: "sess-1" }), {
        status: 200,
        headers: { "Content-Type": "application/json" },
      }),
    );
    vi.stubGlobal("fetch", fetchMock);
    const session = await createWorkbookSession({
      driveId: "d1",
      itemId: "i1",
      persistChanges: true,
    });
    expect(session.id).toBe("sess-1");
    expect(String(fetchMock.mock.calls[0]?.[0])).toContain("createSession");
  });

  it("listWorkbookWorksheets and getWorkbookRange", async () => {
    vi.stubGlobal(
      "fetch",
      vi.fn(async (url: string) => {
        if (String(url).includes("/worksheets") && !String(url).includes("range")) {
          return new Response(
            JSON.stringify({
              value: [{ id: "1", name: "Sheet1", position: 0, visibility: "Visible" }],
            }),
            { status: 200, headers: { "Content-Type": "application/json" } },
          );
        }
        return new Response(
          JSON.stringify({
            address: "Sheet1!A1:B2",
            values: [[1, 2], [3, 4]],
            text: [["1", "2"], ["3", "4"]],
          }),
          { status: 200, headers: { "Content-Type": "application/json" } },
        );
      }),
    );
    const sheets = await listWorkbookWorksheets({ driveId: "d", itemId: "i" });
    expect(sheets[0].name).toBe("Sheet1");
    const range = await getWorkbookRange({
      driveId: "d",
      itemId: "i",
      sheet: "Sheet1",
      address: "A1:B2",
    });
    expect(range.values[0]).toEqual([1, 2]);
  });
});
