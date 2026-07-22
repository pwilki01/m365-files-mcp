import { graphFetch } from "./client.js";

export type WorkbookSession = {
  id: string;
  persistChanges: boolean;
};

function workbookBase(options: { driveId?: string; itemId?: string; path?: string }): string {
  if (options.driveId && options.itemId) {
    return `/drives/${options.driveId}/items/${options.itemId}/workbook`;
  }
  if (options.path) {
    const p = options.path.replace(/^\/+/, "").replace(/\/+$/, "");
    const segments = p.split("/").map(encodeURIComponent).join("/");
    return `/me/drive/root:/${segments}:/workbook`;
  }
  throw new Error("Provide path or driveId+itemId for workbook operations");
}

function sessionHeaders(sessionId?: string): HeadersInit {
  return sessionId ? { "Workbook-Session-Id": sessionId } : {};
}

export async function createWorkbookSession(options: {
  driveId?: string;
  itemId?: string;
  path?: string;
  persistChanges?: boolean;
}): Promise<WorkbookSession> {
  const base = workbookBase(options);
  const persistChanges = options.persistChanges ?? false;
  const res = await graphFetch(`${base}/createSession`, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ persistChanges }),
  });
  const data = (await res.json()) as { id: string };
  return { id: data.id, persistChanges };
}

export async function closeWorkbookSession(options: {
  driveId?: string;
  itemId?: string;
  path?: string;
  sessionId: string;
}): Promise<void> {
  const base = workbookBase(options);
  await graphFetch(`${base}/closeSession`, {
    method: "POST",
    headers: {
      "Content-Type": "application/json",
      ...sessionHeaders(options.sessionId),
    },
    body: "{}",
  });
}

export async function listWorkbookWorksheets(options: {
  driveId?: string;
  itemId?: string;
  path?: string;
  sessionId?: string;
}): Promise<Array<{ id: string; name: string; position: number; visibility: string }>> {
  const base = workbookBase(options);
  const res = await graphFetch(`${base}/worksheets`, {
    headers: sessionHeaders(options.sessionId),
  });
  const data = (await res.json()) as {
    value?: Array<{ id: string; name: string; position: number; visibility: string }>;
  };
  return data.value ?? [];
}

export async function getWorkbookRange(options: {
  driveId?: string;
  itemId?: string;
  path?: string;
  sessionId?: string;
  sheet: string;
  address: string;
}): Promise<{
  address: string;
  values: unknown[][];
  text: string[][];
  formulas?: unknown[][];
}> {
  const base = workbookBase(options);
  const sheet = encodeURIComponent(options.sheet);
  const address = encodeURIComponent(options.address);
  const res = await graphFetch(
    `${base}/worksheets('${sheet}')/range(address='${address}')?$select=address,values,text,formulas`,
    { headers: sessionHeaders(options.sessionId) },
  );
  return (await res.json()) as {
    address: string;
    values: unknown[][];
    text: string[][];
    formulas?: unknown[][];
  };
}

export async function updateWorkbookRange(options: {
  driveId?: string;
  itemId?: string;
  path?: string;
  sessionId?: string;
  sheet: string;
  address: string;
  values: unknown[][];
}): Promise<{ address: string; values: unknown[][] }> {
  const base = workbookBase(options);
  const sheet = encodeURIComponent(options.sheet);
  const address = encodeURIComponent(options.address);
  const res = await graphFetch(
    `${base}/worksheets('${sheet}')/range(address='${address}')`,
    {
      method: "PATCH",
      headers: {
        "Content-Type": "application/json",
        ...sessionHeaders(options.sessionId),
      },
      body: JSON.stringify({ values: options.values }),
    },
  );
  return (await res.json()) as { address: string; values: unknown[][] };
}
