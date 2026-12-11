import { detectKind } from "../parse/detect.js";
import type { OfficeKind } from "../types.js";
import { getAccessToken } from "./auth.js";
import { resolveGraphUrl } from "./url.js";

const GRAPH = "https://graph.microsoft.com/v1.0";

export async function graphFetch(
  path: string,
  init: RequestInit = {},
): Promise<Response> {
  const url = resolveGraphUrl(path, GRAPH);
  const token = await getAccessToken();
  const headers = new Headers(init.headers);
  headers.set("Authorization", `Bearer ${token}`);
  if (!headers.has("Accept")) {
    headers.set("Accept", "application/json");
  }
  const res = await fetch(url, { ...init, headers });
  if (!res.ok) {
    const body = await res.text().catch(() => "");
    throw new Error(`Graph ${res.status} ${res.statusText}: ${body.slice(0, 500)}`);
  }
  return res;
}

export type DriveItemSummary = {
  id: string;
  name: string;
  size?: number;
  webUrl?: string;
  driveId?: string;
  folder?: boolean;
  file?: boolean;
  mimeType?: string;
  kind?: OfficeKind;
  parentPath?: string;
  summary?: string;
};

function summarizeItem(item: Record<string, unknown>, driveIdHint?: string): DriveItemSummary {
  const parentRef = item.parentReference as { driveId?: string; path?: string } | undefined;
  const file = item.file as { mimeType?: string } | undefined;
  const name = String(item.name ?? "");
  return {
    id: String(item.id ?? ""),
    name,
    size: typeof item.size === "number" ? item.size : undefined,
    webUrl: typeof item.webUrl === "string" ? item.webUrl : undefined,
    driveId: driveIdHint ?? parentRef?.driveId,
    folder: Boolean(item.folder),
    file: Boolean(item.file),
    mimeType: file?.mimeType,
    kind: detectKind(name),
    parentPath: parentRef?.path,
  };
}

function isOfficeOrPdf(kind?: OfficeKind): boolean {
  return kind === "docx" || kind === "xlsx" || kind === "pdf" || kind === "pptx";
}

export async function searchOfficeFiles(
  query: string,
  top: number = 25,
): Promise<DriveItemSummary[]> {
  const q = encodeURIComponent(query);
  const res = await graphFetch(
    `/me/drive/root/search(q='${q}')?$top=${Math.min(Math.max(top, 1), 50)}`,
  );
  const data = (await res.json()) as { value?: Record<string, unknown>[] };
  return (data.value ?? [])
    .map((i) => summarizeItem(i))
    .filter((i) => i.file && isOfficeOrPdf(i.kind));
}

/**
 * SharePoint / OneDrive KQL search via Graph Search API (sapientsai-style).
 */
export async function sharePointSearch(
  query: string,
  options: { top?: number; region?: string } = {},
): Promise<DriveItemSummary[]> {
  const top = Math.min(Math.max(options.top ?? 25, 1), 50);
  const body = {
    requests: [
      {
        entityTypes: ["driveItem"],
        query: { queryString: query },
        from: 0,
        size: top,
        ...(options.region
          ? { region: options.region }
          : {}),
      },
    ],
  };
  const res = await graphFetch("/search/query", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(body),
  });
  const data = (await res.json()) as {
    value?: Array<{
      hitsContainers?: Array<{
        hits?: Array<{
          resource?: Record<string, unknown>;
          summary?: string;
        }>;
      }>;
    }>;
  };

  const items: DriveItemSummary[] = [];
  for (const container of data.value ?? []) {
    for (const hitContainer of container.hitsContainers ?? []) {
      for (const hit of hitContainer.hits ?? []) {
        if (!hit.resource) continue;
        const summary = summarizeItem(hit.resource);
        if (hit.summary) summary.summary = hit.summary;
        if (summary.folder || isOfficeOrPdf(summary.kind) || summary.file) {
          items.push(summary);
        }
      }
    }
  }
  return items.filter((i) => i.folder || isOfficeOrPdf(i.kind));
}

export async function listFolder(options: {
  path?: string;
  driveId?: string;
  itemId?: string;
}): Promise<DriveItemSummary[]> {
  let apiPath: string;
  if (options.driveId && options.itemId) {
    apiPath = `/drives/${options.driveId}/items/${options.itemId}/children`;
  } else if (options.path) {
    const p = options.path.replace(/^\/+/, "").replace(/\/+$/, "");
    if (p) {
      const segments = p.split("/").map(encodeURIComponent).join("/");
      apiPath = `/me/drive/root:/${segments}:/children`;
    } else {
      apiPath = `/me/drive/root/children`;
    }
  } else {
    apiPath = `/me/drive/root/children`;
  }

  const res = await graphFetch(apiPath);
  const data = (await res.json()) as { value?: Record<string, unknown>[] };
  return (data.value ?? []).map((i) => summarizeItem(i, options.driveId));
}

export async function downloadDriveItem(options: {
  path?: string;
  driveId?: string;
  itemId?: string;
}): Promise<{
  name: string;
  size: number;
  buffer: Buffer;
  kind: OfficeKind;
  driveId?: string;
  itemId?: string;
  webUrl?: string;
}> {
  let metaPath: string;
  let contentPath: string;

  if (options.driveId && options.itemId) {
    metaPath = `/drives/${options.driveId}/items/${options.itemId}`;
    contentPath = `/drives/${options.driveId}/items/${options.itemId}/content`;
  } else if (options.path) {
    const p = options.path.replace(/^\/+/, "").replace(/\/+$/, "");
    const segments = p.split("/").map(encodeURIComponent).join("/");
    metaPath = `/me/drive/root:/${segments}`;
    contentPath = `/me/drive/root:/${segments}:/content`;
  } else {
    throw new Error("Provide path, or driveId + itemId");
  }

  const metaRes = await graphFetch(metaPath);
  const meta = (await metaRes.json()) as Record<string, unknown>;
  const summary = summarizeItem(meta, options.driveId);

  const contentRes = await graphFetch(contentPath, {
    headers: { Accept: "*/*" },
  });
  const ab = await contentRes.arrayBuffer();
  const buffer = Buffer.from(ab);
  const kind = detectKind(summary.name, buffer);

  return {
    name: summary.name,
    size: summary.size ?? buffer.length,
    buffer,
    kind,
    driveId: summary.driveId,
    itemId: summary.id,
    webUrl: summary.webUrl,
  };
}
