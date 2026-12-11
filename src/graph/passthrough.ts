import { getAccessToken } from "./auth.js";
import { graphBatchRequestUrl, resolveGraphUrl } from "./url.js";

const GRAPH_V1 = "https://graph.microsoft.com/v1.0";
const GRAPH_BETA = "https://graph.microsoft.com/beta";

export type GraphHttpMethod = "GET" | "POST" | "PUT" | "PATCH" | "DELETE";

function baseUrl(apiVersion: "v1.0" | "beta"): string {
  return apiVersion === "beta" ? GRAPH_BETA : GRAPH_V1;
}

/**
 * Generic Microsoft Graph passthrough (sapientsai-style escape hatch).
 * Path should be relative (e.g. /me/drive/root/children) or an absolute
 * https://graph.microsoft.com URL. Any other host is rejected before the
 * access token is read.
 */
export async function graphRequest(options: {
  method?: GraphHttpMethod;
  path: string;
  body?: unknown;
  apiVersion?: "v1.0" | "beta";
  headers?: Record<string, string>;
}): Promise<{
  status: number;
  headers: Record<string, string>;
  body: unknown;
}> {
  const method = options.method ?? "GET";
  const apiVersion = options.apiVersion ?? "v1.0";
  const url = resolveGraphUrl(options.path, baseUrl(apiVersion));
  const token = await getAccessToken();

  const headers = new Headers(options.headers);
  headers.set("Authorization", `Bearer ${token}`);
  if (options.body !== undefined && !headers.has("Content-Type")) {
    headers.set("Content-Type", "application/json");
  }
  if (!headers.has("Accept")) {
    headers.set("Accept", "application/json");
  }

  const res = await fetch(url, {
    method,
    headers,
    body:
      options.body === undefined
        ? undefined
        : typeof options.body === "string"
          ? options.body
          : JSON.stringify(options.body),
  });

  const contentType = res.headers.get("content-type") ?? "";
  let body: unknown;
  if (contentType.includes("application/json")) {
    body = await res.json().catch(() => null);
  } else {
    const text = await res.text();
    body = text.length > 50_000 ? text.slice(0, 50_000) + "\n…[truncated]" : text;
  }

  const outHeaders: Record<string, string> = {};
  res.headers.forEach((v, k) => {
    if (k.toLowerCase() === "authorization") return;
    outHeaders[k] = v;
  });

  if (!res.ok) {
    throw new Error(
      `Graph ${res.status} ${res.statusText}: ${typeof body === "string" ? body.slice(0, 500) : JSON.stringify(body).slice(0, 500)}`,
    );
  }

  return { status: res.status, headers: outHeaders, body };
}

/** Graph $batch — up to 20 requests. */
export async function graphBatch(
  requests: Array<{
    id: string;
    method: GraphHttpMethod;
    url: string;
    headers?: Record<string, string>;
    body?: unknown;
  }>,
  apiVersion: "v1.0" | "beta" = "v1.0",
): Promise<unknown> {
  if (requests.length === 0) {
    throw new Error("batch requires at least one request");
  }
  if (requests.length > 20) {
    throw new Error("Graph $batch allows at most 20 requests");
  }
  const result = await graphRequest({
    method: "POST",
    path: "/$batch",
    apiVersion,
    body: {
      requests: requests.map((r) => ({
        id: r.id,
        method: r.method,
        url: graphBatchRequestUrl(r.url),
        headers: r.headers,
        body: r.body,
      })),
    },
  });
  return result.body;
}
