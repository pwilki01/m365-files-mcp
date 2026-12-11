const GRAPH_HOST = "graph.microsoft.com";

/**
 * Resolve a Graph path or absolute URL and refuse anything that is not
 * https://graph.microsoft.com. The bearer token must never leave that host.
 * Returns the request string unchanged when it is already safe, so Graph
 * path syntax such as search(q='...') is not re-encoded.
 */
export function resolveGraphUrl(pathOrUrl: string, base: string): string {
  const raw = pathOrUrl.trim();
  if (!raw) {
    throw new Error("Graph path is empty");
  }

  if (raw.includes("\\") || raw.startsWith("//") || isNonHttpScheme(raw)) {
    throw new Error("Graph requests are limited to https://graph.microsoft.com");
  }

  const candidate = /^https?:\/\//i.test(raw)
    ? raw
    : `${base}${raw.startsWith("/") ? raw : `/${raw}`}`;

  let url: URL;
  try {
    url = new URL(candidate);
  } catch {
    throw new Error("Invalid Graph URL");
  }

  if (url.protocol !== "https:" || url.hostname !== GRAPH_HOST) {
    throw new Error("Graph requests are limited to https://graph.microsoft.com");
  }
  if (url.username !== "" || url.password !== "") {
    throw new Error("Graph URL must not include credentials");
  }
  if (url.port !== "" && url.port !== "443") {
    throw new Error("Graph requests must use the default HTTPS port");
  }

  return candidate;
}

/** $batch request URLs are relative to the Graph version root, never absolute. */
export function graphBatchRequestUrl(url: string): string {
  const raw = url.trim();
  if (!raw) {
    throw new Error("Graph batch URL is empty");
  }
  if (raw.startsWith("//") || /^[a-z][a-z0-9+.-]*:/i.test(raw)) {
    throw new Error(
      "Graph batch URLs must be relative paths such as /me. Absolute URLs are not accepted.",
    );
  }

  const relative = raw.startsWith("/") ? raw : `/${raw}`;
  assertRelativeBatchPath(relative);
  return relative;
}

function isNonHttpScheme(value: string): boolean {
  return /^[a-z][a-z0-9+.-]*:/i.test(value) && !/^https?:\/\//i.test(value);
}

function assertRelativeBatchPath(path: string): void {
  let current = path;
  for (let i = 0; i < 5; i++) {
    assertSafeRelative(current);
    const decoded = decodeBatchPath(current);
    if (decoded === null || decoded === current) return;
    current = decoded;
  }
  assertSafeRelative(current);
}

function assertSafeRelative(path: string): void {
  if (
    !path.startsWith("/") ||
    path.startsWith("//") ||
    path.includes("\\") ||
    /^\/[a-z][a-z0-9+.-]*:/i.test(path)
  ) {
    throw new Error(
      "Graph batch URLs must be relative paths such as /me. Absolute URLs are not accepted.",
    );
  }
}

/** Returns null when the path contains a literal % that is not an escape. */
function decodeBatchPath(value: string): string | null {
  try {
    return decodeURIComponent(value);
  } catch {
    return null;
  }
}
