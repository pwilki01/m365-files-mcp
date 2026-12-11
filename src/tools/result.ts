import { jsonResult } from "../util/limits.js";

export function text(data: unknown) {
  return {
    content: [
      {
        type: "text" as const,
        text: typeof data === "string" ? data : jsonResult(data),
      },
    ],
  };
}

export function err(e: unknown) {
  const message = e instanceof Error ? e.message : String(e);
  return {
    content: [{ type: "text" as const, text: jsonResult({ error: message }) }],
    isError: true as const,
  };
}
