import { z } from "zod";

export const CONFIRM_PARAM_DESCRIPTION =
  "Set to true only after the user explicitly confirms this write/edit/delete. Do not set true on your own.";

/** Optional boolean; tools must call requireUserConfirm before mutating. */
export const confirmSchema = z
  .boolean()
  .optional()
  .describe(CONFIRM_PARAM_DESCRIPTION);

export function isMutatingHttpMethod(method: string | undefined): boolean {
  const m = (method ?? "GET").toUpperCase();
  return m !== "GET" && m !== "HEAD" && m !== "OPTIONS";
}

/**
 * Hard gate for mutating tools. Throws unless confirm === true.
 * Agents should ask the user, then retry with confirm=true.
 */
export function requireUserConfirm(
  confirm: boolean | undefined,
  actionSummary: string,
): void {
  if (confirm === true) return;
  throw new Error(
    `Confirmation required before ${actionSummary}. Ask the user to approve this write/edit/delete, then retry with confirm=true.`,
  );
}
