import { readFile } from "node:fs/promises";
import { basename } from "node:path";
import { graphFetch } from "./client.js";

export async function uploadDriveFile(options: {
  /** Destination folder path under drive root, e.g. Documents */
  folderPath?: string;
  driveId?: string;
  parentItemId?: string;
  /** Local file path to upload */
  localPath: string;
  /** Override remote filename */
  fileName?: string;
}): Promise<{
  id: string;
  name: string;
  size?: number;
  webUrl?: string;
  driveId?: string;
}> {
  const fileName = options.fileName ?? basename(options.localPath);
  const data = await readFile(options.localPath);

  let uploadPath: string;
  if (options.driveId && options.parentItemId) {
    uploadPath = `/drives/${options.driveId}/items/${options.parentItemId}:/${encodeURIComponent(fileName)}:/content`;
  } else {
    const folder = (options.folderPath ?? "").replace(/^\/+|\/+$/g, "");
    const remote = folder
      ? `${folder.split("/").map(encodeURIComponent).join("/")}/${encodeURIComponent(fileName)}`
      : encodeURIComponent(fileName);
    uploadPath = `/me/drive/root:/${remote}:/content`;
  }

  const res = await graphFetch(uploadPath, {
    method: "PUT",
    headers: {
      "Content-Type": "application/octet-stream",
    },
    body: data,
  });
  const item = (await res.json()) as Record<string, unknown>;
  const parent = item.parentReference as { driveId?: string } | undefined;
  return {
    id: String(item.id ?? ""),
    name: String(item.name ?? fileName),
    size: typeof item.size === "number" ? item.size : data.length,
    webUrl: typeof item.webUrl === "string" ? item.webUrl : undefined,
    driveId: parent?.driveId,
  };
}
