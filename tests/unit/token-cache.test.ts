import { mkdtemp, mkdir, rm, stat, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { writeRestrictedFile } from "../../src/graph/auth.js";

const dirs: string[] = [];

describe("token cache permissions", () => {
  afterEach(async () => {
    await Promise.all(dirs.splice(0).map((dir) => rm(dir, { recursive: true, force: true })));
  });

  it("creates the cache directory as 0700 and the file as 0600", async () => {
    const root = await mkdtemp(join(tmpdir(), "m365-cache-"));
    dirs.push(root);
    const file = join(root, "m365-files-mcp", "token-cache.json");
    await writeRestrictedFile(file, '{"Account":{}}');

    expect((await stat(join(root, "m365-files-mcp"))).mode & 0o777).toBe(0o700);
    expect((await stat(file)).mode & 0o777).toBe(0o600);
  });

  it("tightens an existing world-readable cache", async () => {
    const root = await mkdtemp(join(tmpdir(), "m365-cache-"));
    dirs.push(root);
    const dir = join(root, "m365-files-mcp");
    const file = join(dir, "token-cache.json");
    await mkdir(dir, { recursive: true, mode: 0o755 });
    await writeFile(file, "old", { mode: 0o644 });

    await writeRestrictedFile(file, '{"Account":{}}');

    expect((await stat(dir)).mode & 0o777).toBe(0o700);
    expect((await stat(file)).mode & 0o777).toBe(0o600);
  });
});
