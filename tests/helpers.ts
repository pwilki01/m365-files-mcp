import { existsSync } from "node:fs";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";

export function projectRoot(): string {
  let dir = dirname(fileURLToPath(import.meta.url));
  for (let i = 0; i < 5; i++) {
    if (existsSync(join(dir, "package.json")) && existsSync(join(dir, "fixtures"))) {
      return dir;
    }
    dir = join(dir, "..");
  }
  throw new Error("Could not locate project root");
}

export function fixturePath(name: string): string {
  return join(projectRoot(), "fixtures", name);
}
