import { mkdtemp, readdir, readFile, rm, writeFile, access } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join, dirname } from "node:path";
import { fileURLToPath } from "node:url";
import { execFile } from "node:child_process";
import { promisify } from "node:util";
import JSZip from "jszip";
import * as CFB from "cfb";
import { ovbaDecompress } from "./ovba.js";

const execFileAsync = promisify(execFile);

export type VbaModule = {
  name: string;
  filename: string;
  source: string;
};

async function findExtractorBin(): Promise<string> {
  let dir = dirname(fileURLToPath(import.meta.url));
  for (let i = 0; i < 8; i++) {
    const candidate = join(
      dir,
      "node_modules",
      "vba-extractor",
      "dist",
      "bin",
      "vba-extractor.cjs",
    );
    try {
      await access(candidate);
      return candidate;
    } catch {
      dir = join(dir, "..");
    }
  }
  throw new Error("vba-extractor not found in node_modules");
}

/** Prefer vba-extractor CLI (reliable MS-OVBA). */
async function extractViaCli(xlsmPath: string): Promise<VbaModule[]> {
  const outDir = await mkdtemp(join(tmpdir(), "m365-vba-"));
  try {
    await execFileAsync(process.execPath, [await findExtractorBin(), "export", xlsmPath, outDir], {
      timeout: 60_000,
      maxBuffer: 10 * 1024 * 1024,
    });
    const files = await readdir(outDir);
    const modules: VbaModule[] = [];
    for (const file of files) {
      if (!/\.(bas|cls|frm)$/i.test(file)) continue;
      const source = await readFile(join(outDir, file), "utf8");
      modules.push({
        name: file.replace(/\.(bas|cls|frm)$/i, ""),
        filename: file,
        source,
      });
    }
    return modules;
  } finally {
    await rm(outDir, { recursive: true, force: true });
  }
}

/**
 * Fallback: unzip xl/vbaProject.bin, list CFB streams, try OVBA decompress
 * on VBA/* streams (best-effort if dir offsets unknown).
 */
async function extractViaCfb(buffer: Buffer): Promise<VbaModule[]> {
  const zip = await JSZip.loadAsync(buffer);
  const entry = zip.file("xl/vbaProject.bin");
  if (!entry) {
    throw new Error("No VBA project (xl/vbaProject.bin) — file is not macro-enabled or has no macros.");
  }
  const vbaBin = Buffer.from(await entry.async("uint8array"));
  const cfb = CFB.read(vbaBin, { type: "buffer" });
  const modules: VbaModule[] = [];
  const paths: string[] = Array.isArray(cfb.FullPaths) ? cfb.FullPaths : [];

  for (const entryName of paths) {
    const name = String(entryName);
    if (!/VBA\//i.test(name)) continue;
    const base = name.split("/").filter(Boolean).pop() ?? name;
    if (!base || /^dir$/i.test(base) || base.startsWith("_VBA_PROJECT") || base.startsWith("__SRP")) {
      continue;
    }
    const stream = CFB.find(cfb, name) ?? CFB.find(cfb, base);
    if (!stream || !stream.content) continue;
    const content = Buffer.from(stream.content as Buffer | Uint8Array | number[]);

    // Module source is typically OVBA-compressed after a small performance cache header;
    // try decompress at several offsets used in the wild.
    let source: string | null = null;
    for (const offset of [0, 1, 2, 16, 32, 48, 64]) {
      if (offset >= content.length) continue;
      try {
        const slice = content.subarray(offset);
        if (slice[0] !== 0x01) continue;
        const decompressed = ovbaDecompress(slice);
        const text = decompressed.toString("utf8");
        if (/Attribute\s+VB_/i.test(text) || /\b(Sub|Function|Property)\b/i.test(text)) {
          source = text.replace(/\0/g, "");
          break;
        }
      } catch {
        // try next offset
      }
    }
    if (source) {
      modules.push({ name: base, filename: `${base}.bas`, source });
    }
  }

  if (modules.length === 0) {
    throw new Error(
      "Found vbaProject.bin but could not decompress module source. Try a .xlsm exported with macros, or install/use vba-extractor.",
    );
  }
  return modules;
}

export async function extractVbaModules(
  input: { path?: string; buffer?: Buffer },
): Promise<{ modules: VbaModule[]; method: "cli" | "cfb" }> {
  if (input.path) {
    try {
      const modules = await extractViaCli(input.path);
      if (modules.length > 0) return { modules, method: "cli" };
    } catch (e) {
      // fall through to CFB if we have bytes
      if (!input.buffer) {
        const buffer = await readFile(input.path);
        const modules = await extractViaCfb(buffer);
        return { modules, method: "cfb" };
      }
    }
  }

  if (input.buffer) {
    // Write temp file for CLI when only buffer given
    const tmp = await mkdtemp(join(tmpdir(), "m365-xlsm-"));
    const xlsmPath = join(tmp, "book.xlsm");
    try {
      await writeFile(xlsmPath, input.buffer);
      try {
        const modules = await extractViaCli(xlsmPath);
        if (modules.length > 0) return { modules, method: "cli" };
      } catch {
        // CFB fallback
      }
      const modules = await extractViaCfb(input.buffer);
      return { modules, method: "cfb" };
    } finally {
      await rm(tmp, { recursive: true, force: true });
    }
  }

  throw new Error("Provide path or buffer to extract VBA");
}
