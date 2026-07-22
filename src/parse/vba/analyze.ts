export type VbaProcedure = {
  kind: "Sub" | "Function" | "Property";
  name: string;
  module: string;
  line: number;
  isEventHandler: boolean;
};

export type VbaReference = {
  kind: "object-model" | "external";
  pattern: string;
  module: string;
  line: number;
  snippet: string;
};

export type VbaAnalysis = {
  modules: Array<{ name: string; lineCount: number; procedureCount: number }>;
  procedures: VbaProcedure[];
  callGraph: Array<{ from: string; to: string }>;
  references: VbaReference[];
  summary: {
    moduleCount: number;
    procedureCount: number;
    eventHandlerCount: number;
    externalDependencyCount: number;
  };
};

const PROC_RE =
  /^\s*(?:(?:Public|Private|Friend)\s+)?(?:(?:Static)\s+)?(Sub|Function|Property\s+(?:Get|Let|Set))\s+(\w+)/gim;

const EVENT_RE = /_(Click|Change|BeforeDoubleClick|BeforeRightClick|SelectionChange|Activate|Deactivate|Open|Close|Calculate|FollowHyperlink|Workbook_|Worksheet_)/i;

const OBJECT_MODEL = [
  /\bApplication\./,
  /\bWorkbooks?\./,
  /\bWorksheets?\./,
  /\bActiveSheet\b/,
  /\bActiveWorkbook\b/,
  /\bRange\s*\(/,
  /\bCells\s*\(/,
  /\bThisWorkbook\b/,
];

const EXTERNAL = [
  { pattern: "CreateObject", re: /\bCreateObject\s*\(/i },
  { pattern: "GetObject", re: /\bGetObject\s*\(/i },
  { pattern: "Shell", re: /\bShell\s*\(/i },
  { pattern: "ADODB", re: /\bADODB\b/i },
  { pattern: "Scripting.FileSystemObject", re: /Scripting\.FileSystemObject/i },
  { pattern: "WScript.Shell", re: /WScript\.Shell/i },
  { pattern: "WinHttp", re: /\bWinHttp\b/i },
  { pattern: "MSXML", re: /\bMSXML/i },
  { pattern: "Open for I/O", re: /\bOpen\s+[\"'].+[\"']\s+For\s+(Input|Output|Append)/i },
];

export function analyzeVbaModules(
  modules: Array<{ name: string; source: string }>,
  options: { includeCallGraph?: boolean; moduleName?: string } = {},
): VbaAnalysis {
  const filtered = options.moduleName
    ? modules.filter((m) => m.name === options.moduleName)
    : modules;

  const procedures: VbaProcedure[] = [];
  const references: VbaReference[] = [];
  const moduleSummaries: VbaAnalysis["modules"] = [];
  const procNamesByModule = new Map<string, Set<string>>();

  for (const mod of filtered) {
    const lines = mod.source.split(/\r?\n/);
    const names = new Set<string>();
    let match: RegExpExecArray | null;
    const re = new RegExp(PROC_RE.source, PROC_RE.flags);
    while ((match = re.exec(mod.source)) !== null) {
      const kindRaw = match[1].replace(/\s+/g, " ");
      const kind: VbaProcedure["kind"] = kindRaw.startsWith("Property")
        ? "Property"
        : (kindRaw as "Sub" | "Function");
      const name = match[2];
      const line = mod.source.slice(0, match.index).split(/\r?\n/).length;
      const isEventHandler = EVENT_RE.test(name) || /^(Workbook_|Worksheet_|Document_)/i.test(name);
      procedures.push({ kind, name, module: mod.name, line, isEventHandler });
      names.add(name.toLowerCase());
    }
    procNamesByModule.set(mod.name, names);

    lines.forEach((line, idx) => {
      for (const om of OBJECT_MODEL) {
        if (om.test(line)) {
          references.push({
            kind: "object-model",
            pattern: om.source,
            module: mod.name,
            line: idx + 1,
            snippet: line.trim().slice(0, 200),
          });
          break;
        }
      }
      for (const ext of EXTERNAL) {
        if (ext.re.test(line)) {
          references.push({
            kind: "external",
            pattern: ext.pattern,
            module: mod.name,
            line: idx + 1,
            snippet: line.trim().slice(0, 200),
          });
        }
      }
    });

    moduleSummaries.push({
      name: mod.name,
      lineCount: lines.length,
      procedureCount: names.size,
    });
  }

  const callGraph: Array<{ from: string; to: string }> = [];
  if (options.includeCallGraph !== false) {
    const allProcs = new Map<string, string>();
    for (const p of procedures) {
      allProcs.set(p.name.toLowerCase(), `${p.module}.${p.name}`);
    }
    for (const mod of filtered) {
      const lines = mod.source.split(/\r?\n/);
      for (let i = 0; i < lines.length; i++) {
        const line = lines[i];
        // Skip declarations
        if (/^\s*(Sub|Function|Property)\b/i.test(line)) continue;
        for (const [key, full] of allProcs) {
          const callRe = new RegExp(`\\b${key}\\s*(?:\\(|$)`, "i");
          if (callRe.test(line) && !new RegExp(`^\\s*(Sub|Function|Property).*\\b${key}\\b`, "i").test(line)) {
            // find enclosing proc
            let enclosing = `${mod.name}.?`;
            for (let j = i; j >= 0; j--) {
              const m = lines[j].match(
                /^\s*(?:(?:Public|Private|Friend)\s+)?(?:Static\s+)?(?:Sub|Function|Property\s+(?:Get|Let|Set))\s+(\w+)/i,
              );
              if (m) {
                enclosing = `${mod.name}.${m[1]}`;
                break;
              }
            }
            if (enclosing.toLowerCase() !== full.toLowerCase()) {
              callGraph.push({ from: enclosing, to: full });
            }
          }
        }
      }
    }
  }

  // Dedupe call graph
  const seen = new Set<string>();
  const uniqueCalls = callGraph.filter((c) => {
    const k = `${c.from}->${c.to}`;
    if (seen.has(k)) return false;
    seen.add(k);
    return true;
  });

  return {
    modules: moduleSummaries,
    procedures,
    callGraph: uniqueCalls,
    references: references.slice(0, 200),
    summary: {
      moduleCount: moduleSummaries.length,
      procedureCount: procedures.length,
      eventHandlerCount: procedures.filter((p) => p.isEventHandler).length,
      externalDependencyCount: references.filter((r) => r.kind === "external").length,
    },
  };
}
