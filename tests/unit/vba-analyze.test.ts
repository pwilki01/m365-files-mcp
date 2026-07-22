import { describe, expect, it } from "vitest";
import { analyzeVbaModules } from "../../src/parse/vba/analyze.js";
import { ovbaDecompress } from "../../src/parse/vba/ovba.js";

describe("VBA analyze", () => {
  const sample = `
Attribute VB_Name = "ModMain"
Public Sub Workbook_Open()
  Call DoWork
End Sub

Public Sub DoWork()
  Dim wb As Workbook
  Set wb = ActiveWorkbook
  Range("A1").Value = 1
  CreateObject("Scripting.FileSystemObject")
End Sub

Public Function AddOne(x As Long) As Long
  AddOne = x + 1
End Function
`;

  it("finds procedures, events, object-model and external refs", () => {
    const analysis = analyzeVbaModules([{ name: "ModMain", source: sample }]);
    expect(analysis.summary.procedureCount).toBeGreaterThanOrEqual(3);
    expect(analysis.summary.eventHandlerCount).toBeGreaterThanOrEqual(1);
    expect(analysis.summary.externalDependencyCount).toBeGreaterThanOrEqual(1);
    expect(analysis.procedures.some((p) => p.name === "DoWork")).toBe(true);
    expect(analysis.callGraph.some((c) => c.to.endsWith(".DoWork"))).toBe(true);
  });
});

describe("OVBA decompress", () => {
  it("rejects bad signature", () => {
    expect(() => ovbaDecompress(Buffer.from([0x00, 0x01]))).toThrow(/signature/i);
  });
});
