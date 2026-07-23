import { describe, expect, it } from "vitest";
import {
  isMutatingHttpMethod,
  requireUserConfirm,
} from "../../src/util/confirm.js";

describe("confirm gate", () => {
  it("treats GET/HEAD/OPTIONS as non-mutating", () => {
    expect(isMutatingHttpMethod(undefined)).toBe(false);
    expect(isMutatingHttpMethod("GET")).toBe(false);
    expect(isMutatingHttpMethod("head")).toBe(false);
    expect(isMutatingHttpMethod("OPTIONS")).toBe(false);
  });

  it("treats POST/PUT/PATCH/DELETE as mutating", () => {
    expect(isMutatingHttpMethod("POST")).toBe(true);
    expect(isMutatingHttpMethod("put")).toBe(true);
    expect(isMutatingHttpMethod("PATCH")).toBe(true);
    expect(isMutatingHttpMethod("DELETE")).toBe(true);
  });

  it("requireUserConfirm allows only confirm=true", () => {
    expect(() => requireUserConfirm(true, "upload")).not.toThrow();
    expect(() => requireUserConfirm(undefined, "upload")).toThrow(/Confirmation required/);
    expect(() => requireUserConfirm(false, "upload")).toThrow(/confirm=true/);
  });
});
