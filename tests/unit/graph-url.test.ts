import { describe, expect, it } from "vitest";
import { graphBatchRequestUrl, resolveGraphUrl } from "../../src/graph/url.js";

const BASE = "https://graph.microsoft.com/v1.0";

describe("resolveGraphUrl", () => {
  it("joins a relative path onto the Graph host", () => {
    expect(resolveGraphUrl("me", BASE)).toBe("https://graph.microsoft.com/v1.0/me");
    expect(resolveGraphUrl("/me/drive", "https://graph.microsoft.com/beta")).toBe(
      "https://graph.microsoft.com/beta/me/drive",
    );
  });

  it("preserves Graph path syntax", () => {
    expect(resolveGraphUrl("/me/drive/root/search(q='budget')?$top=25", BASE)).toBe(
      "https://graph.microsoft.com/v1.0/me/drive/root/search(q='budget')?$top=25",
    );
  });

  it("allows an absolute Graph URL", () => {
    expect(resolveGraphUrl("https://graph.microsoft.com/v1.0/me", BASE)).toBe(
      "https://graph.microsoft.com/v1.0/me",
    );
  });

  it("rejects other hosts, schemes, ports, and credentials", () => {
    const rejected = [
      "https://attacker.example/steal",
      "https://graph.microsoft.com.evil.example/me",
      "http://graph.microsoft.com/v1.0/me",
      "https://graph.microsoft.com:8443/v1.0/me",
      "https://user:secret@graph.microsoft.com/v1.0/me",
      "//attacker.example/me",
      "https://graph.microsoft.com\\@evil.example/me",
      "file:///etc/passwd",
    ];
    for (const path of rejected) {
      expect(() => resolveGraphUrl(path, BASE)).toThrow(/graph\.microsoft\.com|credentials|port/i);
    }
  });
});

describe("graphBatchRequestUrl", () => {
  it("keeps relative paths", () => {
    expect(graphBatchRequestUrl("/me")).toBe("/me");
    expect(graphBatchRequestUrl("me")).toBe("/me");
    expect(graphBatchRequestUrl("/files/100%25 done")).toBe("/files/100%25 done");
    expect(graphBatchRequestUrl("/me/drive/root/search(q='https://contoso.example')")).toBe(
      "/me/drive/root/search(q='https://contoso.example')",
    );
    expect(graphBatchRequestUrl("/me?webUrl=https://contoso.example/a")).toBe(
      "/me?webUrl=https://contoso.example/a",
    );
  });

  it("rejects absolute and protocol-relative URLs, including encoded ones", () => {
    const rejected = [
      "https://attacker.example/me",
      "https://graph.microsoft.com/v1.0/me",
      "//attacker.example/me",
      "/%2f%2fattacker.example/me",
      "/%252f%252fattacker.example/me",
      "/%68%74%74%70%73%3a%2f%2fevil.example/steal",
    ];
    for (const url of rejected) {
      expect(() => graphBatchRequestUrl(url)).toThrow(/relative/i);
    }
  });
});
