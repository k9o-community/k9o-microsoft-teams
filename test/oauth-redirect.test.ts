import { describe, expect, test } from "bun:test";
import { isVendorAuthorizeUrl } from "../src/oauth-redirect.ts";

describe("isVendorAuthorizeUrl (Microsoft)", () => {
  test("accepts https on a Microsoft host", () => {
    expect(isVendorAuthorizeUrl("https://microsoftonline.com/oauth/authorize?state=x")).toBe(true);
    expect(isVendorAuthorizeUrl("https://sub.microsoftonline.com/a")).toBe(true);
  });
  test("refuses http, userinfo, lookalike hosts, other schemes, and non-strings", () => {
    for (const bad of [
      "http://microsoftonline.com/a",
      "https://microsoftonline.com:8443/a",
      "https://user:pw@microsoftonline.com/a",
      "https://evilmicrosoftonline.com/a",
      "https://microsoftonline.com.evil.example/a",
      "https://evil.example/microsoftonline.com",
      "javascript:alert(1)",
      "//microsoftonline.com/a",
      "/relative",
      "",
    ]) expect(isVendorAuthorizeUrl(bad)).toBe(false);
    for (const bad of [undefined, null, 5, {}]) expect(isVendorAuthorizeUrl(bad)).toBe(false);
  });
});
