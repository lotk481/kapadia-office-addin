import { describe, expect, it } from "vitest";
import { authResponsePresent, dialogKindFromHash } from "../msalAuth";
import { redirectUri } from "../firmConfig";

describe("Microsoft sign-in callback", () => {
  it("recognizes an authorization response on the registered redirect URI", () => {
    expect(authResponsePresent("https://lotk481.github.io/kapadia-office-addin/?code=abc&state=xyz")).toBe(true);
    expect(authResponsePresent("https://lotk481.github.io/kapadia-office-addin/#code=abc&state=xyz")).toBe(true);
    expect(authResponsePresent("https://lotk481.github.io/kapadia-office-addin/?error=access_denied&state=xyz")).toBe(true);
    expect(authResponsePresent("https://lotk481.github.io/kapadia-office-addin/")).toBe(false);
  });

  it("starts the Office dialog redirect for mail and SharePoint", () => {
    expect(dialogKindFromHash("#start-auth")).toBe("mail");
    expect(dialogKindFromHash("#start-auth-sharepoint")).toBe("sharepoint");
    expect(dialogKindFromHash("")).toBeNull();
  });

  it("keeps the SPA redirect on the already registered site root", () => {
    expect(redirectUri()).toBe("https://lotk481.github.io/kapadia-office-addin/");
  });
});
