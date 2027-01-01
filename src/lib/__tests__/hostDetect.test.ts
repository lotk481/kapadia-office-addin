import { afterEach, describe, expect, it, vi } from "vitest";
import { detectHost } from "../officeHost";

describe("Office host detection", () => {
  afterEach(() => {
    vi.unstubAllGlobals();
  });

  it("waits for Office.onReady and selects Word even after 1.5 seconds", async () => {
    let finish: ((info: { host: string }) => void) | undefined;
    vi.stubGlobal("window", {
      Office: {
        HostType: { Word: "Word", Outlook: "Outlook" },
        context: { host: "Word" },
        onReady: () => new Promise<{ host: string }>((resolve) => {
          finish = resolve;
        }),
      },
    });
    const pending = detectHost();
    await new Promise((resolve) => setTimeout(resolve, 1600));
    finish?.({ host: "Word" });
    await expect(pending).resolves.toBe("word");
  });

  it("uses the Word host from Office.context when onReady has no host", async () => {
    vi.stubGlobal("window", {
      Office: {
        HostType: { Word: "Word", Outlook: "Outlook" },
        context: { host: "Word" },
        onReady: async () => ({}),
      },
    });
    await expect(detectHost()).resolves.toBe("word");
  });
});
