import { readFileSync } from "node:fs";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { DirectBackend } from "./backend/direct";
import { VERSION } from "./version";

/** Den ene kilde: packages/app/package.json, som auto-release.yml bumper. */
const APP_VERSION = (JSON.parse(readFileSync(new URL("../../app/package.json", import.meta.url), "utf8")) as { version: string }).version;

/** Task pane hostet statisk (GitHub Pages), hvor den direkte backend bruges. */
beforeEach(() => {
  const self = {};
  const href = "https://mor10w.github.io/MIAIPlugin/taskpane.html";
  vi.stubGlobal("window", { self, top: self, location: { href, origin: new URL(href).origin } });
  vi.stubGlobal("document", {});
  vi.stubGlobal("navigator", {});
});
afterEach(() => vi.unstubAllGlobals());

describe("add-in'ets version", () => {
  it("er pakkeversionen fra packages/app/package.json (sat ind af Vite)", () => {
    expect(APP_VERSION).toMatch(/^\d+\.\d+\.\d+/);
    expect(VERSION).toBe(APP_VERSION);
  });

  it("den direkte backends health oplyser pakkeversionen – både når modellen svarer, og når den ikke gør", async () => {
    vi.stubGlobal(
      "fetch",
      vi.fn(async () => Response.json({ data: [{ id: "qwen3:4b" }] })),
    );
    expect(await new DirectBackend().health()).toMatchObject({ version: APP_VERSION, endpoint: { reachable: true } });

    vi.stubGlobal(
      "fetch",
      vi.fn(async () => Promise.reject(new TypeError("Failed to fetch"))),
    );
    // Et andet endpoint end ovenfor, så svaret ikke kommer fra modelcachen.
    const org = { settings: { endpoints: [{ id: "x", name: "X", baseUrl: "http://127.0.0.1:9/v1" }], activeEndpoint: "x" } };
    expect(await new DirectBackend(org).health()).toMatchObject({ version: APP_VERSION, endpoint: { reachable: false } });
  });
});
