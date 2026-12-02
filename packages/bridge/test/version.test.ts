import { mkdirSync, mkdtempSync, readFileSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { describe, expect, it } from "vitest";
import { Settings } from "@miai/shared";
import { ConfigStore } from "../src/config.js";
import { buildServer, VERSION } from "../src/server.js";
import { findVersion } from "../src/version.js";

/** Den ene kilde: packages/app/package.json, som auto-release.yml bumper. */
const APP_VERSION = (JSON.parse(readFileSync(new URL("../../app/package.json", import.meta.url), "utf8")) as { version: string }).version;

const PORT = 44321;
const H = { host: `localhost:${PORT}`, "x-miai": "1" };

function tree(files: Record<string, unknown>): string {
  const root = mkdtempSync(join(tmpdir(), "miai-version-"));
  for (const [path, content] of Object.entries(files)) {
    mkdirSync(join(root, path, ".."), { recursive: true });
    writeFileSync(join(root, path), typeof content === "string" ? content : JSON.stringify(content));
  }
  return root;
}

describe("bridgens version", () => {
  it("er pakkeversionen fra packages/app/package.json", () => {
    expect(APP_VERSION).toMatch(/^\d+\.\d+\.\d+/);
    expect(VERSION).toBe(APP_VERSION);
  });

  it("/api/health og statussiden oplyser pakkeversionen – også når modellen ikke svarer", async () => {
    const dir = mkdtempSync(join(tmpdir(), "miai-version-"));
    const store = new ConfigStore(dir, join(dir, "ingen-politik.json"));
    // Ingen model kører på port 9.
    store.update(Settings.parse({ endpoints: [{ id: "x", name: "X", baseUrl: "http://127.0.0.1:9/v1" }], activeEndpoint: "x" }));
    const app = await buildServer({ store, port: PORT });

    const health = await app.inject({ url: "/api/health", headers: H });
    expect(health.json()).toMatchObject({ ok: true, version: APP_VERSION, endpoint: { reachable: false } });

    const status = await app.inject({ url: "/", headers: { host: H.host } });
    expect(status.body).toContain(`<td>${APP_VERSION}</td>`);
    await app.close();
  });
});

describe("findVersion", () => {
  const bridge = { name: "@miai/bridge", version: "0.1.0" };

  it("repoet: packages/bridge/dist finder packages/app/package.json", () => {
    const root = tree({
      "package.json": { name: "miaiplugin", version: "0.1.0" },
      "packages/bridge/package.json": bridge,
      "packages/bridge/dist/server.js": "",
      "packages/app/package.json": { name: "@miai/app", version: "1.2.3" },
    });
    expect(findVersion(join(root, "packages", "bridge", "dist"))).toBe("1.2.3");
    expect(findVersion(join(root, "packages", "bridge", "src"))).toBe("1.2.3");
  });

  it("MIAI App: node_modules/@miai/bridge/dist finder appens egen package.json (også en udviklerversion)", () => {
    const root = tree({
      "package.json": { name: "@miai/app", version: "1.2.3-dev.42" },
      "node_modules/@miai/bridge/package.json": bridge,
      "node_modules/@miai/bridge/dist/server.js": "",
    });
    expect(findVersion(join(root, "node_modules", "@miai", "bridge", "dist"))).toBe("1.2.3-dev.42");
  });

  it("andre pakkers package.json tæller ikke – hverken bridgens egen, en fremmed app-mappe eller ugyldig JSON", () => {
    const root = tree({
      "package.json": "ikke json",
      "app/package.json": { name: "en-anden-app", version: "9.9.9" },
      "bridge/package.json": bridge,
      "bridge/dist/server.js": "",
    });
    expect(findVersion(join(root, "bridge", "dist"))).toBeUndefined();
  });
});
