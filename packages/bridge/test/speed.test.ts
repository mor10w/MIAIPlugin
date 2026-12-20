import { createServer, type IncomingMessage, type Server } from "node:http";
import { existsSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir, totalmem } from "node:os";
import { join } from "node:path";
import { afterAll, afterEach, beforeAll, beforeEach, describe, expect, it } from "vitest";
import type { FastifyInstance } from "fastify";
import { clearModelCache, Settings, type ModelSpeed, type SystemInfo } from "@miai/shared";
import { ConfigStore } from "../src/config.js";
import { buildServer } from "../src/server.js";
import { readSpeeds, recordTaskSpeed, speedFile } from "../src/speed.js";

/** Modellens hastighed i bridgen (#100): målingen gemmes i speed.json, kan hentes og nulstilles. */

let mock: Server;
let mockUrl: string;
/** Pause mellem svarets stykker og det antal tokens, serveren oplyser (undefined = ingen usage). */
let gap = 0;
let usage: number | undefined = 40;
const SECRET = "FORTROLIGT SVAR FRA MODELLEN";

async function readBody(req: IncomingMessage): Promise<string> {
  let s = "";
  for await (const c of req) s += c;
  return s;
}
const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms));

beforeAll(async () => {
  mock = createServer(async (req, res) => {
    if (req.url === "/v1/models") {
      res.setHeader("content-type", "application/json");
      return res.end(JSON.stringify({ object: "list", data: [{ id: "mock-model" }] }));
    }
    if (req.url === "/v1/chat/completions") {
      await readBody(req);
      res.writeHead(200, { "content-type": "text/event-stream" });
      // Langt nok til at tælle, også når antallet af tokens skal anslås ud fra antal tegn.
      const parts = [SECRET, " – ", "anden ", "del ", "af ", "svaret, som er langt nok til at blive målt."];
      for (let i = 0; i < parts.length; i++) {
        if (i > 0) await sleep(gap);
        res.write(`data: ${JSON.stringify({ choices: [{ delta: { content: parts[i] } }] })}\n\n`);
      }
      if (usage !== undefined) res.write(`data: ${JSON.stringify({ choices: [], usage: { prompt_tokens: 7, completion_tokens: usage } })}\n\n`);
      return res.end("data: [DONE]\n\n");
    }
    res.statusCode = 404;
    res.end();
  });
  await new Promise<void>((r) => mock.listen(0, "127.0.0.1", r));
  mockUrl = `http://127.0.0.1:${(mock.address() as { port: number }).port}/v1`;
});
afterAll(() => mock.close());

const PORT = 44322;
const H = { host: `localhost:${PORT}`, "x-miai": "1" };
let app: FastifyInstance;
let dir: string;

beforeEach(async () => {
  clearModelCache();
  gap = 50;
  usage = 40;
  dir = mkdtempSync(join(tmpdir(), "miai-speed-"));
  const store = new ConfigStore(dir, join(dir, "no-policy.json"));
  store.update(Settings.parse({ endpoints: [{ id: "mock", name: "Mock", baseUrl: mockUrl }], activeEndpoint: "mock", auditLog: true }));
  app = await buildServer({ store, port: PORT });
});
afterEach(() => rmSync(dir, { recursive: true, force: true }));

const runTask = (id: string, payload: object = { context: { host: "word", text: "En tekst, der skal forenkles." } }) =>
  app.inject({ method: "POST", url: `/api/tasks/${id}`, headers: H, payload });
const speeds = async () => (await app.inject({ url: "/api/speeds", headers: H })).json() as ModelSpeed[];

describe("hastighedsmålingen i bridgen", () => {
  it("efter en opgave er tokens pr. sekund gemt for modellen – kun adresse, model og tal", async () => {
    expect(await speeds()).toEqual([]);
    await runTask("simplify");
    const [s, ...rest] = await speeds();
    expect(rest).toEqual([]);
    expect(s).toMatchObject({ baseUrl: mockUrl, model: "mock-model", speedSamples: 1 });
    expect(s.estimated).toBeUndefined();
    // 40 tokens over fem pauser a 50 ms: omkring 160 tokens/s, med luft til en langsom testmaskine.
    expect(s.tokensPerSec!).toBeGreaterThan(40);
    expect(s.tokensPerSec!).toBeLessThan(170);
    const stored = readFileSync(speedFile(dir), "utf8");
    expect(stored).not.toContain("FORTROLIGT");
    expect(stored).not.toContain("forenkles");
    expect(Object.keys(JSON.parse(stored)[0]).sort()).toEqual(["baseUrl", "lastAt", "firstSamples", "model", "speedSamples", "tasks", "tokensPerSec"].sort());
    // Grundlaget for tidsestimatet (#102): opgavens id og tal – hverken input eller svar.
    expect(s.tasks).toEqual({ simplify: { tokens: 40, n: 1 } });
  });

  it("uden usage fra serveren er tallet et estimat", async () => {
    usage = undefined;
    await runTask("simplify");
    const [s] = await speeds();
    expect(s).toMatchObject({ estimated: true, speedSamples: 1 });
  });

  it("andet kald kort efter giver også tid til første tegn", async () => {
    await runTask("simplify");
    expect((await speeds())[0].firstMs).toBeUndefined();
    await runTask("simplify");
    const [s] = await speeds();
    expect(s).toMatchObject({ speedSamples: 2, firstSamples: 1 });
    expect(s.firstMs!).toBeGreaterThanOrEqual(0);
  });

  it("forbindelsestjekket og regnearksfunktionen tæller ikke med", async () => {
    await runTask("connection-test", { context: { host: "word", text: "" }, params: { prompt: "ok" } });
    await runTask("cell-ask", { context: { host: "excel", text: "" }, params: { prompt: "Hvad er 2+2?" } });
    expect(await speeds()).toEqual([]);
    expect(existsSync(speedFile(dir))).toBe(false);
  });

  it("audit-loggen får ikke nye felter af målingen", async () => {
    await runTask("simplify");
    const [entry] = (await app.inject({ url: "/api/audit", headers: H })).json() as Record<string, unknown>[];
    expect(Object.keys(entry).sort()).toEqual(
      ["completionTokens", "durationMs", "host", "inputChars", "kind", "model", "outputChars", "promptTokens", "status", "task", "ts"].sort(),
    );
  });

  it("målingerne kan nulstilles", async () => {
    await runTask("simplify");
    expect(await speeds()).toHaveLength(1);
    const r = await app.inject({ method: "DELETE", url: "/api/speeds", headers: H });
    expect(r.statusCode).toBe(200);
    expect(await speeds()).toEqual([]);
    expect(existsSync(speedFile(dir))).toBe(false);
  });

  it("tidsestimatet bygger på de gemte målinger og sendes før svaret (#102)", async () => {
    // Uden målinger: intet skøn.
    expect((await runTask("simplify")).body).not.toContain('"type":"eta"');
    // 2 tokens/s og 700 tegn (200 tokens): ca. 100 sekunder.
    writeFileSync(speedFile(dir), JSON.stringify([{ baseUrl: mockUrl, model: "mock-model", tokensPerSec: 2, speedSamples: 3, firstSamples: 0, lastAt: 1 }]));
    const body = (await runTask("simplify", { context: { host: "word", text: "x".repeat(700) } })).body;
    expect(body).toContain('data: {"type":"eta","seconds":100}');
    expect(body.indexOf('"type":"eta"')).toBeLessThan(body.indexOf('"type":"delta"'));
  });

  it("en ødelagt fil læses som tom og overskrives ved næste måling", () => {
    writeFileSync(speedFile(dir), "{ ikke json");
    expect(readSpeeds(dir)).toEqual([]);
    recordTaskSpeed(dir, mockUrl, "m", { firstMs: 500, genMs: 1_000, outputTokens: 30, estimated: false, loaded: true }, 1_000);
    expect(readSpeeds(dir)).toEqual([{ baseUrl: mockUrl, model: "m", tokensPerSec: 30, speedSamples: 1, firstMs: 500, firstSamples: 1, lastAt: 1_000 }]);
  });

  it("kræver samme adgang som resten af API'et", async () => {
    expect((await app.inject({ url: "/api/speeds", headers: { host: H.host } })).statusCode).toBe(403);
    expect((await app.inject({ url: "/api/system", headers: { host: H.host } })).statusCode).toBe(403);
  });
});

describe("maskinen", () => {
  it("/api/system oplyser hukommelse, arkitektur, styresystem og kerner", async () => {
    const sys = (await app.inject({ url: "/api/system", headers: H })).json() as SystemInfo;
    expect(sys).toEqual({ totalMemBytes: totalmem(), arch: process.arch, platform: process.platform, cpus: expect.any(Number) });
    expect(sys.cpus).toBeGreaterThan(0);
  });
});

describe("forvarmning via bridgen (#102)", () => {
  const warm = async () => (await app.inject({ method: "POST", url: "/api/warm", headers: H })).json() as { status: string; reason?: string; model?: string };
  const audit = async () => (await app.inject({ url: "/api/audit", headers: H })).json() as Record<string, unknown>[];

  it("indlæser standardmodellen på en adresse på maskinen selv, og kaldet står i audit-loggen uden indhold", async () => {
    expect(await warm()).toMatchObject({ status: "loaded", model: "mock-model" });
    const [entry, ...rest] = await audit();
    expect(rest).toEqual([]);
    expect(entry).toMatchObject({ kind: "warm", model: "mock-model", status: "ok" });
    expect(Object.keys(entry).sort()).toEqual(["durationMs", "host", "kind", "model", "status", "ts"]);
    // Forvarmningen er ikke en opgave: den tæller ikke med i hastighedsmålingerne.
    expect(await speeds()).toEqual([]);
  });

  it("slået fra i indstillingerne: modelserveren kontaktes ikke, og intet logges", async () => {
    const store = new ConfigStore(dir, join(dir, "no-policy.json"));
    store.update(Settings.parse({ endpoints: [{ id: "mock", name: "Mock", baseUrl: mockUrl }], activeEndpoint: "mock", auditLog: true, preload: "off" }));
    await app.close();
    app = await buildServer({ store, port: PORT });
    expect(await warm()).toEqual({ status: "skipped", reason: "off" });
    expect(await audit()).toEqual([]);
  });

  it("forbudt af organisationens politik", async () => {
    const policyFile = join(dir, "policy.json");
    writeFileSync(policyFile, JSON.stringify({ preload: false }));
    const store = new ConfigStore(dir, policyFile);
    store.update(Settings.parse({ endpoints: [{ id: "mock", name: "Mock", baseUrl: mockUrl }], activeEndpoint: "mock", preload: "all" }));
    await app.close();
    app = await buildServer({ store, port: PORT });
    expect(await warm()).toEqual({ status: "skipped", reason: "policy" });
  });

  it("kræver samme adgang som resten af API'et", async () => {
    const r = await app.inject({ method: "POST", url: "/api/warm", headers: { host: `localhost:${PORT}` } });
    expect(r.statusCode).toBe(403);
  });
});
