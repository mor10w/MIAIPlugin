import { createServer, type IncomingMessage, type Server } from "node:http";
import { mkdtempSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterAll, beforeAll, beforeEach, describe, expect, it } from "vitest";
import type { FastifyInstance } from "fastify";
import { extractJson, isUrlAllowed, Settings, ThinkFilter, type TaskEvent } from "@miai/shared";
import { ConfigStore } from "../src/config.js";
import { buildServer } from "../src/server.js";

// ---------------------------------------------------------------------------
// Mock af en OpenAI-kompatibel inference-server
// ---------------------------------------------------------------------------
let mock: Server;
let mockUrl: string;
let nextReply: string[] = [];
let lastBody: any;
let lastAuth: string | undefined;

async function readBody(req: IncomingMessage): Promise<string> {
  let s = "";
  for await (const c of req) s += c;
  return s;
}

beforeAll(async () => {
  mock = createServer(async (req, res) => {
    lastAuth = req.headers.authorization;
    if (req.url === "/v1/models") {
      res.setHeader("content-type", "application/json");
      return res.end(JSON.stringify({ object: "list", data: [{ id: "mock-model" }, { id: "other" }] }));
    }
    // Som Ollama (#73): modellen er indlæst med 4.096 tokens kontekst.
    if (req.url === "/api/show") {
      res.setHeader("content-type", "application/json");
      return res.end(
        JSON.stringify({ model_info: { "general.architecture": "llama", "llama.context_length": 131_072 }, capabilities: ["completion", "vision"] }),
      );
    }
    if (req.url === "/api/ps") {
      res.setHeader("content-type", "application/json");
      return res.end(JSON.stringify({ models: [{ name: "mock-model:latest", model: "mock-model:latest", context_length: 4_096 }] }));
    }
    if (req.url === "/v1/chat/completions") {
      lastBody = JSON.parse(await readBody(req));
      const parts = nextReply.shift()?.split("|") ?? ["ok"];
      res.writeHead(200, { "content-type": "text/event-stream" });
      for (const p of parts) res.write(`data: ${JSON.stringify({ choices: [{ delta: { content: p } }] })}\n\n`);
      res.write(`data: ${JSON.stringify({ choices: [{ delta: {} }], usage: { prompt_tokens: 10, completion_tokens: 5 } })}\n\n`);
      return res.end("data: [DONE]\n\n");
    }
    res.statusCode = 404;
    res.end();
  });
  await new Promise<void>((r) => mock.listen(0, "127.0.0.1", r));
  const addr = mock.address() as { port: number };
  mockUrl = `http://127.0.0.1:${addr.port}/v1`;
});

afterAll(() => mock.close());

const PORT = 44321;
const H = { host: `localhost:${PORT}`, "x-miai": "1" };
let app: FastifyInstance;
let dir: string;

beforeEach(async () => {
  dir = mkdtempSync(join(tmpdir(), "miai-"));
  const store = new ConfigStore(dir, join(dir, "no-policy.json"));
  store.update(Settings.parse({ endpoints: [{ id: "mock", name: "Mock", baseUrl: mockUrl }], activeEndpoint: "mock" }));
  app = await buildServer({ store, port: PORT });
});

function events(payload: string): TaskEvent[] {
  return payload
    .split("\n\n")
    .filter((b) => b.startsWith("data: "))
    .map((b) => JSON.parse(b.slice(6)));
}

describe("sikkerhed", () => {
  it("afviser fremmed Host (DNS rebinding)", async () => {
    const r = await app.inject({ url: "/api/health", headers: { host: "evil.example:44321", "x-miai": "1" } });
    expect(r.statusCode).toBe(421);
  });
  it("afviser fremmed origin og manglende X-MIAI", async () => {
    expect((await app.inject({ url: "/api/health", headers: { ...H, origin: "https://evil.example" } })).statusCode).toBe(403);
    expect((await app.inject({ url: "/api/health", headers: { host: H.host } })).statusCode).toBe(403);
  });
  it("afviser preflight – også med Access-Control-Request-Private-Network (#74)", async () => {
    // Task pane serveres af bridgen selv og sender aldrig preflight. Et svar med CORS-headere
    // (herunder Access-Control-Allow-Private-Network) ville kun hjælpe fremmede sider.
    for (const origin of ["https://evil.example", `https://localhost:${PORT}`]) {
      const r = await app.inject({
        method: "OPTIONS",
        url: "/api/health",
        headers: {
          host: H.host,
          origin,
          "access-control-request-method": "GET",
          "access-control-request-headers": "x-miai",
          "access-control-request-private-network": "true",
        },
      });
      expect(r.statusCode).toBe(403);
      expect(Object.keys(r.headers).filter((h) => h.startsWith("access-control-"))).toEqual([]);
    }
  });
  it("tillader egen origin", async () => {
    const r = await app.inject({ url: "/api/health", headers: { ...H, origin: `https://localhost:${PORT}` } });
    expect(r.json()).toMatchObject({ ok: true, endpoint: { reachable: true } });
  });
});

describe("politik", () => {
  it("matcher hosts og wildcards", () => {
    const p = { allowedHosts: ["127.0.0.1", "localhost", "::1", "*.firma.local"], locked: false };
    expect(isUrlAllowed("http://127.0.0.1:11434/v1", p)).toBe(true);
    expect(isUrlAllowed("http://[::1]:8080/v1", p)).toBe(true);
    expect(isUrlAllowed("https://llm.firma.local/v1", p)).toBe(true);
    expect(isUrlAllowed("https://firma.local.evil.com/v1", p)).toBe(false);
    expect(isUrlAllowed("https://api.openai.com/v1", p)).toBe(false);
  });
  it("afviser endpoint uden for politikken", async () => {
    const r = await app.inject({
      method: "PUT",
      url: "/api/settings",
      headers: H,
      payload: { settings: { endpoints: [{ id: "x", name: "Cloud", baseUrl: "https://api.example.com/v1" }], activeEndpoint: "x" } },
    });
    expect(r.statusCode).toBe(400);
    expect(r.json().error).toContain("ikke tilladt");
  });
  it("maskinpolitik er låst og har forrang", () => {
    const pf = join(dir, "policy.json");
    writeFileSync(pf, JSON.stringify({ allowedHosts: ["llm.firma.local"], locked: true }));
    const store = new ConfigStore(dir, pf);
    expect(store.policySource).toBe("machine");
    expect(() => store.update(store.getSettings(), { allowedHosts: ["*"], locked: false })).toThrow(/låst/);
  });
  it("maskinpolitikkens faste instruktioner (#78) sendes før brugerens og kan ikke fjernes via API'et", async () => {
    const pf = join(dir, "policy.json");
    writeFileSync(pf, JSON.stringify({ allowedHosts: ["127.0.0.1"], locked: true, instructions: { word: "ORG: Skriv i du-form." } }));
    const store = new ConfigStore(dir, pf);
    const locked = await buildServer({ store, port: PORT });
    const settings = { ...store.getSettings(), instructions: { word: "BRUGER: Skriv kort.", excel: "BRUGER: Kun til Excel." } };
    expect((await locked.inject({ method: "PUT", url: "/api/settings", headers: H, payload: { settings } })).statusCode).toBe(200);

    const view = (await locked.inject({ url: "/api/settings", headers: H })).json();
    expect(view.policySource).toBe("machine");
    expect(view.policy.instructions.word).toBe("ORG: Skriv i du-form.");
    expect(view.settings.instructions.word).toBe("BRUGER: Skriv kort.");

    // En klient kan ikke gemme en politik uden organisationens instruktion.
    const without = await locked.inject({ method: "PUT", url: "/api/settings", headers: H, payload: { settings, policy: { allowedHosts: ["127.0.0.1"] } } });
    expect(without.statusCode).toBe(400);
    expect(without.json().error).toContain("låst");

    nextReply = ["hej"];
    await locked.inject({ method: "POST", url: "/api/tasks/simplify", headers: H, payload: { context: { host: "word", text: "x" } } });
    const system: string = lastBody.messages[0].content;
    expect(system).toContain("ORG: Skriv i du-form.");
    expect(system.indexOf("BRUGER: Skriv kort.")).toBeGreaterThan(system.indexOf("ORG: Skriv i du-form."));
    expect(system).not.toContain("Kun til Excel");
  });
  it("for lange instruktioner afvises ved gem", async () => {
    const settings = { endpoints: [{ id: "mock", name: "Mock", baseUrl: mockUrl }], activeEndpoint: "mock", instructions: { word: "x".repeat(2_001) } };
    expect((await app.inject({ method: "PUT", url: "/api/settings", headers: H, payload: { settings } })).statusCode).toBe(400);
  });
  it("ulæselig maskinpolitik lukker ned (fail closed)", () => {
    const pf = join(dir, "bad.json");
    writeFileSync(pf, "{ ikke json");
    const store = new ConfigStore(dir, pf);
    expect(store.getPolicy()).toMatchObject({ locked: true, allowedHosts: ["127.0.0.1", "localhost", "::1"] });
  });
  it("maskerer API-nøgler og bevarer dem ved gem", async () => {
    const settings = { endpoints: [{ id: "mock", name: "Mock", baseUrl: mockUrl, apiKey: "hemmelig" }], activeEndpoint: "mock" };
    await app.inject({ method: "PUT", url: "/api/settings", headers: H, payload: { settings } });
    const view = (await app.inject({ url: "/api/settings", headers: H })).json();
    expect(view.settings.endpoints[0].apiKey).toBe("********");
    await app.inject({ method: "PUT", url: "/api/settings", headers: H, payload: { settings: view.settings } });
    nextReply = ["hej"];
    await app.inject({ method: "POST", url: "/api/tasks/simplify", headers: H, payload: { context: { host: "word", text: "x" } } });
    expect(lastBody).toBeDefined();
  });
});

describe("probe (#4)", () => {
  it("tester en ikke-gemt endpoint og finder modellerne", async () => {
    const r = await app.inject({ method: "POST", url: "/api/probe", headers: H, payload: { endpoint: { id: "ny", name: "Ny", baseUrl: mockUrl } } });
    expect(r.json()).toEqual({ ok: true, models: ["mock-model", "other"] });
  });
  it("melder, når intet svarer, og respekterer politikken", async () => {
    const dead = await app.inject({
      method: "POST",
      url: "/api/probe",
      headers: H,
      payload: { endpoint: { id: "d", name: "D", baseUrl: "http://127.0.0.1:9/v1" } },
    });
    expect(dead.json()).toMatchObject({ ok: false, reason: "absent" });
    const remote = await app.inject({
      method: "POST",
      url: "/api/probe",
      headers: H,
      payload: { endpoint: { id: "c", name: "Cloud", baseUrl: "https://api.example.com/v1" } },
    });
    expect(remote.json()).toMatchObject({ ok: false, reason: "policy" });
  });
  it("slår maskerede API-nøgler op", async () => {
    const settings = { endpoints: [{ id: "mock", name: "Mock", baseUrl: mockUrl, apiKey: "hemmelig" }], activeEndpoint: "mock" };
    await app.inject({ method: "PUT", url: "/api/settings", headers: H, payload: { settings } });
    const r = await app.inject({
      method: "POST",
      url: "/api/probe",
      headers: H,
      payload: { endpoint: { id: "mock", name: "Mock", baseUrl: mockUrl, apiKey: "********" } },
    });
    expect(r.json().ok).toBe(true);
    expect(lastAuth).toBe("Bearer hemmelig");
  });
});

describe("modellens kontekst (#73)", () => {
  it("læser Ollamas indlæste kontekst og kapabiliteter for en ikke-gemt endpoint", async () => {
    const r = await app.inject({
      method: "POST",
      url: "/api/model-details",
      headers: H,
      payload: { endpoint: { id: "ny", name: "Ny", baseUrl: mockUrl }, model: "mock-model" },
    });
    expect(r.json()).toMatchObject({ server: "ollama", contextTokens: 4_096, contextSource: "ollama-loaded", maxContextTokens: 131_072, vision: true });
  });
  it("respekterer politikken", async () => {
    const r = await app.inject({
      method: "POST",
      url: "/api/model-details",
      headers: H,
      payload: { endpoint: { id: "c", name: "Cloud", baseUrl: "https://api.example.com/v1" }, model: "m" },
    });
    expect(r.statusCode).toBe(403);
  });
});

describe("opgaver", () => {
  it("streamer tekst og filtrerer <think>", async () => {
    nextReply = ["<thi|nk>overvejer…</th|ink>\n\nEnkel| tekst."];
    const r = await app.inject({ method: "POST", url: "/api/tasks/simplify", headers: H, payload: { context: { host: "word", text: "Kompliceret tekst." } } });
    const ev = events(r.payload);
    expect(ev[0]).toMatchObject({ type: "meta", model: "mock-model" });
    const text = ev
      .filter((e) => e.type === "delta")
      .map((e: any) => e.text)
      .join("");
    expect(text).toBe("Enkel tekst.");
    expect(ev.at(-1)).toMatchObject({ type: "done", usage: { promptTokens: 10 } });
    expect(lastBody.stream).toBe(true);
    expect(lastBody.messages[1].content).toContain("<document>");
  });

  it("returnerer valideret JSON og sender json_schema", async () => {
    nextReply = ['```json\n{"edits":[{"original":"hun|d","replacement":"hund","explanation":"stavefejl"}]}\n```'];
    const r = await app.inject({ method: "POST", url: "/api/tasks/grammar", headers: H, payload: { context: { host: "word", text: "En hun d." } } });
    const result = events(r.payload).find((e) => e.type === "result") as any;
    expect(result.data.edits[0].replacement).toBe("hund");
    expect(lastBody.response_format.type).toBe("json_schema");
    expect(lastBody.temperature).toBe(0);
  });

  it("prøver igen ved ugyldig JSON", async () => {
    nextReply = ["ikke json", '{"formula":"=SUM(B:B)","explanation":"Summerer B"}'];
    const r = await app.inject({
      method: "POST",
      url: "/api/tasks/generate-formula",
      headers: H,
      payload: { context: { host: "excel", address: "C1" }, params: { prompt: "summen af B" } },
    });
    const result = events(r.payload).find((e) => e.type === "result") as any;
    expect(result.data.formula).toBe("=SUM(B:B)");
    expect(lastBody.messages.at(-1).content).toContain("not valid");
  });

  it("gemmer presencePenalty og sender den til fritekst", async () => {
    const settings = { endpoints: [{ id: "mock", name: "Mock", baseUrl: mockUrl, presencePenalty: 1 }], activeEndpoint: "mock" };
    expect((await app.inject({ method: "PUT", url: "/api/settings", headers: H, payload: { settings } })).statusCode).toBe(200);
    expect((await app.inject({ url: "/api/settings", headers: H })).json().settings.endpoints[0].presencePenalty).toBe(1);
    nextReply = ["ok"];
    await app.inject({ method: "POST", url: "/api/tasks/simplify", headers: H, payload: { context: { host: "word", text: "x" } } });
    expect(lastBody.presence_penalty).toBe(1);
  });

  it("kræver input", async () => {
    const r = await app.inject({ method: "POST", url: "/api/tasks/explain-formula", headers: H, payload: { context: { host: "excel" } } });
    expect(r.statusCode).toBe(400);
  });

  it("udfyld efter eksempel (#103): bridgen håndhæver maskinpolitikkens loft og kræver struktureret output", async () => {
    const fill = (srv: FastifyInstance, total: number) =>
      srv.inject({
        method: "POST",
        url: "/api/tasks/fill-range",
        headers: H,
        payload: {
          context: { host: "excel", table: "row\tTekst\n5\tRema 1000\n6\tDSB" },
          params: { prompt: "Kategori", target: "Kategori", total: String(total) },
        },
      });
    const pf = join(dir, "policy.json");
    writeFileSync(pf, JSON.stringify({ allowedHosts: ["127.0.0.1"], locked: true, fillMaxRows: 15 }));
    const store = new ConfigStore(dir, pf);
    store.update(Settings.parse({ endpoints: [{ id: "mock", name: "Mock", baseUrl: mockUrl }], activeEndpoint: "mock", defaultModel: "mock-model" }));
    const limited = await buildServer({ store, port: PORT });

    // Add-in'et siger, at kørslen har 40 rækker: over loftet, også selv om portionen kun har to.
    lastBody = undefined;
    const over = events((await fill(limited, 40)).payload).at(-1);
    expect(over).toMatchObject({ type: "error" });
    expect(JSON.stringify(over)).toContain("Der kan højst udfyldes 15 rækker pr. kørsel");
    expect(lastBody).toBeUndefined();

    nextReply = [
      JSON.stringify({
        rows: [
          { row: 5, value: "Mad" },
          { row: 6, value: "Transport" },
        ],
      }),
    ];
    const ok = events((await fill(limited, 15)).payload);
    expect(ok.at(-1)).toMatchObject({ type: "done" });
    expect(lastBody.response_format.type).toBe("json_schema");
    expect(lastBody.temperature).toBe(0);

    // Uden struktureret output ville svaret være et gæt: ingen kørsel.
    store.update(
      Settings.parse({
        endpoints: [{ id: "mock", name: "Mock", baseUrl: mockUrl, structuredOutput: "none" }],
        activeEndpoint: "mock",
        defaultModel: "mock-model",
      }),
    );
    lastBody = undefined;
    const none = events((await fill(limited, 2)).payload).at(-1);
    expect(JSON.stringify(none)).toContain("kræver struktureret output");
    expect(lastBody).toBeUndefined();
  });

  it("melder fejl når endpoint ikke svarer", async () => {
    const store = new ConfigStore(dir, join(dir, "none.json"));
    store.update(Settings.parse({ endpoints: [{ id: "dead", name: "Død", baseUrl: "http://127.0.0.1:9/v1" }], activeEndpoint: "dead", defaultModel: "m" }));
    const dead = await buildServer({ store, port: PORT });
    const r = await dead.inject({ method: "POST", url: "/api/tasks/simplify", headers: H, payload: { context: { host: "word", text: "x" } } });
    expect(events(r.payload).at(-1)).toMatchObject({ type: "error", code: "UPSTREAM_UNREACHABLE" });
  });
});

describe("hjælpere", () => {
  it("ThinkFilter håndterer split tags", () => {
    const f = new ThinkFilter();
    const out = ["a<", "think>x</", "think>b<t", "x"].map((c) => f.push(c)).join("") + f.flush();
    expect(out).toBe("ab<tx");
  });
  it("extractJson tåler tekst omkring", () => {
    expect(extractJson('Her er svaret: {"a":"}"} tak')).toEqual({ a: "}" });
  });
});
