import { createServer, type Server } from "node:http";
import type { AddressInfo } from "node:net";
import { afterAll, beforeAll, beforeEach, describe, expect, it } from "vitest";
import { clearModelCache } from "./engine.js";
import { resetRejectedFields } from "./openai.js";
import { Policy, Settings } from "./types.js";
import { preloadSkip, warmModel } from "./warm.js";

/** Forvarmning (#102): hvornår der må forvarmes, og hvad der sendes til modelserveren. */

let server: Server;
let base = "";
/** Hvad serveren udgiver sig for at være, og om modellen er indlæst. */
let kind: "ollama" | "lmstudio" | "other" = "other";
let loaded = false;
let failGenerate = false;
let loadMs = 0;
/** Alt, serveren er blevet bedt om: metode, sti og krop. */
let seen: { method: string; url: string; body: unknown; auth?: string }[] = [];
const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms));

beforeAll(async () => {
  server = createServer((req, res) => {
    let raw = "";
    req.on("data", (c) => (raw += c));
    req.on("end", async () => {
      seen.push({ method: req.method ?? "", url: req.url ?? "", body: raw ? JSON.parse(raw) : undefined, auth: req.headers.authorization });
      res.setHeader("content-type", "application/json");
      if (req.url === "/v1/models") return res.end(JSON.stringify({ data: [{ id: "første-model" }, { id: "qwen3:8b" }] }));
      if (kind === "ollama" && req.url === "/api/show") return res.end(JSON.stringify({ model_info: { "general.architecture": "x" }, capabilities: [] }));
      if (kind === "ollama" && req.url === "/api/ps") {
        const model = "qwen3:8b";
        return res.end(JSON.stringify({ models: loaded ? [{ name: model, model }] : [] }));
      }
      if (kind === "ollama" && req.url === "/api/generate") {
        await sleep(loadMs);
        if (failGenerate) return res.writeHead(500).end(JSON.stringify({ error: "model requires more system memory" }));
        return res.end(JSON.stringify({ model: "qwen3:8b", response: "", done: true }));
      }
      if (kind === "lmstudio" && req.url === "/api/v1/models")
        return res.end(
          JSON.stringify({ models: [{ key: "qwen3:8b", loaded_instances: loaded ? [{ id: "qwen3:8b", config: { context_length: 8192 } }] : [] }] }),
        );
      if (req.url === "/v1/chat/completions") {
        res.writeHead(200, { "content-type": "text/event-stream" });
        res.write(`data: ${JSON.stringify({ choices: [{ delta: { content: "H" } }] })}\n\n`);
        return res.end("data: [DONE]\n\n");
      }
      res.writeHead(404).end();
    });
  });
  await new Promise<void>((r) => server.listen(0, "127.0.0.1", r));
  base = `http://127.0.0.1:${(server.address() as AddressInfo).port}/v1`;
});
afterAll(() => new Promise<void>((r) => server.close(() => r())));
beforeEach(() => {
  clearModelCache();
  resetRejectedFields();
  kind = "other";
  loaded = false;
  failGenerate = false;
  loadMs = 0;
  seen = [];
});

const settings = (extra: Record<string, unknown> = {}, baseUrl = base) =>
  Settings.parse({ endpoints: [{ id: "x", name: "X", baseUrl, apiKey: "hemmelig" }], activeEndpoint: "x", defaultModel: "qwen3:8b", ...extra });
const policy = (extra: Record<string, unknown> = {}) => Policy.parse(extra);
const paths = () => seen.map((r) => `${r.method} ${r.url}`);

describe("hvornår der må forvarmes", () => {
  const local = { baseUrl: "http://127.0.0.1:11434/v1" };
  const remote = { baseUrl: "https://api.example.com/v1" };

  it("standarden er kun modelservere på maskinen selv", () => {
    expect(Settings.parse({ endpoints: [{ id: "x", name: "X", baseUrl: base }], activeEndpoint: "x" }).preload).toBe("local");
    expect(preloadSkip(settings(), policy(), local)).toBeUndefined();
    expect(preloadSkip(settings(), policy({ allowedHosts: ["api.example.com"] }), remote)).toBe("remote");
    expect(preloadSkip(settings(), policy(), { baseUrl: "http://localhost:1234/v1" })).toBeUndefined();
    expect(preloadSkip(settings(), policy({ allowedHosts: ["192.168.1.20"] }), { baseUrl: "http://192.168.1.20:11434/v1" })).toBe("remote");
  });

  it("andre adresser kræver, at brugeren har slået det til – og at politikken tillader adressen", () => {
    expect(preloadSkip(settings({ preload: "all" }), policy({ allowedHosts: ["api.example.com"] }), remote)).toBeUndefined();
    expect(preloadSkip(settings({ preload: "all" }), policy(), remote)).toBe("not-allowed");
  });

  it("kan slås fra af brugeren og af organisationen", () => {
    expect(preloadSkip(settings({ preload: "off" }), policy(), local)).toBe("off");
    expect(preloadSkip(settings({ preload: "all" }), policy({ preload: false }), local)).toBe("policy");
    expect(Policy.parse({}).preload).toBe(true);
  });
});

describe("forvarmningen mod modelserveren", () => {
  it("Ollama: modellen indlæses med Ollamas eget kald, uden prompt", async () => {
    kind = "ollama";
    const r = await warmModel(settings(), policy());
    expect(r).toMatchObject({ status: "loaded", model: "qwen3:8b" });
    const generate = seen.find((x) => x.url === "/api/generate")!;
    expect(generate.method).toBe("POST");
    expect(generate.body).toEqual({ model: "qwen3:8b" });
    expect(generate.auth).toBe("Bearer hemmelig");
    expect(paths()).not.toContain("POST /v1/chat/completions");
  });

  it("Ollama: er modellen allerede indlæst, sendes der intet til den", async () => {
    kind = "ollama";
    loaded = true;
    expect(await warmModel(settings(), policy())).toEqual({ status: "already", model: "qwen3:8b" });
    // Kun opslag om modellen – intet kald, der får den til at arbejde.
    expect(paths()).toContain("GET /api/ps");
    expect(paths()).not.toContain("POST /api/generate");
    expect(paths()).not.toContain("POST /v1/chat/completions");
  });

  it("LM Studio: indlæses med et svar på ét token – og kun, når modellen ikke er inde", async () => {
    kind = "lmstudio";
    expect(await warmModel(settings(), policy())).toMatchObject({ status: "loaded" });
    const chat = seen.find((x) => x.url === "/v1/chat/completions")!.body as { model: string; max_tokens: number; messages: { content: string }[] };
    expect(chat).toMatchObject({ model: "qwen3:8b", max_tokens: 1 });
    // Prompten er fast: der sendes aldrig dokumentindhold.
    expect(chat.messages).toEqual([{ role: "user", content: "Hi" }]);
    seen = [];
    clearModelCache();
    loaded = true;
    expect(await warmModel(settings(), policy())).toEqual({ status: "already", model: "qwen3:8b" });
    expect(paths()).not.toContain("POST /v1/chat/completions");
  });

  it("andre servere: et svar på ét token", async () => {
    expect(await warmModel(settings(), policy())).toMatchObject({ status: "loaded", model: "qwen3:8b" });
    expect(paths().filter((p) => p === "POST /v1/chat/completions")).toHaveLength(1);
  });

  it("uden valgt standardmodel indlæses den første, serveren udbyder", async () => {
    expect(await warmModel(settings({ defaultModel: "" }), policy())).toMatchObject({ status: "loaded", model: "første-model" });
  });

  it("slået fra, forbudt eller en anden maskine: serveren kontaktes slet ikke", async () => {
    expect(await warmModel(settings({ preload: "off" }), policy())).toEqual({ status: "skipped", reason: "off" });
    expect(await warmModel(settings(), policy({ preload: false }))).toEqual({ status: "skipped", reason: "policy" });
    const elsewhere = settings({}, "https://api.example.com/v1");
    expect(await warmModel(elsewhere, policy({ allowedHosts: ["api.example.com"] }))).toEqual({ status: "skipped", reason: "remote" });
    expect(seen).toEqual([]);
  });

  it("kan modellen ikke indlæses, er det et svar og ikke en fejl", async () => {
    kind = "ollama";
    failGenerate = true;
    expect(await warmModel(settings(), policy())).toEqual({ status: "failed", model: "qwen3:8b", message: "HTTP 500" });
    // En server, der ikke svarer: heller ikke dér kastes der.
    const dead = settings({ defaultModel: "" }, "http://127.0.0.1:9/v1");
    expect((await warmModel(dead, policy())).status).toBe("failed");
  });

  it("to forvarmninger på samme tid deler én indlæsning", async () => {
    kind = "ollama";
    loadMs = 80;
    const [a, b] = await Promise.all([warmModel(settings(), policy()), warmModel(settings(), policy())]);
    expect(a).toBe(b);
    expect(paths().filter((p) => p === "POST /api/generate")).toHaveLength(1);
  });
});
