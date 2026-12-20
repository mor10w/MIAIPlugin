import { execFileSync } from "node:child_process";
import { createReadStream, existsSync, mkdtempSync, readFileSync, statSync } from "node:fs";
import { createServer as createHttp, type IncomingMessage, type Server } from "node:http";
import { createServer as createHttps } from "node:https";
import type { AddressInfo } from "node:net";
import { tmpdir } from "node:os";
import { extname, join, normalize, resolve } from "node:path";
import { fileURLToPath } from "node:url";

export const DIST = resolve(fileURLToPath(new URL("../../dist", import.meta.url)));

/** Svar fra mock-modellen pr. forespørgsel. */
export type ModelReply =
  /**
   * Streamet svar (SSE), ét chunk pr. element. promptTokens og completionTokens sendes som usage
   * (kun med stream_options). delayMs er pausen mellem chunks (standard 5 ms) – til hastighedsmålingen (#100).
   */
  | { stream: string[]; promptTokens?: number; completionTokens?: number; delayMs?: number; finishReason?: string }
  /** HTTP-fejl fra endpointen. */
  | { status: number; error: string }
  /** Server, der ignorerer stream=true og svarer med ét JSON-objekt. */
  | { json: string }
  /** Værktøjskald (OpenAI tool_calls), evt. med indledende tekst før kaldet. */
  | { toolCall: { name: string; args: unknown }; text?: string };

export interface ChatRequestBody {
  model: string;
  messages: { role: string; content: string; tool_calls?: unknown[] }[];
  stream?: boolean;
  presence_penalty?: number;
  response_format?: { type: string };
  tools?: unknown[];
  [key: string]: unknown;
}

/**
 * Værktøjets eget API ud over /v1 (#73): Ollamas /api/show, /api/ps og /api/tags, LM Studios /api/v1/models.
 * Med Ollama svarer mocken også på /api/generate uden prompt (indlæs model, #102). Uden `ps` viser
 * /api/ps de modeller, der er indlæst på den måde.
 */
export interface MockNative {
  ollama?: { show: unknown; ps?: unknown; tags?: unknown };
  lmstudio?: unknown;
}

/** OpenAI-kompatibel mock (som Ollama/LM Studio) på en tilfældig port. */
export class MockModel {
  readonly requests: ChatRequestBody[] = [];
  /** Tekster sendt til /v1/embeddings (F15). */
  readonly embeddingInputs: string[] = [];
  /** Modeller, der er bedt indlæst med Ollamas /api/generate uden prompt (#102), i rækkefølge. */
  readonly loads: string[] = [];
  /** Bestemmer svaret ud fra forespørgslen. Standard: et kort streamet svar. */
  reply: (body: ChatRequestBody) => ModelReply = () => ({ stream: ["ok"] });
  private server?: Server;
  url = "";

  constructor(readonly opts: { cors?: boolean; models?: string[]; port?: number; native?: MockNative } = {}) {}

  get lastRequest(): ChatRequestBody | undefined {
    return this.requests.at(-1);
  }

  /**
   * Venter på, at task pane har kaldt modellen, og giver den seneste forespørgsel. Bruges lige
   * efter "Kør": før chat-kaldet spørger MIAI efter modellens kontekst (#73), så kaldet kommer
   * ikke nødvendigvis med det samme.
   */
  async waitForRequest(timeoutMs = 10_000): Promise<ChatRequestBody> {
    const end = Date.now() + timeoutMs;
    while (!this.requests.length) {
      if (Date.now() > end) throw new Error("Modellen blev ikke kaldt.");
      await new Promise((ok) => setTimeout(ok, 20));
    }
    return this.requests.at(-1)!;
  }

  async start(): Promise<this> {
    this.server = createHttp(async (req, res) => {
      if (this.opts.cors !== false) {
        res.setHeader("access-control-allow-origin", "*");
        res.setHeader("access-control-allow-headers", "content-type, authorization");
      }
      if (req.method === "OPTIONS") return res.end();
      const native = this.opts.native;
      if (native?.ollama && req.url === "/api/generate" && req.method === "POST") {
        const body = JSON.parse(await readBody(req)) as { model?: string; prompt?: string };
        res.setHeader("content-type", "application/json");
        // Kun indlæsning (ingen prompt) understøttes: MIAI genererer aldrig gennem Ollamas eget API.
        if (!body.model || body.prompt) return res.writeHead(400).end(JSON.stringify({ error: "kun indlæsning" }));
        this.loads.push(body.model);
        return res.end(JSON.stringify({ model: body.model, response: "", done: true }));
      }
      const loadedNow = { models: [...new Set(this.loads)].map((m) => ({ name: m, model: m })) };
      const nativeReply =
        native?.ollama && req.url === "/api/show" && req.method === "POST"
          ? native.ollama.show
          : native?.ollama && req.url === "/api/ps"
            ? (native.ollama.ps ?? loadedNow)
            : native?.ollama && req.url === "/api/tags"
              ? (native.ollama.tags ?? { models: [] })
              : native?.lmstudio && req.url === "/api/v1/models"
                ? native.lmstudio
                : undefined;
      if (nativeReply !== undefined) {
        if (req.method === "POST") await readBody(req);
        res.setHeader("content-type", "application/json");
        return res.end(JSON.stringify(nativeReply));
      }
      if (req.url === "/v1/models") {
        res.setHeader("content-type", "application/json");
        return res.end(JSON.stringify({ object: "list", data: (this.opts.models ?? ["qwen3:4b"]).map((id) => ({ id })) }));
      }
      // Embeddings (F15): ord hashes til 64 dimensioner – deterministisk, og tekster med de samme
      // ord ligner hinanden, så søgningen finder det rigtige uddrag.
      if (req.url === "/v1/embeddings") {
        const { input } = JSON.parse(await readBody(req)) as { input: string[] };
        this.embeddingInputs.push(...input);
        const vec = (t: string) => {
          const v = new Array(64).fill(0);
          for (const w of t.toLowerCase().match(/\p{L}{3,}/gu) ?? []) {
            let h = 0;
            for (const ch of w) h = (h * 31 + ch.charCodeAt(0)) >>> 0;
            v[h % 64] += 1;
          }
          return v;
        };
        res.setHeader("content-type", "application/json");
        return res.end(JSON.stringify({ data: input.map((t, index) => ({ index, embedding: vec(t) })) }));
      }
      if (req.url !== "/v1/chat/completions") {
        res.statusCode = 404;
        return res.end();
      }
      const body = JSON.parse(await readBody(req)) as ChatRequestBody;
      this.requests.push(body);
      const r = this.reply(body);
      if ("status" in r) {
        res.statusCode = r.status;
        res.setHeader("content-type", "application/json");
        return res.end(JSON.stringify({ error: { message: r.error } }));
      }
      if ("json" in r) {
        res.setHeader("content-type", "application/json");
        return res.end(JSON.stringify({ choices: [{ message: { content: r.json }, finish_reason: "stop" }] }));
      }
      res.writeHead(200, { "content-type": "text/event-stream" });
      const chunks =
        "toolCall" in r
          ? [
              ...(r.text ? [{ choices: [{ delta: { content: r.text } }] }] : []),
              {
                choices: [
                  {
                    delta: {
                      tool_calls: [
                        { index: 0, id: "call_1", type: "function", function: { name: r.toolCall.name, arguments: JSON.stringify(r.toolCall.args) } },
                      ],
                    },
                    finish_reason: "tool_calls",
                  },
                ],
              },
            ]
          : [
              ...r.stream.map((content, i) => ({
                choices: [{ delta: { content }, finish_reason: i === r.stream.length - 1 ? (r.finishReason ?? "stop") : null }],
              })),
              ...((r.promptTokens !== undefined || r.completionTokens !== undefined) && body.stream_options
                ? [{ choices: [], usage: { prompt_tokens: r.promptTokens, completion_tokens: r.completionTokens ?? 10 } }]
                : []),
            ];
      const delay = "stream" in r ? (r.delayMs ?? 5) : 5;
      for (const c of chunks) {
        res.write(`data: ${JSON.stringify(c)}\n\n`);
        await new Promise((ok) => setTimeout(ok, delay)); // realistisk streaming: flere renders i UI'et
      }
      res.end("data: [DONE]\n\n");
    });
    this.url = `http://127.0.0.1:${await listen(this.server, this.opts.port)}/v1`;
    return this;
  }

  async stop(): Promise<void> {
    await close(this.server);
  }
}

/** Selvsigneret certifikat for localhost (Office kræver HTTPS). Laves én gang pr. testkørsel. */
export function testCert(): { cert: Buffer; key: Buffer } {
  const dir = process.env.MIAI_E2E_CERT_DIR ?? mkdtempSync(join(tmpdir(), "miai-e2e-cert-"));
  process.env.MIAI_E2E_CERT_DIR = dir;
  const cert = join(dir, "localhost.crt");
  const key = join(dir, "localhost.key");
  if (!existsSync(cert)) {
    execFileSync(
      "openssl",
      [
        "req",
        "-x509",
        "-newkey",
        "rsa:2048",
        "-nodes",
        "-days",
        "2",
        "-sha256",
        "-subj",
        "/CN=localhost",
        "-addext",
        "subjectAltName=DNS:localhost,IP:127.0.0.1",
        "-keyout",
        key,
        "-out",
        cert,
      ],
      { stdio: "ignore" },
    );
  }
  return { cert: readFileSync(cert), key: readFileSync(key) };
}

const TYPES: Record<string, string> = {
  ".html": "text/html; charset=utf-8",
  ".js": "text/javascript",
  ".css": "text/css",
  ".png": "image/png",
  ".svg": "image/svg+xml",
  ".json": "application/json",
};

/** Hoster add-in'ets build statisk over HTTPS – som GitHub Pages (direkte tilstand). */
export async function startStaticHost(): Promise<{ origin: string; stop: () => Promise<void> }> {
  const server = createHttps(testCert(), (req, res) => {
    const path = normalize(decodeURIComponent((req.url ?? "/").split("?")[0]));
    const file = join(DIST, path);
    if (!file.startsWith(DIST) || !existsSync(file) || statSync(file).isDirectory()) {
      res.statusCode = 404;
      return res.end();
    }
    res.setHeader("content-type", TYPES[extname(file)] ?? "application/octet-stream");
    createReadStream(file).pipe(res);
  });
  const port = await listen(server);
  return { origin: `https://localhost:${port}`, stop: () => close(server) };
}

/** Starter den rigtige MIAI Bridge (bygget) med en midlertidig konfiguration, der peger på mock-modellen. */
export async function startBridge(
  modelUrl: string,
  settings: Record<string, unknown> = {},
): Promise<{ origin: string; token: string; opened: string[]; stop: () => Promise<void> }> {
  const { ConfigStore } = await import("@miai/bridge/dist/config.js");
  // Testene må ikke skrive i udviklerens rigtige nøglering (#16).
  const { MemorySecrets } = await import("@miai/bridge/dist/secrets.js");
  const { buildServer } = await import("@miai/bridge/dist/server.js");
  const { Settings } = await import("@miai/shared");
  const dir = mkdtempSync(join(tmpdir(), "miai-e2e-bridge-"));
  const store = new ConfigStore(dir, join(dir, "ingen-politik.json"), new MemorySecrets());
  store.update(Settings.parse({ endpoints: [{ id: "mock", name: "Mock", baseUrl: modelUrl }], activeEndpoint: "mock", ...settings }));
  // Porten skal kendes, før serveren bygges (Host-tjekket), så find en ledig først.
  const port = await freePort();
  // forceCloseConnections: luk browserens keep-alive-forbindelser ved oprydning (ellers venter close ~15 s).
  // Adgangstoken som i det personlige manifest (#11).
  const token = `e2e-${Math.random().toString(36).slice(2)}${Math.random().toString(36).slice(2)}`;
  // "Åbn fil" (F15) må ikke starte et program på testmaskinen – åbnede stier registreres i stedet.
  const opened: string[] = [];
  const app = await buildServer({
    store,
    port,
    token,
    addinDir: DIST,
    https: testCert(),
    fastify: { forceCloseConnections: true },
    open: async (p: string) => void opened.push(p),
  });
  await app.listen({ host: "127.0.0.1", port });
  return { origin: `https://localhost:${port}`, token, opened, stop: () => app.close() };
}

function readBody(req: IncomingMessage): Promise<string> {
  return new Promise((ok, fail) => {
    let s = "";
    req.on("data", (c) => (s += c));
    req.on("end", () => ok(s));
    req.on("error", fail);
  });
}

function listen(server: Server | ReturnType<typeof createHttps>, port = 0): Promise<number> {
  return new Promise((ok, fail) => {
    server.once("error", fail);
    server.listen(port, "127.0.0.1", () => ok((server.address() as AddressInfo).port));
  });
}

/** Er en fast port ledig? (Tests, der bruger kendte værktøjsporte, springes over, hvis fx Ollama kører lokalt.) */
export async function portIsFree(port: number): Promise<boolean> {
  const s = createHttp();
  try {
    await listen(s, port);
    return true;
  } catch {
    return false;
  } finally {
    await close(s);
  }
}

function close(server?: { close: (cb: () => void) => void; closeAllConnections?: () => void }): Promise<void> {
  if (!server) return Promise.resolve();
  server.closeAllConnections?.();
  return new Promise((ok) => server.close(() => ok()));
}

async function freePort(): Promise<number> {
  const s = createHttp();
  const port = await listen(s);
  await close(s);
  return port;
}
