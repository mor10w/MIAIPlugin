import { createServer, type IncomingMessage, type Server } from "node:http";
import type { AddressInfo } from "node:net";
import { afterAll, beforeAll, beforeEach, describe, expect, it } from "vitest";
import { cacheReport, measureCache, QUESTIONS, readStats, turnMessages, type CacheRow } from "../src/cache.js";

/**
 * Måleværktøjet til genbrug af prompten (#102, ADR-0019) mod en efterlignet modelserver, der
 * genbruger det fælles præfiks med forrige kald, som llama.cpp gør. Det viser, at opstillingen
 * giver det præfiks, den skal – ikke hvordan en rigtig server opfører sig.
 */

/** Ca. 4 tegn pr. token, som en server ville tælle det. */
const tokens = (chars: number) => Math.round(chars / 4);

type Mode = "llamacpp" | "openai" | "plain" | "down";
let mode: Mode = "llamacpp";
/** Det, serveren har i sin cache: forrige prompt og det svar, den selv skrev. */
let cache = "";
let server: Server;
let baseUrl: string;

const readBody = (req: IncomingMessage) =>
  new Promise<string>((ok) => {
    let s = "";
    req.on("data", (c) => (s += c));
    req.on("end", () => ok(s));
  });

beforeAll(async () => {
  server = createServer(async (req, res) => {
    if (!req.url?.endsWith("/chat/completions")) return res.writeHead(404).end();
    if (mode === "down") return res.writeHead(503).end("model is loading");
    const body = JSON.parse(await readBody(req)) as { messages: { role: string; content: string }[]; max_tokens: number };
    const prompt = body.messages.map((m) => `<${m.role}>${m.content}`).join("");
    let common = 0;
    while (common < prompt.length && common < cache.length && prompt[common] === cache[common]) common++;
    // Et svar af almindelig længde (ca. 100 tokens): det er den tidligere samtale, der kan genbruges.
    const answer = `Svar ${body.messages.length}: ${"Reglen gælder for alle medarbejdere. ".repeat(11)}`.trim();
    cache = `${prompt}<assistant>${answer}`;
    const usage = {
      prompt_tokens: tokens(prompt.length),
      completion_tokens: 4,
      ...(mode === "openai" ? { prompt_tokens_details: { cached_tokens: tokens(common) } } : {}),
    };
    res.setHeader("content-type", "application/json");
    res.end(
      JSON.stringify({
        choices: [{ message: { content: answer }, finish_reason: "stop" }],
        usage,
        ...(mode === "llamacpp" ? { timings: { cache_n: tokens(common), prompt_n: tokens(prompt.length) - tokens(common) } } : {}),
      }),
    );
  });
  await new Promise<void>((ok) => server.listen(0, "127.0.0.1", ok));
  baseUrl = `http://127.0.0.1:${(server.address() as AddressInfo).port}/v1`;
});
afterAll(() => new Promise<void>((ok) => server.close(() => ok())));
beforeEach(() => {
  mode = "llamacpp";
  cache = "";
});

const later = (rows: CacheRow[], layout: CacheRow["layout"]) => rows.filter((r) => r.layout === layout && r.turn >= 2);
const evaluated = (rows: CacheRow[]) => rows.reduce((s, r) => s + (r.evaluated ?? 0), 0);

describe("opstillingen af samtalen", () => {
  const opts = { nonce: "x", docChars: 2000 };
  it("ny opstilling: uddragene står ved spørgsmålet, og systembeskeden er ens for alle spørgsmål", () => {
    const first = turnMessages("question", 0, [], opts);
    const third = turnMessages("question", 2, ["Svar 1", "Svar 2"], opts);
    expect(third[0]).toEqual(first[0]);
    expect(first[0].content).not.toContain("<source n=");
    expect(third.at(-1)!.content.startsWith(QUESTIONS[2])).toBe(true);
    expect(third.at(-1)!.content).toContain('<source n="1" title="Politik 3.1.docx"');
    expect(third.slice(1, -1).map((m) => m.content)).toEqual([QUESTIONS[0], "Svar 1", QUESTIONS[1], "Svar 2"]);
    // Reglerne for uddragene står i systembeskeden, ikke ved spørgsmålet.
    expect(first[0].content).toMatch(/cite it with its number in square brackets/);
    expect(third.at(-1)!.content).not.toMatch(/cite it/);
  });

  it("gammel opstilling: uddragene står sidst i systembeskeden, og den skifter med dem", () => {
    const first = turnMessages("system", 0, [], opts);
    const second = turnMessages("system", 1, ["Svar 1"], opts);
    expect(first[0].content).toContain('<source n="1" title="Politik 1.1.docx"');
    expect(second[0].content).not.toEqual(first[0].content);
    expect(second.at(-1)).toEqual({ role: "user", content: QUESTIONS[1] });
  });
});

describe("måling mod en server, der genbruger præfikset", () => {
  it("fra tredje spørgsmål beregnes færre tokens med uddragene ved spørgsmålet", async () => {
    const rows = await measureCache({ baseUrl, model: "mock", docChars: 4000 });
    expect(rows).toHaveLength(QUESTIONS.length * 2);
    // Første spørgsmål har intet at genbruge ud over de faste regler fra forrige kørsel.
    expect(rows[0].cached).toBe(0);
    // Den tidligere samtale genbruges kun, når uddragene ikke står foran den.
    expect(evaluated(later(rows, "question"))).toBeLessThan(evaluated(later(rows, "system")));
    for (const r of later(rows, "question")) expect(r.cached! / r.promptTokens!).toBeGreaterThan(0.5);
    // Andet spørgsmål er der ingen forskel på: der er ingen tidligere samtale endnu.
    const second = (layout: CacheRow["layout"]) => rows.find((r) => r.layout === layout && r.turn === 1)!;
    expect(Math.abs(second("question").evaluated! - second("system").evaluated!)).toBeLessThan(20);
    // Fjerde spørgsmål: de to første spørgsmål og svar (ca. 200 tokens) regnes ikke om.
    const fourth = (layout: CacheRow["layout"]) => rows.find((r) => r.layout === layout && r.turn === 3)!;
    expect(fourth("system").evaluated! - fourth("question").evaluated!).toBeGreaterThan(150);
  });

  it("læser også OpenAI-formatets cached_tokens og klarer en server uden tal", async () => {
    mode = "openai";
    const rows = await measureCache({ baseUrl, model: "mock", docChars: 2000 });
    expect(rows.at(-1)!.cached).toBeGreaterThan(0);
    expect(rows.at(-1)!.evaluated).toBe(rows.at(-1)!.promptTokens! - rows.at(-1)!.cached!);

    mode = "plain";
    const plain = await measureCache({ baseUrl, model: "mock", docChars: 2000 });
    expect(plain.every((r) => r.cached === undefined && r.evaluated === undefined && r.promptTokens! > 0)).toBe(true);
    expect(cacheReport(plain, { baseUrl, model: "mock" })).toContain("Serveren oplyser ikke, hvor mange tokens den genbruger.");
  });

  it("rapporten har en tabel pr. opstilling og en sammenligning fra tredje spørgsmål", async () => {
    const report = cacheReport(await measureCache({ baseUrl, model: "mock", docChars: 2000 }), { baseUrl, model: "mock" });
    expect(report).toContain("### Uddrag ved spørgsmålet (nu)");
    expect(report).toContain("### Uddrag i systembeskeden (før)");
    expect(report).toMatch(/Beregnede tokens: \d+ med uddragene ved spørgsmålet mod \d+ med uddragene i systembeskeden\./);
    expect(report.match(/^\| \d \|/gm)).toHaveLength(QUESTIONS.length * 2);
  });

  it("en fejl fra serveren giver en forståelig besked", async () => {
    mode = "down";
    await expect(measureCache({ baseUrl, model: "mock" })).rejects.toThrow("HTTP 503 fra modelserveren: model is loading");
  });
});

describe("serverens tal", () => {
  it("llama.cpp: timings.cache_n og prompt_n", () => {
    expect(readStats({ usage: { prompt_tokens: 237 }, timings: { cache_n: 236, prompt_n: 1 } }, 31)).toEqual({
      ms: 31,
      promptTokens: 237,
      cached: 236,
      evaluated: 1,
    });
  });
  it("uden tal fra serveren er kun tiden kendt", () => {
    expect(readStats({ choices: [] }, 12)).toEqual({ ms: 12, promptTokens: undefined, cached: undefined, evaluated: undefined });
    expect(readStats(null, 12).ms).toBe(12);
  });
});
