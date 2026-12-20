import { createServer, type Server } from "node:http";
import type { AddressInfo } from "node:net";
import { afterAll, beforeAll, beforeEach, describe, expect, it } from "vitest";
import { clearModelCache, executeTask } from "./engine.js";
import { parseSseLine, resetRejectedFields } from "./openai.js";
import {
  addSpeedSample,
  estimateSeconds,
  ETA_MIN_SECONDS,
  fittingModelBytes,
  isLoopbackUrl,
  isRecommended,
  MAX_SPEED_ENTRIES,
  MAX_TASK_LENGTHS,
  memoryFit,
  MIN_RATIO_CHARS,
  parseSpeeds,
  recordSpeed,
  speedFor,
  speedVerdict,
  WARM_WINDOW_MS,
  type CallTiming,
  type ModelSpeed,
} from "./speed.js";
import { getTask } from "./tasks.js";
import { Policy, Settings, TaskRequest, type TaskEvent } from "./types.js";

/** Modellens hastighed (#100): gennemsnittet, vurderingen pr. opgavetype og motorens måling. */

const URL_A = "http://127.0.0.1:11434/v1";
const sample = (t: Partial<CallTiming> = {}): CallTiming => ({ firstMs: 600, genMs: 2_000, outputTokens: 80, estimated: false, loaded: true, ...t });

describe("gennemsnittet pr. adresse og model", () => {
  it("første måling: tokens pr. sekund og tid til første tegn gemmes, som de er", () => {
    expect(addSpeedSample(undefined, `${URL_A}/`, "qwen3:8b", sample(), 1_000)).toEqual({
      baseUrl: URL_A,
      model: "qwen3:8b",
      tokensPerSec: 40,
      speedSamples: 1,
      firstMs: 600,
      firstSamples: 1,
      lastAt: 1_000,
    });
  });

  it("senere målinger glider ind med vægten 0,3", () => {
    const first = addSpeedSample(undefined, URL_A, "m", sample(), 1_000);
    const next = addSpeedSample(first, URL_A, "m", sample({ outputTokens: 40, firstMs: 1_600 }), 2_000);
    expect(next.tokensPerSec).toBeCloseTo(40 + 0.3 * (20 - 40));
    expect(next.firstMs).toBeCloseTo(600 + 0.3 * (1_600 - 600));
    expect(next).toMatchObject({ speedSamples: 2, firstSamples: 2, lastAt: 2_000 });
  });

  it("for korte svar siger intet om hastigheden – men tiden til første tegn tæller stadig", () => {
    const few = addSpeedSample(undefined, URL_A, "m", sample({ outputTokens: 15 }), 1_000);
    expect(few.tokensPerSec).toBeUndefined();
    expect(few).toMatchObject({ speedSamples: 0, firstMs: 600, firstSamples: 1 });
    // Et svar i ét stykke (server uden streaming): ingen tid at dele tokens med.
    expect(addSpeedSample(undefined, URL_A, "m", sample({ genMs: 0 }), 1_000).tokensPerSec).toBeUndefined();
  });

  it("var modellen ikke indlæst, holdes ventetiden ude – hastigheden tæller", () => {
    const cold = addSpeedSample(undefined, URL_A, "m", sample({ loaded: false, firstMs: 25_000 }), 1_000);
    expect(cold).toMatchObject({ tokensPerSec: 40, speedSamples: 1, firstSamples: 0 });
    expect(cold.firstMs).toBeUndefined();
    const warm = addSpeedSample(cold, URL_A, "m", sample({ loaded: true, firstMs: 700 }), 2_000);
    expect(warm).toMatchObject({ firstMs: 700, firstSamples: 1 });
  });

  it("siger værktøjet ikke, om modellen var indlæst, tæller kun kald kort efter et andet", () => {
    const unknown = (firstMs: number) => sample({ loaded: undefined, firstMs });
    const first = addSpeedSample(undefined, URL_A, "m", unknown(9_000), 1_000);
    expect(first.firstMs).toBeUndefined();
    const soon = addSpeedSample(first, URL_A, "m", unknown(500), 1_000 + WARM_WINDOW_MS - 1);
    expect(soon).toMatchObject({ firstMs: 500, firstSamples: 1 });
    const later = addSpeedSample(soon, URL_A, "m", unknown(9_000), soon.lastAt + WARM_WINDOW_MS);
    expect(later).toMatchObject({ firstMs: 500, firstSamples: 1 });
  });

  it("et estimat mærkes; en målt hastighed erstatter det og ændres ikke af senere estimater", () => {
    const est = addSpeedSample(undefined, URL_A, "m", sample({ estimated: true, outputTokens: 60 }), 1_000);
    expect(est).toMatchObject({ tokensPerSec: 30, estimated: true, speedSamples: 1 });
    const est2 = addSpeedSample(est, URL_A, "m", sample({ estimated: true, outputTokens: 100 }), 2_000);
    expect(est2).toMatchObject({ estimated: true, speedSamples: 2 });
    expect(est2.tokensPerSec).toBeCloseTo(30 + 0.3 * (50 - 30));
    const measured = addSpeedSample(est2, URL_A, "m", sample({ outputTokens: 80 }), 3_000);
    expect(measured).toMatchObject({ tokensPerSec: 40, speedSamples: 1 });
    expect(measured.estimated).toBeUndefined();
    const ignored = addSpeedSample(measured, URL_A, "m", sample({ estimated: true, outputTokens: 400 }), 4_000);
    expect(ignored).toMatchObject({ tokensPerSec: 40, speedSamples: 1 });
    expect(ignored.estimated).toBeUndefined();
  });

  it("listen: én post pr. adresse og model, nyeste først, og de ældste falder ud", () => {
    let list: ModelSpeed[] = [];
    list = recordSpeed(list, URL_A, "a", sample(), 1_000);
    list = recordSpeed(list, URL_A, "b", sample(), 2_000);
    list = recordSpeed(list, "http://127.0.0.1:1234/v1", "a", sample(), 3_000);
    list = recordSpeed(list, `${URL_A}/`, "a", sample(), 4_000);
    expect(list.map((s) => `${s.baseUrl}|${s.model}|${s.speedSamples}`)).toEqual([`${URL_A}|a|2`, "http://127.0.0.1:1234/v1|a|1", `${URL_A}|b|1`]);
    expect(speedFor(list, `${URL_A}//`, "a")?.speedSamples).toBe(2);
    expect(speedFor(list, URL_A, "ukendt")).toBeUndefined();
    for (let i = 0; i < MAX_SPEED_ENTRIES + 5; i++) list = recordSpeed(list, URL_A, `m${i}`, sample(), 10_000 + i);
    expect(list).toHaveLength(MAX_SPEED_ENTRIES);
    expect(list[0].model).toBe(`m${MAX_SPEED_ENTRIES + 4}`);
    expect(speedFor(list, URL_A, "a")).toBeUndefined();
  });

  it("en gemt liste læses tolerant: ugyldige poster springes over", () => {
    const good = addSpeedSample(undefined, URL_A, "m", sample(), 1_000);
    expect(parseSpeeds([good, { model: "uden adresse" }, "tekst", { ...good, tokensPerSec: -1 }])).toEqual([good]);
    expect(parseSpeeds({ ikke: "en liste" })).toEqual([]);
  });
});

describe("grundlaget for tidsestimatet (#102)", () => {
  it("hver kørsel gemmer, hvor meget opgaven skrev – og forholdet til input, når der er nok input", () => {
    const first = addSpeedSample(undefined, URL_A, "m", sample({ outputTokens: 200 }), 1_000, { task: "rewrite", inputChars: 800 });
    expect(first.tasks).toEqual({ rewrite: { tokens: 200, perChar: 0.25, n: 1 } });
    const next = addSpeedSample(first, URL_A, "m", sample({ outputTokens: 100 }), 2_000, { task: "rewrite", inputChars: 1_000 });
    expect(next.tasks!.rewrite.tokens).toBeCloseTo(200 + 0.3 * (100 - 200));
    expect(next.tasks!.rewrite.perChar).toBeCloseTo(0.25 + 0.3 * (0.1 - 0.25));
    expect(next.tasks!.rewrite.n).toBe(2);
  });

  it("en kort markering siger intet om forholdet, men antallet af tokens tæller", () => {
    const short = addSpeedSample(undefined, URL_A, "m", sample({ outputTokens: 60 }), 1_000, { task: "rewrite", inputChars: MIN_RATIO_CHARS - 1 });
    expect(short.tasks).toEqual({ rewrite: { tokens: 60, n: 1 } });
    // Et tidligere forhold bevares, når en senere kørsel er for kort til at ændre det.
    const long = addSpeedSample(short, URL_A, "m", sample({ outputTokens: 100 }), 2_000, { task: "rewrite", inputChars: 400 });
    const again = addSpeedSample(long, URL_A, "m", sample({ outputTokens: 10 }), 3_000, { task: "rewrite", inputChars: 20 });
    expect(again.tasks!.rewrite.perChar).toBe(0.25);
  });

  it("uden en opgave gemmes intet om længden, og de ældste opgaver falder ud", () => {
    expect(addSpeedSample(undefined, URL_A, "m", sample(), 1_000).tasks).toBeUndefined();
    let s: ModelSpeed | undefined;
    for (let i = 0; i < MAX_TASK_LENGTHS + 3; i++) s = addSpeedSample(s, URL_A, "m", sample(), 1_000 + i, { task: `opgave-${i}`, inputChars: 500 });
    // En opgave, der bruges igen, rykker bagest og overlever.
    s = addSpeedSample(s, URL_A, "m", sample(), 9_000, { task: "opgave-3", inputChars: 500 });
    const ids = Object.keys(s!.tasks!);
    expect(ids).toHaveLength(MAX_TASK_LENGTHS);
    expect(ids.at(-1)).toBe("opgave-3");
    expect(ids).not.toContain("opgave-0");
  });

  it("ventetiden, før modellen begynder at skrive, gemmes for kald med indlæst model", () => {
    const warm = addSpeedSample(undefined, URL_A, "m", sample({ waitMs: 400 }), 1_000);
    expect(warm.waitMs).toBe(400);
    expect(addSpeedSample(undefined, URL_A, "m", sample({ waitMs: 30_000, loaded: false }), 1_000).waitMs).toBeUndefined();
  });

  it("opgaver, der skriver markeringen om: skønnet følger inputtets længde", () => {
    const speed: ModelSpeed = { baseUrl: URL_A, model: "m", tokensPerSec: 20, speedSamples: 3, firstSamples: 0, lastAt: 1 };
    // Uden tidligere kørsler: et svar på størrelse med input (3,5 tegn pr. token).
    expect(estimateSeconds(speed, { task: "rewrite", inputChars: 3_500, scales: true })).toBeCloseTo(50);
    expect(estimateSeconds(speed, { task: "rewrite", inputChars: 7_000, scales: true })).toBeCloseTo(100);
    // Med tidligere kørsler bruges det målte forhold – fx en model, der tænker, før den svarer.
    const known = { ...speed, waitMs: 2_000, tasks: { rewrite: { tokens: 900, perChar: 0.5, n: 4 } } };
    expect(estimateSeconds(known, { task: "rewrite", inputChars: 1_000, scales: true })).toBeCloseTo(2 + 500 / 20);
    expect(estimateSeconds(speed, { task: "rewrite", inputChars: 0, scales: true })).toBeUndefined();
  });

  it("andre opgaver: skønnet bygger på, hvad opgaven plejer at skrive – og udebliver uden tidligere kørsler", () => {
    const speed: ModelSpeed = { baseUrl: URL_A, model: "m", tokensPerSec: 40, speedSamples: 3, firstSamples: 0, lastAt: 1, waitMs: 1_000 };
    expect(estimateSeconds(speed, { task: "chat", inputChars: 20_000, scales: false })).toBeUndefined();
    const known = { ...speed, tasks: { chat: { tokens: 600, perChar: 0.03, n: 2 } } };
    expect(estimateSeconds(known, { task: "chat", inputChars: 20_000, scales: false })).toBeCloseTo(1 + 15);
    // Uden en målt hastighed er der intet at regne med.
    expect(estimateSeconds({ ...known, tokensPerSec: undefined }, { task: "chat", inputChars: 1, scales: false })).toBeUndefined();
    expect(estimateSeconds(undefined, { task: "chat", inputChars: 1, scales: false })).toBeUndefined();
  });
});

describe("vurderingen pr. opgavetype", () => {
  it("samme hastighed kan være hurtig nok til chat og langsom til agenten", () => {
    expect(speedVerdict("chat", 22)).toBe("fast");
    expect(speedVerdict("edit", 22)).toBe("ok");
    expect(speedVerdict("agent", 22)).toBe("ok");
    expect(speedVerdict("agent", 14)).toBe("slow");
    expect(speedVerdict("chat", 5)).toBe("slow");
    expect(speedVerdict("edit", 30)).toBe("fast");
  });

  it("anbefalinger: tabellen er tom, indtil eval-kørslerne (#2) er lavet", () => {
    expect(isRecommended("edit", "qwen3:8b")).toBe(false);
    const table = { edit: ["Qwen3:8b", "gemma3"] } as const;
    expect(isRecommended("edit", "qwen3:8b", table)).toBe(true);
    expect(isRecommended("edit", "gemma3:latest", table)).toBe(true);
    expect(isRecommended("edit", "gemma3:27b", table)).toBe(false);
    expect(isRecommended("agent", "qwen3:8b", table)).toBe(false);
  });
});

describe("maskinens hukommelse", () => {
  const GB = 1024 ** 3;
  it("en model, der fylder mere end maskinen har, kan ikke være der", () => {
    expect(memoryFit(20 * GB, 16 * GB)).toBe("too-big");
    // Konteksten og værktøjets eget forbrug kommer oveni filens størrelse.
    expect(memoryFit(14 * GB, 16 * GB)).toBe("too-big");
    expect(memoryFit(10 * GB, 16 * GB)).toBe("tight");
    expect(memoryFit(5 * GB, 16 * GB)).toBe("ok");
  });

  it("forslaget er en størrelse, der selv vurderes som i orden", () => {
    for (const ram of [8, 16, 32, 64]) expect(memoryFit(fittingModelBytes(ram * GB), ram * GB)).toBe("ok");
    expect(fittingModelBytes(16 * GB) / GB).toBeCloseTo(9.33, 1);
  });

  it("kun en modelserver på samme maskine siger noget om hukommelsen", () => {
    for (const url of ["http://127.0.0.1:11434/v1", "http://localhost:1234/v1", "http://[::1]:8000/v1", "https://ollama.localhost/v1"])
      expect(isLoopbackUrl(url), url).toBe(true);
    for (const url of ["http://192.168.1.20:11434/v1", "https://llm.firma.dk/v1", "ikke en url"]) expect(isLoopbackUrl(url), url).toBe(false);
  });
});

describe("strømmen: tænkning tæller med i målingen, men gives ikke videre", () => {
  const line = (delta: object) => `data: ${JSON.stringify({ choices: [{ delta }] })}`;
  it("reasoning_content og Ollamas reasoning giver kun en længde", () => {
    expect(parseSseLine(line({ reasoning_content: "Lad mig tænke" }))).toEqual({
      text: undefined,
      usage: undefined,
      toolCalls: undefined,
      finishReason: null,
      reasoningChars: 13,
    });
    expect(parseSseLine(line({ reasoning: "Hm" }))).toMatchObject({ reasoningChars: 2 });
    expect(parseSseLine(line({ content: "Svar" }))).toEqual({ text: "Svar", usage: undefined, toolCalls: undefined, finishReason: null });
    expect(parseSseLine(line({ role: "assistant", content: "" }))).toBeNull();
  });
});

// ---------------------------------------------------------------------------
// Motorens måling mod en server, der streamer med pauser
// ---------------------------------------------------------------------------

let server: Server;
let base = "";
/** Hvad serveren gør ved næste chat-kald. */
let plan: { wait: number; gap: number; reasoning: string[]; content: string[]; usage?: number; ollamaLoaded?: boolean } = {
  wait: 0,
  gap: 0,
  reasoning: [],
  content: [],
};
const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms));

beforeAll(async () => {
  server = createServer((req, res) => {
    let raw = "";
    req.on("data", (c) => (raw += c));
    req.on("end", async () => {
      res.setHeader("content-type", "application/json");
      if (req.url === "/v1/models") return res.end(JSON.stringify({ data: [{ id: "m" }] }));
      if (plan.ollamaLoaded !== undefined && req.url === "/api/show")
        return res.end(JSON.stringify({ model_info: { "general.architecture": "x" }, capabilities: [] }));
      if (plan.ollamaLoaded !== undefined && req.url === "/api/ps")
        return res.end(JSON.stringify({ models: plan.ollamaLoaded ? [{ name: "m", model: "m" }] : [] }));
      if (req.url !== "/v1/chat/completions") return res.writeHead(404).end();
      res.writeHead(200, { "content-type": "text/event-stream" });
      const send = (o: object) => res.write(`data: ${JSON.stringify(o)}\n\n`);
      // Rollen sendes straks, som mange servere gør; den er ikke et tegn fra modellen.
      send({ choices: [{ delta: { role: "assistant", content: "" } }] });
      await sleep(plan.wait);
      const parts = [...plan.reasoning.map((r) => ({ reasoning_content: r })), ...plan.content.map((c) => ({ content: c }))];
      for (let i = 0; i < parts.length; i++) {
        if (i > 0) await sleep(plan.gap);
        send({ choices: [{ delta: parts[i] }] });
      }
      if (plan.usage !== undefined) send({ choices: [], usage: { prompt_tokens: 12, completion_tokens: plan.usage } });
      res.end("data: [DONE]\n\n");
    });
  });
  await new Promise<void>((r) => server.listen(0, "127.0.0.1", r));
  base = `http://127.0.0.1:${(server.address() as AddressInfo).port}/v1`;
});
afterAll(() => new Promise<void>((r) => server.close(() => r())));
beforeEach(() => {
  clearModelCache();
  resetRejectedFields();
});

async function timingOf(id = "simplify") {
  const s = Settings.parse({ endpoints: [{ id: "x", name: "X", baseUrl: base }], activeEndpoint: "x" });
  const summary = await executeTask(getTask(id)!, TaskRequest.parse({ context: { host: "word", text: "En tekst." } }), {
    settings: s,
    endpoint: s.endpoints[0],
    policy: Policy.parse({}),
    emit: () => {},
    signal: new AbortController().signal,
  });
  return summary.timing;
}

/** Kører en opgave og samler hændelserne (#102). */
async function runWith(speed: ModelSpeed | undefined, id: string, text: string) {
  const s = Settings.parse({ endpoints: [{ id: "x", name: "X", baseUrl: base }], activeEndpoint: "x" });
  const events: TaskEvent[] = [];
  const summary = await executeTask(getTask(id)!, TaskRequest.parse({ context: { host: "word", text }, params: { prompt: "Hvad står der?" } }), {
    settings: s,
    endpoint: s.endpoints[0],
    policy: Policy.parse({}),
    emit: (e) => events.push(e),
    signal: new AbortController().signal,
    speed: () => speed,
  });
  return { events, summary };
}

describe("motoren giver et tidsestimat, før modellen kaldes (#102)", () => {
  const speed = (extra: Partial<ModelSpeed> = {}): ModelSpeed => ({
    baseUrl: base,
    model: "m",
    tokensPerSec: 10,
    speedSamples: 2,
    firstSamples: 0,
    lastAt: 1,
    ...extra,
  });

  it("en omskrivning af 700 tegn med 10 tokens/s: ca. 20 sekunder, sendt før svaret", async () => {
    plan = { wait: 0, gap: 0, reasoning: [], content: ["Svar."], usage: 3 };
    const { events, summary } = await runWith(speed(), "simplify", "x".repeat(700));
    const types = events.map((e) => e.type);
    expect(events.find((e) => e.type === "eta")).toEqual({ type: "eta", seconds: 20 });
    expect(types.indexOf("eta")).toBeLessThan(types.indexOf("delta"));
    expect(summary.runInputChars).toBe(700);
  });

  it("uden målt hastighed, og for korte opgaver, sendes intet skøn", async () => {
    plan = { wait: 0, gap: 0, reasoning: [], content: ["Svar."], usage: 3 };
    expect((await runWith(undefined, "simplify", "x".repeat(700))).events.some((e) => e.type === "eta")).toBe(false);
    // 70 tegn med 10 tokens/s er to sekunder: under grænsen for, hvad der vises.
    expect(ETA_MIN_SECONDS).toBeGreaterThan(2);
    expect((await runWith(speed(), "simplify", "x".repeat(70))).events.some((e) => e.type === "eta")).toBe(false);
  });

  it("chatten får først et skøn, når den har kørt med modellen før", async () => {
    plan = { wait: 0, gap: 0, reasoning: [], content: ["Svar."], usage: 3 };
    expect((await runWith(speed(), "chat", "Et dokument.")).events.some((e) => e.type === "eta")).toBe(false);
    const known = speed({ tasks: { chat: { tokens: 300, n: 5 } } });
    expect((await runWith(known, "chat", "Et dokument.")).events.find((e) => e.type === "eta")).toEqual({ type: "eta", seconds: 30 });
  });

  it("er modellen ikke indlæst, siger hændelsen det – også uden et skøn", async () => {
    plan = { wait: 0, gap: 0, reasoning: [], content: ["Svar."], usage: 3, ollamaLoaded: false };
    expect((await runWith(undefined, "simplify", "Kort.")).events.find((e) => e.type === "eta")).toEqual({ type: "eta", loading: true });
    clearModelCache();
    plan = { ...plan, ollamaLoaded: true };
    expect((await runWith(undefined, "simplify", "Kort.")).events.some((e) => e.type === "eta")).toBe(false);
  });

  it("forbindelsestjekket og regnearksfunktionen får intet skøn", async () => {
    plan = { wait: 0, gap: 0, reasoning: [], content: ["ok"], usage: 1, ollamaLoaded: false };
    for (const id of ["connection-test", "cell-ask"]) expect((await runWith(speed(), id, "x".repeat(700))).events.some((e) => e.type === "eta")).toBe(false);
  });

  it("målingen har ventetiden, før modellen begyndte at skrive", async () => {
    plan = { wait: 80, gap: 30, reasoning: ["Tænker."], content: ["Svar ", "nu."], usage: 9 };
    const t = (await runWith(undefined, "simplify", "En tekst.")).summary.timing!;
    expect(t.waitMs!).toBeGreaterThanOrEqual(70);
    // Første synlige tegn kommer et stykke tænkning senere end det første, modellen skrev.
    expect(t.firstMs!).toBeGreaterThan(t.waitMs!);
  });
});

describe("motoren måler hvert modelkald", () => {
  it("med usage fra serveren: tokens er målt, og tiden går fra første til sidste stykke", async () => {
    plan = { wait: 120, gap: 40, reasoning: [], content: ["Et ", "kort ", "svar ", "her."], usage: 42 };
    const t = (await timingOf())!;
    expect(t.estimated).toBe(false);
    expect(t.outputTokens).toBe(42);
    expect(t.loaded).toBeUndefined();
    // Tre pauser a 40 ms mellem fire stykker; ventetiden før første tegn hører ikke med.
    expect(t.genMs).toBeGreaterThanOrEqual(100);
    expect(t.genMs).toBeLessThan(400);
    expect(t.firstMs!).toBeGreaterThanOrEqual(110);
    expect(t.firstMs!).toBeLessThan(600);
  });

  it("uden usage: antallet af tokens anslås ud fra antal tegn og mærkes som estimat", async () => {
    plan = { wait: 20, gap: 20, reasoning: [], content: ["x".repeat(35), "y".repeat(35)] };
    const t = (await timingOf())!;
    expect(t).toMatchObject({ estimated: true, outputTokens: 20 });
  });

  it("tænkning: tiden regnes fra modellen begyndte at skrive, men første synlige tegn kommer senere", async () => {
    plan = { wait: 20, gap: 60, reasoning: ["Jeg tænker ", "videre."], content: ["Svar ", "nu."], usage: 30 };
    const t = (await timingOf())!;
    // Første synlige tegn kommer efter de to stykker tænkning (to pauser a 60 ms).
    expect(t.firstMs!).toBeGreaterThanOrEqual(130);
    // Tre pauser fra første stykke tænkning til sidste stykke svar.
    expect(t.genMs).toBeGreaterThanOrEqual(160);
    expect(t.outputTokens).toBe(30);
  });

  it("Ollama: om modellen var indlæst før kaldet følger med målingen", async () => {
    plan = { wait: 10, gap: 10, reasoning: [], content: ["a", "b"], usage: 5, ollamaLoaded: false };
    expect((await timingOf())!.loaded).toBe(false);
    clearModelCache();
    plan = { ...plan, ollamaLoaded: true };
    expect((await timingOf())!.loaded).toBe(true);
  });

  it("skrev modellen intet, er der ingen måling", async () => {
    plan = { wait: 10, gap: 0, reasoning: [], content: [] };
    expect(await timingOf()).toBeUndefined();
  });
});
