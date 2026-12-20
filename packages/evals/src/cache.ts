import { resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { parseArgs } from "node:util";
import { sourcesData, TASKS, TaskRequest, type ChatMessage, type Source } from "@miai/shared";

/**
 * Måler, hvor meget af prompten modelserveren genbruger fra forrige kald i en chat med opslag i
 * brugerens mapper (#102, ADR-0019).
 *
 *   npm run cache -w @miai/evals -- --base-url http://127.0.0.1:8080/v1 --model <navn>
 *
 * Værktøjet fører den samme samtale to gange: med uddragene ved det seneste spørgsmål (som MIAI
 * gør nu) og med uddragene sidst i systembeskeden (som før). For hvert spørgsmål vises serverens
 * egne tal for genbrug, hvis den oplyser dem, og tiden for kaldet. Svarene er skåret ned til få
 * tokens, så tiden næsten kun er behandlingen af prompten.
 *
 * Serverens tal: llama.cpp sender `timings.cache_n` (genbrugt) og `timings.prompt_n` (beregnet) og
 * `usage.prompt_tokens_details.cached_tokens`. Ollamas OpenAI-lag sender kun antal prompt-tokens;
 * dér er tiden det eneste mål.
 */

export type Layout = "question" | "system";

export const LAYOUT_LABEL: Record<Layout, string> = { question: "Uddrag ved spørgsmålet (nu)", system: "Uddrag i systembeskeden (før)" };

/** Spørgsmålene i samtalen. Fra det tredje er der tidligere samtale, som kan genbruges. */
export const QUESTIONS = [
  "Hvad siger vores rejsepolitik om fly?",
  "Og hvad gælder for tog?",
  "Hvem godkender en rejse over 10.000 kr.?",
  "Skriv de tre regler som en kort punktliste.",
];

const filler = (label: string, chars: number) =>
  Array.from({ length: Math.ceil(chars / 60) }, (_, i) => `${label}, linje ${i + 1}: en sætning med almindelig tekst.`)
    .join("\n")
    .slice(0, chars);

/** Uddrag til et spørgsmål: forskellige fra spørgsmål til spørgsmål, som ved et rigtigt opslag. */
export function sourcesFor(turn: number, chars = 800): Source[] {
  return [1, 2, 3].map((n) => ({
    n,
    title: `Politik ${turn + 1}.${n}.docx`,
    path: `/data/Politik ${turn + 1}.${n}.docx`,
    text: filler(`Uddrag ${turn + 1}.${n}`, chars),
  }));
}

/**
 * Beskederne til spørgsmål nummer `turn` (0 er det første) med de svar, modellen har givet indtil
 * nu. `nonce` står først i dokumentet, så to kørsler ikke deler mere end de faste regler.
 */
export function turnMessages(layout: Layout, turn: number, answers: string[], opts: { nonce: string; docChars: number }): ChatMessage[] {
  const chat = TASKS.find((t) => t.id === "chat")!;
  const history: ChatMessage[] = [];
  for (let i = 0; i < turn; i++) history.push({ role: "user", content: QUESTIONS[i] }, { role: "assistant", content: answers[i] ?? "" });
  const sources = sourcesFor(turn);
  const built = chat.buildMessages(
    TaskRequest.parse({
      context: { host: "word", text: `Kørsel ${opts.nonce}\n${filler("Dokumentet", opts.docChars)}`, isWholeDocument: true },
      params: { prompt: QUESTIONS[turn], useKnowledge: "true" },
      history,
      sources,
    }),
  );
  if (layout === "question") return built;
  // Som før #102: uddragene sidst i systembeskeden og spørgsmålet alene til sidst. Reglerne for
  // uddragene står allerede i systembeskeden, så kun selve uddragene flyttes.
  return [{ ...built[0], content: `${built[0].content}\n${sourcesData(sources)}` }, ...built.slice(1, -1), { role: "user", content: QUESTIONS[turn] }];
}

export interface CallStats {
  /** Tid for hele kaldet i millisekunder. */
  ms: number;
  promptTokens?: number;
  /** Tokens, serveren genbrugte fra forrige kald – kun når den oplyser det. */
  cached?: number;
  /** Tokens, serveren beregnede – kun når den oplyser det. */
  evaluated?: number;
}

const num = (v: unknown): number | undefined => (typeof v === "number" && Number.isFinite(v) ? v : undefined);

/** Læser serverens egne tal for genbrug ud af svaret på et kald (llama.cpp og OpenAI-formatet). */
export function readStats(body: unknown, ms: number): CallStats {
  const b = (body ?? {}) as { usage?: Record<string, unknown>; timings?: Record<string, unknown> };
  const details = (b.usage?.prompt_tokens_details ?? {}) as Record<string, unknown>;
  const cached = num(b.timings?.cache_n) ?? num(details.cached_tokens);
  const promptTokens = num(b.usage?.prompt_tokens);
  const evaluated = num(b.timings?.prompt_n) ?? (cached !== undefined && promptTokens !== undefined ? promptTokens - cached : undefined);
  return { ms, promptTokens, cached, evaluated };
}

export interface CacheRow extends CallStats {
  layout: Layout;
  turn: number;
}

export interface CacheOptions {
  baseUrl: string;
  model: string;
  apiKey?: string;
  docChars?: number;
  fetch?: typeof fetch;
}

/** Fører samtalen igennem for begge opstillinger og returnerer tallene for hvert spørgsmål. */
export async function measureCache(opts: CacheOptions): Promise<CacheRow[]> {
  const call = opts.fetch ?? fetch;
  const rows: CacheRow[] = [];
  for (const layout of ["question", "system"] as const) {
    const nonce = `${layout}-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 8)}`;
    const answers: string[] = [];
    for (let turn = 0; turn < QUESTIONS.length; turn++) {
      const messages = turnMessages(layout, turn, answers, { nonce, docChars: opts.docChars ?? 6000 });
      const started = performance.now();
      const res = await call(`${opts.baseUrl.replace(/\/+$/, "")}/chat/completions`, {
        method: "POST",
        headers: { "content-type": "application/json", ...(opts.apiKey ? { authorization: `Bearer ${opts.apiKey}` } : {}) },
        body: JSON.stringify({ model: opts.model, messages, max_tokens: 16, temperature: 0, stream: false }),
      });
      const text = await res.text();
      if (!res.ok) throw new Error(`HTTP ${res.status} fra modelserveren: ${text.slice(0, 300)}`);
      const body = JSON.parse(text) as { choices?: { message?: { content?: string | null } }[] };
      rows.push({ layout, turn, ...readStats(body, Math.round(performance.now() - started)) });
      answers.push(body.choices?.[0]?.message?.content ?? "");
    }
  }
  return rows;
}

/** Rapporten som Markdown, klar til at sætte ind i ADR-0019. */
export function cacheReport(rows: CacheRow[], meta: { baseUrl: string; model: string }): string {
  const cell = (v: number | undefined) => (v === undefined ? "–" : String(v));
  const table = (layout: Layout) => [
    `### ${LAYOUT_LABEL[layout]}`,
    "",
    "| Spørgsmål | Prompt-tokens | Genbrugt | Beregnet | Tid (ms) |",
    "| --- | ---: | ---: | ---: | ---: |",
    ...rows.filter((r) => r.layout === layout).map((r) => `| ${r.turn + 1} | ${cell(r.promptTokens)} | ${cell(r.cached)} | ${cell(r.evaluated)} | ${r.ms} |`),
    "",
  ];
  const later = (layout: Layout) => rows.filter((r) => r.layout === layout && r.turn >= 2);
  const sum = (list: CacheRow[], pick: (r: CacheRow) => number | undefined) => list.reduce((s, r) => s + (pick(r) ?? 0), 0);
  const reported = rows.some((r) => r.cached !== undefined);
  return [
    `## Genbrug af prompten: ${meta.model} på ${meta.baseUrl}`,
    "",
    ...table("question"),
    ...table("system"),
    "### Fra tredje spørgsmål (dér er der tidligere samtale at genbruge)",
    "",
    reported
      ? `Beregnede tokens: ${sum(later("question"), (r) => r.evaluated)} med uddragene ved spørgsmålet mod ${sum(later("system"), (r) => r.evaluated)} med uddragene i systembeskeden.`
      : "Serveren oplyser ikke, hvor mange tokens den genbruger. Sammenlign tiderne.",
    `Tid: ${sum(later("question"), (r) => r.ms)} ms mod ${sum(later("system"), (r) => r.ms)} ms.`,
    "",
    "Første spørgsmål i hver tabel har intet at genbruge. Kør værktøjet et par gange: enkelte kald svinger, især det første efter at modellen er indlæst.",
    "",
  ].join("\n");
}

const HELP = `Brug: npm run cache -w @miai/evals -- --base-url <url> --model <navn>

  --base-url <url>   OpenAI-kompatibel endpoint inkl. /v1 (fx http://127.0.0.1:8080/v1)
  --model <navn>     Modellen, der måles på
  --api-key <nøgle>  API-nøgle (eller MIAI_EVAL_API_KEY)
  --doc-chars <n>    Dokumentets længde i tegn (standard: 6000)`;

async function main() {
  const { values } = parseArgs({
    options: {
      "base-url": { type: "string" },
      model: { type: "string" },
      "api-key": { type: "string" },
      "doc-chars": { type: "string" },
      help: { type: "boolean", short: "h" },
    },
  });
  if (values.help || !values["base-url"] || !values.model) return console.log(HELP);
  const meta = { baseUrl: values["base-url"], model: values.model };
  const rows = await measureCache({
    ...meta,
    apiKey: values["api-key"] ?? process.env.MIAI_EVAL_API_KEY,
    docChars: values["doc-chars"] ? Number(values["doc-chars"]) : undefined,
  });
  console.log(cacheReport(rows, meta));
}

if (process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  main().catch((err) => {
    console.error((err as Error).message);
    process.exit(1);
  });
}
