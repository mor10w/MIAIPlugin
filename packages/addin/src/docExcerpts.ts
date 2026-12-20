import {
  docBlocks,
  normalize,
  dot,
  keywordScores,
  rankBlocks,
  selectExcerpts,
  EXCERPT_GAP,
  paragraphNumber,
  type DocContext,
  type Excerpts,
} from "@miai/shared";
import type { Backend } from "./backend/types";

type Paragraphs = NonNullable<DocContext["paragraphs"]>;

/** Embeddings til søgningen: modellens navn (indgår i cachen) og kaldet til bridgen. */
export interface DocEmbedder {
  model: string;
  embed(texts: string[], kind: "query" | "document", signal?: AbortSignal): Promise<number[][]>;
}

/** Så mange blokke sendes til embedding-modellen pr. kald. */
const EMBED_BATCH = 32;
/** Så meget af en blok indgår i dens embedding (bridgen tager højst 4.000 tegn). */
const EMBED_CHARS = 2_000;
/** Over så mange blokke (≈ 600 sider) bruges kun nøgleord: første spørgsmål ville vente for længe. */
const MAX_EMBED_BLOCKS = 1_500;
/** Cachen glemmer alt, når den når så mange blokke. */
const MAX_CACHED = 20_000;
/** Efter en fejl fra embedding-modellen søges der kun på nøgleord så længe. */
const RETRY_AFTER_MS = 5 * 60_000;

/**
 * Embeddings for dokumentets blokke, holdt i hukommelsen og nøglet på model og blokkens tekst (#105).
 * Ændres et afsnit, får kun den blok, det står i, en ny embedding ved næste spørgsmål – resten genbruges.
 * Hukommelsen forsvinder med panelet; intet gemmes på disken.
 */
const vectors = new Map<string, Float32Array>();
let failedAt = 0;

const blockInput = (b: { heading?: string; text: string }) => (b.heading ? `${b.heading}\n${b.text}` : b.text).slice(0, EMBED_CHARS);

/** Til tests: glem cachen og en tidligere fejl. */
export function resetDocIndex(): void {
  vectors.clear();
  failedAt = 0;
}

/**
 * Finder de dele af et langt Word-dokument, der passer til spørgsmålet (#105), inden for `budget`
 * tegn. Med en embedder bruges både embeddings og nøgleord; fejler embeddings, søges der på nøgleord.
 */
export async function findExcerpts(query: string, paras: Paragraphs, budget: number, embedder?: DocEmbedder, signal?: AbortSignal): Promise<Excerpts> {
  const blocks = docBlocks(paras);
  const keyword = keywordScores(query, blocks);
  let semantic: number[] | undefined;
  if (embedder && blocks.length <= MAX_EMBED_BLOCKS && Date.now() - failedAt > RETRY_AFTER_MS) {
    try {
      semantic = await semanticScores(query, blocks.map(blockInput), embedder, signal);
    } catch (err) {
      if (signal?.aborted) throw err;
      failedAt = Date.now();
    }
  }
  return selectExcerpts(paras, blocks, rankBlocks(keyword, semantic), budget, semantic ? "embeddings" : "keywords");
}

async function semanticScores(query: string, inputs: string[], embedder: DocEmbedder, signal?: AbortSignal): Promise<number[]> {
  const key = (t: string) => `${embedder.model}\n${t}`;
  const missing = [...new Set(inputs.filter((t) => !vectors.has(key(t))))];
  if (vectors.size + missing.length > MAX_CACHED) vectors.clear();
  for (let i = 0; i < missing.length; i += EMBED_BATCH) {
    const batch = missing.slice(i, i + EMBED_BATCH);
    const out = await embedder.embed(batch, "document", signal);
    if (out.length !== batch.length) throw new Error("Embedding-modellen svarede med et forkert antal vektorer.");
    batch.forEach((t, k) => vectors.set(key(t), normalize(out[k])));
  }
  const [q] = await embedder.embed([query.slice(0, EMBED_CHARS)], "query", signal);
  const qv = normalize(q);
  return inputs.map((t) => Math.max(0, dot(qv, vectors.get(key(t))!)));
}

/**
 * Konteksten til chatten med uddragene i stedet for begyndelsen af dokumentet. `text` er uddragenes
 * tekst (med "[…]" hvor tekst er sprunget over), så længden passer til det, modellen får.
 */
export function excerptContext(ctx: DocContext, all: Paragraphs, found: Excerpts): DocContext {
  const lines: string[] = [];
  let last = 0;
  found.paragraphs.forEach((p, i) => {
    const n = paragraphNumber(p, i);
    if (n !== last + 1) lines.push(EXCERPT_GAP);
    last = n;
    lines.push(p.text);
  });
  if (last < all.length) lines.push(EXCERPT_GAP);
  const { truncated: _t, originalChars: _o, ...rest } = ctx;
  return {
    ...rest,
    text: lines.join("\n"),
    paragraphs: found.paragraphs,
    excerpt: { paragraphs: all.filter((p) => p.text.trim()).length, shown: found.shown, method: found.method },
  };
}

/** Så meget plads får agenten til de fundne dele længere nede i dokumentet. */
export const AGENT_EXCERPT_CHARS = 8_000;

/**
 * Agenten i et langt Word-dokument (#105): den ser de første afsnit med typografi og kan ændre dem.
 * De dele længere nede, der passer til ønsket, får den med som læsestof (`observations`), med
 * dokumentets afsnitsnumre – så den kan bruge dem, fx til et resumé øverst. Ændrer intet i `ctx`,
 * hvis hele dokumentet allerede er med, eller søgningen intet finder.
 */
export async function agentExcerpts(ctx: DocContext, request: string, all: Paragraphs | undefined, embedder?: DocEmbedder): Promise<DocContext> {
  const seen = ctx.paragraphs?.length ?? 0;
  if (ctx.host !== "word" || !ctx.isWholeDocument || !seen || !all || all.length <= seen) return ctx;
  const found = await findExcerpts(request, all, AGENT_EXCERPT_CHARS, embedder);
  const later = found.paragraphs.filter((p, i) => paragraphNumber(p, i) > seen && (p.text.trim() || p.cell));
  if (found.method === "start" || !later.length) return ctx;
  const lines: string[] = [];
  let last = seen;
  for (const p of later) {
    if (p.n! !== last + 1) lines.push(EXCERPT_GAP);
    last = p.n!;
    lines.push(`¶${p.n} ${p.text}`);
  }
  return { ...ctx, observations: [ctx.observations, lines.join("\n")].filter(Boolean).join("\n\n").slice(0, 40_000) };
}

/**
 * Embeddings til søgningen, når bridgen har en embedding-model valgt under Viden; ellers undefined, og
 * der søges på nøgleord (direkte tilstand, eller ingen model).
 */
export async function docEmbedder(api: Pick<Backend, "embed" | "settings">): Promise<DocEmbedder | undefined> {
  if (!api.embed) return undefined;
  const model = await api.settings().then(
    (v) => v.settings.knowledge.embeddingModel,
    () => "",
  );
  return model ? { model, embed: (texts, kind, signal) => api.embed!(texts, kind, signal) } : undefined;
}

/**
 * Det, der søges med i et langt dokument (#105): en kort opfølgning ("og i 2025?") siger ikke selv,
 * hvad den handler om, så den forrige brugerbesked tæller med – som i vidensindekset (F15).
 */
export function searchQuery(prompt: string, earlier: { role: string; content: string }[]): string {
  if (prompt.length >= 40) return prompt;
  const prev = [...earlier].reverse().find((m) => m.role === "user")?.content ?? "";
  return `${prev}\n${prompt}`.trim();
}
