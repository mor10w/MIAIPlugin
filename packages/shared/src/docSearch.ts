import type { DocContext } from "./types.js";

/**
 * Søgning i det åbne Word-dokument (#105). Et dokument, der er for langt til at sendes helt, deles
 * i blokke af afsnit, og de blokke, der passer til spørgsmålet, sendes – med dokumentets egne
 * afsnitsnumre (#77), så svaret kan pege på stedet. Overskrifterne sendes altid med, så modellen
 * kan se, hvor i dokumentet uddragene står.
 *
 * Rangeringen er nøgleord (BM25 med en let stemning, der virker på dansk og engelsk). Har brugeren
 * valgt en embedding-model, lægges dens rangering sammen med nøgleordenes (reciprocal rank fusion).
 * Alt her er ren logik; afsnittene hentes og embeddings beregnes af add-in'et.
 */

type Paragraph = NonNullable<DocContext["paragraphs"]>[number];

/** En blok: afsnit `from`–`to` (1 = dokumentets første), deres tekst og overskriften over dem. */
export interface DocBlock {
  from: number;
  to: number;
  text: string;
  /** Nærmeste overskrift over blokken (eller blokkens egen), som giver søgningen sammenhæng. */
  heading?: string;
}

/** Blokkens mållængde i tegn: et par afsnit, så et svar og dets sammenhæng som regel står i samme blok. */
export const DOC_BLOCK_CHARS = 1_000;
/** Højst så stor en del af pladsen går til overskrifterne. */
const OUTLINE_SHARE = 0.15;
/** Konstanten i reciprocal rank fusion. */
const RRF_K = 60;

export const isHeading = (p: Pick<Paragraph, "style">) => /^(heading|title|overskrift)/i.test(p.style);

/**
 * Deler afsnittene i blokke: en ny blok begynder ved en overskrift, eller når blokken har nået
 * `target` tegn. En tabelrække deles aldrig. Tomme afsnit står i blokken, men tæller ikke.
 */
export function docBlocks(paras: Paragraph[], target = DOC_BLOCK_CHARS): DocBlock[] {
  const blocks: DocBlock[] = [];
  let heading: string | undefined;
  let cur: { from: number; to: number; lines: string[]; chars: number; heading?: string } | undefined;
  const close = () => {
    if (cur && cur.lines.length) blocks.push({ from: cur.from, to: cur.to, text: cur.lines.join("\n"), ...(cur.heading ? { heading: cur.heading } : {}) });
    cur = undefined;
  };
  paras.forEach((p, i) => {
    const n = i + 1;
    const prev = paras[i - 1];
    const sameRow = p.cell && prev?.cell && p.cell.table === prev.cell.table && p.cell.row === prev.cell.row;
    if (isHeading(p) && p.text.trim()) {
      close();
      heading = p.text.trim();
    } else if (cur && cur.chars >= target && !sameRow) close();
    if (!cur) cur = { from: n, to: n, lines: [], chars: 0, heading };
    cur.to = n;
    if (p.text.trim()) {
      cur.lines.push(p.text);
      cur.chars += p.text.length + 1;
    }
  });
  close();
  return blocks;
}

/** Hyppige ord, der ikke siger noget om emnet (dansk og engelsk). */
const STOP = new Set(
  (
    "og i at det en den til er som på de med han af for ikke der var mig sig men et har om vi min havde ham hun nu over da fra du ud sin dem os op man hans hvor eller hvad skal selv her alle vil blev kunne ind når være dog noget ville jo deres efter ned skulle denne end dette mit også under have dig anden hende mine alt meget sit sine vor mod disse hvis din nogle hos blive mange ad bliver hendes været thi jer sådan hvilken hvilke hvordan hvorfor hvem hvornår står dokumentet dokument afsnit " +
    "the a an and or of to in on at for by with from is are was were be been it its this that these those what which who whom how why when where do does did can could should would will shall may might about into than then there their they them you your we our not no yes as if so document paragraph"
  ).split(" "),
);

/**
 * Ordets stamme: små bogstaver, og lange ord kortes til de første 6 tegn, så bøjninger og
 * sammensætninger mødes ("omsætningen" og "omsætning" → "omsætn"). Tal bevares, som de er.
 */
const stem = (w: string) => (/^\d/.test(w) ? w : w.length > 6 ? w.slice(0, 6) : w);

/** Ordene i en tekst, som de indgår i søgningen. */
export function searchTerms(text: string): string[] {
  const out: string[] = [];
  for (const m of text.toLowerCase().matchAll(/[\p{L}\p{N}]+(?:[.,][\p{N}]+)*/gu)) {
    const w = m[0];
    if (w.length < 2 && !/^\d$/.test(w)) continue;
    if (STOP.has(w)) continue;
    out.push(stem(w));
  }
  return out;
}

/** BM25-point for hver blok (overskriften tæller med). Blokke uden et eneste søgeord får 0. */
export function keywordScores(query: string, blocks: DocBlock[]): number[] {
  const q = [...new Set(searchTerms(query))];
  if (!q.length || !blocks.length) return blocks.map(() => 0);
  const docs = blocks.map((b) => searchTerms(`${b.heading ?? ""}\n${b.text}`));
  const avg = docs.reduce((s, d) => s + d.length, 0) / docs.length || 1;
  const df = new Map<string, number>();
  for (const d of docs) for (const w of new Set(d)) df.set(w, (df.get(w) ?? 0) + 1);
  const k1 = 1.2;
  const b = 0.75;
  return docs.map((d) => {
    const tf = new Map<string, number>();
    for (const w of d) tf.set(w, (tf.get(w) ?? 0) + 1);
    let score = 0;
    for (const w of q) {
      const f = tf.get(w);
      if (!f) continue;
      const idf = Math.log(1 + (docs.length - (df.get(w) ?? 0) + 0.5) / ((df.get(w) ?? 0) + 0.5));
      score += (idf * f * (k1 + 1)) / (f + k1 * (1 - b + (b * d.length) / avg));
    }
    return score;
  });
}

/**
 * Blokkenes rækkefølge efter relevans. Nøgleord alene: kun blokke med mindst ét søgeord. Med
 * embeddings (cosinus-lighed pr. blok) lægges de to rangeringer sammen (reciprocal rank fusion),
 * så en blok, der siger det samme med andre ord, også findes.
 */
export function rankBlocks(keyword: number[], semantic?: number[]): number[] {
  const order = (scores: number[]) =>
    scores
      .map((s, i) => ({ s, i }))
      .filter((x) => x.s > 0)
      .sort((a, b) => b.s - a.s || a.i - b.i)
      .map((x) => x.i);
  if (!semantic) return order(keyword);
  const fused = new Map<number, number>();
  for (const ranking of [order(keyword), order(semantic)]) ranking.forEach((i, r) => fused.set(i, (fused.get(i) ?? 0) + 1 / (RRF_K + r + 1)));
  return [...fused.entries()].sort((a, b) => b[1] - a[1] || a[0] - b[0]).map(([i]) => i);
}

export type ExcerptMethod = "keywords" | "embeddings" | "start";

export interface Excerpts {
  /** De udvalgte afsnit med deres nummer i dokumentet (`n`), i dokumentets rækkefølge. */
  paragraphs: Paragraph[];
  /** Hvor mange af dokumentets afsnit, der er med (uden tomme). */
  shown: number;
  /** Hvordan uddragene er fundet; "start" = intet passede, så dokumentets begyndelse sendes. */
  method: ExcerptMethod;
}

/** Hvad et afsnit fylder i prompten: markør, tekst og linjeskift (som renderCitableParagraphs). */
const cost = (p: Paragraph, n: number) => (p.text.trim() || p.cell ? `[¶${n}] `.length + p.text.length + 1 : 0);

/**
 * Vælger afsnittene til modellen inden for `budget` tegn: dokumentets overskrifter (højst 15 % af
 * pladsen), de bedste blokke i rangeringens rækkefølge, og – er der stadig plads – blokken lige efter
 * en fundet blok, fordi et svar ofte fortsætter dér. Passer ingen blok, sendes begyndelsen.
 */
export function selectExcerpts(paras: Paragraph[], blocks: DocBlock[], ranking: number[], budget: number, method: Exclude<ExcerptMethod, "start">): Excerpts {
  const chosen = new Set<number>();
  let used = 0;
  const take = (from: number, to: number): boolean => {
    let c = 0;
    for (let n = from; n <= to; n++) if (!chosen.has(n)) c += cost(paras[n - 1], n);
    if (used + c > budget) return false;
    for (let n = from; n <= to; n++) chosen.add(n);
    used += c + 4;
    return true;
  };
  // Overskrifterne: dokumentets disposition, så modellen ved, hvor uddragene står.
  const outline = Math.floor(budget * OUTLINE_SHARE);
  paras.forEach((p, i) => {
    if (isHeading(p) && p.text.trim() && used + cost(p, i + 1) <= outline) take(i + 1, i + 1);
  });
  const found = ranking.filter((i) => take(blocks[i].from, blocks[i].to));
  if (!found.length) return startOf(paras, budget);
  for (const i of found) if (blocks[i + 1]) take(blocks[i + 1].from, blocks[i + 1].to);
  return finish(paras, chosen, method);
}

/** Dokumentets begyndelse inden for `budget` – når søgningen intet fandt. */
function startOf(paras: Paragraph[], budget: number): Excerpts {
  const chosen = new Set<number>();
  let used = 0;
  for (let n = 1; n <= paras.length; n++) {
    used += cost(paras[n - 1], n);
    if (used > budget) break;
    chosen.add(n);
  }
  return finish(paras, chosen, "start");
}

function finish(paras: Paragraph[], chosen: Set<number>, method: ExcerptMethod): Excerpts {
  // Huller, der kun består af tomme afsnit, lukkes, så "[…]" kun står, hvor der mangler tekst.
  const sorted = [...chosen].sort((a, b) => a - b);
  for (let k = 1; k < sorted.length; k++) {
    const gap = paras.slice(sorted[k - 1], sorted[k] - 1);
    if (gap.length && gap.every((p) => !p.text.trim() && !p.cell)) for (let n = sorted[k - 1] + 1; n < sorted[k]; n++) chosen.add(n);
  }
  const out = [...chosen].sort((a, b) => a - b).map((n) => ({ ...paras[n - 1], n }));
  return { paragraphs: out, shown: out.filter((p) => p.text.trim()).length, method };
}
