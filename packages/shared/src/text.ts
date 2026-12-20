import type { GrammarResult } from "./tasks.js";

/**
 * Anvender grammatik-rettelser på en tekststreng (bruges hvor sporede ændringer ikke findes, fx PowerPoint).
 * Hver rettelse anvendes på første forekomst efter den forrige rettelse, så rækkefølgen bevares.
 * Returnerer ny tekst og antallet af rettelser, der ikke kunne placeres.
 */
export function applyEdits(text: string, edits: GrammarResult["edits"]): { text: string; skipped: number } {
  let out = "";
  let cursor = 0;
  let skipped = 0;
  for (const e of edits) {
    if (!e.original || e.original === e.replacement) continue;
    const idx = text.indexOf(e.original, cursor);
    if (idx < 0) {
      skipped++;
      continue;
    }
    out += text.slice(cursor, idx) + e.replacement;
    cursor = idx + e.original.length;
  }
  return { text: out + text.slice(cursor), skipped };
}

/**
 * Små modeller sætter ofte Markdown-fremhævning i svar, der skal være ren tekst.
 * Fjerner kun parvis **fed** og __fed__ – resten af teksten røres ikke.
 */
export function stripEmphasis(text: string): string {
  return text.replace(/\*\*(\S(?:[^*\n]*\S)?)\*\*/g, "$1").replace(/__(\S(?:[^_\n]*\S)?)__/g, "$1");
}

/** Parser TSV (som modellen returnerer til Excel) til et 2D-array. Fjerner afsluttende tom linje. */
export function parseTsv(tsv: string): string[][] {
  const lines = tsv.replace(/\r\n/g, "\n").replace(/\n+$/, "").split("\n");
  return lines.map((l) => l.split("\t"));
}

/** Gør et 2D-array rektangulært med den ønskede størrelse (fylder med "" / beskærer). */
export function fitGrid<T = string>(grid: T[][], rows: number, cols: number): (T | "")[][] {
  return Array.from({ length: rows }, (_, r) => Array.from({ length: cols }, (_, c) => grid[r]?.[c] ?? ""));
}

/**
 * Markdown-tabeller (GFM) i et chatsvar: `| a | b |` med en skillelinje `|---|---|` under
 * overskrifterne. Tabeller i kodeblokke tæller ikke. Hver tabel er et 2D-array af celletekster,
 * overskriftsrækken først.
 */
export function markdownTables(md: string): string[][][] {
  const lines = md.replace(/\r\n/g, "\n").split("\n");
  const isSeparator = (l: string) => l.includes("|") && /^\s*\|?\s*:?-{2,}:?\s*(?:\|\s*:?-{2,}:?\s*)*\|?\s*$/.test(l);
  const isRow = (l: string) => l.includes("|") && l.trim() !== "";
  const tables: string[][][] = [];
  let fenced = false;
  for (let i = 0; i < lines.length; i++) {
    if (/^\s*(?:```|~~~)/.test(lines[i])) fenced = !fenced;
    if (fenced || !isRow(lines[i]) || i + 1 >= lines.length || !isSeparator(lines[i + 1])) continue;
    const rows = [splitTableRow(lines[i])];
    let j = i + 2;
    for (; j < lines.length && isRow(lines[j]) && !/^\s*(?:```|~~~)/.test(lines[j]); j++) rows.push(splitTableRow(lines[j]));
    tables.push(rows);
    i = j - 1;
  }
  return tables;
}

/** Cellerne i én tabelrække. Kanterne (`|` først og sidst) er valgfri, og `\|` er en lodret streg i cellen. */
function splitTableRow(line: string): string[] {
  let s = line.trim();
  if (s.startsWith("|")) s = s.slice(1);
  if (s.endsWith("|") && !s.endsWith("\\|")) s = s.slice(0, -1);
  return s.split(/(?<!\\)\|/).map((c) => c.trim().replace(/\\\|/g, "|"));
}

/** Har svaret mindst én Markdown-tabel? */
export const hasMarkdownTable = (md: string): boolean => markdownTables(md).length > 0;

/**
 * En Markdown-celle som Excel-værdi: fremhævning, kode og links fjernes, `<br>` bliver linjeskift,
 * og et rent tal (med decimalpunktum, som chat-prompten beder om) bliver et tal. Excel skal ikke
 * selv fortolke "0.7" – i en dansk Excel kan det blive til tekst eller en dato.
 */
export function tableCellValue(cell: string): string | number {
  const text = cell
    .replace(/<br\s*\/?>/gi, "\n")
    .replace(/\*\*(.+?)\*\*|__(.+?)__/g, "$1$2")
    .replace(/(^|[^\p{L}\p{N}*_])[*_]([^*_\n]+)[*_](?=[^\p{L}\p{N}*_]|$)/gu, "$1$2")
    .replace(/`([^`]+)`/g, "$1")
    .replace(/\[([^\]]+)\]\([^)]+\)/g, "$1")
    .trim();
  const num = text.replace(/^[−–]/, "-");
  return /^-?\d+(?:\.\d+)?$/.test(num) && Number.isFinite(Number(num)) ? Number(num) : text;
}

/**
 * Alle Markdown-tabeller i et svar som ét gitter til Excel: tabellerne under hinanden med en tom
 * række imellem, gjort rektangulære. `undefined`, når svaret ingen tabel har.
 */
export function markdownGrid(md: string): (string | number)[][] | undefined {
  const tables = markdownTables(md);
  if (!tables.length) return undefined;
  const rows = tables.flatMap((t, i) => (i ? [[], ...t] : t));
  const width = Math.max(...rows.map((r) => r.length));
  return rows.map((r) => Array.from({ length: width }, (_, c) => (r[c] === undefined ? "" : tableCellValue(r[c]))));
}
