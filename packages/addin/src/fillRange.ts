import { FILL_MAX_EXAMPLES, fillExamples, fillTable, type FillRow, type TaskRequest } from "@miai/shared";
import { colName } from "./hosts/excelSheet";
import type { FillSource } from "./hosts/types";

/**
 * Udfyld efter eksempel (#103): den rene logik bag visningen. Markeringen læses én gang; herfra
 * findes kolonnerne, eksemplerne og de rækker, der skal udfyldes, og forespørgslen til hver portion
 * bygges. Office.js-delen ligger i Excel-adapteren (readFillSource og applyFill).
 */

const blank = (v: unknown) => v === "" || v === null || v === undefined;

export interface FillColumn {
  /** Kolonnens plads i markeringen (0 = første). */
  index: number;
  /** Kolonnens bogstav i arket. */
  letter: string;
  /** Overskriften, eller "" når der ingen er. */
  header: string;
  /** Rækker med og uden indhold (overskriften ikke medregnet). */
  filled: number;
  empty: number;
}

/** Ligner første række overskrifter? Ja, når alle dens celler med indhold er tekst, og der er rækker under. */
export function guessHeader(source: FillSource): boolean {
  const first = source.values[0] ?? [];
  const cells = first.filter((v) => !blank(v));
  return source.values.length > 1 && cells.length > 0 && cells.every((v) => typeof v === "string");
}

export function fillColumns(source: FillSource, hasHeader: boolean): FillColumn[] {
  const body = source.values.slice(hasHeader ? 1 : 0);
  const width = Math.max(0, ...source.values.map((r) => r.length));
  return Array.from({ length: width }, (_, index) => {
    const filled = body.filter((r) => !blank(r[index])).length;
    return {
      index,
      letter: colName(source.col0 + index),
      header: hasHeader && !blank(source.values[0]?.[index]) ? String(source.values[0][index]).trim() : "",
      filled,
      empty: body.length - filled,
    };
  });
}

/**
 * Kolonnen, der mest ligner den, der skal udfyldes: den med flest tomme celler (den længst til højre
 * ved lighed). Uden tomme celler vælges den sidste kolonne, så brugeren får at vide, at der intet er at
 * udfylde, i stedet for et tomt valg. -1 = ingen kolonner.
 */
export function defaultTarget(columns: FillColumn[]): number {
  let best = -1;
  for (const c of columns) if (c.empty > 0 && (best < 0 || c.empty >= columns[best].empty)) best = c.index;
  return best >= 0 ? best : (columns.at(-1)?.index ?? -1);
}

/** Kolonnerne, modellen som standard får at se: alle andre med indhold. */
export const defaultInputs = (columns: FillColumn[], target: number): number[] => columns.filter((c) => c.index !== target && c.filled > 0).map((c) => c.index);

export interface FillPlan {
  /** Navnene på inputkolonnerne, som modellen ser dem: overskriften, ellers "Kolonne B". Altid forskellige. */
  headers: string[];
  /** Målkolonnens navn og bogstav. */
  target: string;
  targetLetter: string;
  /** Rækker, der allerede er udfyldt, og som modellen får som mønster. */
  examples: { cells: unknown[]; value: unknown }[];
  /** Antal udfyldte rækker i alt (kun de første sendes som eksempler). */
  filled: number;
  /** Rækker, der skal udfyldes: målcellen er tom, og mindst én inputcelle har indhold. */
  todo: FillRow[];
  /** Eksemplernes værdier er tal, så tal fra modellen skrives som tal. */
  numeric: boolean;
}

export function planFill(source: FillSource, opts: { hasHeader: boolean; target: number; inputs: number[] }, columnWord = "Kolonne"): FillPlan {
  const columns = fillColumns(source, opts.hasHeader);
  const name = (i: number) => columns[i]?.header || `${columnWord} ${columns[i]?.letter ?? colName(source.col0 + i)}`;
  const seen = new Set<string>();
  // To kolonner med samme overskrift må ikke blive til samme nøgle i prompten.
  const unique = (i: number) => {
    let n = name(i);
    if (seen.has(n.toLowerCase())) n = `${n} (${columns[i].letter})`;
    seen.add(n.toLowerCase());
    return n;
  };
  const target = unique(opts.target);
  const headers = opts.inputs.map(unique);

  const filledRows: { cells: unknown[]; value: unknown }[] = [];
  const todo: FillRow[] = [];
  source.values.forEach((row, i) => {
    if (opts.hasHeader && i === 0) return;
    const cells = opts.inputs.map((c) => row[c] ?? "");
    if (cells.every(blank)) return;
    if (blank(row[opts.target])) todo.push({ row: source.row0 + i, cells });
    else filledRows.push({ cells, value: row[opts.target] });
  });

  // Eksempler med forskellige værdier først, så modellen ser flest mulige af kolonnens udfald.
  const examples: typeof filledRows = [];
  const values = new Set<string>();
  for (const e of filledRows) {
    if (examples.length >= FILL_MAX_EXAMPLES) break;
    const key = String(e.value).trim().toLowerCase();
    if (values.has(key)) continue;
    values.add(key);
    examples.push(e);
  }
  for (const e of filledRows) {
    if (examples.length >= FILL_MAX_EXAMPLES) break;
    if (!examples.includes(e)) examples.push(e);
  }

  return {
    headers,
    target,
    targetLetter: columns[opts.target]?.letter ?? colName(source.col0 + opts.target),
    examples,
    filled: filledRows.length,
    todo,
    numeric: filledRows.length > 0 && filledRows.every((e) => typeof e.value === "number"),
  };
}

/** Deler rækkerne i portioner. */
export function fillBatches(rows: FillRow[], size: number): FillRow[][] {
  const out: FillRow[][] = [];
  for (let i = 0; i < rows.length; i += size) out.push(rows.slice(i, i + size));
  return out;
}

/** Forespørgslen til én portion. `total` er antallet af rækker i hele kørslen (til politikkens loft). */
export function fillRequest(source: FillSource, plan: FillPlan, batch: FillRow[], opts: { total: number; prompt: string; lang: "da" | "en" }): TaskRequest {
  return {
    context: { host: "excel", text: "", address: `${source.sheet}!${source.address}`, table: fillTable(plan.headers, batch) },
    params: {
      target: plan.target,
      total: String(opts.total),
      language: opts.lang === "da" ? "Danish" : "English",
      ...(opts.prompt.trim() ? { prompt: opts.prompt.trim().slice(0, 3_900) } : {}),
      ...(plan.examples.length ? { examples: fillExamples(plan.headers, plan.target, plan.examples) } : {}),
    },
  };
}

/** Resttid i sekunder ud fra tiden pr. færdig række. Uden færdige rækker er der intet at regne med. */
export function fillRemainingSeconds(done: number, total: number, elapsedMs: number): number | undefined {
  if (done < 1 || total <= done) return undefined;
  return Math.round(((elapsedMs / done) * (total - done)) / 1000);
}

/** Rækkenumre som kort tekst: "14, 15, 20 … (12 i alt)". */
export function rowList(rows: number[], max = 12): string {
  const shown = rows.slice(0, max).join(", ");
  return rows.length > max ? `${shown} …` : shown;
}
