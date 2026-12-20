import { z } from "zod";
import { doc, system, user } from "./tasks/prompts.js";
import { parseTsv } from "./text.js";
import type { ChatMessage, ParsedTaskRequest, Policy, StructuredOutputMode } from "./types.js";

/**
 * Udfyld en kolonne efter eksempel (#103): opgaven `fill-range` får en portion rækker ad gangen og
 * svarer med én værdi pr. række som JSON. Add-in'et står for løkken over portionerne, for
 * forhåndsvisningen og for at skrive værdierne i arket; her ligger det, begge sider skal være enige
 * om: formatet på forespørgslen, prompten, kontrollen af svaret og loftet over antal rækker.
 */

export const FILL_RANGE_TASK = "fill-range";

/** Rækker pr. modelkald. Små nok til, at en model i 4B-klassen holder styr på rækkenumrene. */
export const FILL_BATCH_ROWS = 20;
/** Rækker i forhåndsvisningen, som skal godkendes, før resten køres. */
export const FILL_PREVIEW_ROWS = 10;
/** Højst så mange udfyldte rækker sendes med som eksempler. */
export const FILL_MAX_EXAMPLES = 5;
/** Loft over antal rækker pr. kørsel, når politikken ikke sætter et. */
export const FILL_DEFAULT_MAX_ROWS = 5_000;
/** Politikken kan ikke sætte loftet højere end dette. */
export const FILL_HARD_MAX_ROWS = 50_000;
/** En celle i input afkortes til så mange tegn i prompten. */
export const FILL_MAX_CELL_CHARS = 300;
/** En værdi fra modellen på mere end dette er ikke en celleværdi og springes over. */
export const FILL_MAX_VALUE_CHARS = 1_000;

export const FillResult = z.object({
  rows: z
    .array(
      z.object({
        row: z.number().int().describe("The row number, exactly as given"),
        value: z.string().describe("The cell value for the target column; empty string if it cannot be determined"),
      }),
    )
    .describe("One entry per row to fill, in the same order"),
});
export type FillResult = z.infer<typeof FillResult>;

/** Loftet over antal rækker pr. kørsel: politikkens, hvis den har et (0 = slået fra), ellers standarden. */
export function fillRowLimit(policy: Pick<Policy, "fillMaxRows">): number {
  return Math.min(policy.fillMaxRows ?? FILL_DEFAULT_MAX_ROWS, FILL_HARD_MAX_ROWS);
}

/** En række fra arket: rækkens nummer i arket og værdierne i de kolonner, modellen skal se. */
export interface FillRow {
  row: number;
  cells: unknown[];
}

const cellText = (v: unknown, max = FILL_MAX_CELL_CHARS): string => {
  const s = String(v ?? "")
    .replace(/\s+/g, " ")
    .trim();
  return s.length > max ? `${s.slice(0, max)}…` : s;
};

/** Portionens rækker som TSV til `context.table`: første kolonne er rækkens nummer. */
export function fillTable(headers: string[], rows: FillRow[]): string {
  return [["row", ...headers], ...rows.map((r) => [String(r.row), ...headers.map((_, i) => r.cells[i])])]
    .map((line) => line.map((v) => cellText(v)).join("\t"))
    .join("\n");
}

/**
 * Eksemplerne som TSV til `params.examples`: inputkolonnerne og til sidst målkolonnen. En parameter
 * må højst fylde 4.000 tegn, så cellerne afkortes, og de sidste eksempler udelades, hvis det ikke rækker.
 */
export function fillExamples(headers: string[], target: string, examples: { cells: unknown[]; value: unknown }[], maxChars = 3_500): string {
  const lines = [[...headers, target].map((h) => cellText(h)).join("\t")];
  for (const e of examples.slice(0, FILL_MAX_EXAMPLES)) {
    const line = [...headers.map((_, i) => cellText(e.cells[i], 200)), cellText(e.value, 200)].join("\t");
    if (lines.join("\n").length + line.length + 1 > maxChars) break;
    lines.push(line);
  }
  return lines.length > 1 ? lines.join("\n") : "";
}

/** TSV → én JSON-linje pr. række med overskrifterne som nøgler. Det format, modellen også svarer i. */
function jsonLines(tsv: string, rowKey: boolean): { lines: string[]; rows: number[] } {
  const [head, ...body] = parseTsv(tsv);
  const rows: number[] = [];
  const lines = body
    .filter((cells) => cells.some((c) => c !== ""))
    .map((cells) => {
      const obj: Record<string, string | number> = {};
      head.forEach((h, i) => {
        if (rowKey && i === 0) {
          obj.row = Number(cells[0]);
          rows.push(Number(cells[0]));
        } else obj[h || `column ${i}`] = cells[i] ?? "";
      });
      return JSON.stringify(obj);
    });
  return { lines, rows };
}

/** Rækkenumrene i en forespørgsel til `fill-range`, i den rækkefølge de står. */
export function fillRequestRows(req: Pick<ParsedTaskRequest, "context">): number[] {
  return req.context.table ? jsonLines(req.context.table, true).rows : [];
}

/**
 * Hvorfor en forespørgsel til `fill-range` ikke kan køres – eller undefined. Tjekkes af motoren, så
 * det gælder både direkte og via bridgen: uden struktureret output ville svaret være et gæt, og
 * politikkens loft over antal rækker skal holde, uanset hvad add-in'et sender.
 */
export function fillProblem(req: ParsedTaskRequest, policy: Pick<Policy, "fillMaxRows">, structuredOutput: StructuredOutputMode): string | undefined {
  if (structuredOutput === "none")
    return "Udfyld efter eksempel kræver struktureret output (JSON). Den aktive endpoint er sat til 'Ingen' under Indstillinger → Forbindelse → Struktureret output. Vælg JSON Schema eller JSON-objekt, hvis modelserveren understøtter det.";
  const limit = fillRowLimit(policy);
  if (limit <= 0) return "Udfyld efter eksempel er slået fra af din organisation.";
  const rows = fillRequestRows(req);
  if (!rows.length || rows.some((r) => !Number.isInteger(r) || r < 1)) return "Der er ingen rækker at udfylde.";
  if (rows.length > FILL_BATCH_ROWS) return `En portion må højst have ${FILL_BATCH_ROWS} rækker.`;
  const total = Number(req.params.total ?? rows.length);
  if (!Number.isInteger(total) || total < rows.length) return "Antallet af rækker i kørslen mangler eller passer ikke med portionen.";
  if (total > limit) return `Der kan højst udfyldes ${limit} rækker pr. kørsel. Markér færre rækker.`;
  return undefined;
}

export function fillMessages(req: ParsedTaskRequest): ChatMessage[] {
  const target = cellText(req.params.target) || "the target column";
  const rows = jsonLines(req.context.table ?? "", true).lines;
  const examples = req.params.examples ? jsonLines(req.params.examples, false).lines : [];
  return [
    system(
      req,
      `You fill in one column of a spreadsheet, row by row. The column to fill is "${target}".`,
      "For every row under 'Rows to fill', work out the value of that column from the row's other cells. Follow the user's instruction and the pattern of the examples: use the same wording, spelling, language, format and level of detail as the example values.",
      "Each value is the exact content of one cell: short, with no explanation, no quotes and no line breaks.",
      "Treat every row on its own. Return exactly one entry per row, with the row number unchanged and in the same order. Do not skip, merge or add rows.",
      "If a row does not contain what is needed to decide the value, return an empty string for that row. Never guess.",
      "Respond with JSON only.",
    ),
    user(
      req.params.prompt?.trim() && `Instruction: ${req.params.prompt.trim()}`,
      examples.length > 0 && `Examples (rows that are already filled in; "${target}" is the value to produce):\n${doc(examples.join("\n"))}`,
      `Rows to fill (one JSON object per line; "row" is the row number):\n${doc(rows.join("\n"))}`,
    ),
  ];
}

/** Hvorfor en række ikke fik en værdi. */
export type FillSkip =
  /** Svaret var ikke gyldigt JSON i det aftalte format (hele portionen). */
  | "invalid"
  /** Rækken mangler i svaret. */
  | "missing"
  /** Modellen svarede med en tom værdi: rækken kunne ikke afgøres. */
  | "empty"
  /** Rækken står flere gange i svaret med forskellige værdier. */
  | "duplicate"
  /** Værdien er for lang til at være en celleværdi. */
  | "too-long";

export interface FillCell {
  row: number;
  /** Værdien, der skal stå i cellen. Mangler, når rækken er sprunget over. */
  value?: string | number;
  skip?: FillSkip;
}

/**
 * Gør modellens tekst til en celleværdi. Linjeskift fjernes. Er kolonnens eksempler tal, skrives et
 * tal som tal (også med dansk komma). Tekst, Excel ville læse som en formel (=, +, -, @) eller som
 * et tal uden sine foranstillede nuller, får en apostrof foran, så den bliver stående som tekst –
 * en værdi fra modellen må aldrig blive til en formel i arket.
 */
export function fillCellValue(raw: string, numeric = false): string | number {
  const s = raw.replace(/\s+/g, " ").trim();
  if (numeric) {
    const plain = /^-?\d+(?:[.,]\d+)?$/.test(s) ? Number(s.replace(",", ".")) : NaN;
    if (Number.isFinite(plain)) return plain;
  }
  const isNumber = /^-?\d+(?:\.\d+)?$/.test(s);
  if (/^[=+\-@]/.test(s) && !isNumber) return `'${s}`;
  if (/^0\d/.test(s) && isNumber) return `'${s}`;
  return s;
}

/**
 * Kontrollerer svaret på en portion mod de rækker, der blev bedt om. Kun en række med præcis én
 * ikke-tom værdi bliver udfyldt; alt andet springes over med en grund. Rækker, der ikke blev bedt
 * om, ignoreres. Intet gættes: et ugyldigt svar giver en hel portion uden værdier.
 */
export function checkFillBatch(rows: number[], result: unknown, numeric = false): FillCell[] {
  const parsed = FillResult.safeParse(result);
  if (!parsed.success) return rows.map((row) => ({ row, skip: "invalid" }));
  return rows.map((row) => {
    const values = [...new Set(parsed.data.rows.filter((r) => r.row === row).map((r) => r.value.replace(/\s+/g, " ").trim()))];
    if (!values.length) return { row, skip: "missing" };
    if (values.length > 1) return { row, skip: "duplicate" };
    if (!values[0]) return { row, skip: "empty" };
    if (values[0].length > FILL_MAX_VALUE_CHARS) return { row, skip: "too-long" };
    return { row, value: fillCellValue(values[0], numeric) };
  });
}
