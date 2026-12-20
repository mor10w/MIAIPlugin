import { z } from "zod";
import { MAX_READ_CELLS, rangeBox, sheetOfAddress, type AgentAction } from "./agent.js";
import type { DocContext } from "./types.js";

/**
 * Kontrol efter agentens plan (#104): det, planen ændrede, læses tilbage af add-in'et, og modellen
 * vurderer i et ekstra kald, om resultatet svarer til brugerens ønske. Kontrollen ændrer intet. Finder
 * den problemer, kan brugeren bede om en rettelse – det er en ny plan, der skal godkendes som alle andre.
 */
export const AGENT_CHECK_TASK = "agent-check";
/** Loft over det, der læses tilbage til kontrollen (tegn). */
export const AGENT_CHECK_MAX_CHARS = 16_000;

export const AgentCheck = z.object({
  ok: z.boolean().describe("true when the document now does what the user asked"),
  problems: z
    .array(z.string().max(300))
    .max(5)
    .default([])
    .describe("Only when ok is false: each concrete problem as one short sentence in the user's language. Empty when ok is true"),
});
export type AgentCheck = z.infer<typeof AgentCheck>;

/** Et resultat, der er ok, har ingen problemer; et, der ikke er, har mindst ét (ellers kan brugeren intet gøre ved det). */
export function normalizeCheck(c: AgentCheck): AgentCheck {
  const problems = c.problems.map((p) => p.trim()).filter(Boolean);
  return c.ok || !problems.length ? { ok: true, problems: [] } : { ok: false, problems };
}

/** En udført handling og dens udfald, som kontrollen får dem. */
export interface CheckedStep {
  action: AgentAction;
  ok: boolean;
  error?: string;
}

/** Handlingerne som korte JSON-linjer med udfald – uden begrundelser, som ikke siger noget om resultatet. */
export function renderSteps(steps: CheckedStep[]): string {
  return steps
    .map((s) => {
      const { reason: _reason, ...rest } = s.action as AgentAction & { reason?: string };
      return `- ${JSON.stringify(rest)} → ${s.ok ? "done" : `FAILED${s.error ? ` (${s.error})` : ""}`}`;
    })
    .join("\n");
}

const colName = (c: number): string => (c < 26 ? String.fromCharCode(65 + c) : colName(Math.floor(c / 26) - 1) + String.fromCharCode(65 + (c % 26)));
const quoteSheet = (sheet: string) => (/^[A-Za-z_][\w.]*$/.test(sheet) ? sheet : `'${sheet.replace(/'/g, "''")}'`);

/**
 * Excel: de områder, planens skrivende handlinger har ændret værdier i, så de kan læses tilbage.
 * Formatering (tabeltypografi, talformat, bredde) kan ikke vurderes ud fra værdier og læses ikke.
 * Højst MAX_READ_CELLS celler i alt.
 */
export function writtenRanges(actions: AgentAction[], ctx: Pick<DocContext, "excel">): string[] {
  const out: string[] = [];
  let cells = 0;
  const add = (sheet: string | undefined, r0: number, c0: number, r1: number, c1: number) => {
    const n = (r1 - r0 + 1) * (c1 - c0 + 1);
    if (n <= 0 || cells + n > MAX_READ_CELLS) return;
    cells += n;
    const a = `${colName(c0)}${r0 + 1}`;
    const b = `${colName(c1)}${r1 + 1}`;
    out.push(`${sheet ? `${quoteSheet(sheet)}!` : ""}${a === b ? a : `${a}:${b}`}`);
  };
  for (const a of actions) {
    if (a.action === "setValues") {
      const b = rangeBox(a.address);
      const width = Math.max(1, ...a.values.map((r) => r.length));
      add(sheetOfAddress(a.address), b.r0, b.c0, b.r0 + a.values.length - 1, b.c0 + width - 1);
    } else if (a.action === "setFormula" || a.action === "clear") {
      const b = rangeBox(a.address);
      add(sheetOfAddress(a.address), b.r0, b.c0, b.r1, b.c1);
    } else if (a.action === "appendRows") {
      const t = ctx.excel?.tables.find((x) => x.name === a.table);
      if (!t) continue;
      const b = rangeBox(t.address);
      add(sheetOfAddress(t.address), b.r0, b.c0, b.r1 + a.values.length, b.c1);
    }
  }
  return out;
}
