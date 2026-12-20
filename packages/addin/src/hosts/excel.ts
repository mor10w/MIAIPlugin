import {
  fitGrid,
  markdownGrid,
  numberedRows,
  parseTsv,
  rangeBox,
  writesCells,
  writtenRanges,
  type AgentAction,
  type AgentRead,
  type ApplyMode,
  type DocContext,
  type FormulaResult,
  type TraceKind,
} from "@miai/shared";
import { EXCEL_ADDRESS, splitAddress } from "../excelAddress";
import { mdToPlain } from "../markdown";
import type { DocRef } from "../refs";
import { runExcelScript } from "../script";
import { canMergeUndo, countOverwrites, markCells, runAsOneUndo, unmarkCells, type CellMark } from "./excelChanges";
import { FORMAT_PROPS } from "./excelFormats";
import { buildOverview, colIndex, colName, groups, lastRows, range, toTsv } from "./excelSheet";
import { EXPLAIN_LIMITS, startCell, TRACE_LIMITS } from "./excelTrace";
import { traceSupport, traceText } from "./excelTraceReader";
import type {
  AgentOptions,
  AgentOutcome,
  AgentReadBack,
  AgentStepResult,
  ApplyOutcome,
  ContextOptions,
  FillOutcome,
  FillSource,
  HostAdapter,
  Overwrite,
  SelectionInfo,
  TextFormat,
} from "./types";

const MAX_ROWS = 200;
const MAX_COLS = 30;
/** Statistikken regnes over højst dette antal rækker i used range (afgrænsning nævnes i prompten). */
const MAX_STAT_ROWS = 5_000;
/** Uden statistik: overskrifter + så mange rækker af used range. */
const HEADER_ROWS = 6;
/** Agenten kan læse højst så mange områder pr. runde, og så mange formler vises pr. område (#20). */
const MAX_READS = 4;
const MAX_READ_FORMULAS = 60;
/** Agentens overblik over projektmappen dækker højst så mange ark. */
const MAX_SHEETS = 30;

/** Skjult hjælpeark med modellisten bag modelvælgeren (#80). */
export const MODEL_SHEET = "MIAI_modeller";

/** Kører i den ydre batch, når der er én (ét trin i Excels fortryd, #75); ellers i sin egen Excel.run som før. */
const inRun = <T>(outer: Excel.RequestContext | undefined, fn: (ctx: Excel.RequestContext) => Promise<T>): Promise<T> => (outer ? fn(outer) : Excel.run(fn));

export class ExcelAdapter implements HostAdapter {
  readonly host = "excel" as const;
  /**
   * Markeringen af de celler, agenten senest har ændret (#75), og hvem der skal have besked, når den
   * er fjernet. Højst én udførelse er markeret ad gangen.
   */
  private marked?: { marks: CellMark[]; done?: () => void };
  private clearing: Promise<void> = Promise.resolve();

  supports(mode: ApplyMode): boolean {
    if (mode === "comment") return Office.context.requirements.isSetSupported("ExcelApi", "1.10");
    return mode === "cells" || mode === "formula" || mode === "replace" || mode === "agent";
  }

  async getContext(opts: ContextOptions): Promise<DocContext> {
    const withStats = opts.overview === "stats";
    return Excel.run(async (ctx) => {
      const sel = ctx.workbook.getSelectedRange();
      sel.load("address,rowCount,columnCount");

      const ws = sel.worksheet;
      ws.load("name");
      // Arkliste, så modellen kender filens struktur (fx "i tabellen" kan pege på et bestemt ark).
      const sheetList = ctx.workbook.worksheets;
      sheetList.load("items/name");

      // Used range i det aktive ark: basis for oversigt, headers og kolonne-statistik.
      const used = ws.getUsedRangeOrNullObject(true);
      used.load("address,rowCount,columnCount");

      await ctx.sync();

      // Markering som TSV (værdier) – bruges til celle-for-celle-opgaver og chat.
      const rows = Math.min(sel.rowCount, MAX_ROWS);
      const cols = Math.min(sel.columnCount, MAX_COLS);
      const view = sel.getCell(0, 0).getResizedRange(rows - 1, cols - 1);
      view.load("values");
      const topLeft = sel.getCell(0, 0);
      topLeft.load("formulas");

      // Arkoversigt: used range pr. ark + værdier i det aktive arks used range (cappet).
      const sheetUsed = sheetList.items.map((s) => s.getUsedRangeOrNullObject(true));
      for (const r of sheetUsed) r.load("address");
      let data: Excel.Range | undefined;
      if (!used.isNullObject) {
        // Statistik kræver op til 5.000 × 30 celler; ellers hentes kun de første rækker.
        const dRows = Math.min(used.rowCount, withStats ? MAX_STAT_ROWS : HEADER_ROWS);
        const dCols = Math.min(used.columnCount, MAX_COLS);
        data = used.getCell(0, 0).getResizedRange(dRows - 1, dCols - 1);
        data.load("values");
      }

      await ctx.sync();

      let surroundings: string | undefined;
      if (!used.isNullObject && data) {
        const values = (data.values as unknown[][]) ?? [];
        if (values.length > 0) {
          const sheetLines = sheetList.items.map((s, i) => `${s.name} ${sheetUsed[i].isNullObject ? "(empty)" : sheetUsed[i].address}`);
          // 20k tegn er DocContext.surroundings' grænse – afkortning sker der ved validering.
          // used.address indeholder arknavnet ("Ark1!A1:E30"); kolonnebogstaver skal regnes ud fra selve området.
          surroundings = buildOverview(sheetLines, ws.name, splitAddress(used.address).range, used.rowCount, used.columnCount, values, withStats);
        }
      }

      const f = topLeft.formulas[0][0];
      const formula = typeof f === "string" && f.startsWith("=") ? f : undefined;
      const table = toTsv(view.values);
      const excel = opts.structure ? await this.structure(ctx, ws, used, sheetList.items, sheetUsed) : undefined;
      // Formelsporing (#76): formlens præcedenter som en kompakt liste. Kan Excel ikke spore
      // (før ExcelApi 1.12), eller fejler sporingen, køres opgaven uden – den der kalder, afgør, om det er nok.
      const trace =
        opts.trace && formula && this.traces().includes("precedents")
          ? await traceText(ctx, "precedents", startCell(sel.address, ws.name), opts.trace === "explain" ? EXPLAIN_LIMITS : TRACE_LIMITS, {
              whole: opts.trace === "error",
            }).catch(() => undefined)
          : undefined;
      return {
        ...(excel ? { excel } : {}),
        host: "excel",
        address: sel.address,
        text: table,
        table,
        formula,
        ...(trace ? { trace } : {}),
        surroundings,
        isWholeDocument: false,
      };
    });
  }

  /**
   * Agent-tilstand: projektmappens ark (navn, brugt område, overskrifter) og Excel-tabeller (navn,
   * område med arknavn, overskrifter), og det aktive arks talformater i første datarække. Så kan
   * agenten arbejde på tværs af ark (#21), tilføje rækker i tabeller og skrive tal i det rigtige format.
   */
  private async structure(
    ctx: Excel.RequestContext,
    ws: Excel.Worksheet,
    used: Excel.Range,
    sheets: Excel.Worksheet[],
    sheetUsed: Excel.Range[],
  ): Promise<NonNullable<DocContext["excel"]>> {
    const tbls = ctx.workbook.tables;
    tbls.load("items/name");
    // Overskrifter: første række i hvert arks brugte område (højst MAX_SHEETS ark og MAX_COLS kolonner).
    const listed = sheets.slice(0, MAX_SHEETS);
    for (const r of sheetUsed.slice(0, MAX_SHEETS)) if (!r.isNullObject) r.load("columnCount");
    await ctx.sync();
    const headerRows = listed.map((_, i) => {
      const r = sheetUsed[i];
      if (r.isNullObject) return undefined;
      const h = r.getRow(0).getResizedRange(0, Math.min(r.columnCount, MAX_COLS) - r.columnCount);
      h.load("values");
      return h;
    });
    const ranges = tbls.items.map((t) => {
      const r = t.getRange();
      r.load("address");
      const h = t.getHeaderRowRange();
      h.load("values");
      return { name: t.name, r, h };
    });
    let firstData: Excel.Range | undefined;
    if (!used.isNullObject && used.rowCount > 1) {
      firstData = used.getRow(1).getResizedRange(0, Math.min(used.columnCount, MAX_COLS) - used.columnCount);
      firstData.load("numberFormat,columnIndex");
    }
    await ctx.sync();
    const columnFormats = firstData
      ? (firstData.numberFormat[0] ?? []).flatMap((fmt, i) => (fmt && fmt !== "General" ? [`${colName(firstData!.columnIndex + i)}: ${fmt}`] : []))
      : [];
    const text = (v: unknown) => String(v ?? "").slice(0, 255);
    return {
      tables: ranges.map((x) => ({ name: x.name, address: x.r.address, headers: (x.h.values[0] ?? []).map(text) })),
      columnFormats,
      activeSheet: ws.name,
      sheets: listed.map((sh, i) => ({
        name: sh.name,
        used: sheetUsed[i].isNullObject ? undefined : splitAddress(sheetUsed[i].address).range,
        headers: (headerRows[i]?.values[0] ?? []).map(text),
      })),
    };
  }

  private async withRange<T>(address: string, fn: (ctx: Excel.RequestContext, r: Excel.Range) => Promise<T>): Promise<T> {
    return Excel.run(async (ctx) => {
      const { sheet, range } = splitAddress(address);
      return fn(ctx, ctx.workbook.worksheets.getItem(sheet).getRange(range));
    });
  }

  /** Excel kan ikke altid fortryde add-in-ændringer med Ctrl+Z, så vi gemmer de tidligere formler. */
  private snapshotUndo(address: string, formulas: unknown[][]): () => Promise<void> {
    return () =>
      this.withRange(address, async (ctx, r) => {
        r.formulas = formulas as string[][];
        await ctx.sync();
      });
  }

  async applyText(text: string, format: TextFormat, mode: ApplyMode, dc: DocContext): Promise<ApplyOutcome> {
    if (!dc.address) throw new Error("Ingen markering.");
    // En Markdown-tabel i et chatsvar hører hjemme i cellerne, én celle pr. Markdown-celle – ikke som
    // ét langt stykke tekst i den markerede celle.
    const grid = format === "markdown" && mode !== "comment" ? markdownGrid(text) : undefined;
    if (grid) return this.writeGrid(grid, dc.address);
    const plain = format === "markdown" ? mdToPlain(text) : text;
    return this.withRange(dc.address, async (ctx, sel) => {
      if (mode === "comment") {
        const cell = sel.getCell(0, 0);
        cell.load("address");
        await ctx.sync();
        ctx.workbook.comments.add(cell.address, plain);
        await ctx.sync();
        return {};
      }
      sel.load("rowCount,columnCount");
      await ctx.sync();
      const single = mode === "replace" || sel.rowCount * sel.columnCount === 1 || format !== "tsv";
      const target = single
        ? sel.getCell(0, 0)
        : sel.getCell(0, 0).getResizedRange(Math.min(sel.rowCount, MAX_ROWS) - 1, Math.min(sel.columnCount, MAX_COLS) - 1);
      target.load("formulas,rowCount,columnCount,address");
      await ctx.sync();
      const undo = this.snapshotUndo(target.address, target.formulas);
      target.values = single ? [[plain]] : fitGrid(parseTsv(plain), target.rowCount, target.columnCount);
      await ctx.sync();
      return { undo };
    });
  }

  /**
   * Skriver et gitter (en tabel fra chatten) fra markeringens øverste venstre celle. Markeringen er
   * brugerens samtykke til at overskrive: celler med indhold uden for den røres ikke, så tabellen
   * aldrig stille og roligt skriver hen over data ved siden af eller under.
   */
  private writeGrid(grid: (string | number)[][], address: string): Promise<ApplyOutcome> {
    return this.withRange(address, async (ctx, sel) => {
      const rows = Math.min(grid.length, MAX_ROWS);
      const cols = Math.min(grid[0]?.length ?? 1, MAX_COLS);
      sel.load("rowCount,columnCount");
      const target = sel.getCell(0, 0).getResizedRange(rows - 1, cols - 1);
      target.load("formulas,address");
      await ctx.sync();
      let outside = 0;
      target.formulas.forEach((row, r) => row.forEach((f, c) => (r >= sel.rowCount || c >= sel.columnCount) && f !== "" && f !== null && outside++));
      const where = splitAddress(target.address).range;
      if (outside)
        throw new Error(
          `Tabellen skal bruge ${where} og ville overskrive ${outside === 1 ? "1 celle" : `${outside} celler`} med indhold uden for markeringen. Markér en tom celle – eller hele ${where}, hvis indholdet skal overskrives.`,
        );
      const undo = this.snapshotUndo(target.address, target.formulas);
      target.values = fitGrid(grid, rows, cols);
      await ctx.sync();
      const cut = grid.length > rows || (grid[0]?.length ?? 0) > cols;
      return { undo, warning: cut, message: `Tabellen er skrevet i ${where}${cut ? ` (afkortet til ${MAX_ROWS} rækker og ${MAX_COLS} kolonner)` : ""}.` };
    });
  }

  async applyFormula(result: FormulaResult, dc: DocContext): Promise<ApplyOutcome> {
    if (!dc.address) throw new Error("Ingen markering.");
    const formula = result.formula.trim().startsWith("=") ? result.formula.trim() : `=${result.formula.trim()}`;
    return this.withRange(dc.address, async (ctx, sel) => {
      const cell = sel.getCell(0, 0);
      cell.load("formulas,address");
      await ctx.sync();
      const undo = this.snapshotUndo(cell.address, cell.formulas);
      cell.formulas = [[formula]];
      await ctx.sync();
      // Validér: læs resultatet og se om Excel melder fejl.
      cell.load("values,valueTypes");
      await ctx.sync();
      if (cell.valueTypes[0][0] === Excel.RangeValueType.error) {
        return { undo, warning: true, message: `Formlen gav fejlen ${cell.values[0][0]}. Tjek den, eller fortryd.` };
      }
      return { undo, message: `Resultat: ${cell.values[0][0]}` };
    });
  }
  /**
   * Agent-tilstand (#6, ADR-0012): udfører de bekræftede handlinger på markeringens ark og bevarer
   * formateringen:
   *  - værdier og formler ændrer aldrig cellernes format; tomme celler lige under eller ved siden af
   *    data får naboens talformat, skrift og fyld (ExcelApi 1.9);
   *  - tabeller får udseende med Excels indbyggede tabeltypografier (følger temaet), aldrig fri formatering;
   *  - rækker slettes til sidst og nedefra, så adresserne i planen (arket før handlingerne) holder;
   *    rækker i en Excel-tabel slettes som tabelrækker, så tabellen krymper;
   *  - nye tabelrækker tilføjes med tabellen selv (tabellens format og beregnede kolonner).
   * Fortryd gendanner alt i omvendt rækkefølge: slettede rækker sættes ind igen med værdier og
   * formater, tilføjede tabelrækker fjernes, nye tabeller bliver almindelige områder igen, og formler,
   * talformater, formater og kolonnebredder får deres tidligere værdier.
   *
   * Ét fortryd og markering (#75): med ExcelApi 1.20 kører hele udførelsen i én Excel.run med
   * `mergeUndoGroup`, så ét Ctrl+Z i Excel fjerner det hele; uden 1.20 kører hvert trin i sin egen
   * Excel.run som før. De ændrede celler markeres til sidst med en lys fyldfarve, som fjernes igen
   * med `unmark` eller ved fortryd – før fortryd gendanner noget, så markeringen aldrig gemmes som
   * cellernes oprindelige format.
   */
  async applyAgent(actions: AgentAction[], dc: DocContext, opts: AgentOptions = {}): Promise<AgentOutcome> {
    if (!dc.address) throw new Error("Ingen markering.");
    const sheetName = splitAddress(dc.address).sheet;
    // En markering fra en tidligere udførelse fjernes først, så dens farve ikke gemmes til fortryd.
    await this.clearMarks().catch(() => {});
    const script = actions.find((a) => a.action === "runScript");
    if (script?.action === "runScript") {
      if (!opts.scripts) throw new Error("Kodetilstanden er ikke slået til (Indstillinger → Avanceret).");
      if (actions.length > 1) throw new Error("Et script skal stå alene i planen.");
      return runExcelScript(script, sheetName);
    }
    if (!canMergeUndo()) return this.applyActions(actions, dc, opts, sheetName);
    const out = await Excel.run({ mergeUndoGroup: true }, (ctx) => this.applyActions(actions, dc, opts, sheetName, ctx));
    return { ...out, nativeUndo: true };
  }

  /**
   * Fjerner markeringen i arket. Med `marks`: kun hvis det stadig er den markering, der står der.
   * Kaldene sker ét ad gangen, så en ny udførelse venter på en fjernelse, der allerede er i gang.
   */
  private clearMarks(marks?: CellMark[]): Promise<void> {
    const clear = async () => {
      const current = this.marked;
      if (!current || (marks && current.marks !== marks)) return;
      // Fejler det, står markeringen der stadig og kan fjernes ved næste forsøg.
      await unmarkCells(current.marks);
      this.marked = undefined;
      current.done?.();
    };
    this.clearing = this.clearing.catch(() => {}).then(clear);
    return this.clearing;
  }

  /**
   * Udfyld efter eksempel (#103): den brugte del af markeringen. Rækkerne er dem med indhold (en
   * markeret hel kolonne læses altså ikke i fuld længde); kolonnerne er markeringens, så en tom
   * målkolonne yderst i markeringen kommer med.
   */
  async readFillSource(maxRows: number): Promise<FillSource | null> {
    return Excel.run(async (ctx) => {
      const sel = ctx.workbook.getSelectedRange();
      sel.load("columnIndex,columnCount");
      const used = sel.getUsedRangeOrNullObject(true);
      used.load("rowIndex,columnIndex,rowCount,columnCount,isNullObject");
      await ctx.sync();
      if (used.isNullObject) return null;
      const wide = sel.columnCount <= MAX_COLS;
      const col0 = wide ? sel.columnIndex : used.columnIndex;
      const allCols = wide ? sel.columnCount : used.columnCount;
      const rows = Math.min(used.rowCount, maxRows);
      const cols = Math.min(allCols, MAX_COLS);
      const r = used.getCell(0, col0 - used.columnIndex).getResizedRange(rows - 1, cols - 1);
      r.load("values,address");
      await ctx.sync();
      const { sheet, range } = splitAddress(r.address);
      return {
        sheet,
        address: range,
        row0: used.rowIndex + 1,
        col0,
        values: r.values as unknown[][],
        ...(rows < used.rowCount || cols < allCols ? { truncated: true } : {}),
      };
    });
  }

  /** Udfyld efter eksempel (#103): se HostAdapter.applyFill. */
  async applyFill(
    source: FillSource,
    target: number,
    cells: { row: number; value: string | number }[],
    opts: { onUnmarked?: () => void } = {},
  ): Promise<FillOutcome> {
    // En markering fra en tidligere udførelse fjernes først, så dens farve ikke gemmes som cellernes egen.
    await this.clearMarks().catch(() => {});
    const letter = colName(source.col0 + target);
    const out = await runAsOneUndo(async (ctx) => {
      const ws = ctx.workbook.worksheets.getItem(source.sheet);
      const now = ws.getRange(source.address);
      now.load("values");
      await ctx.sync();
      // Kørslen kan have taget minutter. En række skrives kun, hvis den står, som da den blev læst.
      const same = (row: number) => {
        const before = source.values[row - source.row0];
        const after = (now.values as unknown[][])[row - source.row0];
        return !!before && !!after && before.length === after.length && before.every((v, k) => v === after[k]);
      };
      const ok = cells.filter((c) => same(c.row));
      const byRow = new Map(ok.map((c) => [c.row, c.value]));
      const runs = groups([...byRow.keys()].sort((a, b) => a - b));
      const addresses = runs.map(([a, b]) => (a === b ? `${letter}${a}` : `${letter}${a}:${letter}${b}`));
      runs.forEach(([a, b], k) => (ws.getRange(addresses[k]).values = range(a, b).map((r) => [byRow.get(r)!])));
      await ctx.sync();
      const marks = await markCells(ctx, ws, source.sheet, addresses);
      return { written: ok.length, runs, addresses, marks };
    });
    if (out.marks.length) this.marked = { marks: out.marks, done: opts.onUnmarked };
    const unmark = () => this.clearMarks(out.marks);
    const undo = async () => {
      // Markeringen fjernes først, så cellerne har deres eget fyld, når de tømmes.
      await unmark().catch(() => {});
      await Excel.run(async (ctx) => {
        const ws = ctx.workbook.worksheets.getItem(source.sheet);
        // Cellerne var tomme før kørslen: fortryd tømmer dem igen.
        out.runs.forEach(([a, b], k) => (ws.getRange(out.addresses[k]).formulas = range(a, b).map(() => [""])));
        await ctx.sync();
      });
    };
    return { written: out.written, changed: cells.length - out.written, undo, ...(out.marks.length ? { unmark } : {}), nativeUndo: canMergeUndo() };
  }

  /** Advarsel før overskrivning (#75): læser arket og ændrer intet. */
  overwrites(actions: AgentAction[], dc: DocContext): Promise<(Overwrite | undefined)[]> {
    return countOverwrites(actions, dc);
  }

  /** Udfører planens faste handlinger (se applyAgent). `outer`: batchen, alt skal køre i (ExcelApi 1.20). */
  private async applyActions(
    actions: AgentAction[],
    dc: DocContext,
    opts: AgentOptions,
    sheetName: string,
    outer?: Excel.RequestContext,
  ): Promise<AgentOutcome> {
    // Flere ark (#21): handlingerne grupperes pr. ark og udføres ark for ark med samme fremgangsmåde
    // og fortryd. Nye ark oprettes først, så planen kan skrive på dem; omdøbning sker til sidst, så
    // alle adresser i planen bruger navnene fra før planen.
    const tableSheet = new Map((dc.excel?.tables ?? []).map((t) => [t.name, t.address.includes("!") ? splitAddress(t.address).sheet : sheetName]));
    const sheetFor = (a: AgentAction): string => {
      // En pivottabel hører til det ark, den placeres på (kilden kan stå på et andet ark).
      if (a.action === "addPivotTable") return a.destination.includes("!") ? splitAddress(a.destination).sheet : sheetName;
      const ref = "address" in a ? a.address : "target" in a ? a.target : "source" in a ? a.source : "table" in a ? a.table : undefined;
      if (!ref) return sheetName;
      if (EXCEL_ADDRESS.test(ref)) return ref.includes("!") ? splitAddress(ref).sheet : sheetName;
      return tableSheet.get(ref) ?? sheetName;
    };
    const results: AgentStepResult[] = actions.map(() => ({ ok: true }));
    const message = (e: unknown) => (e instanceof Error ? e.message : String(e));

    const added: string[] = [];
    if (actions.some((a) => a.action === "addSheet"))
      await inRun(outer, async (ctx) => {
        for (const [i, a] of actions.entries()) {
          if (a.action !== "addSheet") continue;
          try {
            ctx.workbook.worksheets.add(a.name);
            await ctx.sync();
            added.push(a.name);
          } catch (e) {
            results[i] = { ok: false, error: "failed", detail: message(e) };
          }
        }
      });

    const structural = (a: AgentAction) => a.action === "addSheet" || a.action === "renameSheet";
    const order = [...new Set(actions.filter((a) => !structural(a)).map(sheetFor))];
    const undos: (() => Promise<void>)[] = [];
    const marks: CellMark[] = [];
    for (const name of order) {
      const idx = actions.flatMap((a, i) => (!structural(a) && sheetFor(a) === name ? [i] : []));
      try {
        const out = await this.applyOnSheet(
          idx.map((i) => actions[i]),
          dc,
          opts,
          name,
          name === sheetName,
          outer,
        );
        idx.forEach((i, k) => (results[i] = out.results[k]));
        marks.push(...out.marks);
        // Et ark, planen selv har oprettet, fjernes helt ved fortryd.
        if (!added.includes(name)) undos.push(out.undo);
      } catch (e) {
        for (const i of idx) results[i] = { ok: false, error: "failed", detail: message(e) };
      }
    }

    const renamed: { from: string; to: string }[] = [];
    if (actions.some((a) => a.action === "renameSheet"))
      await inRun(outer, async (ctx) => {
        for (const [i, a] of actions.entries()) {
          if (a.action !== "renameSheet") continue;
          try {
            ctx.workbook.worksheets.getItem(a.sheet).name = a.name;
            await ctx.sync();
            renamed.push({ from: a.sheet, to: a.name });
          } catch (e) {
            results[i] = { ok: false, error: "failed", detail: message(e) };
          }
        }
      });

    // Markeringen findes under arkenes navne efter planen (et omdøbt ark har fået sit nye navn).
    for (const m of marks) m.sheet = renamed.find((r) => r.from.toLowerCase() === m.sheet.toLowerCase())?.to ?? m.sheet;
    if (marks.length) this.marked = { marks, done: opts.onUnmarked };
    const unmark = () => this.clearMarks(marks);

    const undo = async () => {
      // Markeringen fjernes først, så cellerne har deres eget fyld, når de gendannes.
      await unmark().catch(() => {});
      // Omvendt rækkefølge: navnene tilbage, så arkene kan findes; så hvert arks ændringer; så de nye ark væk.
      if (renamed.length)
        await Excel.run(async (ctx) => {
          for (const r of [...renamed].reverse()) ctx.workbook.worksheets.getItem(r.to).name = r.from;
          await ctx.sync();
        });
      for (const u of [...undos].reverse()) await u();
      if (added.length)
        await Excel.run(async (ctx) => {
          for (const name of [...added].reverse()) ctx.workbook.worksheets.getItem(name).delete();
          await ctx.sync();
        });
    };
    return { results, undo, undoKind: "cells", ...(marks.length ? { unmark } : {}) };
  }

  /** Det markerede område med arknavn (#26). */
  async insertModelPicker(model: string): Promise<string> {
    return Excel.run(async (ctx) => {
      const sheets = ctx.workbook.worksheets;
      let helper = sheets.getItemOrNullObject(MODEL_SHEET);
      await ctx.sync();
      if (helper.isNullObject) {
        helper = sheets.add(MODEL_SHEET);
        helper.visibility = "Hidden";
      }
      // Listen er et dynamisk område, så den følger med, når en model hentes eller fjernes.
      helper.getRange("A1").formulas = [["=MIAI.MODELS()"]];
      const cell = ctx.workbook.getSelectedRange().getCell(0, 0);
      cell.dataValidation.rule = { list: { inCellDropDown: true, source: `=${MODEL_SHEET}!$A$1#` } };
      if (model) cell.values = [[model]];
      cell.load("address");
      await ctx.sync();
      return cell.address;
    });
  }

  async selectionInfo(): Promise<SelectionInfo | null> {
    return Excel.run(async (ctx) => {
      const sel = ctx.workbook.getSelectedRange();
      sel.load("address");
      await ctx.sync();
      return { kind: "range", address: sel.address };
    });
  }

  /** Markerer cellerne eller tabellen og skifter til arket (#22). Ændrer intet. */
  async goTo(ref: DocRef, dc?: DocContext): Promise<void> {
    await Excel.run(async (ctx) => {
      let range: Excel.Range;
      if (ref.table) range = ctx.workbook.tables.getItem(ref.table).getRange();
      else if (ref.address) {
        const onSheet = ref.address.includes("!");
        const active = dc?.address?.includes("!") ? splitAddress(dc.address).sheet : undefined;
        const ws = onSheet
          ? ctx.workbook.worksheets.getItem(splitAddress(ref.address).sheet)
          : active
            ? ctx.workbook.worksheets.getItem(active)
            : ctx.workbook.worksheets.getActiveWorksheet();
        range = ws.getRange((onSheet ? splitAddress(ref.address).range : ref.address).replace(/\$/g, ""));
      } else return;
      range.worksheet.activate();
      range.select();
      await ctx.sync();
    });
  }

  /** Formelsporing (#76): hvad denne Excel kan spore – præcedenter fra ExcelApi 1.12, afhængige fra 1.13. */
  traces(): TraceKind[] {
    return traceSupport();
  }

  /**
   * Agent i flere trin (#20): værdierne i de områder, agenten har bedt om at se, som TSV med arkets
   * rækkenummer først og en liste over formler. Intet ændres. Tomme rækker i bunden udelades.
   * En sporing (#76) giver i stedet cellens præcedenter eller afhængige som en kompakt liste.
   */
  async readForAgent(reads: AgentRead[], dc: DocContext): Promise<string> {
    const active = dc.address?.includes("!") ? splitAddress(dc.address).sheet : undefined;
    return Excel.run(async (ctx) => {
      const parts: string[] = [];
      for (const read of reads.slice(0, MAX_READS)) {
        if (!("address" in read)) continue;
        try {
          if (read.action !== "readRange") {
            let sheet = active;
            if (!sheet && !read.address.includes("!")) {
              const ws = ctx.workbook.worksheets.getActiveWorksheet();
              ws.load("name");
              await ctx.sync();
              sheet = ws.name;
            }
            parts.push(await traceText(ctx, read.action === "tracePrecedents" ? "precedents" : "dependents", startCell(read.address, sheet ?? "")));
            continue;
          }
          const onSheet = read.address.includes("!");
          const ws = onSheet
            ? ctx.workbook.worksheets.getItem(splitAddress(read.address).sheet)
            : active
              ? ctx.workbook.worksheets.getItem(active)
              : ctx.workbook.worksheets.getActiveWorksheet();
          const r = ws.getRange((onSheet ? splitAddress(read.address).range : read.address).replace(/\$/g, ""));
          r.load("address,values,formulas,rowIndex,columnIndex");
          await ctx.sync();
          const values = r.values as unknown[][];
          let last = values.length;
          while (last > 0 && values[last - 1].every((v) => v === "" || v === null)) last--;
          const formulas = (r.formulas as unknown[][])
            .slice(0, last)
            .flatMap((row, y) =>
              row.flatMap((f, x) => (typeof f === "string" && f.startsWith("=") ? [`${colName(r.columnIndex + x)}${r.rowIndex + y + 1}: ${f}`] : [])),
            )
            .slice(0, MAX_READ_FORMULAS);
          parts.push(
            [
              `${r.address} (TSV; the first column is the sheet's row number, not data)${last < values.length ? ` – rows ${r.rowIndex + last + 1}–${r.rowIndex + values.length} are empty` : ""}:`,
              last ? numberedRows(toTsv(values.slice(0, last)), r.address) : "(all cells are empty)",
              formulas.length ? `Formulas: ${formulas.join("; ")}` : "",
            ]
              .filter(Boolean)
              .join("\n"),
          );
        } catch (e) {
          parts.push(`${read.address}: could not be ${read.action === "readRange" ? "read" : "traced"} (${e instanceof Error ? e.message : String(e)})`);
        }
      }
      return parts.join("\n\n");
    });
  }

  /**
   * Kontrol efter planen (#104): værdierne i de områder, planens handlinger har skrevet i, læst på
   * samme måde som readRange. Formatering kan ikke ses i værdier; en plan med kun formatering giver
   * tom tekst, og så springes kontrollen over.
   */
  async agentReadBack(actions: AgentAction[], dc: DocContext): Promise<AgentReadBack> {
    const ranges = writtenRanges(actions, dc);
    const parts: string[] = [];
    for (let i = 0; i < ranges.length; i += MAX_READS)
      parts.push(
        await this.readForAgent(
          ranges.slice(i, i + MAX_READS).map((address) => ({ action: "readRange" as const, address, reason: "" })),
          dc,
        ),
      );
    return { text: parts.join("\n\n"), scope: `the cells the actions wrote to: ${ranges.join(", ")}` };
  }

  /** Udfører handlingerne for ét ark (se applyAgent). `active`: arket er det, markeringen står på. */
  private async applyOnSheet(
    actions: AgentAction[],
    dc: DocContext,
    opts: AgentOptions,
    sheetName: string,
    active: boolean,
    outer?: Excel.RequestContext,
  ): Promise<AgentOutcome & { marks: CellMark[] }> {
    const has = (v: string) => Office.context.requirements.isSetSupported("ExcelApi", v);
    const formats = has("1.9");
    return inRun(outer, async (ctx) => {
      const sheet = ctx.workbook.worksheets.getItem(sheetName);
      const results: AgentStepResult[] = actions.map(() => ({ ok: true }));
      const fail = (i: number, detail: string) => (results[i] = { ok: false, error: "failed", detail });
      /** Adresse på arket (uden arknavn), eller undefined hvis den peger på et andet ark. */
      const local = (i: number, address: string): string | undefined => {
        const { sheet: s, range } = address.includes("!") ? splitAddress(address) : { sheet: sheetName, range: address };
        if (s !== sheetName) {
          results[i] = { ok: false, error: "other-sheet" };
          return undefined;
        }
        return range.replace(/\$/g, "");
      };
      // Kun tabellerne på dette ark (tabeladresser har arknavn; uden arknavn gælder det aktive ark).
      const knownTables = (dc.excel?.tables ?? [])
        .filter((t) => (t.address.includes("!") ? splitAddress(t.address).sheet === sheetName : active))
        .map((t) => ({ name: t.name, box: rangeBox(t.address) }));
      const isTableName = (target: string) => !EXCEL_ADDRESS.test(target);

      // 1) Find målområderne. formatTable på et område gemmer også områdets formater (til fortryd).
      const targets = actions.map((a, i): Excel.Range | undefined => {
        switch (a.action) {
          case "setValues": {
            const r = local(i, a.address);
            if (!r) return undefined;
            const cols = Math.max(...a.values.map((row) => row.length));
            return sheet
              .getRange(r)
              .getCell(0, 0)
              .getResizedRange(a.values.length - 1, cols - 1);
          }
          case "setFormula": {
            const r = local(i, a.address);
            return r ? sheet.getRange(r).getCell(0, 0) : undefined;
          }
          case "clear":
          case "setNumberFormat":
          case "autofitColumns": {
            const r = local(i, a.address);
            return r ? sheet.getRange(r) : undefined;
          }
          case "formatTable": {
            if (isTableName(a.target)) return undefined;
            if (!formats) {
              fail(i, "Kræver ExcelApi 1.9 (for at kunne fortryde formateringen)");
              return undefined;
            }
            const r = local(i, a.target);
            return r ? sheet.getRange(r) : undefined;
          }
          case "sortRange": {
            if (isTableName(a.target)) return sheet.tables.getItem(a.target).getRange();
            const r = local(i, a.target);
            return r ? sheet.getRange(r) : undefined;
          }
          case "conditionalFormat": {
            if (!has("1.6")) {
              fail(i, "Kræver ExcelApi 1.6");
              return undefined;
            }
            const r = local(i, a.address);
            return r ? sheet.getRange(r) : undefined;
          }
          case "freezeRows":
            if (!has("1.7")) fail(i, "Kræver ExcelApi 1.7");
            return undefined;
          case "addPivotTable":
            if (!has("1.8")) fail(i, "Kræver ExcelApi 1.8");
            return undefined;
          case "setValidation": {
            if (!has("1.8")) {
              fail(i, "Kræver ExcelApi 1.8");
              return undefined;
            }
            const r = local(i, a.address);
            return r ? sheet.getRange(r) : undefined;
          }
          case "saveSheet":
            if (!opts.exportSheet) fail(i, "Eksport kræver MIAI Bridge (Indstillinger → Eksport)");
            return undefined;
          case "appendRows":
          case "deleteRows":
          case "deleteEmptyRows":
          case "addChart":
            return undefined;
          default:
            fail(i, `${a.action} findes ikke i Excel`);
            return undefined;
        }
      });
      for (const t of targets) t?.load("address,formulas,numberFormat,rowIndex,columnIndex,rowCount,columnCount");
      // Eksisterende tabeller, der skal have en ny typografi: den gamle gemmes til fortryd.
      const styled = actions.map((a) => (a.action === "formatTable" && isTableName(a.target) ? sheet.tables.getItem(a.target) : undefined));
      for (const t of styled) t?.load("name,style");
      const appendTables = actions.map((a) => (a.action === "appendRows" ? sheet.tables.getItem(a.table) : undefined));
      for (const t of appendTables) t?.rows.load("count");
      // Datavalidering før ændringen (til fortryd).
      const oldValidation = actions.map((a, i) => (a.action === "setValidation" && targets[i] ? targets[i]!.dataValidation : undefined));
      for (const v of oldValidation) v?.load("rule");
      // Frysning før ændringen (til fortryd).
      const freezeBefore = actions.some((a, i) => a.action === "freezeRows" && results[i].ok) ? sheet.freezePanes.getLocationOrNullObject() : undefined;
      freezeBefore?.load("address");
      // Kolonnebredder før autofit (højst 50 kolonner pr. handling).
      const widths = actions.map((a, i) => {
        if (a.action !== "autofitColumns" || !targets[i]) return undefined;
        const b = rangeBox(a.address);
        const n = Math.min(b.c1 - b.c0 + 1, 50);
        return Array.from({ length: n }, (_, c) => {
          const column = targets[i]!.getColumn(c);
          column.format.load("columnWidth");
          return column;
        });
      });
      await ctx.sync();
      // Naboer til tomme mål for nye værdier: rækken over og kolonnen til venstre (samme størrelse).
      const writes = (k: number) => actions[k].action === "setValues" || actions[k].action === "setFormula";
      const neighbours = targets.map((t, i) => {
        if (!t || !formats || !writes(i)) return undefined;
        const up = t.rowIndex > 0 ? t.getOffsetRange(-1, 0) : undefined;
        const left = t.columnIndex > 0 ? t.getOffsetRange(0, -1) : undefined;
        up?.load("formulas");
        left?.load("formulas");
        return { up, left };
      });
      const props = targets.map((t) => (t && formats ? t.getCellProperties(FORMAT_PROPS) : undefined));
      await ctx.sync();

      const snapshots = targets.flatMap((t) =>
        t
          ? [
              {
                address: t.address,
                formulas: t.formulas,
                numberFormat: t.numberFormat,
                props: props[targets.indexOf(t)]?.value as Excel.SettableCellProperties[][] | undefined,
              },
            ]
          : [],
      );
      const added = appendTables.flatMap((t, i) =>
        t ? [{ name: (actions[i] as Extract<AgentAction, { action: "appendRows" }>).table, from: t.rows.count }] : [],
      );
      const oldStyles = styled.flatMap((t) => (t ? [{ name: t.name, style: t.style }] : []));
      const oldWidths = widths.flatMap((cols, i) =>
        cols ? cols.map((c, k) => ({ address: targets[i]!.address, column: k, width: c.format.columnWidth })) : [],
      );
      const isEmpty = (f: unknown[][]) => f.every((row) => row.every((v) => v === "" || v === null));
      const hasData = (r?: Excel.Range) => !!r && !isEmpty(r.formulas);

      // 2) Værdier, formler, talformater, kolonnebredder, tabeltypografier, sortering, diagrammer …
      const created: { name?: string; table: Excel.Table; box: ReturnType<typeof rangeBox>; i: number }[] = [];
      const charts: { chart: Excel.Chart; name?: string }[] = [];
      const condFormats: { address: string; cf: Excel.ConditionalFormat; id?: string }[] = [];
      let froze = false;
      actions.forEach((a, i) => {
        const t = targets[i];
        if (!results[i].ok) return;
        if (a.action === "addChart") {
          const tbl = isTableName(a.source) ? knownTables.find((x) => x.name === a.source) : undefined;
          const r = tbl ? undefined : local(i, a.source);
          if (!tbl && !r) return;
          const box = tbl?.box ?? rangeBox(r!);
          const chart = sheet.charts.add(
            CHART_TYPES[a.type] as Excel.ChartType,
            tbl ? sheet.tables.getItem(a.source).getRange() : sheet.getRange(r!),
            Excel.ChartSeriesBy.auto,
          );
          if (a.title) chart.title.text = a.title;
          // Ved siden af data: én kolonne fri til højre, øverst ud for overskriften.
          chart.setPosition(sheet.getRange(`${colName(box.c1 + 2)}${box.r0 + 1}`));
          chart.load("name");
          charts.push({ chart });
          return;
        }
        if (a.action === "freezeRows") {
          if (a.rows === 0) sheet.freezePanes.unfreeze();
          else sheet.freezePanes.freezeRows(a.rows);
          froze = true;
          return;
        }
        if (a.action === "formatTable" && styled[i]) {
          styled[i]!.style = a.style;
          return;
        }
        if (a.action === "appendRows") {
          const width = (dc.excel?.tables.find((x) => x.name === a.table)?.headers.length ?? Math.max(...a.values.map((r) => r.length))) || 1;
          // null = Excel udfylder selv (beregnede kolonner) / lader cellen være.
          appendTables[i]!.rows.add(
            undefined,
            a.values.map((row) => [...row, ...Array(Math.max(0, width - row.length)).fill(null)]) as (string | number | boolean)[][],
          );
          results[i] = { ok: true, count: a.values.length };
          return;
        }
        if (!t) return;
        if (writes(i)) {
          // Tomme celler får naboens format, før værdien skrives (så fx talformatet gælder med det samme).
          const n = neighbours[i];
          if (n && isEmpty(t.formulas)) {
            const src = hasData(n.up) ? n.up : hasData(n.left) ? n.left : undefined;
            if (src) t.copyFrom(src, Excel.RangeCopyType.formats);
          }
        }
        switch (a.action) {
          case "setValues": {
            const cols = Math.max(...a.values.map((row) => row.length));
            t.values = a.values.map((row) => [...row, ...Array(cols - row.length).fill(null)]) as (string | number | boolean)[][];
            results[i] = { ok: true, count: a.values.length * cols };
            break;
          }
          case "setFormula": {
            const f = a.formula.trim();
            t.formulas = [[f.startsWith("=") ? f : `=${f}`]];
            results[i] = { ok: true, count: 1 };
            break;
          }
          case "clear":
            t.clear(Excel.ClearApplyTo.contents);
            break;
          case "setNumberFormat":
            t.numberFormat = Array.from({ length: t.rowCount }, () => Array(t.columnCount).fill(a.format) as string[]);
            results[i] = { ok: true, count: t.rowCount * t.columnCount };
            break;
          case "autofitColumns":
            t.format.autofitColumns();
            break;
          case "formatTable": {
            const table = sheet.tables.add(t, true);
            table.style = a.style;
            table.load("name");
            created.push({ table, box: rangeBox(t.address), i });
            break;
          }
          case "sortRange": {
            // Kolonnen efter overskrift (uden forskel på store/små bogstaver) eller bogstav.
            const headers = (t.formulas[0] ?? []).map((h) => String(h).trim().toLowerCase());
            let key = headers.indexOf(a.by.trim().toLowerCase());
            if (key < 0 && /^[A-Z]{1,3}$/i.test(a.by.trim())) key = colIndex(a.by.trim().toUpperCase()) - t.columnIndex;
            if (key < 0 || key >= t.columnCount) {
              fail(i, `Kolonnen "${a.by}" findes ikke`);
              break;
            }
            const fields = [{ key, ascending: a.order !== "desc" }];
            if (isTableName(a.target)) sheet.tables.getItem(a.target).sort.apply(fields);
            else t.sort.apply(fields, false, true);
            break;
          }
          case "conditionalFormat": {
            const cf = addConditionalFormat(t, a);
            cf.load("id");
            condFormats.push({ address: t.address, cf });
            break;
          }
        }
      });
      await ctx.sync();

      // Pivottabeller og datavalidering (#25) udføres én ad gangen med egen synkronisering: afviser
      // Excel en af dem (fx et felt, der ikke findes), fejler kun den handling, og det halve ryddes op.
      const pivots: string[] = [];
      const validated: { address: string; rule: Excel.DataValidationRule }[] = [];
      const activeName = dc.address?.includes("!") ? splitAddress(dc.address).sheet : sheetName;
      const rangeOn = (address: string) => {
        const onSheet = address.includes("!");
        return ctx.workbook.worksheets
          .getItem(onSheet ? splitAddress(address).sheet : activeName)
          .getRange((onSheet ? splitAddress(address).range : address).replace(/\$/g, ""));
      };
      for (const [i, a] of actions.entries()) {
        if (!results[i].ok) continue;
        if (a.action === "addPivotTable") {
          const dest = local(i, a.destination);
          if (!dest) continue;
          const name = `MIAI-pivot-${Date.now().toString(36)}-${i}`;
          // Feltnavne skrives som i kildens overskrifter (modellen kan have ramt store/små bogstaver forkert).
          const headers = dc.excel?.tables.find((t) => t.name === a.source)?.headers ?? [];
          const field = (f: string) => headers.find((h) => h.trim().toLowerCase() === f.trim().toLowerCase()) ?? f;
          try {
            const pivot = sheet.pivotTables.add(name, isTableName(a.source) ? ctx.workbook.tables.getItem(a.source) : rangeOn(a.source), sheet.getRange(dest));
            for (const f of a.rows) pivot.rowHierarchies.add(pivot.hierarchies.getItem(field(f)));
            for (const f of a.columns) pivot.columnHierarchies.add(pivot.hierarchies.getItem(field(f)));
            for (const v of a.values)
              pivot.dataHierarchies.add(pivot.hierarchies.getItem(field(v.field))).summarizeBy = PIVOT_FUNCTIONS[v.summarize] as Excel.AggregationFunction;
            await ctx.sync();
            pivots.push(name);
          } catch (e) {
            fail(i, e instanceof Error ? e.message : String(e));
            try {
              sheet.pivotTables.getItem(name).delete();
              await ctx.sync();
            } catch {
              // Pivottabellen nåede ikke at blive oprettet.
            }
          }
        } else if (a.action === "setValidation" && targets[i]) {
          try {
            // Den tidligere regel uden tomme felter, så den kan sættes igen ved fortryd.
            const before = Object.fromEntries(Object.entries(oldValidation[i]?.rule ?? {}).filter(([, v]) => v !== null && v !== undefined));
            const between = a.min !== undefined && a.max !== undefined;
            const numeric = {
              formula1: (a.min ?? a.max)!,
              ...(between ? { formula2: a.max! } : {}),
              operator: (between ? "Between" : a.min !== undefined ? "GreaterThanOrEqualTo" : "LessThanOrEqualTo") as Excel.DataValidationOperator,
            };
            targets[i]!.dataValidation.rule = a.list
              ? { list: { inCellDropDown: true, source: a.list.join(",") } }
              : a.whole
                ? { wholeNumber: numeric }
                : { decimal: numeric };
            await ctx.sync();
            validated.push({ address: targets[i]!.address, rule: before as Excel.DataValidationRule });
          } catch (e) {
            fail(i, e instanceof Error ? e.message : String(e));
          }
        }
      }

      // saveSheet (tillæg ADR-0012): arket læses og eksporteres som .xlsx via bridgen.
      // Det sker efter ændringerne, så filen viser arket med de udførte handlinger.
      for (let i = 0; i < actions.length; i++) {
        const a = actions[i];
        if (a.action !== "saveSheet" || !results[i].ok) continue;
        try {
          if (!opts.exportSheet) throw new Error("Eksport kræver MIAI Bridge (Indstillinger → Eksport)");
          const ws = a.sheet ? ctx.workbook.worksheets.getItem(a.sheet) : sheet;
          const used = ws.getUsedRangeOrNullObject(true);
          if (!used) throw new Error("Arket har ingen data");
          used.load("values,formulas,numberFormat,columnCount");
          const widths = Array.from({ length: Math.min(used.columnCount, 256) }, (_, c) => {
            const column = used.getColumn(c);
            column.format.load("columnWidth");
            return column;
          });
          await ctx.sync();
          if (used.isNullObject) throw new Error("Arket har ingen data");
          const path = await opts.exportSheet({
            fileName: a.fileName,
            folder: "desktop",
            name: a.sheet ?? sheetName,
            address: splitAddress(used.address).range,
            values: used.values as (string | number | boolean | null)[][],
            formulas: used.formulas as string[][],
            numberFormats: used.numberFormat as string[][],
            // Skjulte kolonner (bredde 0) springes over, så de får standardbredden i den nye fil.
            columnWidths: widths.map((c) => c.format.columnWidth).filter((w) => Number.isFinite(w) && w >= 1),
          });
          results[i] = { ok: true, count: 1, detail: path };
        } catch (e) {
          fail(i, e instanceof Error ? e.message : String(e));
        }
      }
      for (const c of created) c.name = c.table.name;
      for (const c of charts) c.name = c.chart.name;
      for (const c of condFormats) c.id = c.cf.id;

      // 3) Formelfejl (#VALUE!, #NAME? …) meldes pr. handling – før sletninger flytter cellerne.
      const formulaCells = actions.map((a, i) => (a.action === "setFormula" ? targets[i] : undefined));
      for (const c of formulaCells) c?.load("values,valueTypes");
      await ctx.sync();
      formulaCells.forEach((c, i) => {
        if (c && c.valueTypes[0][0] === Excel.RangeValueType.error) results[i] = { ok: false, error: "formula-error", detail: String(c.values[0][0]) };
      });

      // 4) Rækker, der skal slettes. Nye tabeller fra trin 2 tæller med som tabeller.
      const tablesNow = [...knownTables, ...created.map((c) => ({ name: c.name!, box: c.box }))];
      type Unit = { i: number; top: number } & ({ kind: "table"; table: string; index: number } | { kind: "range"; address: string });
      const units: Unit[] = [];
      const tableRows = (i: number, table: { name: string; box: ReturnType<typeof rangeBox> }, rows: number[]) =>
        rows.forEach((r) => units.push({ i, top: r, kind: "table", table: table.name, index: r - table.box.r0 - 1 }));
      const scans: { i: number; table?: { name: string; box: ReturnType<typeof rangeBox> }; range: Excel.Range; box?: ReturnType<typeof rangeBox> }[] = [];
      // Tomme rækker i et område tælles kun inden for arkets data (ikke de tomme rækker under det).
      const used = actions.some((a) => a.action === "deleteEmptyRows" && !isTableName(a.target)) ? sheet.getUsedRangeOrNullObject(true) : undefined;
      used?.load("rowIndex,rowCount");
      actions.forEach((a, i) => {
        if (a.action === "deleteRows") {
          const r = local(i, a.address);
          if (!r) return;
          const b = rangeBox(r);
          const table = tablesNow.find((t) => b.r0 > t.box.r0 && b.r1 <= t.box.r1 && b.c0 <= t.box.c1 && t.box.c0 <= b.c1);
          if (table) tableRows(i, table, range(b.r0, b.r1));
          else units.push({ i, top: b.r0, kind: "range", address: r });
        } else if (a.action === "deleteEmptyRows") {
          const target = isTableName(a.target) ? a.target : local(i, a.target);
          if (!target) return;
          const b = isTableName(target) ? undefined : rangeBox(target);
          // Et område, der rammer en tabel, behandles som tabellen (tabellens tomme rækker).
          const table = tablesNow.find((t) => (b ? b.r0 <= t.box.r1 && t.box.r0 <= b.r1 && b.c0 <= t.box.c1 && t.box.c0 <= b.c1 : t.name === target));
          if (!table && !b) {
            fail(i, `Tabellen ${target} findes ikke`);
            return;
          }
          const scan = table ? sheet.tables.getItem(table.name).getDataBodyRange() : sheet.getRange(target);
          scan.load("formulas");
          scans.push({ i, table, range: scan, box: table ? { ...table.box, r0: table.box.r0 + 1 } : b });
        }
      });
      await ctx.sync();
      const lastUsed = used ? (used.isNullObject ? -1 : used.rowIndex + used.rowCount - 1) : Infinity;
      for (const s of scans) {
        const empty = s.range.formulas.flatMap((row, k) => (isEmpty([row]) ? [s.box!.r0 + k] : [])).filter((r) => r <= lastUsed);
        if (s.table) tableRows(s.i, s.table, empty);
        else
          for (const [from, to] of groups(empty)) {
            units.push({ i: s.i, top: from, kind: "range", address: `${colName(s.box!.c0)}${from + 1}:${colName(s.box!.c1)}${to + 1}` });
          }
      }
      // Nedefra og hver række kun én gang, så de øvrige adresser og tabelindeks holder.
      const seen = new Set<string>();
      const ordered = units
        .sort((x, y) => y.top - x.top)
        .filter((u) => {
          const k = u.kind === "table" ? `${u.table}:${u.index}` : u.address;
          return !seen.has(k) && !!seen.add(k);
        });
      const rowRange = (c: Excel.RequestContext, ws: Excel.Worksheet, u: Unit) =>
        u.kind === "table" ? ws.tables.getItem(u.table).rows.getItemAt(u.index).getRange() : ws.getRange(u.address);
      const deleted: (Unit & { formulas: unknown[][]; numberFormat: string[][]; props?: Excel.SettableCellProperties[][] })[] = [];
      for (const u of ordered) {
        const r = rowRange(ctx, sheet, u);
        r.load("formulas,numberFormat");
        const p = formats ? r.getCellProperties(FORMAT_PROPS) : undefined;
        try {
          await ctx.sync();
          // Gem værdierne, før rækken forsvinder.
          const snap = { formulas: r.formulas, numberFormat: r.numberFormat, props: p?.value as Excel.SettableCellProperties[][] | undefined };
          if (u.kind === "table") sheet.tables.getItem(u.table).rows.getItemAt(u.index).delete();
          else r.delete(Excel.DeleteShiftDirection.up);
          await ctx.sync();
          deleted.push({ ...u, ...snap });
        } catch (e) {
          fail(u.i, e instanceof Error ? e.message : String(e));
        }
      }
      actions.forEach((a, i) => {
        if ((a.action === "deleteRows" || a.action === "deleteEmptyRows") && results[i].ok) {
          const n = deleted.filter((d) => d.i === i).reduce((sum, d) => sum + (d.kind === "table" ? 1 : d.formulas.length), 0);
          results[i] = { ok: true, count: n };
        }
      });

      // 5) De ændrede celler markeres (#75): målene for værdier, formler og ryd, og nye tabelrækker.
      // Har planen flyttet celler på arket (slettede rækker, sortering), passer adresserne ikke
      // længere, og så markeres intet. Markeringen er kun en hjælp: kan den ikke sættes, er
      // handlingerne stadig udført.
      const moved = deleted.length > 0 || actions.some((a, i) => a.action === "sortRange" && results[i].ok);
      let marks: CellMark[] = [];
      if (formats && !moved) {
        try {
          const changed = (i: number) => results[i].ok || results[i].error === "formula-error";
          const appended = [...new Set(added.map((t) => t.name))].map((name) => {
            const body = sheet.tables.getItem(name).getDataBodyRange();
            body.load("address");
            return { body, rows: actions.reduce((n, a, i) => n + (a.action === "appendRows" && a.table === name && results[i].ok ? a.values.length : 0), 0) };
          });
          if (appended.length) await ctx.sync();
          marks = await markCells(ctx, sheet, sheetName, [
            ...actions.flatMap((a, i) => (writesCells(a) && targets[i] && changed(i) ? [splitAddress(targets[i]!.address).range] : [])),
            ...appended.flatMap((x) => (x.rows > 0 ? [lastRows(splitAddress(x.body.address).range, x.rows)] : [])),
          ]);
        } catch {
          marks = [];
        }
      }

      const undo = () =>
        Excel.run(async (c) => {
          const ws = c.workbook.worksheets.getItem(sheetName);
          // Slettede rækker sættes ind igen oppefra (omvendt af sletningen) med værdier og formater.
          for (const d of [...deleted].reverse()) {
            if (d.kind === "table") ws.tables.getItem(d.table).rows.add(d.index, d.formulas as (string | number | boolean)[][]);
            else ws.getRange(d.address).insert(Excel.InsertShiftDirection.down);
            await c.sync();
            const r = rowRange(c, ws, d);
            r.formulas = d.formulas as string[][];
            r.numberFormat = d.numberFormat;
            if (d.props) r.setCellProperties(d.props);
            await c.sync();
          }
          // Nye tabeller bliver almindelige områder igen; tabeltypografiens formater ryddes (cellerne gendannes nedenfor).
          for (const t of [...created].reverse()) {
            if (!t.name) continue;
            ws.tables.getItem(t.name).convertToRange();
            ws.getRange(`${colName(t.box.c0)}${t.box.r0 + 1}:${colName(t.box.c1)}${t.box.r1 + 1}`).clear(Excel.ClearApplyTo.formats);
          }
          for (const s of oldStyles) ws.tables.getItem(s.name).style = s.style;
          // Cellerne (på de adresser, de havde under sessionen).
          for (const snap of [...snapshots].reverse()) {
            const r = ws.getRange(splitAddress(snap.address).range);
            r.formulas = snap.formulas as string[][];
            r.numberFormat = snap.numberFormat;
            if (snap.props) r.setCellProperties(snap.props);
          }
          for (const w of oldWidths) ws.getRange(splitAddress(w.address).range).getColumn(w.column).format.columnWidth = w.width;
          // Pivottabeller fjernes, og datavalideringen får sin tidligere regel (eller ingen).
          for (const name of pivots) ws.pivotTables.getItem(name).delete();
          for (const v of [...validated].reverse()) {
            const dv = ws.getRange(splitAddress(v.address).range).dataValidation;
            dv.clear();
            if (Object.keys(v.rule).length) dv.rule = v.rule;
          }
          // Diagrammer og betinget formatering, agenten har lavet, fjernes; frysningen sættes tilbage.
          for (const ch of charts) if (ch.name) ws.charts.getItem(ch.name).delete();
          for (const cf of condFormats) if (cf.id) ws.getRange(splitAddress(cf.address).range).conditionalFormats.getItem(cf.id).delete();
          if (froze) {
            if (!freezeBefore || freezeBefore.isNullObject) ws.freezePanes.unfreeze();
            else ws.freezePanes.freezeAt(ws.getRange(splitAddress(freezeBefore.address).range));
          }
          await c.sync();
          // Tilføjede tabelrækker (bagfra, så indeks ikke flytter sig).
          for (const t of [...added].reverse()) {
            const rows = ws.tables.getItem(t.name).rows;
            rows.load("count");
            await c.sync();
            for (let k = rows.count - 1; k >= t.from; k--) rows.getItemAt(k).delete();
          }
          await c.sync();
        });
      return { results, undo, undoKind: "cells", marks };
    });
  }
}

/** Pivottabellens beregninger → Excels (AggregationFunction). */
const PIVOT_FUNCTIONS: Record<string, string> = { sum: "Sum", count: "Count", average: "Average", max: "Max", min: "Min" };

/** Agentens diagramtyper → Excels. */
const CHART_TYPES: Record<string, string> = {
  column: "ColumnClustered",
  bar: "BarClustered",
  line: "Line",
  pie: "Pie",
  area: "Area",
  scatter: "XYScatter",
};

/**
 * Excels standardformater til betinget formatering: farveskala (rød-gul-grøn), datalinjer og
 * "lys rød udfyldning med mørkerød tekst" til fremhævning – de samme forvalg som i Excels menu.
 */
function addConditionalFormat(r: Excel.Range, a: Extract<AgentAction, { action: "conditionalFormat" }>): Excel.ConditionalFormat {
  const highlight = (f: { fill: { color: string }; font: { color: string } }) => {
    f.fill.color = "#FFC7CE";
    f.font.color = "#9C0006";
  };
  switch (a.rule) {
    case "colorScale": {
      const cf = r.conditionalFormats.add(Excel.ConditionalFormatType.colorScale);
      cf.colorScale.criteria = {
        minimum: { formula: undefined, type: Excel.ConditionalFormatColorCriterionType.lowestValue, color: "#F8696B" },
        midpoint: { formula: "50", type: Excel.ConditionalFormatColorCriterionType.percentile, color: "#FFEB84" },
        maximum: { formula: undefined, type: Excel.ConditionalFormatColorCriterionType.highestValue, color: "#63BE7B" },
      };
      return cf;
    }
    case "dataBar":
      return r.conditionalFormats.add(Excel.ConditionalFormatType.dataBar);
    case "greaterThan":
    case "lessThan": {
      const cf = r.conditionalFormats.add(Excel.ConditionalFormatType.cellValue);
      highlight(cf.cellValue.format);
      cf.cellValue.rule = { formula1: String(a.value ?? 0), operator: a.rule === "greaterThan" ? "GreaterThan" : "LessThan" };
      return cf;
    }
    case "duplicates": {
      const cf = r.conditionalFormats.add(Excel.ConditionalFormatType.presetCriteria);
      highlight(cf.preset.format);
      cf.preset.rule = { criterion: Excel.ConditionalFormatPresetCriterion.duplicateValues };
      return cf;
    }
    case "top10": {
      const cf = r.conditionalFormats.add(Excel.ConditionalFormatType.topBottom);
      highlight(cf.topBottom.format);
      cf.topBottom.rule = { rank: 10, type: "TopItems" };
      return cf;
    }
  }
}
