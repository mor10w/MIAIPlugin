import { runWordScript } from "../script";
import { selectedText, wordCount } from "./selection";
import type { SelectionInfo } from "./types";
import { locateParagraph, type DocRef } from "../refs";
import {
  minimalEdit,
  occurrences,
  AGENT_CHECK_MAX_CHARS,
  paragraphMark,
  parseBlocks,
  renderParagraphs,
  type AgentAction,
  type AgentRead,
  type ApplyMode,
  type DiagramResult,
  type DocContext,
  type GrammarResult,
  type InlineText,
  type WordStyle,
} from "@miai/shared";
import { diagramToPng, graphicToPng, pointSize, type PngImage } from "../image";
import { mdToSafeHtml } from "../markdown";
import { extractGraphic } from "../svg";
import {
  MAX_CONTEXT_CHARS,
  truncate,
  type AgentOptions,
  type AgentOutcome,
  type AgentReadBack,
  type AgentReadResult,
  type AgentStepResult,
  type ApplyOutcome,
  type ContextOptions,
  type HostAdapter,
  type TextFormat,
} from "./types";

const has = (v: string) => Office.context.requirements.isSetSupported("WordApi", v);

/** Escape af Words specialtegn i søgning (^ bruges til fx ^p). */
const escapeSearch = (s: string) => s.replace(/\^/g, "^^");

/** Agentens typografier → Words indbyggede (kun indbyggede typografier; ingen fri formatering). */
const STYLE: Record<WordStyle, string> = {
  normal: "Normal",
  heading1: "Heading1",
  heading2: "Heading2",
  heading3: "Heading3",
  bullet: "ListBullet",
  numbered: "ListNumber",
  quote: "Quote",
};

/** Agent-sessionens afsnit: som modellen så dem, ændret før start (stale) og slettet undervejs (gone). */
/** Række og kolonne hentes for højst så mange afsnit i tabeller (hvert koster et opslag i Word). */
const MAX_TABLE_PARAGRAPHS = 1_500;
/** DocContext' grænser for afsnit: antal og tegn pr. afsnit. */
const MAX_PARAGRAPHS = 5_000;
const MAX_PARAGRAPH_CHARS = 20_000;
/** Søgningen i et langt dokument (#105) læser højst så mange afsnit (≈ 1.000 sider). */
const MAX_DOCUMENT_PARAGRAPHS = 50_000;
/** Tabeltypografi til nye tabeller, når dokumentet ikke har en tabel at følge. */
const DEFAULT_TABLE_STYLE = "GridTable4_Accent1";

interface Session {
  paras: Word.Paragraph[];
  stale: Set<number>;
  gone: Set<number>;
}

export class WordAdapter implements HostAdapter {
  readonly host = "word" as const;
  /** Markeringen fra seneste getContext, sporet så den kan bruges senere selvom brugeren klikker andetsteds. */
  private range: Word.Range | undefined;

  supports(mode: ApplyMode): boolean {
    if (mode === "trackChanges" || mode === "comment") return has("1.4");
    return mode === "replace" || mode === "insertAfter" || mode === "diagram" || mode === "image" || mode === "agent";
  }

  async getContext(opts: ContextOptions): Promise<DocContext> {
    if (this.range) {
      const old = this.range;
      this.range = undefined;
      await Word.run(old, async (ctx) => {
        ctx.trackedObjects.remove(old);
        await ctx.sync();
      }).catch(() => {});
    }
    return Word.run(async (ctx) => {
      const sel = ctx.document.getSelection();
      sel.load("text");
      await ctx.sync();
      let target: Word.Range = sel;
      let text = sel.text ?? "";
      let isWholeDocument = false;
      if (!text.trim() && opts.wholeDocumentFallback) {
        const body = ctx.document.body.getRange("Whole");
        body.load("text");
        await ctx.sync();
        target = body;
        text = body.text;
        isWholeDocument = true;
      }
      ctx.trackedObjects.add(target);
      await ctx.sync();
      this.range = target;
      const plain: DocContext = { host: "word", ...truncate(text, opts.maxChars), isWholeDocument };
      if (!has("1.3")) return plain;
      if (opts.structure) {
        const s = await this.structure(ctx, target, opts.maxChars);
        return { ...plain, paragraphs: s.paragraphs, ...(await this.location(ctx, isWholeDocument, s)) };
      }
      // Chatten (#77) kan henvise til afsnit, når hele dokumentet er konteksten (for en markering giver
      // Word de hele afsnit, også den tekst, der ikke er markeret).
      if (!opts.numbered || !isWholeDocument) return plain;
      const s = await this.structure(ctx, target, opts.maxChars, true);
      // Uden for DocContext' grænser sendes dokumentet som tekst uden numre, som før.
      if (s.paragraphs.length > MAX_PARAGRAPHS || s.paragraphs.some((p) => p.text.length > MAX_PARAGRAPH_CHARS)) return plain;
      // Markørerne fylder: nåede afsnittene ikke alle med, afkortes teksten samme sted, så brugeren får
      // at vide, at modellen ikke så hele dokumentet.
      const cut = s.cut ? { text: `${text.slice(0, s.chars)}\n[… afkortet]`, truncated: true, originalChars: text.length } : {};
      return { ...plain, ...cut, paragraphs: s.paragraphs };
    });
  }

  /**
   * Alle dokumentets afsnit med typografi og tabel (#105), uden tegngrænse – til søgningen i et langt
   * dokument. Ændrer intet. undefined i ældre Word (uden WordApi 1.3) eller over DocContext' grænser
   * for et afsnit.
   */
  async documentParagraphs(): Promise<NonNullable<DocContext["paragraphs"]> | undefined> {
    if (!has("1.3")) return undefined;
    return Word.run(async (ctx) => {
      const { paragraphs } = await this.structure(ctx, ctx.document.body.getRange("Whole"), Number.POSITIVE_INFINITY);
      return paragraphs.length > MAX_DOCUMENT_PARAGRAPHS || paragraphs.some((p) => p.text.length > MAX_PARAGRAPH_CHARS) ? undefined : paragraphs;
    });
  }

  /**
   * Afsnittene i området med typografi, liste og tabel – så agenten kan se (og bevare)
   * dokumentets struktur. Afkortes ved samme tegngrænse som teksten. Med `marks` tæller chattens
   * afsnitsmarkører (#77) med i grænsen; `chars` er så meget af teksten, afsnittene dækker.
   */
  private async structure(
    ctx: Word.RequestContext,
    target: Word.Range,
    maxChars = MAX_CONTEXT_CHARS,
    marks = false,
  ): Promise<{ paragraphs: NonNullable<DocContext["paragraphs"]>; cut: boolean; chars: number; total: number }> {
    const paras = target.paragraphs;
    paras.load("items/text,items/style,items/styleBuiltIn,items/isListItem,items/tableNestingLevel");
    await ctx.sync();
    // Tabelceller (#24): række og kolonne for afsnit i tabeller, så agenten kan tilføje og slette rækker.
    const cells = paras.items.map((p, i) => (p.tableNestingLevel > 0 && i < MAX_TABLE_PARAGRAPHS ? p.parentTableCellOrNullObject : undefined));
    for (const c of cells) c?.load("rowIndex,cellIndex");
    if (cells.some(Boolean)) await ctx.sync();
    const out: NonNullable<DocContext["paragraphs"]> = [];
    let used = 0;
    let chars = 0;
    let table = 0;
    const cut = !paras.items.every((p, i) => {
      const inTable = p.tableNestingLevel > 0;
      // Tomme afsnit uden for tabeller vises ikke for chatten og får derfor ingen markør.
      used += p.text.length + 1 + (marks && (inTable || p.text.trim()) ? paragraphMark(i + 1).length + 1 : 0);
      if (used > maxChars) return false;
      chars += p.text.length + 1;
      // Tabeller nummereres i dokumentets rækkefølge: en ny tabel begynder efter et afsnit uden for en tabel.
      if (inTable && !(paras.items[i - 1]?.tableNestingLevel > 0)) table++;
      const c = cells[i];
      out.push({
        text: p.text,
        // Indbygget navn (fx "Heading2") er det samme på alle sprog; ellers dokumentets eget typografinavn.
        style: p.styleBuiltIn && p.styleBuiltIn !== "Other" ? p.styleBuiltIn : p.style || "Normal",
        ...(p.isListItem ? { list: true } : {}),
        ...(inTable ? { table: true } : {}),
        ...(c && !c.isNullObject ? { cell: { table, row: c.rowIndex + 1, col: c.cellIndex + 1 } } : {}),
      });
      return true;
    });
    return { paragraphs: out, cut, chars, total: paras.items.length };
  }

  /**
   * Agenten (#104): hvor mange afsnit dokumentet har, og hvilket afsnit markeringen begynder ved, så
   * modellen ved, hvad den ikke ser, og kan læse det med readParagraphs. Markeringens afsnit findes
   * ved at sammenligne teksten med dokumentets afsnit; står de samme afsnit flere steder, bruges det
   * første. Kan det ikke bestemmes, udelades det.
   */
  private async location(
    ctx: Word.RequestContext,
    whole: boolean,
    s: { paragraphs: NonNullable<DocContext["paragraphs"]>; total: number },
  ): Promise<Pick<DocContext, "docParagraphs" | "firstParagraph">> {
    if (whole) return { docParagraphs: s.total, firstParagraph: 1 };
    try {
      const all = ctx.document.body.getRange("Whole").paragraphs;
      all.load("items/text");
      await ctx.sync();
      const texts = all.items.map((p) => p.text);
      const sel = s.paragraphs.map((p) => p.text);
      if (!sel.length || texts.length > MAX_PARAGRAPHS) return {};
      for (let i = 0; i + sel.length <= texts.length; i++)
        if (sel.every((t, k) => texts[i + k] === t)) return { docParagraphs: texts.length, firstParagraph: i + 1 };
      return { docParagraphs: texts.length };
    } catch {
      return {};
    }
  }

  /**
   * Agenten læser afsnit (#104), uden at noget ændres. Er hele dokumentet konteksten, og fortsætter
   * afsnittene dem, modellen ser, bliver de en del af konteksten og kan ændres som de andre. Ellers
   * (afsnit uden for markeringen) får modellen dem som tekst med dokumentets numre, kun til orientering.
   */
  async readForAgent(reads: AgentRead[], dc: DocContext): Promise<AgentReadResult> {
    return Word.run(async (ctx) => {
      const all = (await this.structure(ctx, ctx.document.body.getRange("Whole"), Number.MAX_SAFE_INTEGER)).paragraphs;
      let context = dc;
      const parts: string[] = [];
      for (const r of reads) {
        if (r.action !== "readParagraphs") continue;
        const to = Math.min(r.to, all.length);
        if (r.from > to) {
          parts.push(`Paragraphs ${r.from}–${r.to}: the document has only ${all.length} paragraphs.`);
          continue;
        }
        const shown = context.paragraphs?.length ?? 0;
        if (context.isWholeDocument && context.paragraphs) {
          if (to <= shown) continue;
          if (r.from <= shown + 1) {
            context = { ...context, paragraphs: [...context.paragraphs, ...all.slice(shown, to)] };
            continue;
          }
        }
        parts.push(`Document paragraphs ${r.from}–${to}:\n${renderParagraphs(all.slice(r.from - 1, to), r.from, "#")}`);
      }
      return { text: parts.join("\n\n"), context };
    });
  }

  /** Kontrol efter planen (#104): markeringens eller dokumentets afsnit, som de er nu. */
  async agentReadBack(_actions: AgentAction[], dc: DocContext): Promise<AgentReadBack> {
    return this.run(async (ctx, range) => {
      const scope = dc.isWholeDocument ? ctx.document.body.getRange("Whole") : range;
      const s = await this.structure(ctx, scope, AGENT_CHECK_MAX_CHARS);
      return {
        text: renderParagraphs(s.paragraphs) + (s.cut ? "\n[… the rest is not shown]" : ""),
        scope: dc.isWholeDocument ? "the whole document as numbered paragraphs" : "the selection as numbered paragraphs",
      };
    });
  }

  private run<T>(fn: (ctx: Word.RequestContext, range: Word.Range) => Promise<T>): Promise<T> {
    const r = this.range;
    if (!r) return Word.run((ctx) => fn(ctx, ctx.document.getSelection()));
    return Word.run(r, (ctx) => fn(ctx, r));
  }

  /** Kører fn med sporede ændringer slået til og gendanner derefter brugerens indstilling. */
  private async withTracking<T>(ctx: Word.RequestContext, on: boolean, fn: () => Promise<T>): Promise<T> {
    if (!on) return fn();
    ctx.document.load("changeTrackingMode");
    await ctx.sync();
    const prev = ctx.document.changeTrackingMode;
    ctx.document.changeTrackingMode = Word.ChangeTrackingMode.trackAll;
    try {
      return await fn();
    } finally {
      ctx.document.changeTrackingMode = prev;
      await ctx.sync();
    }
  }

  async applyText(text: string, format: TextFormat, mode: ApplyMode, dc: DocContext): Promise<ApplyOutcome> {
    return this.run(async (ctx, range) => {
      if (mode === "comment") {
        range.insertComment(text);
        await ctx.sync();
        return {};
      }
      const target = mode === "insertAfter" && dc.isWholeDocument ? ctx.document.body.getRange("End") : range;
      const loc = mode === "insertAfter" ? "After" : "Replace";
      await this.withTracking(ctx, mode === "trackChanges", async () => {
        if (format === "markdown") target.insertHtml(mdToSafeHtml(text), loc as "After" | "Replace");
        else target.insertText(mode === "insertAfter" ? `\n${text}` : text, loc as "After" | "Replace");
        await ctx.sync();
      });
      return {};
    });
  }

  async applyGrammar(result: GrammarResult, mode: ApplyMode): Promise<ApplyOutcome> {
    const edits = result.edits.filter((e) => e.original && e.original !== e.replacement && e.original.length <= 255);
    if (!edits.length) return { message: "Ingen rettelser at anvende." };
    return this.run(async (ctx, range) => {
      const searches = edits.map((e) => {
        const res = range.search(escapeSearch(e.original), { matchCase: true });
        res.load("items");
        return res;
      });
      await ctx.sync();
      // Samme original kan forekomme flere gange: brug n'te forekomst for n'te rettelse.
      const seen = new Map<string, number>();
      let applied = 0;
      await this.withTracking(ctx, mode === "trackChanges" && has("1.4"), async () => {
        edits.forEach((e, i) => {
          const n = seen.get(e.original) ?? 0;
          seen.set(e.original, n + 1);
          const hit = searches[i].items[n] ?? searches[i].items[0];
          if (hit) {
            hit.insertText(e.replacement, "Replace");
            applied++;
          }
        });
        await ctx.sync();
      });
      const skipped = edits.length - applied;
      return { message: `${applied} af ${edits.length} rettelser anvendt${mode === "trackChanges" ? " som sporede ændringer" : ""}.`, warning: skipped > 0 };
    });
  }

  /**
   * Indsætter diagrammet som billede i et nyt afsnit efter markeringen (eller sidst i
   * dokumentet, hvis hele dokumentet blev brugt) – ADR-0009.
   */
  async applyDiagram(result: DiagramResult, dc: DocContext): Promise<ApplyOutcome> {
    const png = await diagramToPng(result);
    return this.insertPicture(png, dc, result.title ?? "Diagram", result.nodes.map((n) => n.label).join(" → "));
  }

  /** Indsætter den første ```mermaid- eller ```svg-blok i teksten som billede efter markeringen. */
  async applyImage(text: string, dc?: DocContext): Promise<ApplyOutcome> {
    const block = extractGraphic(text);
    if (!block) throw new Error("Svaret indeholder ikke et diagram (mermaid eller svg).");
    const png = await graphicToPng(block);
    return this.insertPicture(png, dc, "Figur", block.kind === "mermaid" ? block.code.slice(0, 500) : "");
  }

  /**
   * Fælles indsættelse af billeder: i et nyt afsnit efter markeringen (eller sidst i dokumentet, hvis
   * hele dokumentet blev brugt), i naturlig størrelse – højst A4's tekstbredde – og med alt-tekst.
   */
  private insertPicture(png: PngImage, dc: DocContext | undefined, title: string, description: string): Promise<ApplyOutcome> {
    const { width, height } = pointSize(png);
    return this.run(async (ctx, range) => {
      const para = dc?.isWholeDocument ? ctx.document.body.insertParagraph("", "End") : range.insertParagraph("", "After");
      const pic = para.insertInlinePictureFromBase64(png.base64, "Start");
      pic.width = width;
      pic.height = height;
      pic.altTextTitle = title;
      if (description) pic.altTextDescription = description;
      await ctx.sync();
      return { message: "Figuren er indsat efter markeringen." };
    });
  }
  agentTracking(): boolean {
    return has("1.4");
  }

  /** Antal markerede ord, eller null når intet er markeret (#26). */
  async selectionInfo(): Promise<SelectionInfo | null> {
    const words = wordCount(await selectedText());
    return words ? { kind: "text", words } : null;
  }

  /**
   * Markerer afsnittet eller teksten i dokumentet (#22). Ændrer intet. Har henvisningen et uddrag af
   * afsnittet (#77), findes afsnittet igen ud fra det, når nummeret ikke længere passer.
   */
  async goTo(ref: DocRef): Promise<void> {
    await Word.run(async (ctx) => {
      const scope = ctx.document.body.getRange();
      if (ref.paragraph) {
        const paras = scope.paragraphs;
        paras.load("items/text");
        await ctx.sync();
        const texts = paras.items.map((p) => p.text);
        const n = locateParagraph(texts, ref.paragraph, ref.excerpt ?? "");
        if (n) paras.items[n - 1].select();
      } else if (ref.find) {
        const hits = await this.find(ctx, scope, ref.find.slice(0, 255));
        hits[0]?.select();
      }
      await ctx.sync();
    });
  }

  /**
   * Agent-tilstand (#6, ADR-0012): udfører de bekræftede handlinger én ad gangen og bevarer
   * dokumentets formatering:
   *  - afsnit adresseres med de numre, modellen så (¶), via afsnitsobjekter hentet før første
   *    ændring – så numrene gælder, selv om tidligere handlinger har indsat eller slettet afsnit;
   *  - erstat ændrer kun de ord, der faktisk er forskellige;
   *  - ny tekst får en eksplicit typografi og arver ikke naboens formatering;
   *  - hele afsnit slettes og flyttes som afsnit (ingen tomme afsnitsmærker).
   *
   * Fortryd afviser sessionens sporede ændringer (WordApi 1.6), så resten af dokumentet ikke
   * røres; uden sporede ændringer gendannes indholdet fra et øjebliksbillede.
   */
  async applyAgent(actions: AgentAction[], dc: DocContext, opts: AgentOptions = {}): Promise<AgentOutcome> {
    // Kodetilstand (#23): et script står alene i planen og kører i sandkassen med sit eget øjebliksbillede.
    const script = actions.find((a) => a.action === "runScript");
    if (script?.action === "runScript") {
      if (!opts.scripts) throw new Error("Kodetilstanden er ikke slået til (Indstillinger → Avanceret).");
      if (actions.length > 1) throw new Error("Et script skal stå alene i planen.");
      return runWordScript(script);
    }
    return this.run(async (ctx, range) => {
      const body = ctx.document.body;
      const tracking = !!opts.trackChanges && has("1.4");
      const undoKind = tracking && has("1.6") ? "tracked" : "snapshot";
      const snapshot = undoKind === "snapshot" ? body.getOoxml() : undefined;
      const scope = dc.isWholeDocument ? body.getRange("Whole") : range;
      // Afsnittene, som modellen så dem (samme rækkefølge som DocContext.paragraphs).
      const paraList = has("1.3") ? scope.paragraphs : undefined;
      paraList?.load("items/text");
      await ctx.sync();
      const ooxml = snapshot?.value;
      const paras = paraList?.items ?? [];
      // Er dokumentet ændret siden planen? Tjekkes én gang før første handling – bagefter ændrer
      // planens egne handlinger afsnittene, og det er forventet.
      const stale = new Set<number>();
      dc.paragraphs?.forEach((seen, i) => {
        if (paras[i]?.text.trim() !== seen.text.trim()) stale.add(i + 1);
      });
      const gone = new Set<number>();
      const results: AgentStepResult[] = [];
      const commentIds: string[] = [];
      const started = Date.now();
      await this.withTracking(ctx, tracking, async () => {
        for (const a of actions) {
          try {
            results.push(await this.agentStep(ctx, scope, dc, { paras, stale, gone }, a, commentIds));
          } catch (err) {
            results.push({ ok: false, error: "failed", detail: (err as Error).message });
          }
        }
      });
      const ended = Date.now();

      const undo = () =>
        Word.run(async (c) => {
          // Agentens kommentarer fjernes i begge tilfælde (de er ikke sporede ændringer).
          if (commentIds.length && has("1.4")) {
            const comments = c.document.body.getComments();
            comments.load("items/id");
            await c.sync();
            for (const cm of comments.items) if (commentIds.includes(cm.id)) cm.delete();
          }
          if (undoKind === "tracked") {
            // Kun ændringer lavet under sessionen (±2 s) – brugerens egne sporede ændringer røres ikke.
            const changes = c.document.body.getTrackedChanges();
            changes.load("items/date");
            await c.sync();
            for (const ch of changes.items) {
              const t = new Date(ch.date).getTime();
              if (t >= started - 2_000 && t <= ended + 2_000) ch.reject();
            }
          } else if (ooxml) {
            c.document.body.insertOoxml(ooxml, "Replace");
          }
          await c.sync();
        });
      return { results, undo, undoKind };
    });
  }

  private async find(ctx: Word.RequestContext, scope: Word.Range, text: string): Promise<Word.Range[]> {
    const res = scope.search(escapeSearch(text), { matchCase: true });
    res.load("items");
    await ctx.sync();
    return res.items;
  }

  /**
   * Afsnit ¶n, som modellen så det – eller en fejl, hvis dokumentet var ændret, før agenten gik i
   * gang, eller afsnittet er slettet af en tidligere handling i planen.
   */
  private paragraph(dc: DocContext, s: Session, n: number | undefined): Word.Paragraph | AgentStepResult {
    if (!has("1.3") || !dc.paragraphs) return { ok: false, error: "no-structure" };
    const p = n !== undefined ? s.paras[n - 1] : undefined;
    if (!p || n === undefined || s.stale.has(n)) return { ok: false, error: "changed" };
    if (s.gone.has(n)) return { ok: false, error: "failed", detail: `¶${n} er slettet af en tidligere handling` };
    return p;
  }

  /**
   * Giver et nyt afsnit en eksplicit typografi og fjerner formatering, det har arvet fra naboen
   * (Word kopierer naboafsnittets egenskaber ved indsættelse), og sætter derefter fed, kursiv og links.
   */
  private async formatNew(ctx: Word.RequestContext, p: Word.Paragraph, block: { style: WordStyle; inline: InlineText }): Promise<void> {
    if (!has("1.3")) return;
    p.styleBuiltIn = STYLE[block.style] as Word.BuiltInStyleName;
    // Brødtekst og lister: nulstil arvet fed/kursiv/understregning (overskrifter og citater får deres fra typografien).
    if (block.style === "normal" || block.style === "bullet" || block.style === "numbered")
      p.getRange("Whole").font.set({ bold: false, italic: false, underline: "None", strikeThrough: false });
    p.load("isListItem");
    await ctx.sync();
    if (p.isListItem && block.style !== "bullet" && block.style !== "numbered") p.detachFromList();
    const { text, spans } = block.inline;
    for (const span of spans) {
      const seg = text.slice(span.start, span.end);
      if (!seg.trim() || seg.length > 255) continue;
      const hits = p.search(escapeSearch(seg), { matchCase: true });
      hits.load("items");
      await ctx.sync();
      const r = hits.items[occurrences(text.slice(0, span.start), seg)] ?? hits.items[0];
      if (!r) continue;
      if (span.bold) r.font.bold = true;
      if (span.italic) r.font.italic = true;
      if (span.link) r.hyperlink = span.link;
    }
    await ctx.sync();
  }

  private async agentStep(
    ctx: Word.RequestContext,
    scope: Word.Range,
    dc: DocContext,
    session: Session,
    a: AgentAction,
    commentIds: string[],
  ): Promise<AgentStepResult> {
    switch (a.action) {
      case "replace": {
        const hits = await this.find(ctx, scope, a.find);
        if (!hits.length) return { ok: false, error: "not-found" };
        const targets = a.all ? hits : hits.slice(0, 1);
        // Kun den del, der faktisk ændres, erstattes – formatering før og efter bevares.
        const { before, oldCore, newCore } = minimalEdit(a.find, a.replace);
        if (!oldCore) return { ok: true, count: 0 };
        for (const h of targets) {
          let target: Word.Range = h;
          if (oldCore !== a.find && oldCore.length <= 255) {
            const sub = h.search(escapeSearch(oldCore), { matchCase: true });
            sub.load("items");
            await ctx.sync();
            target = sub.items[occurrences(before, oldCore)] ?? sub.items[0] ?? h;
          }
          const replacement = target === h ? a.replace : newCore;
          if (replacement) target.insertText(replacement, "Replace");
          else target.delete();
        }
        await ctx.sync();
        return { ok: true, count: targets.length };
      }
      case "delete": {
        if (a.paragraph !== undefined) {
          const p = this.paragraph(dc, session, a.paragraph);
          if (!("delete" in p)) return p;
          p.delete();
          session.gone.add(a.paragraph);
          await ctx.sync();
          return { ok: true, count: 1 };
        }
        const [hit] = await this.find(ctx, scope, a.find ?? "");
        if (!hit) return { ok: false, error: "not-found" };
        // Er det hele afsnittets tekst, slettes afsnittet – ellers bliver et tomt afsnit (eller punkt) stående.
        if (has("1.3")) {
          const para = hit.paragraphs.getFirst();
          para.load("text");
          await ctx.sync();
          if (para.text.trim() === (a.find ?? "").trim()) {
            para.delete();
            await ctx.sync();
            return { ok: true, count: 1 };
          }
        }
        hit.delete();
        await ctx.sync();
        return { ok: true, count: 1 };
      }
      case "comment": {
        const [hit] = await this.find(ctx, scope, a.find);
        if (!hit) return { ok: false, error: "not-found" };
        const c = hit.insertComment(a.text);
        c.load("id");
        await ctx.sync();
        commentIds.push(c.id);
        return { ok: true, count: 1 };
      }
      case "setStyle": {
        const p = this.paragraph(dc, session, a.paragraph);
        if (!("delete" in p)) return p;
        p.styleBuiltIn = STYLE[a.style] as Word.BuiltInStyleName;
        p.load("isListItem");
        await ctx.sync();
        if (p.isListItem && a.style !== "bullet" && a.style !== "numbered") {
          p.detachFromList();
          await ctx.sync();
        }
        return { ok: true, count: 1 };
      }
      case "insert": {
        const blocks = parseBlocks(a.text, a.style ?? "normal");
        if (!blocks.length) return { ok: false, error: "failed", detail: "Ingen tekst" };
        let anchor: Word.Paragraph | undefined;
        if (a.position === "before" || a.position === "after") {
          const p = this.paragraph(dc, session, a.paragraph);
          if (!("delete" in p)) return p;
          anchor = p;
        }
        let prev: Word.Paragraph | undefined;
        for (const b of blocks) {
          let p: Word.Paragraph;
          if (prev) p = prev.insertParagraph(b.inline.text, "After");
          else if (anchor) p = anchor.insertParagraph(b.inline.text, a.position === "before" ? "Before" : "After");
          else if (dc.isWholeDocument || !session.paras.length) p = ctx.document.body.insertParagraph(b.inline.text, a.position === "start" ? "Start" : "End");
          else
            p =
              a.position === "start"
                ? session.paras[0].insertParagraph(b.inline.text, "Before")
                : session.paras[session.paras.length - 1].insertParagraph(b.inline.text, "After");
          await this.formatNew(ctx, p, b);
          prev = p;
        }
        return { ok: true, count: blocks.length };
      }
      case "move": {
        const src = this.paragraph(dc, session, a.paragraph);
        if (!("delete" in src)) return src;
        const dst = this.paragraph(dc, session, a.to);
        if (!("delete" in dst)) return dst;
        // Hele afsnittet (inkl. afsnitsmærket) flyttes som OOXML, så typografi, lister og
        // inline-formatering følger med. Originalen slettes først, når indsættelsen er gået igennem.
        const xml = src.getRange("Whole").getOoxml();
        await ctx.sync();
        dst.getRange("Whole").insertOoxml(xml.value, a.position === "before" ? "Before" : "After");
        await ctx.sync();
        src.delete();
        await ctx.sync();
        session.gone.add(a.paragraph);
        return { ok: true, count: 1 };
      }
      case "insertTable": {
        if (!has("1.3")) return { ok: false, error: "no-structure" };
        const cols = Math.max(...a.rows.map((r) => r.length));
        const values = a.rows.map((r) => [...r, ...Array(cols - r.length).fill("")]);
        // Den nye tabel får samme typografi som dokumentets første tabel, så den ligner resten.
        const existing = ctx.document.body.tables;
        existing.load("items/style");
        await ctx.sync();
        const style = existing.items[0]?.style;
        let table: Word.Table;
        if (a.position === "before" || a.position === "after") {
          const p = this.paragraph(dc, session, a.paragraph);
          if (!("delete" in p)) return p;
          table = p.insertTable(values.length, cols, a.position === "before" ? "Before" : "After", values);
        } else if (dc.isWholeDocument || !session.paras.length)
          table = ctx.document.body.insertTable(values.length, cols, a.position === "start" ? "Start" : "End", values);
        else
          table =
            a.position === "start"
              ? session.paras[0].insertTable(values.length, cols, "Before", values)
              : session.paras[session.paras.length - 1].insertTable(values.length, cols, "After", values);
        table.headerRowCount = 1;
        if (style) table.style = style;
        else table.styleBuiltIn = DEFAULT_TABLE_STYLE as Word.BuiltInStyleName;
        await ctx.sync();
        return { ok: true, count: values.length };
      }
      case "addTableRow":
      case "deleteTableRow": {
        if (!has("1.3")) return { ok: false, error: "no-structure" };
        const p = this.paragraph(dc, session, a.paragraph);
        if (!("delete" in p)) return p;
        const cell = p.parentTableCellOrNullObject;
        cell.load("isNullObject");
        await ctx.sync();
        if (cell.isNullObject) return { ok: false, error: "failed", detail: `¶${a.paragraph} står ikke i en tabel` };
        const row = cell.parentRow;
        if (a.action === "deleteTableRow") {
          row.delete();
          await ctx.sync();
          // Alle afsnit i rækken er væk; senere handlinger på dem skal afvises.
          const at = dc.paragraphs?.[a.paragraph - 1]?.cell;
          dc.paragraphs?.forEach((x, i) => {
            if (at ? x.cell?.table === at.table && x.cell.row === at.row : i === a.paragraph - 1) session.gone.add(i + 1);
          });
          return { ok: true, count: 1 };
        }
        row.load("cellCount");
        await ctx.sync();
        // Præcis én værdi pr. celle i rækken: manglende celler bliver tomme.
        const values = Array.from({ length: row.cellCount }, (_, i) => a.values[i] ?? "");
        row.insertRows(a.position === "before" ? "Before" : "After", 1, [values]);
        await ctx.sync();
        return { ok: true, count: 1 };
      }
      default:
        return { ok: false, error: "failed", detail: `${a.action} findes ikke i Word` };
    }
  }
}
