import type {
  AgentAction,
  AgentRead,
  ApplyMode,
  DesignPlan,
  DiagramResult,
  DocContext,
  ExportSheetRequest,
  FormulaResult,
  GrammarResult,
  HostKind,
  SlidesResult,
  TraceKind,
} from "@miai/shared";
import type { DocRef } from "../refs";

export type TextFormat = "plain" | "markdown" | "tsv";

export interface ApplyOutcome {
  /** Kald for at fortryde (bruges hvor Office ikke selv kan fortryde add-in-ændringer, fx Excel). */
  undo?: () => Promise<void>;
  /** Besked til brugeren, fx "3 af 4 rettelser anvendt" eller en formelfejl. */
  message?: string;
  warning?: boolean;
}

/** Udfaldet af én agent-handling (#6). */
export interface AgentStepResult {
  ok: boolean;
  /** Antal steder, handlingen ramte (fx forekomster erstattet eller celler skrevet). */
  count?: number;
  /** Hvorfor handlingen ikke blev udført – oversættes i UI'et. */
  error?: "not-found" | "anchor-missing" | "other-sheet" | "formula-error" | "changed" | "no-structure" | "failed";
  /** Teknisk detalje, fx Office' fejlbesked eller Excels fejlværdi (#VALUE!). */
  detail?: string;
}

export interface AgentOutcome extends ApplyOutcome {
  /** Ét resultat pr. udført handling, i samme rækkefølge. */
  results: AgentStepResult[];
  /** Fortryder hele agent-sessionen. */
  undo: () => Promise<void>;
  /**
   * Hvordan fortryd virker: tracked = afviser sessionens sporede ændringer (resten af dokumentet
   * røres ikke); snapshot = gendanner dokumentets indhold fra før sessionen; cells = Excel-celler.
   */
  undoKind: "tracked" | "snapshot" | "cells" | "slides" | "text" | "script";
  /** Kodetilstand: scriptet fejlede (og er rullet tilbage) – fejlen og koden kan sendes til modellen. */
  retry?: { error: string; code: string };
  /**
   * Excel (#75): de ændrede celler er markeret med en fyldfarve. Kaldet fjerner markeringen og giver
   * cellerne deres fyld tilbage. Fortryd fjerner den også.
   */
  unmark?: () => Promise<void>;
  /** Excel (#75): udførelsen er ét trin i Excels egen fortryd (ExcelApi 1.20), så ét Ctrl+Z fjerner det hele. */
  nativeUndo?: boolean;
}

/** Excel (#75): hvor meget eksisterende indhold en handling vil overskrive. */
export interface Overwrite {
  /** Ikke-tomme celler, der får nyt indhold eller ryddes. */
  cells: number;
  /** Heraf celler med en formel. */
  formulas: number;
}

/** Udfyld efter eksempel (#103): den brugte del af markeringen, læst én gang før kørslen. */
export interface FillSource {
  sheet: string;
  /** Området uden arknavn, fx "A1:C501". */
  address: string;
  /** Første rækkes nummer i arket (1 = række 1) og første kolonnes index (0 = A). */
  row0: number;
  col0: number;
  values: unknown[][];
  /** Markeringen var større end det, der blev læst. */
  truncated?: boolean;
}

export interface FillOutcome {
  /** Celler, der fik en værdi. */
  written: number;
  /** Rækker, der ikke blev skrevet, fordi arket er ændret, siden markeringen blev læst. */
  changed: number;
  /** Tømmer de udfyldte celler igen og fjerner markeringen. */
  undo: () => Promise<void>;
  /** Fjerner markeringen af de udfyldte celler. */
  unmark?: () => Promise<void>;
  /** Skrivningen er ét trin i Excels egen fortryd (ExcelApi 1.20). */
  nativeUndo: boolean;
}

export interface DesignOutcome {
  /** Antal indsatte slides. */
  inserted: number;
  /** Antal fjernede (gamle) slides. */
  removed: number;
  /** Sat, hvis de gamle slides ikke kunne fjernes (fx ældre PowerPoint). */
  keptOld?: boolean;
  undo: () => Promise<void>;
}

export interface AgentOptions {
  /** Word: udfør som sporede ændringer, så de også kan gennemgås i Word. */
  trackChanges?: boolean;
  /** Excel: kodetilstanden er slået til og tilladt af politikken (ADR-0017). */
  scripts?: boolean;
  /** Excel: eksport af et ark som .xlsx (tillæg ADR-0012); leveres kun med bridge. Svarer med filens sti. */
  exportSheet?: (data: ExportSheetRequest) => Promise<string>;
  /**
   * Excel (#75): kaldes, når markeringen af de ændrede celler er fjernet – af `unmark`, af fortryd
   * eller fordi en ny udførelse har fjernet den – så knappen til at fjerne den kan skjules.
   */
  onUnmarked?: () => void;
}

export interface ContextOptions {
  /** Brug hele dokumentet, hvis intet er markeret. */
  wholeDocumentFallback: boolean;
  /**
   * Excel: hvor meget af arket modellen skal se ud over markeringen.
   * "headers" (standard) = overskrifter og første rækker – billigt.
   * "stats" = kolonnestatistik over hele used range (op til 5.000 rækker) – kun når opgaven bruger den.
   */
  overview?: "headers" | "stats";
  /** Word: medtag afsnittene med typografi, liste og tabel (agent-tilstand, kræver WordApi 1.3). */
  structure?: boolean;
  /**
   * Word: medtag afsnittene, når hele dokumentet er konteksten, så chatten kan henvise til dem med
   * en markør (#77, kræver WordApi 1.3). Markørerne tæller med i tegngrænsen.
   */
  numbered?: boolean;
  /** Maks. antal tegn tekst (standard MAX_CONTEXT_CHARS; opgaver med map-reduce får mere). */
  maxChars?: number;
  /**
   * Excel (#76): spor den markerede formels præcedenter og læg dem i `DocContext.trace`.
   * "explain" = kun de nærmeste celler (Forklar formel); "error" = hele kæden (Find fejlkilden).
   * Uden ExcelApi 1.12, eller hvis sporingen fejler, udelades `trace`.
   */
  trace?: "explain" | "error";
}

export interface HostAdapter {
  readonly host: HostKind;
  /** Hvilke indsætningsmåder host'en understøtter. */
  supports(mode: ApplyMode): boolean;
  getContext(opts: ContextOptions): Promise<DocContext>;
  applyText(text: string, format: TextFormat, mode: ApplyMode, ctx: DocContext): Promise<ApplyOutcome>;
  applyGrammar?(result: GrammarResult, mode: ApplyMode, ctx: DocContext): Promise<ApplyOutcome>;
  applySlides?(result: SlidesResult): Promise<ApplyOutcome>;
  applyFormula?(result: FormulaResult, ctx: DocContext): Promise<ApplyOutcome>;
  /** Indsætter diagrammet visuelt (billede i Word, native shapes i PowerPoint). */
  applyDiagram?(result: DiagramResult, ctx: DocContext): Promise<ApplyOutcome>;
  /** Indsætter den første ```mermaid- eller ```svg-blok i teksten som billede. Kaster, hvis ingen blok findes. */
  applyImage?(text: string, ctx?: DocContext): Promise<ApplyOutcome>;
  /** Agent-tilstand (#6): udfører de bekræftede handlinger og returnerer fortryd for hele sessionen. */
  applyAgent?(actions: AgentAction[], ctx: DocContext, opts?: AgentOptions): Promise<AgentOutcome>;
  /**
   * Agent i flere trin (#20): læser det, agenten har bedt om (fx celler på et andet ark), uden at
   * ændre noget. Returnerer tekst til modellen. Kun værter, hvor agenten ikke ser hele dokumentet.
   * Word og PowerPoint (#104) kan også give en udvidet kontekst: afsnit, der fortsætter det viste
   * dokument, og slides med hele deres tekst bliver en del af det, planen kan ændre.
   */
  readForAgent?(reads: AgentRead[], ctx: DocContext): Promise<string | AgentReadResult>;
  /**
   * Kontrol efter planen (#104): det, handlingerne har ændret, som det ser ud nu – afsnittene, slides
   * eller cellerne – som tekst til modellen. Ændrer intet. Tom tekst = intet at kontrollere (fx kun
   * formatering i Excel).
   */
  agentReadBack?(actions: AgentAction[], ctx: DocContext): Promise<AgentReadBack>;
  /**
   * Formelsporing (#76): de retninger, værten kan spore fra en celle – præcedenter (ExcelApi 1.12)
   * og afhængige (1.13). Tom liste eller ingen metode = værten kan ikke spore.
   */
  traces?(): TraceKind[];
  /**
   * Advarsel før overskrivning (#75): læser, hvor mange celler med indhold (og heraf formler) hver
   * handling vil overskrive i dokumentet, som det er nu. Ændrer intet. Ét svar pr. handling, i samme
   * rækkefølge; undefined for handlinger, der ikke overskriver noget.
   */
  overwrites?(actions: AgentAction[], ctx: DocContext): Promise<(Overwrite | undefined)[]>;
  /**
   * Excel (#80): laver en dropdown med modellerne i den markerede celle, så =MIAI.ASK() kan pege på
   * den som model. Listen kommer fra =MIAI.MODELS() på et skjult hjælpeark. Returnerer cellens adresse.
   */
  insertModelPicker?(model: string): Promise<string>;
  /**
   * Udfyld efter eksempel (#103): læser den brugte del af markeringen, højst `maxRows` rækker.
   * null = markeringen er tom. Ændrer intet.
   */
  readFillSource?(maxRows: number): Promise<FillSource | null>;
  /**
   * Udfyld efter eksempel (#103): skriver værdierne i målkolonnen som ét fortryd-trin og markerer
   * cellerne. En række skrives kun, hvis den står, som da markeringen blev læst (målcellen er stadig
   * tom, og de andre celler er uændrede) – ellers tælles den som ændret og springes over.
   */
  applyFill?(source: FillSource, target: number, cells: { row: number; value: string | number }[], opts?: { onUnmarked?: () => void }): Promise<FillOutcome>;
  /**
   * Hvad er markeret lige nu (#26)? Vises ved chattens skrivefelt, så brugeren ved, hvad modellen får
   * at se. null = intet markeret (så bruges hele dokumentet).
   */
  selectionInfo?(): Promise<SelectionInfo | null>;
  /** Viser et sted i dokumentet (#22): markerer cellerne, afsnittet eller teksten, eller går til sliden. Ændrer intet. */
  goTo?(ref: DocRef, ctx?: DocContext): Promise<void>;
  /**
   * PowerPoint (ADR-0014): sætter designets master og slides ind. replace = fjern de nuværende
   * slides bagefter (kræver PowerPointApi 1.8, så det kan fortrydes).
   */
  applyDesign?(plan: DesignPlan, opts: { replace: boolean; lang: "da" | "en" }): Promise<DesignOutcome>;
  /**
   * Word (#105): alle dokumentets afsnit med typografi og tabel, uden tegngrænse, så chatten kan søge
   * i et dokument, der er for langt til at sendes helt. Ændrer intet. undefined = kan ikke læses.
   */
  documentParagraphs?(): Promise<DocContext["paragraphs"] | undefined>;
  /** Kan agentens ændringer udføres som sporede ændringer? */
  agentTracking?(): boolean;
}

/** Det, en læsning gav (#104): tekst til modellen og evt. en kontekst med mere af dokumentet. */
export interface AgentReadResult {
  text: string;
  context?: DocContext;
}

/** Det, der er læst tilbage efter planen (#104): teksten og en kort beskrivelse af, hvad den dækker. */
export interface AgentReadBack {
  text: string;
  scope: string;
}

/** Ca. 6-8k tokens. Større dokumenter afkortes – i Word-chatten sendes i stedet de dele, en søgning finder (#105). */
export const MAX_CONTEXT_CHARS = 24_000;

/** Opgaver, der deler lange tekster op (map-reduce), kan få så meget (≈ 60 sider; DocContext' grænse). */
export const MAX_CHUNKED_CHARS = 200_000;

/** Afkorter teksten og fortæller, om det skete, så UI'et kan vise det (#3). */
export function truncate(text: string, maxChars = MAX_CONTEXT_CHARS): { text: string; truncated?: true; originalChars?: number } {
  if (text.length <= maxChars) return { text };
  return { text: `${text.slice(0, maxChars)}\n[… afkortet]`, truncated: true, originalChars: text.length };
}

/** Den aktuelle markering: et celleområde (Excel) eller tekst af en vis længde (Word, PowerPoint). */
export type SelectionInfo = { kind: "range"; address: string } | { kind: "text"; words: number };
