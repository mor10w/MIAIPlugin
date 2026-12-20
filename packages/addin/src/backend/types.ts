import type {
  AuditEntry,
  Endpoint,
  ExportSheetRequest,
  HealthInfo,
  KnowledgeStatus,
  ModelDetails,
  ProbeResult,
  ModelInfo,
  ModelSpeed,
  Policy,
  Settings,
  SettingsView,
  SystemInfo,
  TaskEvent,
  TaskRequest,
  TaskView,
  UserTaskFile,
  WarmResult,
} from "@miai/shared";

/**
 * Hvordan add-in'et når modellen (ADR-0007):
 *  - direct: add-in'et kalder selv endpointens OpenAI-API (standard for privat/SMB)
 *  - bridge: via den lokale MIAI Bridge (valgfri; offline, låst politik, audit-log)
 */
export type BackendMode = "direct" | "bridge";

/** Brugerdefineret opgave (F14) og dens oprindelse. */
export interface UserTaskInfo {
  spec: UserTaskFile;
  /** user = brugers mappe (redigerbar); machine = organisationen (read-only). */
  source: "user" | "machine";
}

/** Lokal RAG (F15) – kun bridgen kan læse brugerens mapper. */
export interface KnowledgeApi {
  status(): Promise<KnowledgeStatus>;
  reindex(): Promise<KnowledgeStatus>;
  /** Hele uddraget bag en kildehenvisning. */
  chunk(id: number): Promise<{ title: string; path: string; text: string }>;
  /** Åbner kildefilen i dens standardprogram på maskinen. */
  open(chunkId: number): Promise<void>;
}

export interface Backend {
  readonly mode: BackendMode;
  health(): Promise<HealthInfo>;
  models(endpointId?: string): Promise<ModelInfo[]>;
  settings(): Promise<SettingsView>;
  saveSettings(settings: Settings, policy?: Policy): Promise<void>;
  /** Det samlede opgavekatalog (indbygget + brugerdefineret); UI'et filtrerer på host. */
  tasks(): Promise<TaskView[]>;
  userTasks(): Promise<UserTaskInfo[]>;
  saveUserTask(spec: UserTaskFile): Promise<void>;
  deleteUserTask(id: string): Promise<void>;
  /** Tester en (evt. ikke gemt) endpoint: svarer den, og hvilke modeller har den? (#4) */
  probe(endpoint: Endpoint): Promise<ProbeResult>;
  /** Kontekst og kapabiliteter for en model på en (evt. ikke gemt) endpoint (#73). */
  modelDetails(endpoint: Endpoint, model: string): Promise<ModelDetails>;
  /** Modellernes målte hastighed (#100): tokens pr. sekund og tid til første tegn pr. adresse og model. */
  speeds(): Promise<ModelSpeed[]>;
  /** Sletter alle hastighedsmålinger. */
  resetSpeeds(): Promise<void>;
  /** Maskinens hukommelse og arkitektur (#100). Kun i bridge-tilstand: browseren kan ikke læse dem pålideligt. */
  system?(): Promise<SystemInfo>;
  /**
   * Forvarmning (#102): indlæser standardmodellen i baggrunden, hvis indstillingerne og politikken
   * tillader det. Kaster ikke, når modellen ikke kan indlæses – svaret siger, hvad der skete.
   */
  warm(): Promise<WarmResult>;
  /** Seneste audit-logposter (kun metadata). */
  audit(): Promise<AuditEntry[]>;
  /** Kører en opgave; kalder onEvent for hver hændelse. Kaster kun ved transportfejl. */
  runTask(id: string, req: TaskRequest, onEvent: (e: TaskEvent) => void, signal: AbortSignal): Promise<void>;
  /**
   * Embeddings med vidensindeksets model på den aktive endpoint (#105), til søgningen i et langt
   * Word-dokument. Kun i bridge-tilstand; i direkte tilstand søges der på nøgleord.
   */
  embed?(texts: string[], kind: "query" | "document", signal?: AbortSignal): Promise<number[][]>;
  /** Søgning i egne mapper (F15). Kun i bridge-tilstand. */
  readonly knowledge?: KnowledgeApi;
  /** Gemmer et Excel-ark som .xlsx-fil (tillæg ADR-0012) og svarer med filens sti. Kun i bridge-tilstand. */
  exportSheet?(data: ExportSheetRequest): Promise<{ ok: true; path: string }>;
  /** Tekst fra en PDF- eller Office-fil, brugeren vedhæfter i chatten (#27). Kun i bridge-tilstand. */
  extractFile?(file: File): Promise<string>;
}
