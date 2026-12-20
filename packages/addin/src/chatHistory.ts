import { clearChat, loadChat, saveChat, storedKeys, type StoredMessage } from "./chatStore";

/**
 * Chathistorikken pr. dokument (#106) i IndexedDB: plads til lange samtaler, resuméet af de ældste
 * beskeder og de afsnit, et svar henviste til (#77). Nogle Mac-udgaver af Office rydder
 * localStorage; IndexedDB er mere holdbart. Uden IndexedDB (eller hvis det fejler) bruges
 * localStorage som før (#26) med dets lofter, og uden resumé og afsnit.
 *
 * Alt bliver på maskinen: intet sendes nogen steder hen.
 */

/** Resuméet af de ældste beskeder: `covers` = så mange af de første beskeder, resuméet dækker. */
export interface ChatSummary {
  text: string;
  covers: number;
}

export interface ChatRecord {
  /** documentKey(dokumentets adresse). */
  key: string;
  /** Filnavnet (uden sti), så samtalen kan fortsættes i en kopi eller en omdøbt fil. */
  name?: string;
  /** Senest gemt (ms siden 1970). */
  updated: number;
  messages: StoredMessage[];
  summary?: ChatSummary;
}

/** Til listen "Fortsæt en tidligere samtale". */
export type ChatListing = Pick<ChatRecord, "key" | "name" | "updated"> & { count: number };

export interface ChatHistory {
  readonly kind: "indexeddb" | "localStorage";
  load(key: string): Promise<ChatRecord | undefined>;
  save(record: Omit<ChatRecord, "updated">): Promise<void>;
  remove(key: string): Promise<void>;
  /** Sletter historikken for alle dokumenter. */
  clearAll(): Promise<void>;
  /** De senest brugte samtaler med navn, nyeste først. */
  recent(limit: number): Promise<ChatListing[]>;
}

const DB = "miai-chat";
const STORE = "chats";
/** IndexedDB kan rumme langt mere end localStorage: så mange beskeder pr. dokument og dokumenter. */
export const MAX_DB_MESSAGES = 400;
export const MAX_DB_DOCUMENTS = 100;
/** Afsnittene gemmes kun med så mange af de nyeste svar (de fylder som dokumentets tekst). */
export const MAX_DB_PARAGRAPH_ANSWERS = 20;

/** Tidsstempel, der altid stiger – også for to gem i samme millisekund – så "senest brugt" er entydig. */
let lastStamp = 0;
const stamp = () => (lastStamp = Math.max(Date.now(), lastStamp + 1));

const req = <T>(r: IDBRequest<T>) =>
  new Promise<T>((ok, fail) => {
    r.onsuccess = () => ok(r.result);
    r.onerror = () => fail(r.error);
  });
const done = (tx: IDBTransaction) =>
  new Promise<void>((ok, fail) => {
    tx.oncomplete = () => ok();
    tx.onerror = () => fail(tx.error);
    tx.onabort = () => fail(tx.error);
  });

/** Holder posten inden for lofterne: de nyeste beskeder, resuméet flyttet med, afsnit kun på de nyeste svar. */
export function trimRecord<R extends Omit<ChatRecord, "updated">>(record: R, maxMessages = MAX_DB_MESSAGES): R {
  const drop = Math.max(0, record.messages.length - maxMessages);
  let answers = 0;
  const messages = record.messages
    .slice(drop)
    .reverse()
    .map((m) => {
      if (!m.paragraphs) return m;
      if (++answers <= MAX_DB_PARAGRAPH_ANSWERS) return m;
      const { paragraphs: _p, ...rest } = m;
      return rest;
    })
    .reverse();
  const covers = record.summary ? Math.max(0, record.summary.covers - drop) : 0;
  const summary = record.summary && covers > 0 ? { ...record.summary, covers: Math.min(covers, messages.length) } : undefined;
  const { summary: _s, ...rest } = record;
  return { ...rest, messages, ...(summary ? { summary } : {}) } as R;
}

class IdbHistory implements ChatHistory {
  readonly kind = "indexeddb" as const;
  constructor(
    private db: IDBDatabase,
    private fallback: ChatHistory,
  ) {}

  private store(mode: IDBTransactionMode) {
    const tx = this.db.transaction(STORE, mode);
    return { tx, store: tx.objectStore(STORE) };
  }

  async load(key: string) {
    try {
      return (await req(this.store("readonly").store.get(key))) as ChatRecord | undefined;
    } catch {
      return this.fallback.load(key);
    }
  }

  async save(record: Omit<ChatRecord, "updated">) {
    try {
      if (!record.messages.length) return await this.remove(record.key);
      const { tx, store } = this.store("readwrite");
      store.put({ ...trimRecord(record), updated: stamp() });
      // De ældste dokumenter ryger ud, når der er for mange.
      const all = (await req(store.index("updated").getAllKeys())) as string[];
      for (const old of all.slice(0, Math.max(0, all.length - MAX_DB_DOCUMENTS))) if (old !== record.key) store.delete(old);
      await done(tx);
    } catch {
      // Fuldt eller spærret lager: prøv localStorage, så samtalen i det mindste huskes der.
      await this.fallback.save(record);
    }
  }

  async remove(key: string) {
    // Også i localStorage: en samtale kan være gemt dér, mens IndexedDB fejlede.
    await this.fallback.remove(key);
    const { tx, store } = this.store("readwrite");
    store.delete(key);
    await done(tx);
  }

  async clearAll() {
    await this.fallback.clearAll();
    const { tx, store } = this.store("readwrite");
    store.clear();
    await done(tx);
  }

  async recent(limit: number) {
    try {
      const all = (await req(this.store("readonly").store.getAll())) as ChatRecord[];
      return all
        .filter((r) => r.name && r.messages.length)
        .sort((a, b) => b.updated - a.updated)
        .slice(0, limit)
        .map((r) => ({ key: r.key, name: r.name, updated: r.updated, count: r.messages.length }));
    } catch {
      return [];
    }
  }
}

/** localStorage (#26): som før – højst 40 beskeder pr. dokument, uden resumé, afsnit og navn. */
export class LocalHistory implements ChatHistory {
  readonly kind = "localStorage" as const;
  constructor(private store: Pick<Storage, "getItem" | "setItem" | "removeItem"> | undefined = safeLocalStorage()) {}
  async load(key: string) {
    if (!this.store) return undefined;
    const messages = loadChat(key, this.store);
    return messages.length ? { key, updated: 0, messages } : undefined;
  }
  async save(record: Omit<ChatRecord, "updated">) {
    if (!this.store) return;
    saveChat(
      record.key,
      record.messages.map(({ paragraphs: _p, ...m }) => m),
      this.store,
    );
  }
  async remove(key: string) {
    if (this.store) clearChat(key, this.store);
  }
  async clearAll() {
    if (this.store) for (const key of storedKeys(this.store)) clearChat(key, this.store);
  }
  async recent() {
    return [];
  }
}

function safeLocalStorage() {
  try {
    return typeof localStorage === "undefined" ? undefined : localStorage;
  } catch {
    return undefined;
  }
}

/**
 * Flytter samtaler fra localStorage (#26) til IndexedDB. En samtale, der allerede findes i
 * IndexedDB, overskrives ikke. localStorage ryddes først, når alt er skrevet.
 */
async function migrate(db: IDBDatabase, local: Pick<Storage, "getItem" | "setItem" | "removeItem">): Promise<void> {
  const keys = storedKeys(local);
  if (!keys.length) return;
  const tx = db.transaction(STORE, "readwrite");
  const store = tx.objectStore(STORE);
  const now = Date.now();
  for (const [i, key] of keys.entries()) {
    const messages = loadChat(key, local);
    if (!messages.length) continue;
    const exists = await req(store.getKey(key));
    // Indekset står nyeste først: rækkefølgen bevares med faldende tidsstempler.
    if (exists === undefined) store.put({ key, updated: now - i, messages } satisfies ChatRecord);
  }
  await done(tx);
  for (const key of keys) clearChat(key, local);
}

let opened: Promise<ChatHistory> | undefined;

/** Historikken for panelet (åbnes én gang): IndexedDB med migrering fra localStorage, ellers localStorage. */
export function openChatHistory(): Promise<ChatHistory> {
  opened ??= createChatHistory(typeof indexedDB === "undefined" ? undefined : indexedDB, safeLocalStorage());
  return opened;
}

/**
 * Åbner historikken i `factory` og flytter samtaler fra `local` dertil. Mangler IndexedDB, eller
 * fejler det, bruges `local` som før.
 */
export async function createChatHistory(
  factory: IDBFactory | undefined,
  local: Pick<Storage, "getItem" | "setItem" | "removeItem"> | undefined,
): Promise<ChatHistory> {
  const fallback = new LocalHistory(local);
  if (!factory) return fallback;
  try {
    const open = factory.open(DB, 1);
    open.onupgradeneeded = () => {
      const store = open.result.createObjectStore(STORE, { keyPath: "key" });
      store.createIndex("updated", "updated");
    };
    let timer: ReturnType<typeof setTimeout> | undefined;
    const db = await Promise.race([
      req(open),
      // WKWebView kan hænge ved åbning: så bruges localStorage.
      new Promise<never>((_, fail) => (timer = setTimeout(() => fail(new Error("timeout")), 3_000))),
    ]).finally(() => clearTimeout(timer));
    // En database uden lageret (fx oprettet af en ældre eller anden kode) bruges ikke.
    if (!db.objectStoreNames.contains(STORE)) {
      db.close();
      return fallback;
    }
    if (local) await migrate(db, local).catch(() => {});
    return new IdbHistory(db, fallback);
  } catch {
    return fallback;
  }
}

/** Filnavnet i en adresse eller sti (uden mappe), eller undefined. */
export function fileName(url: string | null | undefined): string | undefined {
  if (!url) return undefined;
  const raw = url.split(/[?#]/)[0].split(/[\\/]/).pop() ?? "";
  let last = raw;
  try {
    last = decodeURIComponent(raw);
  } catch {
    // Ugyldig %-kode: navnet bruges, som det står.
  }
  last = last.trim();
  return last ? last.slice(0, 200) : undefined;
}
