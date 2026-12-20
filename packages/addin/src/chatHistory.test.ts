import { IDBFactory } from "fake-indexeddb";
import { describe, expect, it } from "vitest";
import { createChatHistory, fileName, MAX_DB_PARAGRAPH_ANSWERS, trimRecord } from "./chatHistory";
import { loadChat, saveChat, type StoredMessage } from "./chatStore";

function memory() {
  const data = new Map<string, string>();
  return {
    data,
    getItem: (k: string) => data.get(k) ?? null,
    setItem: (k: string, v: string) => void data.set(k, v),
    removeItem: (k: string) => void data.delete(k),
  };
}
const msg = (content: string, role: "user" | "assistant" = "user"): StoredMessage => ({ role, content });
const para = (text: string) => ({ text, style: "Normal" });

describe("chathistorik i IndexedDB (#106)", () => {
  it("eksisterende samtaler i localStorage flyttes uden tab, og localStorage ryddes bagefter", async () => {
    const local = memory();
    saveChat("a", [msg("Hvad er summen?"), { role: "assistant", content: "Sorterer.", planned: true, log: "- Sortér: done" }], local);
    saveChat("b", [msg("andet dokument")], local);
    const h = await createChatHistory(new IDBFactory(), local);
    expect(h.kind).toBe("indexeddb");
    expect((await h.load("a"))?.messages).toEqual([msg("Hvad er summen?"), { role: "assistant", content: "Sorterer.", planned: true, log: "- Sortér: done" }]);
    expect((await h.load("b"))?.messages).toEqual([msg("andet dokument")]);
    expect([...local.data.keys()].filter((k) => k.startsWith("miai.chat.v1:"))).toEqual([]);
    expect(loadChat("a", local)).toEqual([]);
  });

  it("en samtale, der allerede er i IndexedDB, overskrives ikke af migreringen", async () => {
    const idb = new IDBFactory();
    const first = await createChatHistory(idb, memory());
    await first.save({ key: "a", messages: [msg("ny")] });
    const local = memory();
    saveChat("a", [msg("gammel")], local);
    const again = await createChatHistory(idb, local);
    expect((await again.load("a"))?.messages).toEqual([msg("ny")]);
  });

  it("gemmer navn, resumé og afsnit; sletter for ét dokument og for alle", async () => {
    const h = await createChatHistory(new IDBFactory(), memory());
    const answer: StoredMessage = { role: "assistant", content: "Prisen står i [¶2].", paragraphs: [para("Tilbud"), para("Prisen er 499 kr.")] };
    await h.save({
      key: "a",
      name: "Tilbud.docx",
      messages: [msg("Hvad koster det?"), answer],
      summary: { text: "- Brugeren spurgte om leveringen.", covers: 1 },
    });
    await h.save({ key: "b", name: "Notat.docx", messages: [msg("hej")] });
    const a = await h.load("a");
    expect(a).toMatchObject({ key: "a", name: "Tilbud.docx", summary: { covers: 1 } });
    expect(a!.messages[1].paragraphs).toEqual([para("Tilbud"), para("Prisen er 499 kr.")]);
    expect((await h.recent(5)).map((r) => [r.name, r.count])).toEqual([
      ["Notat.docx", 1],
      ["Tilbud.docx", 2],
    ]);
    await h.remove("a");
    expect(await h.load("a")).toBeUndefined();
    expect(await h.load("b")).toBeDefined();
    await h.clearAll();
    expect(await h.load("b")).toBeUndefined();
    expect(await h.recent(5)).toEqual([]);
  });

  it("en samtale på 100 beskeder gemmes helt (localStorage holdt kun 40)", async () => {
    const h = await createChatHistory(new IDBFactory(), memory());
    const many = Array.from({ length: 100 }, (_, i) => msg(`Besked ${i + 1}`, i % 2 ? "assistant" : "user"));
    await h.save({ key: "a", messages: many });
    expect((await h.load("a"))?.messages).toHaveLength(100);
  });

  it("uden IndexedDB, eller når det ikke kan åbnes, bruges localStorage som før", async () => {
    const local = memory();
    const h = await createChatHistory(undefined, local);
    expect(h.kind).toBe("localStorage");
    await h.save({ key: "a", name: "x.docx", messages: [msg("Hej"), { role: "assistant", content: "Svar [¶1].", paragraphs: [para("Afsnit")] }] });
    // Afsnittene (dokumentets indhold) kommer ikke i localStorage.
    expect(loadChat("a", local)).toEqual([msg("Hej"), { role: "assistant", content: "Svar [¶1]." }]);
    expect((await h.load("a"))?.messages).toHaveLength(2);
    await h.clearAll();
    expect(loadChat("a", local)).toEqual([]);

    const broken = { open: () => ({}) as IDBOpenDBRequest } as unknown as IDBFactory;
    expect((await createChatHistory(broken, memory())).kind).toBe("localStorage");
  }, 10_000);

  it("lofterne: de nyeste beskeder bevares, resuméet følger med, og afsnit kun på de nyeste svar", () => {
    const messages: StoredMessage[] = Array.from({ length: 30 }, (_, i) => ({ role: "assistant", content: `Svar ${i}`, paragraphs: [para(`¶ ${i}`)] }));
    const out = trimRecord({ key: "a", messages, summary: { text: "Resumé", covers: 12 } }, 25);
    expect(out.messages).toHaveLength(25);
    expect(out.messages[0].content).toBe("Svar 5");
    expect(out.summary).toEqual({ text: "Resumé", covers: 7 });
    expect(out.messages.filter((m) => m.paragraphs)).toHaveLength(MAX_DB_PARAGRAPH_ANSWERS);
    expect(out.messages.at(-1)!.paragraphs).toBeDefined();
    // Et resumé, der kun dækkede beskeder, som er faldet ud, forsvinder.
    expect(trimRecord({ key: "a", messages, summary: { text: "x", covers: 3 } }, 25).summary).toBeUndefined();
  });

  it("filnavnet uden mappe, også fra Windows-stier og med %-koder", () => {
    expect(fileName("https://firma.sharepoint.com/sites/Salg/Budget%202026.xlsx?web=1")).toBe("Budget 2026.xlsx");
    expect(fileName("C:\\Dokumenter\\Notat.docx")).toBe("Notat.docx");
    expect(fileName("https://x/%E0%A4%A.docx")).toBe("%E0%A4%A.docx");
    expect(fileName("")).toBeUndefined();
  });
});
