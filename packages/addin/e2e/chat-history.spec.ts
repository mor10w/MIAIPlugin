import type { Page } from "@playwright/test";
import { chunks, expect, test } from "./fixtures/test";

/**
 * Chathistorik i IndexedDB (#106): migrering fra localStorage, resumé af lange samtaler,
 * afsnitshenvisninger i en genåbnet samtale, fortsæt i en kopi og "Slet al chathistorik".
 */

const URL_A = "https://firma.sharepoint.com/sites/Salg/Rapport.docx";

/** documentKey fra chatStore.ts (FNV-1a + længde), så testen kan lægge data, som panelet finder. */
const keyOf = (url: string) => {
  let h = 0x811c9dc5;
  for (let i = 0; i < url.length; i++) {
    h ^= url.charCodeAt(i);
    h = Math.imul(h, 0x01000193);
  }
  return (h >>> 0).toString(16).padStart(8, "0") + url.length.toString(16);
};

/** Lægger en samtale i localStorage, som MIAI før #106 gjorde – kun ved første indlæsning. */
async function seedLocal(page: Page, url: string, messages: { role: string; content: string }[]) {
  await page.addInitScript(
    ([key, msgs]) => {
      if (sessionStorage.getItem("seeded")) return;
      sessionStorage.setItem("seeded", "1");
      localStorage.setItem(`miai.chat.v1:${key}`, msgs as string);
      localStorage.setItem("miai.chat.v1.index", JSON.stringify([key]));
    },
    [keyOf(url), JSON.stringify(messages)],
  );
}

/** Posterne i IndexedDB (nøgle, navn, antal beskeder, resumé). */
const records = (page: Page) =>
  page.evaluate(
    () =>
      new Promise<{ key: string; name?: string; count: number; covers?: number }[]>((ok, fail) => {
        const open = indexedDB.open("miai-chat", 1);
        open.onerror = () => fail(open.error);
        open.onsuccess = () => {
          const db = open.result;
          if (!db.objectStoreNames.contains("chats")) return ok([]);
          const r = db.transaction("chats").objectStore("chats").getAll();
          r.onsuccess = () =>
            ok(
              (r.result as { key: string; name?: string; messages: unknown[]; summary?: { covers: number } }[]).map((x) => ({
                key: x.key,
                name: x.name,
                count: x.messages.length,
                covers: x.summary?.covers,
              })),
            );
        };
      }),
  );
const localChats = (page: Page) => page.evaluate(() => Object.keys(localStorage).filter((k) => k.startsWith("miai.chat.v1:")));

const ask = async (page: Page, q: string) => {
  await page.getByPlaceholder("Spørg om dit dokument…").fill(q);
  await page.keyboard.press("Enter");
};

test("eksisterende historik flyttes fra localStorage til IndexedDB uden tab", async ({ page, open }) => {
  await seedLocal(page, URL_A, [
    { role: "user", content: "Hvad handler rapporten om?" },
    { role: "assistant", content: "Rapporten handler om levering." },
  ]);
  const tp = await open({ host: "Word", apiSets: { WordApi: "1.4" }, documentUrl: URL_A });
  await tp.tab("Chat");
  await expect(tp.page.getByText("Rapporten handler om levering.")).toBeVisible();
  // Den gemte samtale får filens navn, når den er hentet.
  await expect.poll(() => records(tp.page)).toEqual([{ key: keyOf(URL_A), name: "Rapport.docx", count: 2, covers: undefined }]);
  expect(await localChats(tp.page)).toEqual([]);

  // Næste besked gemmes i IndexedDB med filens navn, og samtalen er der efter genindlæsning.
  tp.model.reply = () => ({ stream: chunks("Den er på 12 sider.") });
  await ask(tp.page, "Hvor lang er den?");
  await expect(tp.page.getByText("Den er på 12 sider.")).toBeVisible();
  await expect.poll(() => records(tp.page)).toEqual([{ key: keyOf(URL_A), name: "Rapport.docx", count: 4, covers: undefined }]);
  await tp.page.reload();
  await tp.tab("Chat");
  await expect(tp.page.getByText("Rapporten handler om levering.")).toBeVisible();
  await expect(tp.page.getByText("Den er på 12 sider.")).toBeVisible();
});

test("en samtale på 100 beskeder sendes inden for budgettet via et resumé, og panelet viser det", async ({ page, open }) => {
  const old = Array.from({ length: 100 }, (_, i) => ({
    role: i % 2 ? "assistant" : "user",
    content: `${i % 2 ? "Svar" : "Spørgsmål"} ${i + 1}: ${"om leveringen og prisen i rapporten ".repeat(8)}`.trim(),
  }));
  await seedLocal(page, URL_A, old);
  const tp = await open({ host: "Word", apiSets: { WordApi: "1.4" }, documentUrl: URL_A });
  tp.model.reply = (body) =>
    String(body.messages[0].content).includes("You condense the earlier part of a conversation")
      ? { stream: chunks("- Brugeren har spurgt til levering og pris.\n- Prisen er 499 kr.") }
      : { stream: chunks("Leveringen er torsdag.") };
  await tp.tab("Chat");
  await expect(tp.page.getByText("Spørgsmål 99:")).toBeVisible();
  await ask(tp.page, "Hvornår kommer leveringen?");
  await expect(tp.page.getByText("Leveringen er torsdag.")).toBeVisible();

  // Først resuméet (med de ældste beskeder som data), så svaret med resuméet og de nyeste beskeder.
  const [summaryReq, chatReq] = tp.model.requests.slice(-2);
  expect(String(summaryReq.messages[0].content)).toContain("You condense the earlier part of a conversation");
  expect(String(summaryReq.messages.at(-1)!.content)).toMatch(/User: Spørgsmål \d+:/);
  const system = String(chatReq.messages[0].content);
  expect(system).toContain("<summary>\n- Brugeren har spurgt til levering og pris.\n- Prisen er 499 kr.\n</summary>");
  const history = chatReq.messages.slice(1, -1);
  expect(history.length).toBeGreaterThanOrEqual(2);
  expect(history.length).toBeLessThan(40);
  expect(history.reduce((n, m) => n + String(m.content).length, 0)).toBeLessThanOrEqual(12_000);
  expect(String(history.at(-1)!.content)).toContain("Svar 100:");
  expect(JSON.stringify(chatReq.messages)).not.toContain("Spørgsmål 1:");

  // Panelet viser, hvor resuméet begynder, og resuméet kan vises.
  const note = tp.page.getByTestId("chat-summary");
  await expect(note).toContainText("ældre beskeder sendes som et resumé til modellen");
  await note.getByRole("button", { name: "Vis resumé" }).click();
  await expect(note).toContainText("Prisen er 499 kr.");
  // Alle beskeder står stadig i panelet.
  await expect(tp.page.getByText("Spørgsmål 1:", { exact: false })).toBeVisible();

  // Resuméet gemmes: efter genindlæsning bruges det igen uden et nyt resumé.
  // Historikken gemmes asynkront: vent på resuméet i lageret, før panelet genindlæses.
  await expect.poll(async () => (await records(tp.page))[0]?.covers ?? 0).toBeGreaterThan(50);
  await tp.page.reload();
  await tp.tab("Chat");
  await expect(tp.page.getByTestId("chat-summary")).toBeVisible();
  const before = tp.model.requests.length;
  await ask(tp.page, "Og prisen?");
  await expect(tp.page.getByText("Leveringen er torsdag.")).toHaveCount(2);
  expect(tp.model.requests.length).toBe(before + 1);
  expect(String(tp.model.lastRequest!.messages[0].content)).toContain("Prisen er 499 kr.");
});

test("afsnitshenvisninger virker i en genåbnet samtale", async ({ open }) => {
  const tp = await open({
    host: "Word",
    apiSets: { WordApi: "1.4" },
    documentUrl: URL_A,
    paragraphs: [{ text: "Tilbud" }, { text: "Prisen er 499 kr. pr. måned." }, { text: "Bindingen er 12 måneder." }],
  });
  tp.model.reply = () => ({ stream: chunks("Bindingen står i [¶3].") });
  await tp.tab("Chat");
  await ask(tp.page, "Hvor står bindingen?");
  await expect(tp.page.locator("button.docref")).toHaveText(["[¶3]"]);
  // Historikken gemmes asynkront: vent på svaret i lageret, før panelet genindlæses.
  await expect.poll(async () => (await records(tp.page))[0]?.count ?? 0).toBe(2);

  await tp.page.reload();
  await tp.tab("Chat");
  await expect(tp.page.getByText("Bindingen står i")).toBeVisible();
  const ref = tp.page.locator("button.docref");
  await expect(ref).toHaveText(["[¶3]"]);
  await ref.click();
  await expect
    .poll(() =>
      tp.page.evaluate(() =>
        (window as unknown as { __miai: { calls: { kind: string; paragraph?: number }[] } }).__miai.calls
          .filter((c) => c.kind === "select")
          .map((c) => c.paragraph),
      ),
    )
    .toEqual([3]);
});

test("en samtale kan fortsættes i en kopi eller omdøbt fil, og al historik kan slettes", async ({ open }) => {
  const tp = await open({ host: "Word", apiSets: { WordApi: "1.4" }, documentUrl: "https://firma.sharepoint.com/Rapport (kopi).docx" });
  // Chatten opretter historikken; derefter lægges en samtale om originalen i den.
  await tp.tab("Chat");
  await expect.poll(() => tp.page.evaluate(async () => (await indexedDB.databases()).map((d) => d.name))).toContain("miai-chat");
  await tp.page.evaluate(
    ([key]) =>
      new Promise<void>((ok, fail) => {
        const open = indexedDB.open("miai-chat", 1);
        open.onerror = () => fail(open.error);
        open.onsuccess = () => {
          const tx = open.result.transaction("chats", "readwrite");
          tx.objectStore("chats").put({
            key,
            name: "Rapport.docx",
            updated: Date.now(),
            messages: [
              { role: "user", content: "Hvem er kunden?" },
              { role: "assistant", content: "Kunden er Nordhavn A/S." },
            ],
          });
          tx.oncomplete = () => ok();
        };
      }),
    [keyOf(URL_A)],
  );
  await tp.page.reload();
  await tp.tab("Chat");
  const recent = tp.page.getByTestId("chat-recent");
  await expect(recent).toContainText("Fortsæt en tidligere samtale");
  await recent.getByRole("button", { name: "Rapport.docx (2 beskeder)" }).click();
  await expect(tp.page.getByText("Kunden er Nordhavn A/S.")).toBeVisible();
  // Historikken følger med til modellen, og samtalen gemmes nu også for kopien.
  tp.model.reply = () => ({ stream: chunks("Kunden er stadig Nordhavn.") });
  await ask(tp.page, "Og i kopien?");
  await expect(tp.page.getByText("Kunden er stadig Nordhavn.")).toBeVisible();
  expect(tp.model.lastRequest!.messages.map((m) => m.role)).toEqual(["system", "user", "assistant", "user"]);
  await expect.poll(async () => (await records(tp.page)).map((r) => r.name).sort()).toEqual(["Rapport (kopi).docx", "Rapport.docx"]);

  // "Slet al chathistorik" under Indstillinger fjerner alt.
  await tp.tab("Indstillinger");
  await tp.section("Privatliv og politik");
  await tp.page.getByRole("button", { name: "Slet al chathistorik" }).click();
  await expect(tp.page.getByText("Chathistorikken for alle dokumenter er slettet.")).toBeVisible();
  expect(await records(tp.page)).toEqual([]);
});
