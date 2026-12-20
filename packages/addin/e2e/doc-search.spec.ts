import type { Page } from "@playwright/test";
import { chunks, expect, test } from "./fixtures/test";

/**
 * Store Word-dokumenter (#105): er dokumentet for langt til at sendes helt, får chatten de dele, der
 * passer til spørgsmålet, med dokumentets egne afsnitsnumre – i stedet for begyndelsen.
 */

const CHAPTERS = 50;
const PER_CHAPTER = 30;
const filler = (n: number) =>
  `Afsnit ${n}: Driften i afdelingen forløb planmæssigt, og der var ingen væsentlige afvigelser fra budgettet i perioden. Arbejdet med processer og kvalitet fortsatte som beskrevet i handlingsplanen.`;
const ANSWER = "Bestyrelsen foreslår et udbytte på 12 kr. pr. aktie for regnskabsåret 2026.";

/** Ca. 100 sider: 50 kapitler à 30 afsnit og svaret i sidste afsnit af sidste kapitel. */
function report() {
  const paras: { text: string; style?: string }[] = [{ text: "Årsrapport 2026", style: "Title" }];
  for (let ch = 1; ch <= CHAPTERS; ch++) {
    paras.push({ text: `Kapitel ${ch}: Drift og udvikling`, style: "Heading1" });
    for (let k = 0; k < PER_CHAPTER; k++) paras.push({ text: filler(paras.length + 1) });
  }
  paras.push({ text: "Udbytte", style: "Heading1" });
  paras.push({ text: ANSWER });
  return paras;
}

const ask = async (page: Page, q: string) => {
  await page.getByPlaceholder("Spørg om dit dokument…").fill(q);
  await page.keyboard.press("Enter");
};
const documentIn = (system: string) => /<document>\n([\s\S]*)\n<\/document>/.exec(system)![1];

test("direkte tilstand: et spørgsmål til slutningen af et dokument på 100 sider besvares ud fra uddrag med de rigtige afsnit", async ({ open }) => {
  const paras = report();
  const answerAt = paras.length;
  const tp = await open({ host: "Word", apiSets: { WordApi: "1.4" }, paragraphs: paras });
  expect(paras.reduce((s, p) => s + p.text.length + 1, 0)).toBeGreaterThan(250_000);
  // Ingen kald må gå andre steder hen end til panelets egen adresse og modellen (allowedHosts).
  const hosts = new Set<string>();
  tp.page.on("request", (r) => hosts.add(new URL(r.url()).hostname));
  tp.model.reply = () => ({ stream: chunks(`Udbyttet er 12 kr. pr. aktie [¶${answerAt}].`) });
  await tp.tab("Chat");
  await ask(tp.page, "Hvor stort er udbyttet pr. aktie?");
  await expect(tp.page.getByText("Udbyttet er 12 kr. pr. aktie")).toBeVisible();

  const system = tp.model.lastRequest!.messages[0].content as string;
  const sent = documentIn(system);
  expect(system).toContain(`The user's current document is long (${paras.length} paragraphs), so you see only its headings and the parts a search found`);
  expect(sent).toContain(`[¶${answerAt}] ${ANSWER}`);
  expect(sent).toContain(`[¶${answerAt - 1}] Udbytte`);
  // Overskrifterne er med som disposition; fyldteksten fra begyndelsen er det ikke.
  expect(sent).toContain("[¶2] Kapitel 1: Drift og udvikling\n[…]");
  expect(sent).not.toContain(filler(3));
  expect(sent.length).toBeLessThanOrEqual(24_500);
  expect(system).not.toContain("[… afkortet]");

  // Panelet siger, at svaret bygger på uddrag, og henvisningen går til det rigtige afsnit.
  await expect(tp.page.getByTestId("chat-excerpt")).toHaveText(
    `Dokumentet er for langt til at sendes helt: svaret bygger på uddrag (${(await tp.page.getByTestId("chat-excerpt").textContent())!.match(/\((\S+) af/)![1]} af ${new Intl.NumberFormat("da-DK").format(paras.length)} afsnit), fundet ved søgning på ord fra dit spørgsmål.`,
  );
  await expect(tp.page.getByText(/Dokumentet er afkortet|Kun de første/)).toHaveCount(0);
  await tp.page.locator("button.docref").click();
  await expect
    .poll(() =>
      tp.page.evaluate(() =>
        (window as unknown as { __miai: { calls: { kind: string; paragraph?: number }[] } }).__miai.calls
          .filter((c) => c.kind === "select")
          .map((c) => c.paragraph),
      ),
    )
    .toEqual([answerAt]);

  // Ingen embeddings i direkte tilstand, og ingen andre adresser.
  expect(tp.model.embeddingInputs).toEqual([]);
  expect([...hosts].filter((h) => !["127.0.0.1", "localhost", "appsforoffice.microsoft.com"].includes(h))).toEqual([]);
});

test("et kort dokument sendes helt som før, uden besked om uddrag", async ({ open }) => {
  const tp = await open({ host: "Word", apiSets: { WordApi: "1.4" }, paragraphs: report().slice(0, 40) });
  tp.model.reply = () => ({ stream: chunks("Det handler om driften.") });
  await tp.tab("Chat");
  await ask(tp.page, "Hvad handler dokumentet om?");
  await expect(tp.page.getByText("Det handler om driften.")).toBeVisible();
  const system = tp.model.lastRequest!.messages[0].content as string;
  expect(system).toContain("The user's current document, one paragraph per line");
  expect(documentIn(system)).toContain(`[¶3] ${filler(3)}`);
  await expect(tp.page.getByTestId("chat-excerpt")).toHaveCount(0);
});

test("bridge med embedding-model: blokkene indekseres én gang, og et ændret afsnit indekseres igen uden at genåbne panelet", async ({ open }) => {
  const paras = report();
  const tp = await open({
    host: "Word",
    mode: "bridge",
    models: ["qwen3:4b", "bge-m3"],
    apiSets: { WordApi: "1.4" },
    paragraphs: paras,
    settings: { knowledge: { enabled: false, folders: [], embeddingModel: "bge-m3", topK: 5 } },
  });
  tp.model.reply = () => ({ stream: chunks("Udbyttet er 12 kr.") });
  await tp.tab("Chat");
  await ask(tp.page, "Hvor stort er udbyttet pr. aktie?");
  await expect(tp.page.getByText("Udbyttet er 12 kr.")).toBeVisible();
  await expect(tp.page.getByTestId("chat-excerpt")).toContainText("fundet med embedding-modellen og ord fra dit spørgsmål");
  const first = tp.model.embeddingInputs.length;
  expect(first).toBeGreaterThan(100);
  expect(tp.model.embeddingInputs).toContainEqual(expect.stringContaining(ANSWER));
  expect(documentIn(tp.model.lastRequest!.messages[0].content as string)).toContain(`[¶${paras.length}] ${ANSWER}`);

  // Brugeren retter svaret i dokumentet: kun den blok, afsnittet står i, får en ny embedding.
  const changed = "Bestyrelsen foreslår et udbytte på 14 kr. pr. aktie for regnskabsåret 2026.";
  await tp.page.evaluate(
    ([i, text]) => (window as unknown as { __miai: { editParagraph: (i: number, t: string) => void } }).__miai.editParagraph(i as number, text as string),
    [paras.length - 1, changed],
  );
  tp.model.reply = () => ({ stream: chunks("Nu er det 14 kr.") });
  await ask(tp.page, "Og hvad er udbyttet nu?");
  await expect(tp.page.getByText("Nu er det 14 kr.")).toBeVisible();
  const added = tp.model.embeddingInputs.slice(first);
  // Én dokumentblok og selve spørgsmålet.
  expect(added).toHaveLength(2);
  expect(added[0]).toContain(changed);
  expect(documentIn(tp.model.lastRequest!.messages[0].content as string)).toContain(`[¶${paras.length}] ${changed}`);
});

test("agenten får de dele længere nede, der passer til ønsket, som læsestof", async ({ open }) => {
  const paras = report();
  const tp = await open({ host: "Word", apiSets: { WordApi: "1.4" }, paragraphs: paras });
  tp.model.reply = () => ({ json: JSON.stringify({ summary: "Intet at ændre.", actions: [] }) });
  await tp.tab("Chat");
  await ask(tp.page, "Tilføj udbyttet til indledningen");
  await expect(tp.page.getByText("Intet at ændre.")).toBeVisible();
  const user = tp.model.lastRequest!.messages.at(-1)!.content as string;
  expect(user).toContain("Parts further down the document that match the request, found by search");
  expect(user).toContain(`¶${paras.length} ${ANSWER}`);
  expect(user).toMatch(/Only ¶1–¶\d+ of the document's \d+ paragraphs are shown\./);
  // Søgefundene er adskilt fra det, agenten selv beder om at læse (#104).
  expect(user).not.toContain("Paragraphs you asked to read");
});

test("søgefundene er stadig med, når agenten har læst flere afsnit (#104)", async ({ open }) => {
  const paras = report();
  const tp = await open({ host: "Word", apiSets: { WordApi: "1.6" }, paragraphs: paras });
  tp.model.reply = (body) => {
    const shown = Number(/Only ¶1–¶(\d+) of the document's/.exec(body.messages.at(-1)!.content as string)?.[1] ?? 0);
    return tp.model.requests.length === 1
      ? { json: JSON.stringify({ summary: "", actions: [{ action: "readParagraphs", from: shown + 1, to: shown + 5, reason: "Læser videre" }] }) }
      : { json: JSON.stringify({ summary: "Intet at ændre.", actions: [] }) };
  };
  await tp.tab("Chat");
  await ask(tp.page, "Tilføj udbyttet til indledningen");
  await expect(tp.page.getByText("Intet at ændre.")).toBeVisible();
  expect(tp.model.requests).toHaveLength(2);
  const second = tp.model.requests[1].messages.at(-1)!.content as string;
  expect(second).toContain("Parts further down the document that match the request, found by search");
  expect(second).toContain(`¶${paras.length} ${ANSWER}`);
});
