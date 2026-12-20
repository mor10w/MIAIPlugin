import { expect, test, type Taskpane } from "./fixtures/test";
import type { ChatRequestBody, ModelReply } from "./fixtures/servers";

/**
 * Agenten læser og kontrollerer (#104): i Word og PowerPoint kan den læse afsnit og slides, den ikke
 * ser, før den laver planen, og efter udførelsen kan modellen kontrollere resultatet. Kontrollen
 * ændrer intet; en rettelse er en ny plan, der skal godkendes.
 */

type DocP = { text: string; style: string };
const doc = (tp: Taskpane) => tp.page.evaluate(() => (window as unknown as { __miai: { doc: () => DocP[] } }).__miai.doc());
type Deck = { shapes: { text: string }[] }[];
const deck = (tp: Taskpane) => tp.page.evaluate(() => (window as unknown as { __miai: { deck: () => Deck } }).__miai.deck());

const system = (b: ChatRequestBody) => b.messages[0].content;
const lastUser = (b: ChatRequestBody) => b.messages.at(-1)!.content;
const isCheck = (b: ChatRequestBody) => system(b).includes("You check the result of edits");
const plan = (summary: string, actions: unknown[]): ModelReply => ({ json: JSON.stringify({ summary, actions }) });

// --- Læsning i Word -------------------------------------------------------------------------------

/** Et dokument, der er længere end konteksten: kun de første afsnit kommer med. */
const LONG = [
  { text: "Håndbog", style: "Heading1" },
  ...Array.from({ length: 339 }, (_, i) => ({ text: `Afsnit ${i + 2}: ${"tekst ".repeat(12).trim()}`, style: "Normal" })),
  { text: "Kontakt: info@firma.dk", style: "Normal" },
];

test("Word: et langt dokument – agenten læser afsnittene efter det viste, og de kan ændres som resten", async ({ open }) => {
  const tp = await open({ host: "Word", apiSets: { WordApi: "1.6" }, paragraphs: LONG });
  let shown = 0;
  tp.model.reply = (body) => {
    const m = lastUser(body).match(/Only ¶1–¶(\d+) of the document's (\d+) paragraphs are shown\./);
    if (tp.model.requests.length === 1) {
      shown = Number(m?.[1]);
      return plan("", [{ action: "readParagraphs", from: shown + 1, to: 400, reason: "Kontaktlinjen står sidst" }]);
    }
    return plan("Retter mailadressen.", [{ action: "replace", find: "info@firma.dk", replace: "kontakt@firma.dk", reason: "Ny adresse" }]);
  };
  await tp.page.getByRole("button", { name: "Agent: redigér dokumentet", exact: true }).click();
  // Ønsket har ingen ord til fælles med kontaktlinjen, så søgningen i lange dokumenter (#105) ikke finder den.
  await tp.page.getByRole("textbox", { name: "Hvad skal ændres?" }).fill("Opdatér mailadressen nederst");
  await tp.page.getByRole("button", { name: "Kør", exact: true }).click();
  await expect(tp.page.getByText("Foreslåede handlinger")).toBeVisible();

  // Første runde: modellen får at vide, at dokumentet er længere, og hvordan den læser resten.
  const [first, second] = tp.model.requests;
  expect(shown).toBeGreaterThan(100);
  expect(shown).toBeLessThan(341);
  expect(system(first)).toContain("- readParagraphs {from, to}: LOOK at paragraphs you cannot see");
  expect(lastUser(first)).not.toContain("info@firma.dk");
  // Anden runde: afsnittene fortsætter det viste dokument og står nu i det med ¶-numre – ikke som læst tekst.
  expect(lastUser(second)).toContain("¶341 [Normal] Kontakt: info@firma.dk");
  expect(lastUser(second)).not.toContain("Paragraphs you asked to read");
  expect(lastUser(second)).not.toContain("Only ¶1–");
  expect(tp.model.requests).toHaveLength(2);

  // Planen kan udføres på et afsnit, der først blev set ved læsningen.
  await tp.page.getByRole("button", { name: "Udfør 1 handling" }).click();
  await expect(tp.page.getByText("1 af 1 handlinger udført.")).toBeVisible();
  expect((await doc(tp)).at(-1)!.text).toBe("Kontakt: kontakt@firma.dk");
});

const PARAS = [
  { text: "Kundeinformation", style: "Heading1" },
  { text: "Alle priser er uden moms.", style: "Normal" },
  { text: "Pris: 499 kr pr. md.", style: "Normal" },
  { text: "Kontakt os på info@firma.dk.", style: "Normal" },
];

test("Word: en markering – agenten læser afsnit uden for den som orientering og ændrer kun i markeringen", async ({ open }) => {
  const tp = await open({ host: "Word", apiSets: { WordApi: "1.6" }, paragraphs: PARAS, selection: "Pris: 499 kr pr. md." });
  tp.model.reply = () =>
    tp.model.requests.length === 1
      ? plan("", [{ action: "readParagraphs", from: 1, to: 2, reason: "Se, om priserne er med moms" }])
      : plan("Tilføjer 'ekskl. moms'.", [{ action: "replace", find: "499 kr pr. md.", replace: "499 kr pr. md. ekskl. moms", reason: "Som resten" }]);
  await tp.page.getByRole("button", { name: "Agent: redigér dokumentet", exact: true }).click();
  await tp.page.getByRole("textbox", { name: "Hvad skal ændres?" }).fill("Skriv, om prisen er med eller uden moms");
  await tp.page.getByRole("button", { name: "Kør", exact: true }).click();
  await expect(tp.page.getByText("Foreslåede handlinger")).toBeVisible();

  const [first, second] = tp.model.requests;
  expect(lastUser(first)).toContain("¶1 [Normal] Pris: 499 kr pr. md.");
  expect(lastUser(first)).toContain("The selection is paragraphs 3–3 of the document's 4 paragraphs");
  expect(system(first)).toContain("readParagraphs {from, to}");
  // Det læste er orientering med dokumentets numre (#), ikke afsnit, planen kan ændre.
  expect(lastUser(second)).toContain(
    "Paragraphs you asked to read (read-only: you can only change the ¶ paragraphs above):\n<document>\nDocument paragraphs 1–2:\n#1 [Heading1] Kundeinformation\n#2 [Normal] Alle priser er uden moms.",
  );

  await tp.page.getByRole("button", { name: "Udfør 1 handling" }).click();
  await expect(tp.page.getByText("1 af 1 handlinger udført.")).toBeVisible();
  expect((await doc(tp)).map((p) => p.text)).toEqual([
    "Kundeinformation",
    "Alle priser er uden moms.",
    "Pris: 499 kr pr. md. ekskl. moms",
    "Kontakt os på info@firma.dk.",
  ]);
});

test("Word: et dokument, der er vist helt, giver ingen læsehandling i prompten", async ({ open }) => {
  const tp = await open({ host: "Word", apiSets: { WordApi: "1.6" }, paragraphs: PARAS });
  tp.model.reply = () => plan("Intet at gøre.", []);
  await tp.run("Agent: redigér dokumentet");
  await expect(tp.page.getByText("Intet at gøre.")).toBeVisible();
  // Handlingen står i svarets skema, men vejledningen til den kommer kun med, når der er noget at læse.
  expect(system(tp.model.requests[0])).not.toContain("LOOK at paragraphs you cannot see");
  expect(lastUser(tp.model.requests[0])).not.toContain("paragraphs are shown");
});

// --- Læsning i PowerPoint -------------------------------------------------------------------------

const filler = (n: number) => Array.from({ length: n }, (_, i) => `Punkt ${i + 1} om resultaterne i kvartalet`).join("\n");
const LONG_DECK = [
  ...Array.from({ length: 5 }, (_, i) => ({
    layout: "Title and Content",
    shapes: [
      { name: "Title 1", ph: "Title", text: `Afsnit ${i + 1}` },
      { name: "Content 2", ph: "Body", text: filler(150) },
    ],
  })),
  {
    layout: "Title and Content",
    shapes: [
      { name: "Title 1", ph: "Title", text: "Spørgsmål" },
      { name: "Content 2", ph: "Body", text: "Skriv til info@firma.dk" },
    ],
  },
];
const LAYOUTS = [{ name: "Title and Content", placeholders: ["Title", "Body"] }];

test("PowerPoint: tekst, der ikke er med, læses med readSlide og kan derefter rettes", async ({ open }) => {
  const tp = await open({ host: "PowerPoint", apiSets: { PowerPointApi: "1.8" }, slides: LONG_DECK, layouts: LAYOUTS });
  tp.model.reply = () =>
    tp.model.requests.length === 1
      ? plan("", [{ action: "readSlide", slide: 6, reason: "Teksten mangler" }])
      : plan("Retter adressen.", [{ action: "replace", find: "info@firma.dk", replace: "kontakt@firma.dk", reason: "Ny adresse" }]);
  await tp.run("Agent: redigér dokumentet");
  await expect(tp.page.getByText("Foreslåede handlinger")).toBeVisible();

  const [first, second] = tp.model.requests;
  expect(system(first)).toContain("- readSlide {slide}: LOOK at the full text of a slide");
  expect(lastUser(first)).toContain("6.2 [body] Content 2: (text not shown – the presentation is long)");
  expect(lastUser(second)).toContain("6.2 [body] Content 2: Skriv til info@firma.dk");

  // Erstatningen findes i den læste tekst, så den kan vælges og udføres.
  const box = tp.page.getByRole("checkbox", { name: /info@firma\.dk/ });
  await expect(box).toBeChecked();
  await tp.page.getByRole("button", { name: "Udfør 1 handling" }).click();
  await expect(tp.page.getByText("1 af 1 handlinger udført.")).toBeVisible();
  expect((await deck(tp))[5].shapes[1].text).toBe("Skriv til kontakt@firma.dk");
});

// --- Kontrol efter planen -------------------------------------------------------------------------

const SHORT = [{ text: "Vi har mange kunder. Alle kunder får besked.", style: "Normal" }];

for (const mode of ["direct", "bridge"] as const) {
  test(`kontrollen finder en fejlet ændring og foreslår en rettelse, der skal godkendes (${mode})`, async ({ open }) => {
    const tp = await open({ host: "Word", mode, apiSets: { WordApi: "1.6" }, paragraphs: SHORT, settings: { agentVerify: true } });
    let checks = 0;
    tp.model.reply = (body) => {
      if (isCheck(body)) {
        checks++;
        return checks === 1
          ? { json: JSON.stringify({ ok: false, problems: ["Der står stadig 'kunder' i ¶1."] }) }
          : { json: JSON.stringify({ ok: true, problems: [] }) };
      }
      // Første plan retter kun den første forekomst – kontrollen skal fange det.
      return lastUser(body).includes("A check of the result found these problems")
        ? plan("Retter den sidste forekomst.", [{ action: "replace", find: "Alle kunder", replace: "Alle klienter", reason: "Den manglede" }])
        : plan("Retter kunder til klienter.", [{ action: "replace", find: "kunder", replace: "klienter", reason: "Ønsket" }]);
    };
    await tp.page.getByRole("button", { name: "Agent: redigér dokumentet", exact: true }).click();
    await tp.page.getByRole("textbox", { name: "Hvad skal ændres?" }).fill("Ret alle 'kunder' til 'klienter'");
    await tp.page.getByRole("button", { name: "Kør", exact: true }).click();
    await tp.page.getByRole("button", { name: "Udfør 1 handling" }).click();
    await expect(tp.page.getByText("1 af 1 handlinger udført.")).toBeVisible();

    // Kontrollen: dokumentet, som det er nu, ønsket og handlingerne med udfald.
    const check = tp.page.getByTestId("agent-check");
    await expect(check).toContainText("Kontrollen fandt noget, der ikke svarer til ønsket:");
    await expect(check).toContainText("Der står stadig 'kunder' i ¶1.");
    const req = tp.model.requests.find(isCheck)!;
    expect(lastUser(req)).toContain("Request: Ret alle 'kunder' til 'klienter'");
    expect(lastUser(req)).toContain('- {"action":"replace","find":"kunder","replace":"klienter"} → done');
    expect(lastUser(req)).toContain(
      "The document now (the whole document as numbered paragraphs):\n<document>\n¶1 [Normal] Vi har mange klienter. Alle kunder får besked.",
    );
    expect(req.response_format?.type).toBe("json_schema");

    // Rettelsen er en ny plan med kontrollens fund. Intet ændres, før den er godkendt.
    await tp.page.getByRole("button", { name: "Bed modellen rette det" }).click();
    await expect(tp.page.getByRole("button", { name: "Udfør 1 handling" })).toBeVisible();
    const fix = tp.model.requests.at(-1)!;
    expect(lastUser(fix)).toContain("A check of the result found these problems:\n- Der står stadig 'kunder' i ¶1.");
    expect((await doc(tp))[0].text).toBe("Vi har mange klienter. Alle kunder får besked.");

    await tp.page.getByRole("button", { name: "Udfør 1 handling" }).click();
    await expect(tp.page.getByText("1 af 1 handlinger udført.")).toBeVisible();
    await expect(tp.page.getByTestId("agent-check")).toContainText("Kontrol: resultatet ser ud til at svare til ønsket.");
    expect((await doc(tp))[0].text).toBe("Vi har mange klienter. Alle klienter får besked.");
    expect(checks).toBe(2);
  });
}

test("kontrollen kan stoppes, og en kontrol, der ikke kan gennemføres, ændrer intet", async ({ open }) => {
  const tp = await open({ host: "Word", apiSets: { WordApi: "1.6" }, paragraphs: SHORT, settings: { agentVerify: true } });
  tp.model.reply = (body) =>
    isCheck(body)
      ? tp.model.requests.filter(isCheck).length === 1
        ? { stream: ['{"ok":', " false, ", '"problems": []}'], delayMs: 2_000 }
        : { json: "Det ser fint ud." }
      : plan("Retter.", [{ action: "replace", find: "mange kunder", replace: "mange klienter", reason: "" }]);
  await tp.run("Agent: redigér dokumentet");
  await tp.page.getByRole("button", { name: "Udfør 1 handling" }).click();
  const check = tp.page.getByTestId("agent-check");
  await expect(check).toContainText("Kontrollerer resultatet…");
  await check.getByRole("button", { name: "Stop" }).click();
  await expect(check).toHaveCount(0);
  const after = (await doc(tp))[0].text;
  expect(after).toBe("Vi har mange klienter. Alle kunder får besked.");

  // Fortryd og kør igen: modellen svarer ikke med JSON, heller ikke ved genforsøget.
  await tp.page.getByRole("button", { name: "Fortryd agent-session" }).click();
  await expect(tp.page.getByText("Agent-sessionen er fortrudt.")).toBeVisible();
  await tp.page.getByRole("button", { name: "Kør", exact: true }).click();
  await tp.page.getByRole("button", { name: "Udfør 1 handling" }).click();
  await expect(tp.page.getByTestId("agent-check")).toContainText("Kontrollen kunne ikke gennemføres");
  expect((await doc(tp))[0].text).toBe(after);
  await expect(tp.page.getByRole("button", { name: "Bed modellen rette det" })).toHaveCount(0);
});

test("Excel: kontrollen læser de skrevne celler tilbage", async ({ open }) => {
  const tp = await open({
    host: "Excel",
    settings: { agentVerify: true },
    excel: {
      sheet: "Ark1",
      values: [
        ["Vare", "Antal"],
        ["Æbler", 3],
      ],
    },
  });
  tp.model.reply = (body) =>
    isCheck(body)
      ? { json: JSON.stringify({ ok: true, problems: [] }) }
      : plan("Tilføjer pærer.", [{ action: "setValues", address: "A3", values: [["Pærer", 5]], reason: "Ny vare" }]);
  await tp.run("Agent: redigér dokumentet");
  await tp.page.getByRole("button", { name: "Udfør 1 handling" }).click();
  await expect(tp.page.getByTestId("agent-check")).toContainText("Kontrol: resultatet ser ud til at svare til ønsket.");
  const req = tp.model.requests.find(isCheck)!;
  expect(lastUser(req)).toContain("The document now (the cells the actions wrote to: A3:B3)");
  expect(lastUser(req)).toContain("3\tPærer\t5");
});

test("Excel: en plan med kun formatering kontrolleres ikke (formatering kan ikke ses i værdierne)", async ({ open }) => {
  const tp = await open({
    host: "Excel",
    settings: { agentVerify: true },
    excel: {
      sheet: "Ark1",
      values: [
        ["Vare", "Antal"],
        ["Æbler", 3],
      ],
    },
  });
  tp.model.reply = () => plan("Bredere kolonner.", [{ action: "autofitColumns", address: "A1:B2", reason: "" }]);
  await tp.run("Agent: redigér dokumentet");
  await tp.page.getByRole("button", { name: "Udfør 1 handling" }).click();
  await expect(tp.page.getByText("1 af 1 handlinger udført.")).toBeVisible();
  await expect(tp.page.getByTestId("agent-check")).toHaveCount(0);
  expect(tp.model.requests).toHaveLength(1);
});

test("kontrollen kan slås fra i Indstillinger, og så sendes intet ekstra kald", async ({ open }) => {
  const tp = await open({ host: "Word", apiSets: { WordApi: "1.6" }, paragraphs: SHORT, settings: { agentVerify: true } });
  await tp.page.getByRole("tab", { name: "Indstillinger" }).click();
  await tp.page.getByRole("button", { name: "Privatliv og politik" }).click();
  const toggle = tp.page.getByRole("switch", { name: "Kontrollér agentens resultat" });
  await expect(toggle).toBeChecked();
  await toggle.click();
  await tp.page.getByRole("button", { name: "Gem", exact: true }).click();
  await expect(tp.page.getByText("Gemt.")).toBeVisible();

  await tp.page.getByRole("tab", { name: "Handlinger" }).click();
  tp.model.reply = () => plan("Retter.", [{ action: "replace", find: "kunder", replace: "klienter", all: true, reason: "" }]);
  await tp.run("Agent: redigér dokumentet");
  await tp.page.getByRole("button", { name: "Udfør 1 handling" }).click();
  await expect(tp.page.getByText("1 af 1 handlinger udført.")).toBeVisible();
  await expect(tp.page.getByTestId("agent-check")).toHaveCount(0);
  expect(tp.model.requests.filter(isCheck)).toHaveLength(0);
});
