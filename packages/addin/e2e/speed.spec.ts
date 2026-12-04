import { chunks, expect, test, type Taskpane } from "./fixtures/test";

/**
 * Modellens hastighed (#100): motoren måler tokens pr. sekund og tid til første ord, gennemsnittet
 * gemmes på maskinen, og det vises ved modelvalget under Indstillinger → Modeller. I bridge-tilstand
 * vises også maskinens hukommelse med en advarsel, når modellen ikke kan være der.
 */

const SELECTION = "FORTROLIGT: Den foreliggende tekst er af en overordentlig kompliceret beskaffenhed, og den bør forenkles.";
const ANSWER = "Teksten er nu skrevet om, så den er kortere og lettere at læse for alle.";

/** Kører Forenkl og venter på, at kørslen er færdig: målingen gemmes først, når hele svaret er kommet. */
async function simplify(tp: Taskpane, answer = ANSWER) {
  await tp.run("Forenkl");
  await expect(tp.page.getByText(answer)).toBeVisible();
  await expect(tp.page.getByRole("button", { name: "Erstat" })).toBeVisible();
}

async function models(tp: Taskpane) {
  await tp.tab("Indstillinger");
  await tp.section("Modeller");
  return tp.page.getByTestId("model-speed");
}

for (const mode of ["direct", "bridge"] as const) {
  test(`efter en opgave står tokens pr. sekund ved modelvalget, og målingerne kan nulstilles (${mode})`, async ({ open }) => {
    const tp = await open({ host: "Word", mode, selection: SELECTION, models: ["qwen3:4b", "gemma3:27b"] });
    // 200 tokens over 17 pauser a 25 ms (godt over den korteste tid, der måles på): hurtig nok til
    // alle opgavetyper, også på en langsom testmaskine.
    tp.model.reply = () => ({ stream: chunks(ANSWER, 4), completionTokens: 200, delayMs: 25 });

    // Før første kørsel er der intet målt.
    const box = await models(tp);
    await expect(box).toContainText("Ingen målinger for qwen3:4b endnu. MIAI måler hastigheden, når du kører en opgave.");
    await expect(box.getByRole("button", { name: "Nulstil målinger" })).toBeDisabled();
    await expect(tp.page.getByTestId("speed-verdict-edit")).toHaveCount(0);

    await tp.tab("Handlinger");
    await simplify(tp);
    await models(tp);
    await expect(box).toContainText(/ca\. \d+ tokens\/s – Antal kørsler bag tallet: 1\./);
    await expect(box).not.toContainText("estimat");
    // Tid til første ord tæller først, når modellen vides at være indlæst: her efter et kald kort forinden.
    await expect(box).not.toContainText("første ord efter");
    await expect(box).toContainText("Målingerne er omtrentlige og bliver på denne maskine.");

    await tp.tab("Handlinger");
    await simplify(tp);
    await models(tp);
    await expect(box).toContainText(/ca\. \d+ tokens\/s · første ord efter \d+,\d s – Antal kørsler bag tallet: 2\./);

    // Vurderingen pr. opgavetype gælder den model, typen bruger nu (her standardmodellen).
    await expect(tp.page.getByTestId("speed-verdict-edit")).toHaveText(/^qwen3:4b: ca\. \d+ tokens\/s – hurtig nok til Ret og omskriv\.$/);
    await expect(tp.page.getByTestId("speed-verdict-agent")).toHaveText(/hurtig nok til Agent\.$/);
    await expect(tp.page.getByTestId("speed-verdict-chat")).toHaveText(/hurtig nok til Chat\.$/);

    // I rullemenuen står hastigheden ud for den målte model; den anden er ikke målt.
    await tp.page.getByRole("combobox", { name: "Standardmodel" }).click();
    await expect(tp.page.getByRole("option", { name: /^qwen3:4b · ca\. \d+ tokens\/s$/ })).toBeVisible();
    await expect(tp.page.getByRole("option", { name: "gemma3:27b", exact: true })).toBeVisible();
    await tp.page.getByRole("option", { name: "gemma3:27b", exact: true }).click();
    await expect(tp.page.getByRole("combobox", { name: "Standardmodel" })).toHaveText("gemma3:27b");
    await expect(box).toContainText("Ingen målinger for gemma3:27b endnu.");
    await expect(tp.page.getByTestId("speed-verdict-edit")).toHaveCount(0);

    // Målingen gemmes kun som adresse, model og tal – aldrig tekst fra dokumentet eller svaret.
    if (mode === "direct") {
      const stored = await tp.page.evaluate(() => localStorage.getItem("miai.speed.v1") ?? "");
      expect(JSON.parse(stored)).toHaveLength(1);
      expect(stored).toContain("qwen3:4b");
      expect(stored).not.toContain("FORTROLIGT");
      expect(stored).not.toContain("Teksten");
    }

    await box.getByRole("button", { name: "Nulstil målinger" }).click();
    await expect(box.getByRole("button", { name: "Nulstil målinger" })).toBeDisabled();
    await tp.page.getByRole("combobox", { name: "Standardmodel" }).click();
    await expect(tp.page.getByRole("option", { name: "qwen3:4b", exact: true })).toBeVisible();
    await tp.page.keyboard.press("Escape");
    if (mode === "direct") expect(await tp.page.evaluate(() => localStorage.getItem("miai.speed.v1"))).toBe("[]");

    // Også efter fanen er åbnet igen er der intet målt.
    await tp.tab("Handlinger");
    await models(tp);
    await expect(box.getByRole("button", { name: "Nulstil målinger" })).toBeDisabled();
  });
}

test("en langsom model: vurderingen siger, hvad den er for langsom til", async ({ open }) => {
  const tp = await open({ host: "Word", selection: SELECTION });
  // 16 tokens over 23 pauser a mindst 60 ms: højst 11,6 tokens/s, uanset hvor hurtig testmaskinen er.
  const words = Array.from({ length: 24 }, (_, i) => `ord${i} `);
  tp.model.reply = () => ({ stream: words, completionTokens: 16, delayMs: 60 });
  await simplify(tp, words.join("").trim());
  const box = await models(tp);
  await expect(box).toContainText(/ca\. \d+(,\d)? tokens\/s/);
  await expect(tp.page.getByTestId("speed-verdict-agent")).toHaveText(/langsom til Agent\.$/);
});

test("uden usage fra serveren vises et estimat, som er mærket som estimat", async ({ open }) => {
  const tp = await open({ host: "Word", selection: SELECTION });
  // Ingen completionTokens: mock-modellen sender ikke usage, som en server uden stream_options.
  tp.model.reply = () => ({ stream: chunks(ANSWER, 4), delayMs: 25 });
  await simplify(tp);
  const box = await models(tp);
  await expect(box).toContainText(/ca\. \d+ tokens\/s \(estimat\)/);
  await expect(box).toContainText("Serveren oplyser ikke, hvor mange tokens modellen skrev, så hastigheden er anslået ud fra antal tegn.");
  await expect(tp.page.getByTestId("speed-verdict-edit")).toContainText("qwen3:4b: ca.");
});

/** Mock-modellen som Ollama: modellen er indlæst og fylder `size` bytes på disken. */
const ollama = (size: number) => ({
  ollama: {
    show: { parameters: "", model_info: { "general.architecture": "qwen3", "qwen3.context_length": 40_960 }, capabilities: ["completion", "tools"] },
    ps: { models: [{ name: "qwen3:4b", model: "qwen3:4b", context_length: 32_768 }] },
    tags: { models: [{ name: "qwen3:4b", model: "qwen3:4b", size }] },
  },
});
const GB = 1024 ** 3;

test("bridge: maskinens hukommelse vises, og en model, der er større end den, giver en advarsel med et forslag", async ({ open }) => {
  // 4.000.000 GB: større end enhver maskine, testen kan køre på.
  const tp = await open({ host: "Word", mode: "bridge", native: ollama(4_000_000 * GB) });
  await tp.tab("Indstillinger");
  await tp.section("Modeller");
  await expect(tp.page.getByTestId("model-memory")).toHaveText(/^Modellen fylder 4\.000\.000 GB på disken\. Maskinen har \d+(,\d)? GB hukommelse \(\w+\)\.$/);
  const warning = tp.page.getByTestId("model-memory-warning");
  await expect(warning).toContainText(/Modellen fylder mere, end maskinen har hukommelse til \(4\.000\.000 GB mod \d+(,\d)? GB\)\./);
  await expect(warning).toContainText(/Vælg en model på højst ca\. \d+(,\d)? GB\./);
});

test("bridge: en lille model giver ingen advarsel", async ({ open }) => {
  const tp = await open({ host: "Word", mode: "bridge", native: ollama(0.2 * GB) });
  await tp.tab("Indstillinger");
  await tp.section("Modeller");
  await expect(tp.page.getByTestId("model-memory")).toContainText("Modellen fylder 0,2 GB på disken. Maskinen har");
  await expect(tp.page.getByTestId("model-memory-warning")).toHaveCount(0);
});

test("direkte tilstand: ingen råd om hukommelse, kun modellens størrelse og målingerne", async ({ open }) => {
  const tp = await open({ host: "Word", native: ollama(4_000_000 * GB) });
  await tp.tab("Indstillinger");
  await tp.section("Modeller");
  await expect(tp.page.getByTestId("model-memory")).toHaveText("Modellen fylder 4.000.000 GB på disken.");
  await expect(tp.page.getByTestId("model-memory-warning")).toHaveCount(0);
  await expect(tp.page.getByTestId("model-speed")).toContainText("Ingen målinger for qwen3:4b endnu.");
});

test("engelsk brugerflade: hastighed og vurdering er oversat", async ({ open }) => {
  const tp = await open({ host: "Word", selection: SELECTION, settings: { uiLanguage: "en" } });
  tp.model.reply = () => ({ stream: chunks(ANSWER, 4), completionTokens: 200, delayMs: 25 });
  await tp.page.getByRole("button", { name: "Simplify", exact: true }).click();
  await tp.page.getByRole("button", { name: "Run" }).click();
  await expect(tp.page.getByText(ANSWER)).toBeVisible();
  await expect(tp.page.getByRole("button", { name: "Replace" })).toBeVisible();
  await tp.page.getByRole("tab", { name: "Settings" }).click();
  const header = tp.page.getByRole("button", { name: "Models", exact: true });
  if ((await header.getAttribute("aria-expanded")) !== "true") await header.click();
  await expect(tp.page.getByTestId("model-speed")).toContainText(/approx\. \d+ tokens\/s – Runs behind the figure: 1\./);
  await expect(tp.page.getByTestId("speed-verdict-edit")).toHaveText(/^qwen3:4b: approx\. \d+ tokens\/s – fast enough for Edit and rewrite\.$/);
  await expect(tp.page.getByRole("button", { name: "Reset measurements" })).toBeEnabled();
});
