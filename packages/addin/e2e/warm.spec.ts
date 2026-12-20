import { chunks, expect, test, type Taskpane } from "./fixtures/test";

/**
 * Kortere ventetid (#102): standardmodellen indlæses i baggrunden, når panelet åbnes, og når
 * indstillingerne gemmes, og en opgave viser et tidsestimat, når modellens hastighed er målt.
 *
 * De øvrige tests kører med forvarmning slået fra (se fixtures/test.ts). Her bruges produktets
 * standard: kun når modellen kører på maskinen selv.
 */

/** Produktets egen standard for forvarmning i stedet for testenes "fra". */
const DEFAULT = { preload: undefined };

const OLLAMA = {
  ollama: {
    show: {
      parameters: "",
      model_info: { "general.architecture": "qwen3", "qwen3.context_length": 40_960 },
      capabilities: ["completion", "tools"],
    },
  },
};

/** Mock-modellen gemmer kun det, der sendes til /v1/chat/completions: altså alle kald med en prompt. */
const chatCalls = (tp: Taskpane) => tp.model.requests;

async function preloadSetting(tp: Taskpane) {
  await tp.tab("Indstillinger");
  await tp.section("Modeller");
  return tp.page.getByTestId("preload");
}

for (const mode of ["direct", "bridge"] as const) {
  test(`Ollama: standardmodellen indlæses, når panelet åbnes, og igen når en anden model vælges (${mode})`, async ({ open }) => {
    const tp = await open({ host: "Word", mode, native: OLLAMA, models: ["qwen3:4b", "gemma3:27b"], settings: DEFAULT });

    // Indlæst uden at brugeren har gjort noget – og uden at der er sendt en prompt.
    await expect.poll(() => tp.model.loads).toEqual(["qwen3:4b"]);
    expect(chatCalls(tp)).toEqual([]);

    const setting = await preloadSetting(tp);
    await expect(setting).toHaveText("Kun når modellen kører på denne maskine");

    // En ny standardmodel indlæses, når indstillingerne er gemt.
    await tp.page.getByRole("combobox", { name: "Standardmodel" }).click();
    await tp.page.getByRole("option", { name: "gemma3:27b", exact: true }).click();
    await tp.page.getByRole("button", { name: "Gem" }).click();
    await expect.poll(() => tp.model.loads).toEqual(["qwen3:4b", "gemma3:27b"]);

    // Gemmes igen uden ændringer, er modellen allerede inde (/api/ps), og der sendes intet.
    await tp.page.getByRole("button", { name: "Gem" }).click();
    await expect(tp.page.getByText("Gemt")).toBeVisible();
    await tp.page.waitForTimeout(300);
    expect(tp.model.loads).toEqual(["qwen3:4b", "gemma3:27b"]);
    expect(chatCalls(tp)).toEqual([]);
  });

  test(`andre servere får ét kald med ét tokens svar og en fast prompt uden indhold fra dokumentet (${mode})`, async ({ open }) => {
    const tp = await open({ host: "Word", mode, selection: "FORTROLIGT: må ikke sendes ved forvarmning.", settings: DEFAULT });

    await expect.poll(() => chatCalls(tp).length).toBe(1);
    const body = chatCalls(tp)[0] as unknown as { model: string; max_tokens: number; messages: { role: string; content: string }[] };
    expect(body.model).toBe("qwen3:4b");
    expect(body.max_tokens).toBe(1);
    expect(body.messages).toEqual([{ role: "user", content: "Hi" }]);
    expect(tp.model.loads).toEqual([]);
  });

  test(`slået fra i Indstillinger: modelserveren får intet kald, før brugeren kører en opgave (${mode})`, async ({ open }) => {
    const tp = await open({ host: "Word", mode, native: OLLAMA, settings: { preload: "off" } });

    const setting = await preloadSetting(tp);
    await expect(setting).toHaveText("Fra");
    await tp.page.waitForTimeout(300);
    expect(tp.model.loads).toEqual([]);
    expect(chatCalls(tp)).toEqual([]);

    // Slås det til, indlæses modellen, når indstillingerne er gemt.
    await setting.click();
    await tp.page.getByRole("option", { name: "Kun når modellen kører på denne maskine" }).click();
    await tp.page.getByRole("button", { name: "Gem" }).click();
    await expect.poll(() => tp.model.loads).toEqual(["qwen3:4b"]);
  });

  test(`en model, der ikke er indlæst, giver besked om ventetiden, mens opgaven kører (${mode})`, async ({ open }) => {
    const tp = await open({ host: "Word", mode, native: OLLAMA, selection: "Den foreliggende tekst er af en kompliceret beskaffenhed." });
    tp.model.reply = () => ({ stream: chunks("Teksten er nu lettere at læse.", 3), delayMs: 150 });

    await tp.run("Forenkl");
    await expect(tp.page.getByTestId("task-eta")).toHaveText("Modellen indlæses først, så svaret lader vente lidt på sig.");
    await expect(tp.page.getByRole("button", { name: "Erstat" })).toBeVisible();
    await expect(tp.page.getByTestId("task-eta")).toHaveCount(0);
  });
}

test("forvarmning forbudt af organisationen: intet kald, og valget er låst med en forklaring", async ({ open }) => {
  const tp = await open({ host: "Word", native: OLLAMA, settings: { preload: "all" }, orgConfig: { policy: { preload: false } } });

  const setting = await preloadSetting(tp);
  await expect(setting).toBeDisabled();
  await expect(tp.page.getByText("Slået fra af din organisation.")).toBeVisible();
  await tp.page.waitForTimeout(300);
  expect(tp.model.loads).toEqual([]);
  expect(chatCalls(tp)).toEqual([]);
});

test("en opgave viser et tidsestimat ud fra modellens målte hastighed", async ({ open }) => {
  // 700 tegn er ca. 200 tokens. Med 10 tokens pr. sekund giver det ca. 20 sekunder.
  const tp = await open({ host: "Word", selection: "Lang tekst. ".repeat(59).slice(0, 700) });
  tp.model.reply = () => ({ stream: chunks("Teksten er nu lettere at læse.", 3), delayMs: 150 });

  // Uden målinger: intet skøn.
  await tp.run("Forenkl");
  await expect(tp.page.getByRole("button", { name: "Erstat" })).toBeVisible();

  await tp.page.evaluate(
    (baseUrl) =>
      localStorage.setItem("miai.speed.v1", JSON.stringify([{ baseUrl, model: "qwen3:4b", tokensPerSec: 10, speedSamples: 3, firstSamples: 0, lastAt: 1 }])),
    tp.model.url,
  );
  await tp.run("Forenkl");
  await expect(tp.page.getByTestId("task-eta")).toHaveText("Forventet tid: ca. 20 sek.");
  // Skønnet forsvinder, når svaret er færdigt.
  await expect(tp.page.getByRole("button", { name: "Erstat" })).toBeVisible();
  await expect(tp.page.getByTestId("task-eta")).toHaveCount(0);
});
