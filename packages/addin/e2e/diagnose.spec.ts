import { readFileSync } from "node:fs";
import type { Page } from "@playwright/test";
import { expect, test, type Taskpane } from "./fixtures/test";

/**
 * Forbindelsestjekket (#101): Indstillinger → Forbindelse → "Fejlsøg forbindelsen" går kæden fra
 * panelet til modellen igennem trin for trin og stopper ved det første, der fejler.
 */

/** MIAI's version står ét sted (packages/app/package.json); bridgen skal oplyse netop den. */
const APP_VERSION = (JSON.parse(readFileSync(new URL("../../app/package.json", import.meta.url), "utf8")) as { version: string }).version;

const EXCEL = { host: "Excel" as const, apiSets: { ExcelApi: "1.10" }, excel: { sheet: "Ark1", values: [["By"], ["Aarhus"]] } };
const ALL_OK = "Alt virker: et kald når hele vejen til modellen og tilbage.";

async function check(tp: Taskpane) {
  await tp.tab("Indstillinger");
  await tp.page.getByRole("button", { name: "Fejlsøg forbindelsen" }).click();
  // Knappen til at kopiere kommer først, når tjekket er færdigt.
  await expect(tp.page.getByRole("button", { name: "Kopiér resultat" })).toBeVisible();
  return tp.page.getByTestId("diag");
}

const step = (tp: Taskpane, id: string) => tp.page.locator(`[data-testid="diag"] [data-step="${id}"]`);
const statuses = (tp: Taskpane) =>
  tp.page.locator('[data-testid="diag"] [data-step]').evaluateAll((els) => els.map((e) => `${e.getAttribute("data-step")}:${e.getAttribute("data-status")}`));

/** Fanger det, panelet lægger på udklipsholderen (Office-webviews og testbrowseren giver ikke altid adgang). */
async function captureClipboard(page: Page, fail = false) {
  await page.addInitScript((reject) => {
    const w = window as unknown as { __copied?: string };
    Object.defineProperty(navigator, "clipboard", {
      configurable: true,
      value: { writeText: (text: string) => (reject ? Promise.reject(new Error("nægtet")) : ((w.__copied = text), Promise.resolve())) },
    });
  }, fail);
}
const copied = (page: Page) => page.evaluate(() => (window as unknown as { __copied?: string }).__copied);

for (const mode of ["direct", "bridge"] as const) {
  test(`alt virker: hvert trin er OK, og modellen får kun den faste testprompt (${mode})`, async ({ open, page }) => {
    await captureClipboard(page);
    const tp = await open({ host: "Word", mode, selection: "FORTROLIGT INDHOLD I DOKUMENTET", endpoint: { apiKey: "sk-hemmelig-123" } });
    tp.model.reply = () => ({ stream: ["O", "K"] });
    const diag = await check(tp);

    const bridge = mode === "bridge" ? ["bridge:ok"] : [];
    expect(await statuses(tp)).toEqual(["mode:ok", ...bridge, "server:ok", "model:ok", "answer:ok"]);
    await expect(step(tp, "mode")).toContainText(
      mode === "bridge" ? "Via MIAI Bridge. Panelet er indlæst fra https://" : "Direkte forbindelse. Panelet er indlæst fra https://",
    );
    if (mode === "bridge") await expect(step(tp, "bridge")).toContainText(`Bridgen svarer (version ${APP_VERSION}), og adgangstokenet er godkendt.`);
    await expect(step(tp, "server")).toContainText(/http:\/\/127\.0\.0\.1:\d+\/v1 svarer\. Antal modeller: 1\./);
    await expect(step(tp, "model")).toContainText("Der er ikke valgt en standardmodel, så MIAI bruger serverens første: qwen3:4b.");
    await expect(step(tp, "answer")).toContainText(/qwen3:4b svarede\. Første tegn efter \d+,\d s, i alt \d+,\d s\./);
    await expect(diag.getByTestId("diag-summary")).toHaveText(ALL_OK);

    // Ét modelkald med den faste prompt: ingen værktøjer, kort svar og intet fra dokumentet.
    expect(tp.model.requests).toHaveLength(1);
    const sent = tp.model.requests[0] as unknown as Record<string, unknown>;
    expect(sent.messages).toEqual([
      { role: "system", content: "This is a connection test. Reply with only the word OK." },
      { role: "user", content: "OK?" },
    ]);
    expect(sent).toMatchObject({ model: "qwen3:4b", max_tokens: 64 });
    expect(sent.tools).toBeUndefined();

    // Den kopierede tekst har trinene, men hverken token, API-nøgle eller dokumentindhold.
    await diag.getByRole("button", { name: "Kopiér resultat" }).click();
    await expect(diag.getByRole("button", { name: "Kopieret" })).toBeVisible();
    const report = (await copied(page))!;
    expect(report).toContain("MIAI forbindelsestjek");
    expect(report).toContain("[OK] Svar fra modellen: qwen3:4b svarede.");
    if (mode === "bridge") expect(report).toContain(`[OK] MIAI Bridge: Bridgen svarer (version ${APP_VERSION}), og adgangstokenet er godkendt.`);
    expect(report).toMatch(/Panel: https:\/\/[^\s?]+\/taskpane\.html \((direct|bridge)\)/);
    // Adressen står uden forespørgselsdelen, hvor bridgens token ligger.
    expect(report).not.toContain("?");
    expect(report).not.toContain("sk-hemmelig-123");
    expect(report).not.toContain("FORTROLIGT");
    const token = new URL(page.url()).searchParams.get("token");
    if (mode === "bridge") expect(token).toBeTruthy();
    if (token) expect(report).not.toContain(token);
  });
}

test("modelserveren er slukket: tjekket stopper ved serveren med forklaringen, og resten køres ikke", async ({ open }) => {
  const tp = await open({ host: "Word", selection: "Tekst" });
  await tp.tab("Indstillinger");
  await tp.model.stop();
  const diag = await check(tp);

  expect(await statuses(tp)).toEqual(["mode:ok", "server:fail", "model:skipped", "answer:skipped"]);
  await expect(step(tp, "server")).toContainText("Endpointen svarer ikke. Kører værktøjet, og er adressen rigtig (inkl. /v1)?");
  await expect(step(tp, "server")).toContainText("Start værktøjet, fx Ollama eller LM Studio, og tjek, at adressen og porten passer.");
  await expect(diag.getByTestId("diag-summary")).toHaveText("Kæden stopper ved: Modelserver.");
  expect(tp.model.requests).toHaveLength(0);
});

for (const mode of ["direct", "bridge"] as const) {
  test(`en valgt model, der ikke findes på serveren: tjekket stopper ved modellen og viser serverens modeller (${mode})`, async ({ open }) => {
    const tp = await open({ host: "Word", mode, selection: "Tekst", models: ["qwen3:4b", "qwen3:32b"], settings: { defaultModel: "gemma3:27b" } });
    const diag = await check(tp);

    expect((await statuses(tp)).slice(-3)).toEqual(["server:ok", "model:fail", "answer:skipped"]);
    await expect(step(tp, "model")).toContainText("Valgt i MIAI, men findes ikke på serveren: gemma3:27b.");
    await expect(step(tp, "model")).toContainText("Serveren har: qwen3:4b, qwen3:32b");
    await expect(step(tp, "model")).toContainText("Vælg en af serverens modeller under Indstillinger → Modeller, og gem.");
    await expect(diag.getByTestId("diag-summary")).toHaveText("Kæden stopper ved: Model.");
    expect(tp.model.requests).toHaveLength(0);
  });
}

test("modellen fejler: fejlen forklares, og serverens egen besked vises som detalje", async ({ open }) => {
  const tp = await open({ host: "Word", selection: "Tekst" });
  tp.model.reply = () => ({ status: 404, error: "model 'qwen3:4b' not found" });
  await check(tp);

  expect(await statuses(tp)).toEqual(["mode:ok", "server:ok", "model:ok", "answer:fail"]);
  await expect(step(tp, "answer")).toContainText("Modellen eller adressen findes ikke");
  await expect(step(tp, "answer")).toContainText("model 'qwen3:4b' not found");
});

for (const mode of ["direct", "bridge"] as const) {
  test(`Excel: =MIAI.ASK er registreret, og et kald gennem køen svarer (${mode})`, async ({ open }) => {
    const tp = await open({ ...EXCEL, mode, customFunctions: true });
    const diag = await check(tp);

    expect((await statuses(tp)).slice(-2)).toEqual(["answer:ok", "functions:ok"]);
    await expect(step(tp, "functions")).toContainText(/=MIAI\.ASK er registreret her, og et kald gennem køen svarede efter \d+,\d s\./);
    await expect(step(tp, "functions")).toContainText("kan Excel være knyttet til en anden installation af MIAI");
    await expect(diag.getByTestId("diag-summary")).toHaveText(ALL_OK);
    // To kald med samme faste prompt: ét direkte og ét gennem funktionernes kø. Cachen er urørt.
    expect(tp.model.requests).toHaveLength(2);
    expect(tp.model.requests[1].messages).toEqual(tp.model.requests[0].messages);
    await tp.section("Excel-funktioner");
    await expect(tp.page.getByText(/^0 svar i cachen/)).toBeVisible();
  });
}

test("Excel uden regnearksfunktionerne i manifestet: det siges, men er ikke en fejl", async ({ open }) => {
  const tp = await open(EXCEL);
  const diag = await check(tp);

  expect((await statuses(tp)).slice(-2)).toEqual(["answer:ok", "functions:info"]);
  await expect(step(tp, "functions")).toContainText("Denne installation af MIAI har ikke regnearksfunktionerne med");
  await expect(diag.getByTestId("diag-summary")).toHaveText(ALL_OK);
  expect(tp.model.requests).toHaveLength(1);
});

test("kan udklipsholderen ikke bruges, vises teksten, så den kan kopieres i hånden", async ({ open, page }) => {
  await captureClipboard(page, true);
  const tp = await open({ host: "Word", selection: "Tekst" });
  const diag = await check(tp);
  await diag.getByRole("button", { name: "Kopiér resultat" }).click();
  await expect(diag.getByText("Kopiér teksten herunder:")).toBeVisible();
  await expect(diag.getByRole("textbox", { name: "Kopiér resultat" })).toHaveValue(/MIAI forbindelsestjek[\s\S]*\[OK\] Svar fra modellen/);
});

test("Stop afbryder tjekket, mens modellen svarer, og intet vises som fejl", async ({ open }) => {
  const tp = await open({ host: "Word", selection: "Tekst" });
  // Et svar, der varer længe nok til, at der kan trykkes Stop.
  tp.model.reply = () => ({ stream: Array.from({ length: 2_000 }, () => "x") });
  await tp.tab("Indstillinger");
  const diag = tp.page.getByTestId("diag");
  await diag.getByRole("button", { name: "Fejlsøg forbindelsen" }).click();
  await expect(step(tp, "answer")).toHaveAttribute("data-status", "running");
  await diag.getByRole("button", { name: "Stop" }).click();

  await expect(step(tp, "answer")).toHaveAttribute("data-status", "skipped");
  await expect(step(tp, "answer")).toContainText("Stoppet.");
  await expect(diag.getByTestId("diag-summary")).toHaveCount(0);
  await expect(diag.getByRole("button", { name: "Fejlsøg forbindelsen" })).toBeEnabled();
});

test("engelsk brugerflade: knap, trin og sammenfatning er oversat", async ({ open }) => {
  const tp = await open({ host: "Word", selection: "Text", settings: { uiLanguage: "en" } });
  await tp.page.getByRole("tab", { name: "Settings" }).click();
  await tp.page.getByRole("button", { name: "Troubleshoot connection" }).click();
  await expect(tp.page.getByTestId("diag-summary")).toHaveText("Everything works: a call gets all the way to the model and back.");
  await expect(step(tp, "answer")).toContainText(/qwen3:4b answered\. First character after \d+\.\d s, \d+\.\d s in total\./);
});

for (const mode of ["direct", "bridge"] as const) {
  test(`testopgaven er intern: den står ikke under model pr. opgave (${mode})`, async ({ open }) => {
    const tp = await open({ host: "Word", mode, settings: { taskModels: { simplify: "qwen3:4b" } } });
    await tp.tab("Indstillinger");
    await tp.section("Modeller");
    // Listen er åben, når der er valg; den anden skjulte opgave (regnearksfunktionen) kan vælges her.
    await expect(tp.page.getByText("MIAI.ASK (Excel-funktion)", { exact: true })).toBeVisible();
    await expect(tp.page.getByText("Forbindelsestjek", { exact: true })).toHaveCount(0);
  });
}
