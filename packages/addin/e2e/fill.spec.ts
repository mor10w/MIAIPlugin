import { expect, test, type Taskpane } from "./fixtures/test";
import type { ChatRequestBody, ModelReply } from "./fixtures/servers";

/**
 * Udfyld efter eksempel (#103): en kolonne udfyldes række for række i portioner. De første rækker
 * vises som forhåndsvisning og skal godkendes; resten køres med fremdrift og stop, og værdierne
 * skrives som ét fortryd-trin med markering af cellerne.
 */

type Sheet = { values: (string | number)[][]; formats: Record<string, { fill?: string }> };
const sheet = (tp: Taskpane) => tp.page.evaluate(() => (window as unknown as { __miai: { sheet: () => Sheet } }).__miai.sheet());
const undoGroups = (tp: Taskpane) => tp.page.evaluate(() => (window as unknown as { __miai: { undoGroups: () => number } }).__miai.undoGroups());
/** Fyldfarven, de udfyldte celler markeres med (MARK_COLOR i excelChanges.ts). */
const MARK = "#FFF2CC";

/** Tre udfyldte rækker som eksempler og `empty` rækker uden kategori. Lige rækker er mad, ulige transport. */
const workbook = (empty: number) => ({
  sheet: "Ark1",
  values: [
    ["Tekst", "Beløb", "Kategori"],
    ["Rema 1000", 132, "Mad"],
    ["Movia månedskort", 440, "Transport"],
    ["Netto", 99, "Mad"],
    ...Array.from({ length: empty }, (_, i) => [(i + 5) % 2 === 0 ? `Føtex ${i + 5}` : `DSB ${i + 5}`, 100 + i, ""]),
  ] as (string | number)[][],
});
const expected = (row: number) => (row % 2 === 0 ? "Mad" : "Transport");

/** Rækkenumrene i en forespørgsel til modellen. Ved motorens genforsøg står fejlbeskeden sidst, så rækkerne findes i beskeden med dem. */
const rowsIn = (body: ChatRequestBody) => {
  const content = body.messages.find((m) => m.role === "user" && m.content.includes("Rows to fill"))!.content;
  return [...content.split("Rows to fill")[1].matchAll(/"row":(\d+)/g)].map((m) => Number(m[1]));
};
/** Modellen svarer rigtigt på alle rækker. */
const answer = (body: ChatRequestBody, value: (row: number) => string = expected): ModelReply => ({
  json: JSON.stringify({ rows: rowsIn(body).map((row) => ({ row, value: value(row) })) }),
});
const column = (s: Sheet, c: number) => s.values.map((r) => r[c]);

async function openFill(tp: Taskpane) {
  await tp.page.getByRole("button", { name: "Udfyld efter eksempel", exact: true }).click();
  await expect(tp.page.getByTestId("fill-source")).toBeVisible();
}

for (const mode of ["direct", "bridge"] as const) {
  test(`forhåndsvisningen skal godkendes, før resten køres i portioner og skrives som ét fortryd-trin (${mode})`, async ({ open }) => {
    const tp = await open({ host: "Excel", mode, apiSets: { ExcelApi: "1.20" }, excel: workbook(45) });
    tp.model.reply = (body) => answer(body);
    const before = await sheet(tp);

    await openFill(tp);
    await expect(tp.page.getByTestId("fill-source")).toHaveText("Markering: Ark1!A1:C49 · 48 rækker");
    await expect(tp.page.getByTestId("fill-target")).toHaveText("C · Kategori");
    await expect(tp.page.getByTestId("fill-inputs")).toHaveText("A · Tekst, B · Beløb");
    await expect(tp.page.getByTestId("fill-summary")).toHaveText("Tomme rækker, der udfyldes: 45 · Udfyldte rækker: 3, heraf bruges 3 som eksempler");
    await tp.page.getByRole("textbox", { name: "Hvad skal kolonnen indeholde?" }).fill("Kategorisér som Mad eller Transport");

    // Forhåndsvisning: ét kald med de første 10 rækker. Intet er skrevet i arket.
    await tp.page.getByRole("button", { name: "Forhåndsvis" }).click();
    const preview = tp.page.getByTestId("fill-preview");
    await expect(preview.locator("tbody tr")).toHaveCount(10);
    await expect(preview.locator("tbody tr").first()).toHaveText("5DSB 5Transport");
    await expect(tp.page.getByText("Intet er skrevet i arket endnu. Ser værdierne rigtige ud?")).toBeVisible();
    await expect(tp.page.getByTestId("fill-rest")).toContainText("Rækker tilbage: 35");
    expect(tp.model.requests).toHaveLength(1);
    expect(await sheet(tp)).toEqual(before);
    expect(await undoGroups(tp)).toBe(0);

    // Forespørgslen: rækkerne og eksemplerne som data, struktureret output og ingen tilfældighed.
    const first = tp.model.requests[0];
    expect(rowsIn(first)).toEqual([5, 6, 7, 8, 9, 10, 11, 12, 13, 14]);
    const user = first.messages.at(-1)!.content;
    expect(user).toContain("Instruction: Kategorisér som Mad eller Transport");
    expect(user).toContain('{"Tekst":"Rema 1000","Beløb":"132","Kategori":"Mad"}');
    expect(user).toContain('{"row":5,"Tekst":"DSB 5","Beløb":"100"}');
    expect(first.messages[0].content).toContain('The column to fill is "Kategori".');
    expect(first.response_format?.type).toBe("json_schema");
    expect(first.temperature).toBe(0);
    expect(first.tools).toBeUndefined();

    // Godkendt: resten køres i portioner på 20, og alt skrives til sidst.
    await tp.page.getByRole("button", { name: "Godkend og udfyld resten" }).click();
    const outcome = tp.page.getByTestId("fill-outcome");
    await expect(outcome).toContainText("Rækker udfyldt i kolonne C: 45. Cellerne er markeret med gult.");
    expect(tp.model.requests.map((r) => rowsIn(r).length)).toEqual([10, 20, 15]);

    const after = await sheet(tp);
    expect(column(after, 2)).toEqual(["Kategori", "Mad", "Transport", "Mad", ...Array.from({ length: 45 }, (_, i) => expected(i + 5))]);
    // Kun målkolonnen er rørt, og værdierne er værdier – ikke formler.
    expect(column(after, 0)).toEqual(column(before, 0));
    expect(column(after, 1)).toEqual(column(before, 1));
    // Ét trin i Excels egen fortryd (ExcelApi 1.20), og de udfyldte celler er markeret.
    expect(await undoGroups(tp)).toBe(1);
    await expect(outcome).toContainText("Du kan også fortryde det hele med ét Ctrl+Z i Excel.");
    const marked = Object.entries(after.formats).filter(([, f]) => f.fill === MARK);
    expect(marked).toHaveLength(45);
    expect(marked.map(([cell]) => cell)).toContain("C49");
    expect(after.formats.C4?.fill).toBeUndefined();

    // Fortryd tømmer cellerne igen og fjerner markeringen.
    await outcome.getByRole("button", { name: "Fortryd" }).click();
    await expect(outcome).toContainText("Fortrudt.");
    expect(await sheet(tp)).toEqual(before);
  });

  test(`stop undervejs efterlader de rækker, der er nået, og ét fortryd (${mode})`, async ({ open }) => {
    const tp = await open({ host: "Excel", mode, excel: workbook(45) });
    // De to første portioner svarer straks; den tredje er langsom, så der kan trykkes Stop imens.
    tp.model.reply = (body) =>
      tp.model.requests.length <= 2
        ? answer(body)
        : { stream: (JSON.stringify({ rows: rowsIn(body).map((row) => ({ row, value: expected(row) })) }).match(/.{1,40}/g) ?? []) as string[], delayMs: 400 };
    const before = await sheet(tp);

    await openFill(tp);
    await tp.page.getByRole("button", { name: "Forhåndsvis" }).click();
    await tp.page.getByRole("button", { name: "Godkend og udfyld resten" }).click();
    await expect(tp.page.getByTestId("fill-progress")).toContainText("30 af 45 rækker");
    await tp.page.getByRole("button", { name: "Stop" }).click();

    const outcome = tp.page.getByTestId("fill-outcome");
    await expect(outcome).toContainText("Rækker udfyldt i kolonne C: 30.");
    await expect(outcome).toContainText("Kørslen blev stoppet. Rækker, der ikke nåede at blive udfyldt: 15.");
    const after = await sheet(tp);
    expect(column(after, 2).slice(4, 34)).toEqual(Array.from({ length: 30 }, (_, i) => expected(i + 5)));
    expect(column(after, 2).slice(34)).toEqual(Array.from({ length: 15 }, () => ""));
    // Uden ExcelApi 1.20 er der intet løfte om ét Ctrl+Z; MIAI's egen Fortryd tager det hele.
    await expect(outcome).not.toContainText("Ctrl+Z");
    await outcome.getByRole("button", { name: "Fortryd" }).click();
    await expect(outcome).toContainText("Fortrudt.");
    expect(await sheet(tp)).toEqual(before);
  });
}

test("stop under forhåndsvisningen skriver intet, og en kasseret forhåndsvisning heller ikke", async ({ open }) => {
  const tp = await open({ host: "Excel", excel: workbook(12) });
  tp.model.reply = (body) => ({
    stream: (JSON.stringify({ rows: rowsIn(body).map((row) => ({ row, value: expected(row) })) }).match(/.{1,30}/g) ?? []) as string[],
    delayMs: 300,
  });
  const before = await sheet(tp);

  await openFill(tp);
  await tp.page.getByRole("button", { name: "Forhåndsvis" }).click();
  await expect(tp.page.getByText("Udfylder de første 10 rækker som forhåndsvisning…")).toBeVisible();
  await tp.page.getByRole("button", { name: "Stop" }).click();
  await expect(tp.page.getByRole("button", { name: "Forhåndsvis" })).toBeEnabled();
  await expect(tp.page.getByTestId("fill-preview")).toHaveCount(0);

  tp.model.reply = (body) => answer(body);
  await tp.page.getByRole("button", { name: "Forhåndsvis" }).click();
  await expect(tp.page.getByTestId("fill-preview")).toBeVisible();
  await tp.page.getByRole("button", { name: "Kassér" }).click();
  await expect(tp.page.getByTestId("fill-preview")).toHaveCount(0);
  expect(await sheet(tp)).toEqual(before);
  expect(await undoGroups(tp)).toBe(0);
});

test("ugyldigt JSON og rækker, modellen ikke kan afgøre, springes over i stedet for at blive gættet", async ({ open }) => {
  const tp = await open({ host: "Excel", excel: workbook(30) });
  tp.model.reply = (body) => {
    const rows = rowsIn(body);
    // Anden portion (række 15–34): modellen svarer med almindelig tekst, også ved motorens genforsøg.
    if (rows[0] === 15) return { json: "Her er kategorierne: Mad, Transport, Mad …" };
    // Forhåndsvisningen: række 6 kan ikke afgøres, række 7 mangler, og række 8 står to gange med hver sin værdi.
    return {
      json: JSON.stringify({
        rows: rows.flatMap((row) =>
          row === 6
            ? [{ row, value: "" }]
            : row === 7
              ? []
              : row === 8
                ? [
                    { row, value: "Mad" },
                    { row, value: "Transport" },
                  ]
                : [{ row, value: expected(row) }],
        ),
      }),
    };
  };

  await openFill(tp);
  await tp.page.getByRole("button", { name: "Forhåndsvis" }).click();
  const preview = tp.page.getByTestId("fill-preview");
  await expect(preview.locator("tbody tr").nth(1)).toContainText("sprunget over: kunne ikke afgøres");
  await expect(preview.locator("tbody tr").nth(2)).toContainText("sprunget over: mangler i svaret");
  await expect(preview.locator("tbody tr").nth(3)).toContainText("sprunget over: modstridende svar");

  await tp.page.getByRole("button", { name: "Godkend og udfyld resten" }).click();
  const outcome = tp.page.getByTestId("fill-outcome");
  // 30 rækker: 3 i forhåndsvisningen og hele portionen på 20 er sprunget over.
  await expect(outcome).toContainText("Rækker udfyldt i kolonne C: 7.");
  await expect(outcome).toContainText("Rækker sprunget over og ladt tomme: 23 (række 6, 7, 8, 15, 16, 17, 18, 19, 20, 21, 22, 23 …).");
  // Motoren prøver et ugyldigt svar én gang til, før portionen opgives: 1 + 2 kald.
  expect(tp.model.requests).toHaveLength(3);

  const after = await sheet(tp);
  const c = column(after, 2);
  expect(c.slice(4, 14)).toEqual(["Transport", "", "", "", "Transport", "Mad", "Transport", "Mad", "Transport", "Mad"]);
  expect(c.slice(14)).toEqual(Array.from({ length: 20 }, () => ""));
  // Kun de udfyldte celler er markeret.
  expect(Object.values(after.formats).filter((f) => f.fill === MARK)).toHaveLength(7);
});

test("en værdi fra modellen bliver aldrig til en formel, og tal skrives som tal, når eksemplerne er tal", async ({ open }) => {
  const tp = await open({
    host: "Excel",
    excel: {
      sheet: "Ark1",
      values: [
        ["Linje", "Timer"],
        ["Support, 5 timer", 5],
        ["Kursus, 2 timer", 2],
        ["Rådgivning, 12 timer", ""],
        ["Workshop, 3,5 timer", ""],
        ["Ondsindet", ""],
      ],
    },
  });
  tp.model.reply = (body) => answer(body, (row) => (row === 4 ? "12" : row === 5 ? "3,5" : '=HYPERLINK("http://ond.example")'));

  await openFill(tp);
  await tp.page.getByRole("button", { name: "Forhåndsvis" }).click();
  await tp.page.getByRole("button", { name: "Godkend og skriv i arket" }).click();
  await expect(tp.page.getByTestId("fill-outcome")).toContainText("Rækker udfyldt i kolonne B: 3.");
  expect(column(await sheet(tp), 1)).toEqual(["Timer", 5, 2, 12, 3.5, '\'=HYPERLINK("http://ond.example")']);
});

test("uden struktureret output forklares hvorfor, og modellen kaldes ikke", async ({ open }) => {
  const tp = await open({ host: "Excel", excel: workbook(5), endpoint: { structuredOutput: "none" } });
  await openFill(tp);
  await expect(tp.page.getByText(/Udfyld efter eksempel kræver struktureret output \(JSON\)/)).toBeVisible();
  await expect(tp.page.getByRole("button", { name: "Forhåndsvis" })).toBeDisabled();
  expect(tp.model.requests).toHaveLength(0);
});

test("politikkens loft over antal rækker: kun så mange rækker køres og skrives", async ({ open }) => {
  const tp = await open({ host: "Excel", excel: workbook(40), orgConfig: { policy: { fillMaxRows: 15 } } });
  tp.model.reply = (body) => answer(body);

  await openFill(tp);
  await expect(
    tp.page.getByText("Der kan højst udfyldes 15 rækker pr. kørsel. De første 15 af de 40 tomme rækker udfyldes nu. Kør igen for resten."),
  ).toBeVisible();
  await tp.page.getByRole("button", { name: "Forhåndsvis" }).click();
  await tp.page.getByRole("button", { name: "Godkend og udfyld resten" }).click();
  await expect(tp.page.getByTestId("fill-outcome")).toContainText("Rækker udfyldt i kolonne C: 15.");
  expect(tp.model.requests.map((r) => rowsIn(r).length)).toEqual([10, 5]);
  expect(column(await sheet(tp), 2).filter((v) => v === "").length).toBe(25);

  // Udfyld flere: markeringen læses igen, og de næste 15 tomme rækker står for tur.
  await tp.page.getByRole("button", { name: "Udfyld flere" }).click();
  await expect(tp.page.getByTestId("fill-summary")).toHaveText("Tomme rækker, der udfyldes: 25 · Udfyldte rækker: 18, heraf bruges 5 som eksempler");
});

test("slået fra af organisationen: ingen kørsel", async ({ open }) => {
  const tp = await open({ host: "Excel", excel: workbook(5), orgConfig: { policy: { fillMaxRows: 0 } } });
  await openFill(tp);
  await expect(tp.page.getByText("Udfyld efter eksempel er slået fra af din organisation.")).toBeVisible();
  await expect(tp.page.getByRole("button", { name: "Forhåndsvis" })).toBeDisabled();
});

test("uden instruktion og uden eksempler bedes brugeren om et mønster", async ({ open }) => {
  const tp = await open({
    host: "Excel",
    excel: {
      sheet: "Ark1",
      values: [
        ["Tekst", "Kategori"],
        ["Rema 1000", ""],
        ["DSB", ""],
      ],
    },
  });
  await openFill(tp);
  await expect(tp.page.getByText("Skriv, hvad kolonnen skal indeholde, eller udfyld et par rækker selv, så MIAI har et mønster at følge.")).toBeVisible();
  await expect(tp.page.getByRole("button", { name: "Forhåndsvis" })).toBeDisabled();
  await tp.page.getByRole("textbox", { name: "Hvad skal kolonnen indeholde?" }).fill("Mad eller Transport");
  await expect(tp.page.getByRole("button", { name: "Forhåndsvis" })).toBeEnabled();
});

test("en helt udfyldt kolonne har intet at udfylde", async ({ open }) => {
  const tp = await open({
    host: "Excel",
    excel: {
      sheet: "Ark1",
      values: [
        ["Tekst", "Kategori"],
        ["Rema 1000", "Mad"],
        ["DSB", "Transport"],
      ],
    },
  });
  await openFill(tp);
  await expect(tp.page.getByTestId("fill-summary")).toHaveText("Der er ingen tomme celler at udfylde i den valgte kolonne.");
  await expect(tp.page.getByRole("button", { name: "Forhåndsvis" })).toBeDisabled();
});
