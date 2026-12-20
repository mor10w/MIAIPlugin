import type { Page } from "@playwright/test";
import { expect, test, type Taskpane } from "./fixtures/test";

/** Egne opgaver i bridge-tilstand: opgaven gemmes som fil af bridgen og kan slettes igen fra panelet. */

/** Opretter en egen opgave i panelet og venter på, at den står i listen. */
async function createTask(tp: Taskpane, id: string, name: string): Promise<void> {
  await tp.tab("Egne opgaver");
  await tp.page.getByRole("button", { name: "Ny opgave" }).click();
  await tp.page.getByLabel("Id (lille bogstaver/bindestreger)").fill(id);
  await tp.page.getByLabel("Navn (dansk)").fill(name);
  await tp.page.getByRole("checkbox", { name: "Word" }).check();
  await tp.page.getByLabel("Brugerskabelon").fill("Skriv et tilbud:\n{{selection}}");
  await tp.page.getByRole("button", { name: "Gem" }).click();
  await expect(tp.page.getByText("Gemt.")).toBeVisible();
  await expect(tp.page.getByText(name, { exact: true })).toBeVisible();
}

/** Bridgens egen liste over egne opgaver (uden om panelet), med de headere task pane bruger til kald uden krop. */
async function storedTaskIds(page: Page): Promise<string[]> {
  const res = await page.request.get(new URL("/api/user-tasks", page.url()).href, { headers: apiHeaders(page) });
  expect(res.ok()).toBe(true);
  return ((await res.json()) as { spec: { id: string } }[]).map((x) => x.spec.id);
}

function apiHeaders(page: Page): Record<string, string> {
  return { "x-miai": "1", "x-miai-token": new URL(page.url()).searchParams.get("token") ?? "" };
}

test("bridge: en egen opgave kan oprettes og slettes, og er væk efter genindlæsning", async ({ open }) => {
  const tp = await open({ host: "Word", mode: "bridge" });
  await createTask(tp, "pris-tilbud", "Pris-tilbud");
  expect(await storedTaskIds(tp.page)).toEqual(["pris-tilbud"]);

  tp.page.once("dialog", (d) => void d.accept());
  await tp.page.getByRole("button", { name: "Slet" }).click();

  await expect(tp.page.getByText("Ingen egne opgaver endnu")).toBeVisible();
  // Beskeden fra oprettelsen ("Gemt.") bliver ikke stående, og der er ingen fejl.
  await expect(tp.page.getByText("Gemt.")).toHaveCount(0);
  await expect(tp.page.getByText("Pris-tilbud", { exact: true })).toHaveCount(0);
  expect(await storedTaskIds(tp.page)).toEqual([]);

  await tp.page.reload();
  await expect(tp.page.getByText("Via MIAI Bridge")).toBeVisible();
  await tp.tab("Egne opgaver");
  await expect(tp.page.getByText("Ingen egne opgaver endnu")).toBeVisible();
  await expect(tp.page.getByText("Pris-tilbud", { exact: true })).toHaveCount(0);
});

test("bridge: afviser bridgen sletningen, ser brugeren dens fejl, og listen opdateres", async ({ open }) => {
  const tp = await open({ host: "Word", mode: "bridge" });
  await createTask(tp, "pris-tilbud", "Pris-tilbud");

  // Opgaven forsvinder bag om panelet (fx slettet fra et andet Office-program) – bridgen svarer 404.
  const gone = await tp.page.request.delete(new URL("/api/user-tasks/pris-tilbud", tp.page.url()).href, { headers: apiHeaders(tp.page) });
  expect(gone.ok()).toBe(true);

  tp.page.once("dialog", (d) => void d.accept());
  await tp.page.getByRole("button", { name: "Slet" }).click();

  await expect(tp.page.getByText("Opgaven findes ikke.")).toBeVisible();
  await expect(tp.page.getByText("Ingen egne opgaver endnu")).toBeVisible();
});

test("bridge: en fejl uden bridgens eget fejlformat vises med sin forklaring", async ({ open }) => {
  const tp = await open({ host: "Word", mode: "bridge" });
  await createTask(tp, "pris-tilbud", "Pris-tilbud");

  // Fastifys egne fejl (fx en afvist krop) har forklaringen i "message" og kun statusteksten i "error".
  await tp.page.route("**/api/user-tasks/pris-tilbud", (route) =>
    route.request().method() === "DELETE"
      ? route.fulfill({
          status: 400,
          contentType: "application/json",
          body: JSON.stringify({ statusCode: 400, code: "FST_ERR_CTP_EMPTY_JSON_BODY", error: "Bad Request", message: "Body cannot be empty" }),
        })
      : route.continue(),
  );

  tp.page.once("dialog", (d) => void d.accept());
  await tp.page.getByRole("button", { name: "Slet" }).click();

  await expect(tp.page.getByText("Body cannot be empty")).toBeVisible();
  // Opgaven er ikke slettet og står stadig i listen.
  await expect(tp.page.getByText("Pris-tilbud", { exact: true })).toBeVisible();
  expect(await storedTaskIds(tp.page)).toEqual(["pris-tilbud"]);
});
