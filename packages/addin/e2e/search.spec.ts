import { createServer, type Server } from "node:http";
import { expect, test } from "./fixtures/test";

/** Web-søgning gennem bridgen med selvhostet SearXNG (#12) – hele kæden, uden internet. */

let searx: Server;
let searxUrl = "";
const queries: string[] = [];

test.beforeAll(async () => {
  searx = createServer((req, res) => {
    queries.push(new URL(req.url ?? "/", "http://x").searchParams.get("q") ?? "");
    res.setHeader("content-type", "application/json");
    res.end(JSON.stringify({ results: [{ title: "Ollama 0.9 udgivet", url: "https://ollama.com/blog/0.9", content: "Version 0.9 kom i oktober." }] }));
  });
  await new Promise<void>((r) => searx.listen(0, "127.0.0.1", r));
  searxUrl = `http://127.0.0.1:${(searx.address() as { port: number }).port}`;
});
test.afterAll(() => searx.close());

test("modellen søger via SearXNG; indledningen fra søgerunden fjernes fra svaret", async ({ open }) => {
  const tp = await open({ host: "Word", mode: "bridge", settings: { webSearch: true, search: { provider: "searxng", url: searxUrl } } });
  tp.model.reply = (b) =>
    b.messages.some((m) => m.role === "tool")
      ? { stream: ["Ifølge ollama.com kom version 0.9 i oktober."] }
      : { text: "Lad mig søge efter det. ", toolCall: { name: "web_search", args: { query: "ollama nyeste version" } } };

  await tp.tab("Chat");
  await tp.page.getByPlaceholder("Spørg om dit dokument…").fill("Hvad er nyeste Ollama-version?");
  await tp.page.keyboard.press("Enter");
  await expect(tp.page.getByText("Ifølge ollama.com kom version 0.9 i oktober.")).toBeVisible();
  await expect(tp.page.getByText(/Lad mig søge/)).toHaveCount(0); // trukket tilbage (retract)

  expect(queries).toContain("ollama nyeste version"); // bridgen søgte hos SearXNG, ikke DuckDuckGo
  const toolMsg = tp.model.lastRequest!.messages.find((m) => m.role === "tool");
  expect(toolMsg?.content).toContain("https://ollama.com/blog/0.9");
  expect(tp.model.requests[0].tools).toBeDefined(); // værktøjet tilbydes, når søgning er slået til
});

test("opslag, der skal ind i arket, går til chatten og søger – ikke til agenten, som ikke kan søge", async ({ open }) => {
  const tp = await open({
    host: "Excel",
    apiSets: { ExcelApi: "1.10" },
    excel: { sheet: "Ark1", values: [["Note"]] },
    mode: "bridge",
    settings: { webSearch: true, search: { provider: "searxng", url: searxUrl } },
  });
  tp.model.reply = (b) =>
    b.messages.some((m) => m.role === "tool")
      ? { stream: ["Kurserne i dag:\n\n| Valuta | Kurs |\n|---|---:|\n| EUR | 7.46 |\n| USD | 6.41 |"] }
      : { toolCall: { name: "web_search", args: { query: "valutakurser i dag" } } };

  await tp.tab("Chat");
  await tp.page.getByPlaceholder("Spørg om dit dokument…").fill("Slå valutakurserne op og sæt dem ind i arket");
  await tp.page.keyboard.press("Enter");
  await expect(tp.page.getByText("Kurserne i dag:")).toBeVisible();

  // Chatten svarede (med søgning) – agenten blev ikke spurgt.
  expect(queries).toContain("valutakurser i dag");
  expect(tp.model.requests.every((r) => !String(r.messages[0].content).includes("You are in agent mode"))).toBe(true);
  expect(tp.model.requests[0].messages[0].content).toContain("When the user asks you to find or look up information and put it into the document");
  // Tallene kan nu skrives i cellerne eller gives videre til agenten.
  await expect(tp.page.getByRole("button", { name: "Skriv i celler" })).toBeVisible();
  await expect(tp.page.getByRole("button", { name: "Gør det med agenten" })).toBeVisible();
});

test("uden websøgning går samme ønske stadig til agenten", async ({ open }) => {
  const tp = await open({
    host: "Excel",
    apiSets: { ExcelApi: "1.10" },
    excel: { sheet: "Ark1", values: [["Note"]] },
    mode: "bridge",
    settings: { webSearch: false },
  });
  tp.model.reply = () => ({ json: JSON.stringify({ summary: "Jeg kan ikke hente kurserne – bed chatten finde dem først.", actions: [] }) });
  await tp.tab("Chat");
  await tp.page.getByPlaceholder("Spørg om dit dokument…").fill("Slå valutakurserne op og sæt dem ind i arket");
  await tp.page.keyboard.press("Enter");
  await expect(tp.page.getByText("Jeg kan ikke hente kurserne – bed chatten finde dem først.")).toBeVisible();
  expect(tp.model.lastRequest!.messages[0].content).toContain("You are in agent mode");
});
