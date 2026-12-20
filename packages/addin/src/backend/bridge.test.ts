import { afterEach, describe, expect, it, vi } from "vitest";
import type { Endpoint, ExportSheetRequest, Settings, TaskRequest, UserTaskFile } from "@miai/shared";
import { BridgeBackend, BridgeError } from "./bridge";

/** Erstatter fetch med et fast svar og giver adgang til de kald, backenden lavede. */
function mockFetch(status = 200, body: unknown = { ok: true }, statusText = "") {
  const fetch = vi.fn(
    async (_url: string, _init?: RequestInit) =>
      new Response(typeof body === "string" ? body : JSON.stringify(body), { status, statusText, headers: { "content-type": "application/json" } }),
  );
  vi.stubGlobal("fetch", fetch);
  return fetch;
}

afterEach(() => vi.unstubAllGlobals());

describe("BridgeBackend: headere", () => {
  it("deleteUserTask sender DELETE uden krop og uden content-type", async () => {
    const fetch = mockFetch();
    await new BridgeBackend().deleteUserTask("pris tilbud");
    const [url, init] = fetch.mock.calls[0];
    expect(url).toBe("/api/user-tasks/pris%20tilbud");
    expect(init).toMatchObject({ method: "DELETE", headers: { "x-miai": "1" } });
    expect(init?.body).toBeUndefined();
    expect(init?.headers).not.toHaveProperty("content-type");
  });

  // Fastify afviser en tom krop med 400, når content-type er application/json – gælder alle kald, der ikke er GET.
  it("intet kald uden krop sender content-type, og alle kald med krop gør", async () => {
    const fetch = mockFetch();
    const api = new BridgeBackend();
    const ep = {} as Endpoint;
    await api.health();
    await api.models("mock");
    await api.settings();
    await api.saveSettings({} as Settings);
    await api.tasks();
    await api.userTasks();
    await api.saveUserTask({ id: "x" } as UserTaskFile);
    await api.deleteUserTask("x");
    await api.probe(ep);
    await api.modelDetails(ep, "m");
    await api.audit();
    await api.exportSheet({} as ExportSheetRequest);
    await api.extractFile(new File(["abc"], "a.pdf"));
    await api.knowledge.status();
    await api.knowledge.reindex();
    await api.knowledge.chunk(1);
    await api.knowledge.open(1);
    await api.runTask("simplify", {} as TaskRequest, () => {}, new AbortController().signal);

    expect(fetch.mock.calls.length).toBe(18);
    for (const [url, init] of fetch.mock.calls) {
      const method = init?.method ?? "GET";
      const hasType = "content-type" in ((init?.headers ?? {}) as Record<string, string>);
      if (method === "GET") expect(init?.body, `${method} ${url}`).toBeUndefined();
      else expect(hasType, `${method} ${url}`).toBe(init?.body !== undefined);
    }
  });
});

describe("BridgeBackend: fejl fra bridgen", () => {
  it("bridgens egne fejl giver forklaringen fra error og koden", async () => {
    mockFetch(409, { error: "Opgaven er defineret af din organisation og kan ikke slettes.", code: "MACHINE" });
    const err = await new BridgeBackend().deleteUserTask("x").catch((e: unknown) => e);
    expect(err).toBeInstanceOf(BridgeError);
    expect(err).toMatchObject({ message: "Opgaven er defineret af din organisation og kan ikke slettes.", code: "MACHINE" });
  });

  it("Fastifys egne fejl giver forklaringen fra message – ikke kun statusteksten", async () => {
    mockFetch(400, {
      statusCode: 400,
      code: "FST_ERR_CTP_EMPTY_JSON_BODY",
      error: "Bad Request",
      message: "Body cannot be empty when content-type is set to 'application/json'",
    });
    const err = await new BridgeBackend().deleteUserTask("x").catch((e: unknown) => e);
    expect(err).toMatchObject({ message: "Body cannot be empty when content-type is set to 'application/json'", code: "FST_ERR_CTP_EMPTY_JSON_BODY" });
  });

  it("et svar uden JSON giver statuskode og -tekst", async () => {
    mockFetch(502, "<html>Bad Gateway</html>", "Bad Gateway");
    const err = await new BridgeBackend().userTasks().catch((e: unknown) => e);
    expect(err).toMatchObject({ message: "502 Bad Gateway" });
  });
});
