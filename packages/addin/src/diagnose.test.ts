import { defaultSettings, Settings, type ProbeResult, type TaskEvent, type TaskRequest } from "@miai/shared";
import { describe, expect, it } from "vitest";
import type { Backend, BackendMode } from "./backend";
import { askConnectionTest, ConnectionTestError } from "./connectionTest";
import { diagnose, diagnosisSteps, firstFailure, formatReport, type DiagStep } from "./diagnose";
import { makeT } from "./i18n";

const t = makeT("da");

/** En backend, hvor testen bestemmer hvert led i kæden. */
function fake(mode: BackendMode = "direct", over: Partial<Settings> = {}) {
  const calls: { id: string; req: TaskRequest }[] = [];
  const state = {
    settings: Settings.parse({ ...defaultSettings(), ...over }),
    health: async (): Promise<unknown> => ({ ok: true, version: "1.2.3", endpoint: { id: "ollama", baseUrl: "x", reachable: true } }),
    probe: { ok: true, models: ["qwen3:4b", "qwen3:32b"] } as ProbeResult,
    events: [{ type: "meta", model: "qwen3:4b", endpoint: "ollama" }, { type: "delta", text: "OK" }, { type: "done" }] as TaskEvent[],
    runFails: undefined as Error | undefined,
  };
  let probes = 0;
  const backend = {
    mode,
    health: () => state.health(),
    settings: async () => ({ settings: state.settings, policy: {}, policySource: "default" }),
    probe: async () => {
      probes++;
      return state.probe;
    },
    runTask: async (id: string, req: TaskRequest, onEvent: (e: TaskEvent) => void) => {
      calls.push({ id, req });
      if (state.runFails) throw state.runFails;
      for (const e of state.events) onEvent(e);
    },
  } as unknown as Backend;
  return { backend, state, calls, probes: () => probes };
}

/** Et ur, der går 250 ms frem, hver gang det aflæses. */
const clock = () => {
  let ms = 0;
  return () => (ms += 250);
};

const run = (f: ReturnType<typeof fake>, extra: Partial<Parameters<typeof diagnose>[0]> = {}) => {
  const seen: DiagStep[] = [];
  return diagnose({
    backend: f.backend,
    t,
    lang: "da",
    host: "word",
    location: "https://miai.example/taskpane.html",
    signal: new AbortController().signal,
    onStep: (s) => seen.push(s),
    now: clock(),
    ...extra,
  }).then((r) => ({ ...r, seen }));
};

const status = (steps: DiagStep[]) => Object.fromEntries(steps.map((s) => [s.id, s.status]));

describe("hvilke trin der gælder", () => {
  it("bridgen kun i bridge-tilstand, regnearksfunktionerne kun i Excel", () => {
    expect(diagnosisSteps("direct", "word")).toEqual(["mode", "server", "model", "answer"]);
    expect(diagnosisSteps("bridge", "word")).toEqual(["mode", "bridge", "server", "model", "answer"]);
    expect(diagnosisSteps("direct", "excel")).toEqual(["mode", "server", "model", "answer", "functions"]);
  });
});

describe("forbindelsestjekket (#101)", () => {
  it("alt virker: hvert trin er OK, og svaret har tid til første tegn og samlet tid", async () => {
    const f = fake();
    const { steps, seen } = await run(f);
    expect(status(steps)).toEqual({ mode: "ok", server: "ok", model: "ok", answer: "ok" });
    expect(firstFailure(steps)).toBeUndefined();
    expect(steps[0].text).toBe("Direkte forbindelse. Panelet er indlæst fra https://miai.example/taskpane.html.");
    expect(steps[1].text).toBe("http://127.0.0.1:11434/v1 svarer. Antal modeller: 2.");
    // Ingen standardmodel valgt: motoren ville tage serverens første, og det siger tjekket.
    expect(steps[2].text).toBe("Der er ikke valgt en standardmodel, så MIAI bruger serverens første: qwen3:4b.");
    expect(steps[3].text).toBe("qwen3:4b svarede. Første tegn efter 0,3 s, i alt 0,5 s.");
    // Panelet får hvert trin at se som "i gang", før resultatet kommer.
    expect(seen.filter((s) => s.status === "running").map((s) => s.id)).toEqual(["mode", "server", "model", "answer", "answer"]);
  });

  it("testkaldet går gennem den faste testopgave med standardmodellen og uden dokumentindhold", async () => {
    const f = fake("direct", { defaultModel: "qwen3:32b" });
    const { steps } = await run(f);
    expect(f.calls).toEqual([{ id: "connection-test", req: { context: { host: "word", text: "" }, params: { prompt: "ok" }, model: "qwen3:32b" } }]);
    expect(steps[2].text).toBe("qwen3:32b findes på serveren.");
  });

  it("modelserveren svarer ikke: tjekket stopper dér med samme forklaring som ved gem, og resten køres ikke", async () => {
    const f = fake();
    f.state.probe = { ok: false, reason: "absent", message: "connect ECONNREFUSED 127.0.0.1:11434" };
    const { steps } = await run(f);
    expect(status(steps)).toEqual({ mode: "ok", server: "fail", model: "skipped", answer: "skipped" });
    expect(steps[1]).toMatchObject({ text: t("saveAbsent"), detail: "connect ECONNREFUSED 127.0.0.1:11434", hint: t("diagHintAbsent") });
    expect(f.calls).toEqual([]);
    expect(firstFailure(steps)?.id).toBe("server");
  });

  it("CORS, politik og blokeret lokal netværksadgang får hver sin forklaring", async () => {
    const cases: [ProbeResult, string, string][] = [
      [{ ok: false, reason: "cors", message: "m" }, t("saveCors"), t("diagHintCors")],
      [{ ok: false, reason: "policy", message: "m" }, t("err_policy"), t("diagHintPolicy")],
      [{ ok: false, reason: "blocked", message: "m", lna: "denied" }, t("lnaTitle"), t("lnaDenied")],
      [{ ok: false, reason: "blocked", message: "m", lna: "frame" }, t("lnaTitle"), t("lnaFrame")],
      [{ ok: false, reason: "absent", message: "m", lna: "prompt" }, t("saveAbsent"), t("lnaPrompt")],
      [{ ok: false, reason: "http", message: "401" }, t("saveHttp"), t("diagHintHttp")],
    ];
    for (const [probe, text, hint] of cases) {
      const f = fake();
      f.state.probe = probe;
      const { steps } = await run(f);
      expect(steps[1]).toMatchObject({ status: "fail", text, hint });
    }
  });

  it("en valgt model, der ikke findes på serveren, stopper tjekket og viser serverens modeller", async () => {
    const f = fake("direct", { defaultModel: "qwen3:4b", groupModels: { agent: "gemma3:27b" } } as Partial<Settings>);
    const { steps } = await run(f);
    expect(status(steps)).toEqual({ mode: "ok", server: "ok", model: "fail", answer: "skipped" });
    expect(steps[2]).toMatchObject({
      text: "Valgt i MIAI, men findes ikke på serveren: gemma3:27b.",
      detail: "Serveren har: qwen3:4b, qwen3:32b",
      hint: t("diagHintModelMissing"),
    });
    expect(f.calls).toEqual([]);
  });

  it("en server uden modeller stopper ved modellen", async () => {
    const f = fake();
    f.state.probe = { ok: true, models: [] };
    const { steps } = await run(f);
    expect(steps[2]).toMatchObject({ status: "fail", text: t("diagModelNone") });
  });

  it("en lang modelliste afkortes", async () => {
    const f = fake("direct", { defaultModel: "findes-ikke" });
    f.state.probe = { ok: true, models: Array.from({ length: 12 }, (_, i) => `m${i}`) };
    const { steps } = await run(f);
    expect(steps[2].detail).toBe("Serveren har: m0, m1, m2, m3, m4, m5, m6, m7 (+4)");
  });

  it("modellen fejler: motorens kode bliver til en forklaring, og dens egen besked er detaljen", async () => {
    const f = fake();
    f.state.events = [{ type: "error", message: "404 model 'qwen3:4b' not found", code: "UPSTREAM_HTTP", status: 404 }];
    const { steps } = await run(f);
    expect(steps[3]).toMatchObject({ status: "fail", text: t("err_notFound"), detail: "404 model 'qwen3:4b' not found" });
  });

  it("en transportfejl under testkaldet vises som fejl i svaret", async () => {
    const f = fake("bridge");
    f.state.runFails = new Error("Failed to fetch");
    const { steps } = await run(f);
    expect(steps.at(-1)).toMatchObject({ id: "answer", status: "fail", text: t("diagAnswerFailed"), detail: "Failed to fetch" });
  });

  it("et svar uden tekst er ikke en fejl i forbindelsen", async () => {
    const f = fake();
    f.state.events = [{ type: "done" }];
    const { steps } = await run(f);
    expect(steps[3]).toMatchObject({
      status: "ok",
      text: "qwen3:4b svarede efter 0,3 s, men uden tekst. Den kan have brugt testens få tokens på at tænke. Forbindelsen virker.",
    });
  });

  it("en langsom model: tjekket siger, at modellen nok er ved at blive indlæst", async () => {
    const f = fake();
    let release!: () => void;
    const original = f.backend.runTask;
    f.backend.runTask = async (...a) => {
      await new Promise<void>((r) => (release = r));
      return original(...a);
    };
    const seen: DiagStep[] = [];
    const done = run(f, { slowAfterMs: 5, onStep: (s) => seen.push(s) });
    await expect.poll(() => seen.at(-1)?.text).toBe(t("diagAnswerLoading", { model: "qwen3:4b" }));
    release();
    expect(status((await done).steps).answer).toBe("ok");
  });

  it("bridge-tilstand: bridgens svar og version er et trin for sig", async () => {
    const { steps } = await run(fake("bridge"));
    expect(steps.map((s) => s.id)).toEqual(["mode", "bridge", "server", "model", "answer"]);
    expect(steps[0].text).toContain("Via MIAI Bridge");
    expect(steps[1]).toMatchObject({ status: "ok", text: "Bridgen svarer (version 1.2.3), og adgangstokenet er godkendt." });
  });

  it("bridge-tilstand: et afvist token stopper tjekket med vejledningen i at geninstallere", async () => {
    const f = fake("bridge");
    f.state.health = async () => {
      throw Object.assign(new Error("Adgang nægtet"), { code: "TOKEN" });
    };
    const { steps } = await run(f);
    expect(status(steps)).toEqual({ mode: "ok", bridge: "fail", server: "skipped", model: "skipped", answer: "skipped" });
    expect(steps[1]).toMatchObject({ text: t("diagBridgeToken"), hint: t("tokenHelp") });
    expect(f.probes()).toBe(0);
  });

  it("bridge-tilstand: en bridge, der ikke svarer, stopper tjekket", async () => {
    const f = fake("bridge");
    f.state.health = async () => {
      throw new Error("Failed to fetch");
    };
    const { steps } = await run(f);
    expect(steps[1]).toMatchObject({ status: "fail", text: t("diagBridgeDown"), detail: "Failed to fetch", hint: t("diagHintBridge") });
  });

  it("stoppet undervejs: det igangværende trin og resten er ikke kørt, og intet er en fejl", async () => {
    const f = fake();
    const ctrl = new AbortController();
    f.backend.runTask = async () => {
      ctrl.abort();
      throw new Error("aborted");
    };
    const { steps } = await run(f, { signal: ctrl.signal, host: "excel", functions: { declared: true } });
    expect(status(steps)).toEqual({ mode: "ok", server: "ok", model: "ok", answer: "skipped", functions: "skipped" });
    expect(steps[3].text).toBe(t("diagStopped"));
    expect(firstFailure(steps)).toBeUndefined();
  });
});

describe("regnearksfunktionerne i Excel", () => {
  const excel = (functions: Parameters<typeof diagnose>[0]["functions"], f = fake()) => run(f, { host: "excel", functions });

  it("registreret, og et kald gennem køen svarer – med forbeholdet om, at Excel kan kalde en anden installation", async () => {
    const tested: (string | undefined)[] = [];
    const { steps } = await excel({
      declared: true,
      runtime: {
        selfTest: async (model) => {
          tested.push(model);
          return { text: "OK", totalMs: 400 };
        },
      },
    });
    expect(steps.at(-1)).toMatchObject({
      id: "functions",
      status: "ok",
      text: "=MIAI.ASK er registreret her, og et kald gennem køen svarede efter 0,4 s.",
      hint: t("diagFnNote"),
    });
    // Samme model som i trinnet før, så de to tider kan sammenlignes.
    expect(tested).toEqual(["qwen3:4b"]);
  });

  it("med i manifestet, men ikke registreret i panelet, er en fejl", async () => {
    const { steps } = await excel({ declared: true });
    expect(steps.at(-1)).toMatchObject({ status: "fail", text: t("diagFnNotRegistered"), hint: t("diagHintFnNotRegistered") });
  });

  it("et manifest uden funktionerne er kun en oplysning – kæden er ikke brudt", async () => {
    const { steps } = await excel({ declared: false });
    expect(steps.at(-1)).toMatchObject({ status: "info", text: t("diagFnNotDeclared") });
    expect(firstFailure(steps)).toBeUndefined();
  });

  it("et kald gennem køen, der fejler, viser den fejl, cellen ville vise", async () => {
    const { steps } = await excel({
      declared: true,
      runtime: {
        selfTest: async () => {
          throw new Error("MIAI kan ikke nå modellen");
        },
      },
    });
    expect(steps.at(-1)).toMatchObject({ status: "fail", text: t("diagFnFailed"), detail: "MIAI kan ikke nå modellen" });
  });

  it("fejler modellen i trinnet før, køres funktionerne ikke", async () => {
    const f = fake();
    f.state.events = [{ type: "error", message: "boom", code: "UPSTREAM_UNREACHABLE" }];
    let called = false;
    const { steps } = await excel({ declared: true, runtime: { selfTest: async () => ((called = true), { text: "", totalMs: 1 }) } }, f);
    expect(steps.at(-1)).toMatchObject({ id: "functions", status: "skipped" });
    expect(called).toBe(false);
  });
});

describe("testkaldet", () => {
  it("samler teksten, trækker tilbagetrukket tekst fra og måler tiderne", async () => {
    const f = fake();
    f.state.events = [
      { type: "meta", model: "qwen3:4b", endpoint: "ollama" },
      { type: "delta", text: "Søger…" },
      { type: "retract", chars: 6 },
      { type: "delta", text: " OK " },
      { type: "done" },
    ];
    expect(await askConnectionTest(f.backend, "excel", undefined, new AbortController().signal, clock())).toEqual({
      text: "OK",
      model: "qwen3:4b",
      firstMs: 250,
      totalMs: 500,
    });
  });

  it("en fejl fra motoren kastes med kode og status", async () => {
    const f = fake();
    f.state.events = [{ type: "error", message: "nej", code: "UPSTREAM_HTTP", status: 401 }];
    await expect(askConnectionTest(f.backend, "word", "m", new AbortController().signal)).rejects.toMatchObject(
      new ConnectionTestError("nej", "UPSTREAM_HTTP", 401),
    );
  });
});

describe("rapporten til support", () => {
  const steps: DiagStep[] = [
    { id: "mode", status: "ok", text: "Via MIAI Bridge." },
    { id: "server", status: "fail", text: "Endpointen svarede med en fejl.", detail: "401 ugyldig nøgle sk-hemmelig-123", hint: "Tjek API-nøglen." },
    { id: "model", status: "skipped" },
  ];
  const report = (secrets: string[]) =>
    formatReport(steps, {
      t,
      mode: "bridge",
      location: "https://localhost:44321/taskpane.html",
      userAgent: "Mozilla/5.0 Test",
      when: new Date("2026-12-02T20:00:00Z"),
      secrets,
    });

  it("har hvert trin med status, detalje og næste skridt", () => {
    expect(report([])).toBe(
      [
        "MIAI forbindelsestjek · 2026-12-02T20:00:00.000Z",
        "Panel: https://localhost:44321/taskpane.html (bridge)",
        "Browser: Mozilla/5.0 Test",
        "",
        "[OK] Tilstand: Via MIAI Bridge.",
        "[Fejl] Modelserver: Endpointen svarede med en fejl.",
        "    401 ugyldig nøgle sk-hemmelig-123",
        "    → Tjek API-nøglen.",
        "[Ikke kørt] Model",
      ].join("\n"),
    );
  });

  it("fjerner API-nøgle og token, også når en fejlbesked gentager dem", () => {
    const text = report(["sk-hemmelig-123", "tok-abcdef", ""]);
    expect(text).not.toContain("sk-hemmelig-123");
    expect(text).toContain("401 ugyldig nøgle •••");
  });

  it("API-nøglen fra indstillingerne kommer med som hemmelighed, så rapporten kan renses", async () => {
    const f = fake();
    f.state.settings = Settings.parse({ ...defaultSettings(), endpoints: [{ ...defaultSettings().endpoints[0], apiKey: "sk-hemmelig-123" }] });
    expect((await run(f)).secrets).toEqual(["sk-hemmelig-123"]);
  });
});
