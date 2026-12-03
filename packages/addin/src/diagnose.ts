import type { HostKind, ProbeResult } from "@miai/shared";
import type { Backend, BackendMode } from "./backend";
import type { CellRuntime } from "./cell/functions";
import { askConnectionTest, ConnectionTestError } from "./connectionTest";
import { describeError } from "./errorText";
import type { Lang, T } from "./i18n";

/**
 * Forbindelsestjekket (#101): går kæden fra panelet til modellen igennem trin for trin og stopper
 * ved det første, der fejler, så brugeren kan se, hvor et kald bliver væk – uden en terminal.
 *
 * Alt går gennem den almindelige backend, så tjekket ser det samme som en opgave: samme gemte
 * indstillinger, samme politik (allowedHosts) og samme vej i direkte tilstand og via bridgen.
 * Det eneste, der sendes til modellen, er testopgavens faste prompt – aldrig dokumentindhold.
 */

export type DiagStepId = "mode" | "bridge" | "server" | "model" | "answer" | "functions";

/** info: trinnet er kørt og siger noget, brugeren bør vide, men kæden er ikke brudt. skipped: ikke kørt. */
export type DiagStatus = "running" | "ok" | "info" | "fail" | "skipped";

export interface DiagStep {
  id: DiagStepId;
  status: DiagStatus;
  /** Hvad trinnet fandt. */
  text?: string;
  /** Teknisk detalje, fx serverens egen fejlbesked. */
  detail?: string;
  /** Hvad brugeren kan gøre. */
  hint?: string;
}

export interface DiagResult {
  steps: DiagStep[];
  /** Værdier, der ikke må stå i den kopierede rapport (API-nøglen); de fjernes i formatReport. */
  secrets: string[];
}

export interface DiagnoseOptions {
  backend: Backend;
  t: T;
  lang: Lang;
  host: HostKind;
  /** Adressen, panelet er indlæst fra – uden forespørgselsdelen, hvor bridgens token står. */
  location: string;
  /** Excels regnearksfunktioner: er de med i manifestet, og er de registreret i denne runtime? */
  functions?: { declared: boolean; runtime?: Pick<CellRuntime, "selfTest"> };
  signal: AbortSignal;
  /** Kaldes, hver gang et trin skifter tilstand, så panelet kan følge med. */
  onStep?: (step: DiagStep) => void;
  now?: () => number;
  /** Så længe ventes der på modellen, før det forklares, at den nok er ved at blive indlæst. */
  slowAfterMs?: number;
}

/** De trin, der gælder her: bridgen kun i bridge-tilstand, regnearksfunktionerne kun i Excel. */
export function diagnosisSteps(mode: BackendMode, host: HostKind): DiagStepId[] {
  return ["mode", ...(mode === "bridge" ? (["bridge"] as const) : []), "server", "model", "answer", ...(host === "excel" ? (["functions"] as const) : [])];
}

type Outcome = Omit<DiagStep, "id">;

/** Sekunder med én decimal, skrevet som på brugerens sprog (0,6 / 0.6). */
function seconds(ms: number, lang: Lang): string {
  return (ms / 1000).toLocaleString(lang === "da" ? "da-DK" : "en-GB", { minimumFractionDigits: 1, maximumFractionDigits: 1 });
}

/** Højst `max` navne, resten som antal – en server kan have hundredvis af modeller. */
function listNames(names: string[], max = 8): string {
  return names.length <= max ? names.join(", ") : `${names.slice(0, max).join(", ")} (+${names.length - max})`;
}

function probeFailure(t: T, r: Extract<ProbeResult, { ok: false }>): Outcome {
  switch (r.reason) {
    case "policy":
      return { status: "fail", text: t("err_policy"), detail: r.message, hint: t("diagHintPolicy") };
    case "cors":
      return { status: "fail", text: t("saveCors"), detail: r.message, hint: t("diagHintCors") };
    case "blocked":
      return { status: "fail", text: t("lnaTitle"), hint: t(r.lna === "frame" ? "lnaFrame" : "lnaDenied") };
    case "absent":
      return { status: "fail", text: t("saveAbsent"), detail: r.message, hint: r.lna === "prompt" ? t("lnaPrompt") : t("diagHintAbsent") };
    default:
      return { status: "fail", text: t("saveHttp"), detail: r.message, hint: t("diagHintHttp") };
  }
}

export async function diagnose(o: DiagnoseOptions): Promise<DiagResult> {
  const { backend, t, lang, signal } = o;
  const now = o.now ?? Date.now;
  const ids = diagnosisSteps(backend.mode, o.host);
  const steps: DiagStep[] = [];
  const secrets: string[] = [];
  let broken = false;

  /** Kører et trin, medmindre kæden allerede er brudt eller tjekket er stoppet. */
  const step = async (id: DiagStepId, run: (update: (o: Outcome) => void) => Promise<Outcome>): Promise<void> => {
    if (!ids.includes(id)) return;
    const emit = (out: Outcome) => o.onStep?.({ id, ...out });
    let out: Outcome;
    if (broken || signal.aborted) out = { status: "skipped" };
    else {
      emit({ status: "running" });
      try {
        out = await run(emit);
      } catch (err) {
        out = { status: "fail", text: (err as Error)?.message || String(err) };
      }
      // Stoppet undervejs: trinnets fejl skyldes afbrydelsen og siger intet om forbindelsen.
      if (signal.aborted) out = { status: "skipped", text: t("diagStopped") };
    }
    if (out.status === "fail") broken = true;
    steps.push({ id, ...out });
    emit(out);
  };

  await step("mode", async () => ({ status: "ok", text: t(backend.mode === "bridge" ? "diagModeBridge" : "diagModeDirect", { url: o.location }) }));

  await step("bridge", async () => {
    try {
      // Versionen er MIAI's udgivne version (packages/app/package.json), som bridgen læser ved start.
      const { version } = await backend.health();
      return { status: "ok", text: t("diagBridgeOk", { version }) };
    } catch (err) {
      if ((err as { code?: string })?.code === "TOKEN") return { status: "fail", text: t("diagBridgeToken"), hint: t("tokenHelp") };
      return { status: "fail", text: t("diagBridgeDown"), detail: (err as Error)?.message, hint: t("diagHintBridge") };
    }
  });

  let models: string[] = [];
  let chosen: string[] = [];
  let defaultModel = "";
  await step("server", async () => {
    const { settings } = await backend.settings();
    const ep = settings.endpoints.find((e) => e.id === settings.activeEndpoint) ?? settings.endpoints[0];
    if (!ep) return { status: "fail", text: t("diagNoEndpoint"), hint: t("diagHintNoEndpoint") };
    if (ep.apiKey) secrets.push(ep.apiKey);
    defaultModel = settings.defaultModel;
    // Alle modeller, brugeren har valgt: standardmodellen og valgene pr. opgavetype og pr. opgave.
    chosen = [
      ...new Set([settings.defaultModel, ...Object.values(settings.groupModels), ...Object.values(settings.taskModels)].filter((m): m is string => !!m)),
    ];
    const r = await backend.probe(ep);
    if (!r.ok) return probeFailure(t, r);
    models = r.models;
    return { status: "ok", text: t("diagServerOk", { url: ep.baseUrl, n: models.length }) };
  });

  let testModel: string | undefined;
  await step("model", async () => {
    if (!models.length) return { status: "fail", text: t("diagModelNone"), hint: t("diagHintModelNone") };
    const missing = chosen.filter((m) => !models.includes(m));
    if (missing.length)
      return {
        status: "fail",
        text: t("diagModelMissing", { models: listNames(missing) }),
        detail: t("diagModelServerHas", { models: listNames(models) }),
        hint: t("diagHintModelMissing"),
      };
    testModel = defaultModel || models[0];
    return { status: "ok", text: t(defaultModel ? "diagModelOk" : "diagModelFirst", { model: testModel }) };
  });

  await step("answer", async (update) => {
    const model = testModel!;
    update({ status: "running", text: t("diagAnswerWaiting", { model }) });
    // En kold model skal først indlæses. Sig det, i stedet for at det ligner, at tjekket hænger.
    const slow = setTimeout(() => update({ status: "running", text: t("diagAnswerLoading", { model }) }), o.slowAfterMs ?? 5_000);
    try {
      const a = await askConnectionTest(backend, o.host, model, signal, now);
      const vars = { model: a.model ?? model, first: seconds(a.firstMs ?? 0, lang), total: seconds(a.totalMs, lang) };
      if (!a.text) return { status: "ok", text: t("diagAnswerEmpty", vars) };
      return { status: "ok", text: t(a.firstMs === undefined ? "diagAnswerOkTotal" : "diagAnswerOk", vars) };
    } catch (err) {
      if (err instanceof ConnectionTestError)
        return { status: "fail", text: describeError(t, err.code, err.status) ?? t("diagAnswerFailed"), detail: err.message };
      return { status: "fail", text: t("diagAnswerFailed"), detail: (err as Error)?.message };
    } finally {
      clearTimeout(slow);
    }
  });

  await step("functions", async () => {
    if (!o.functions?.declared) return { status: "info", text: t("diagFnNotDeclared") };
    if (!o.functions.runtime) return { status: "fail", text: t("diagFnNotRegistered"), hint: t("diagHintFnNotRegistered") };
    try {
      const a = await o.functions.runtime.selfTest(testModel, signal);
      // Registreret her betyder ikke, at Excel kalder netop denne installation (#85) – det kan ikke ses indefra.
      return { status: "ok", text: t("diagFnOk", { total: seconds(a.totalMs, lang) }), hint: t("diagFnNote") };
    } catch (err) {
      return { status: "fail", text: t("diagFnFailed"), detail: (err as Error)?.message };
    }
  });

  return { steps, secrets };
}

/** Det første trin, der fejlede – eller undefined, når kæden holder hele vejen. */
export function firstFailure(steps: DiagStep[]): DiagStep | undefined {
  return steps.find((s) => s.status === "fail");
}

/**
 * Resultatet som ren tekst til support. Indeholder adresser, modelnavne og fejlbeskeder, men
 * hverken bridgens token, API-nøglen eller noget fra dokumentet: `secrets` fjernes fra hele teksten.
 */
export function formatReport(steps: DiagStep[], o: { t: T; mode: BackendMode; location: string; userAgent: string; when: Date; secrets?: string[] }): string {
  const { t } = o;
  const lines = [
    `${t("diagReportTitle")} · ${o.when.toISOString()}`,
    `${t("diagReportPanel")}: ${o.location} (${o.mode})`,
    `${t("diagReportBrowser")}: ${o.userAgent}`,
    "",
  ];
  for (const s of steps) {
    lines.push(`[${t(`diagStatus_${s.status}`)}] ${t(`diagStep_${s.id}`)}${s.text ? `: ${s.text}` : ""}`);
    if (s.detail) lines.push(`    ${s.detail}`);
    if (s.hint) lines.push(`    → ${s.hint}`);
  }
  let text = lines.join("\n");
  // Korte værdier udelades: at fjerne fx "a" overalt ville ødelægge teksten uden at skjule noget.
  for (const secret of o.secrets ?? []) if (secret.length >= 4) text = text.split(secret).join("•••");
  return text;
}
