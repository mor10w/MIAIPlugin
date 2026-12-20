import { activeEndpoint } from "./defaults.js";
import { cachedModels, modelDetails } from "./engine.js";
import { serverRoot } from "./modelInfo.js";
import { streamChat, type ClientOptions } from "./openai.js";
import { isUrlAllowed } from "./policy.js";
import { isLoopbackUrl } from "./speed.js";
import type { Endpoint, Policy, Settings } from "./types.js";

/**
 * Forvarmning (#102): standardmodellen indlæses i baggrunden, så det første svar ikke venter på,
 * at modelserveren henter modellen ind i hukommelsen. Ollama smider som standard en model ud efter
 * 5 minutter uden brug (docs/faq i Ollamas repo), så det sker også efter en pause.
 *
 *  - Ollama: POST /api/generate med kun modelnavnet. Det er Ollamas eget kald til formålet
 *    ("Load a model" i docs/api.md) og genererer intet.
 *  - LM Studio og andre: en chat-forespørgsel med et svar på ét token. Det er den eneste vej, der
 *    virker ens på tværs af OpenAI-kompatible servere.
 *
 * Der sendes aldrig dokumentindhold: prompten er fast. Som standard forvarmes kun, når
 * modelserveren kører på samme maskine (loopback) – en cloud-adresse ville koste penge, og en
 * fælles server ville blive belastet af alle, der åbner panelet.
 */

/** Hvorfor der ikke blev forvarmet. */
export type WarmSkip =
  /** Slået fra i indstillingerne. */
  | "off"
  /** Forbudt af politikken. */
  | "policy"
  /** Adressen er ikke på maskinen selv, og brugeren har ikke slået forvarmning af andre adresser til. */
  | "remote"
  /** Adressen er ikke tilladt af politikken (allowedHosts). */
  | "not-allowed"
  /** Endpointen har ingen modeller. */
  | "no-model";

export type WarmResult =
  | { status: "skipped"; reason: WarmSkip }
  /** Modellen var allerede indlæst – der blev ikke sendt noget til den. */
  | { status: "already"; model: string }
  /** Modellen blev indlæst (eller var det allerede, hvor værktøjet ikke kan sige det). */
  | { status: "loaded"; model: string; ms: number }
  | { status: "failed"; model?: string; message: string };

/** Den faste prompt til servere uden et kald, der kun indlæser. */
const WARM_PROMPT = "Hi";

/** Må der forvarmes mod denne endpoint? undefined = ja. */
export function preloadSkip(settings: Pick<Settings, "preload">, policy: Policy, ep: Pick<Endpoint, "baseUrl">): WarmSkip | undefined {
  if (policy.preload === false) return "policy";
  if (settings.preload === "off") return "off";
  if (!isUrlAllowed(ep.baseUrl, policy)) return "not-allowed";
  if (settings.preload !== "all" && !isLoopbackUrl(ep.baseUrl)) return "remote";
  return undefined;
}

/** Forvarmninger i gang, så to kald for samme model deler én indlæsning. */
const inFlight = new Map<string, Promise<WarmResult>>();

/**
 * Indlæser standardmodellen på den aktive endpoint, hvis det er tilladt. Kaster aldrig: en
 * forvarmning, der ikke lykkes, må ikke stå i vejen for noget – den første opgave indlæser så selv.
 */
export async function warmModel(
  settings: Settings,
  policy: Policy,
  opts: { signal?: AbortSignal; client?: ClientOptions; fetch?: typeof fetch } = {},
): Promise<WarmResult> {
  const ep = activeEndpoint(settings);
  const skip = preloadSkip(settings, policy, ep);
  if (skip) return { status: "skipped", reason: skip };

  let model: string | undefined = settings.defaultModel;
  try {
    model ||= (await cachedModels(ep, opts.signal, opts.client))[0];
  } catch (err) {
    return { status: "failed", message: (err as Error).message };
  }
  if (!model) return { status: "skipped", reason: "no-model" };

  const key = `${ep.baseUrl}|${model}`;
  const running = inFlight.get(key);
  if (running) return running;
  const job = load(ep, model, opts).finally(() => inFlight.delete(key));
  inFlight.set(key, job);
  return job;
}

async function load(ep: Endpoint, model: string, opts: { signal?: AbortSignal; client?: ClientOptions; fetch?: typeof fetch }): Promise<WarmResult> {
  const started = Date.now();
  try {
    // Spørg værktøjet, om modellen allerede er inde (Ollama, LM Studio): så er der intet at gøre.
    const details = await modelDetails(ep, model, { signal: opts.signal, client: opts.client, fresh: true }).catch(() => undefined);
    if (details?.loaded) return { status: "already", model };

    if (details?.server === "ollama") {
      const res = await (opts.fetch ?? fetch)(`${serverRoot(ep.baseUrl)}/api/generate`, {
        method: "POST",
        headers: { "content-type": "application/json", ...(ep.apiKey ? { authorization: `Bearer ${ep.apiKey}` } : {}) },
        body: JSON.stringify({ model }),
        signal: opts.signal ?? AbortSignal.timeout(ep.timeoutMs),
      });
      // Svaret kommer, når modellen er inde. Læs det til ende, så forbindelsen frigives.
      await res.text().catch(() => "");
      if (!res.ok) return { status: "failed", model, message: `HTTP ${res.status}` };
    } else {
      const stream = streamChat(
        ep,
        { model, messages: [{ role: "user", content: WARM_PROMPT }], maxTokens: 1, temperature: 0, signal: opts.signal },
        opts.client,
      );
      // Svaret bruges ikke; strømmen læses til ende, så serveren ikke ser en afbrudt forespørgsel.
      for await (const chunk of stream) void chunk;
    }
    return { status: "loaded", model, ms: Date.now() - started };
  } catch (err) {
    return { status: "failed", model, message: (err as Error).message };
  }
}
