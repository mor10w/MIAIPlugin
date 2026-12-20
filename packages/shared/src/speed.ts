import { z } from "zod";
import type { ModelGroupId } from "./modelGroups.js";

/**
 * Modellens hastighed (#100): motoren måler tid til første tegn og output-tokens pr. sekund for
 * hvert modelkald, og et glidende gennemsnit gemmes pr. adresse og model – i bridgens datamappe
 * eller i add-in'ets localStorage. Tallene bliver på maskinen: de sendes ingen steder hen og står
 * ikke i audit-loggen.
 *
 * Tallene er omtrentlige. De afhænger af promptens længde, af hvad maskinen ellers laver, og af
 * om modellen var indlæst, da kaldet kom.
 */

/** Målingen af én opgavekørsel (alle dens modelkald lagt sammen). */
export interface CallTiming {
  /** Fra forespørgslen blev sendt, til det første synlige tegn kom (første modelkald i kørslen). */
  firstMs?: number;
  /** Tiden, modellen skrev: fra første til sidste stykke af svaret, inkl. tænkning og værktøjskald. */
  genMs: number;
  /** Tokens, modellen skrev i den tid. */
  outputTokens: number;
  /** Serveren oplyste ikke tokenforbruget, så antallet er anslået ud fra antal tegn. */
  estimated: boolean;
  /** Var modellen indlæst før kaldet? undefined = værktøjet siger det ikke. */
  loaded?: boolean;
}

/** Gennemsnittet for én model på én adresse. */
export const ModelSpeed = z.object({
  /** Endpointens basis-URL uden afsluttende skråstreg. */
  baseUrl: z.string().max(500),
  model: z.string().max(200),
  /** Output-tokens pr. sekund (glidende gennemsnit). */
  tokensPerSec: z.number().positive().max(100_000).optional(),
  /** Hastigheden bygger på et anslået antal tokens. */
  estimated: z.boolean().optional(),
  /** Antal kørsler bag hastigheden. */
  speedSamples: z.number().int().nonnegative().max(1_000_000),
  /** Tid til første tegn i ms (glidende gennemsnit over kald, hvor modellen var indlæst). */
  firstMs: z.number().nonnegative().max(3_600_000).optional(),
  firstSamples: z.number().int().nonnegative().max(1_000_000),
  /** Seneste kørsel (ms siden 1970). */
  lastAt: z.number().nonnegative(),
});
export type ModelSpeed = z.infer<typeof ModelSpeed>;

/** Svar under dette antal tokens er for korte til at sige noget om hastigheden. */
export const MIN_SPEED_TOKENS = 16;
/** … og det samme gælder svar, der blev skrevet på under så kort tid (fx et svar i ét stykke). */
export const MIN_SPEED_MS = 200;
/** Vægten af den nyeste måling i gennemsnittet. */
const SPEED_ALPHA = 0.3;
/**
 * Siger værktøjet ikke, om modellen var indlæst, regnes den som indlæst, når den er brugt på samme
 * adresse inden for dette tidsrum (Ollama holder som standard en model i hukommelsen i 5 minutter).
 */
export const WARM_WINDOW_MS = 5 * 60_000;
/** Der gemmes målinger for højst så mange modeller; de ældste falder ud. */
export const MAX_SPEED_ENTRIES = 100;

/** Samme adresse skal give samme nøgle, uanset om den er skrevet med afsluttende skråstreg. */
export function speedBaseUrl(baseUrl: string): string {
  return baseUrl.trim().replace(/\/+$/, "");
}

const ema = (prev: number | undefined, x: number) => (prev === undefined ? x : prev + SPEED_ALPHA * (x - prev));

/**
 * Lægger en måling til gennemsnittet for en model.
 *  - Hastigheden tæller, når svaret er langt nok. En målt hastighed erstatter en anslået, og et
 *    anslået tal ændrer ikke på en målt.
 *  - Tid til første tegn tæller kun, når modellen var indlæst: ellers måles indlæsningen, ikke modellen.
 */
export function addSpeedSample(prev: ModelSpeed | undefined, baseUrl: string, model: string, t: CallTiming, at: number): ModelSpeed {
  const next: ModelSpeed = prev ? { ...prev } : { baseUrl: speedBaseUrl(baseUrl), model, speedSamples: 0, firstSamples: 0, lastAt: at };

  if (t.outputTokens >= MIN_SPEED_TOKENS && t.genMs >= MIN_SPEED_MS) {
    const tps = t.outputTokens / (t.genMs / 1000);
    const hasMeasured = next.tokensPerSec !== undefined && !next.estimated;
    if (!t.estimated && !hasMeasured) {
      // Første målte tal: begynd forfra, så et tidligere estimat ikke trækker gennemsnittet skævt.
      next.tokensPerSec = tps;
      next.speedSamples = 1;
      delete next.estimated;
    } else if (t.estimated === !hasMeasured) {
      next.tokensPerSec = ema(next.tokensPerSec, tps);
      next.speedSamples += 1;
      if (t.estimated) next.estimated = true;
    }
  }

  const warm = t.loaded ?? (prev !== undefined && at - prev.lastAt >= 0 && at - prev.lastAt < WARM_WINDOW_MS);
  if (warm && t.firstMs !== undefined && t.firstMs >= 0) {
    next.firstMs = ema(next.firstMs, t.firstMs);
    next.firstSamples += 1;
  }

  next.lastAt = at;
  return next;
}

/** Lægger en måling ind i listen (nyeste model først beholdes; de ældste falder ud over loftet). */
export function recordSpeed(list: ModelSpeed[], baseUrl: string, model: string, t: CallTiming, at: number): ModelSpeed[] {
  const url = speedBaseUrl(baseUrl);
  const i = list.findIndex((s) => s.baseUrl === url && s.model === model);
  const updated = addSpeedSample(i >= 0 ? list[i] : undefined, url, model, t, at);
  const rest = i >= 0 ? [...list.slice(0, i), ...list.slice(i + 1)] : list;
  return [updated, ...rest].sort((a, b) => b.lastAt - a.lastAt).slice(0, MAX_SPEED_ENTRIES);
}

/** Målingen for en model på en adresse, hvis der er en. */
export function speedFor(list: readonly ModelSpeed[], baseUrl: string, model: string): ModelSpeed | undefined {
  const url = speedBaseUrl(baseUrl);
  return list.find((s) => s.baseUrl === url && s.model === model);
}

/** Læser en gemt liste og springer poster over, der ikke passer (fx fra en ældre version). */
export function parseSpeeds(raw: unknown): ModelSpeed[] {
  if (!Array.isArray(raw)) return [];
  const out: ModelSpeed[] = [];
  for (const r of raw) {
    const p = ModelSpeed.safeParse(r);
    if (p.success) out.push(p.data);
  }
  return out.slice(0, MAX_SPEED_ENTRIES);
}

export type SpeedVerdict = "fast" | "ok" | "slow";

/**
 * Grænser i tokens pr. sekund pr. opgavetype: [hurtig fra, brugbar fra]. Under den sidste er
 * modellen langsom til typen. Grænserne er et skøn ud fra, hvordan svaret bruges: chat og nye
 * tekster læses, mens de skrives (læsehastighed er ca. 5–7 tokens/s), rettelser og strukturerede
 * svar bruges først, når de er færdige, og agentens planer er lange og vises ikke undervejs.
 */
export const SPEED_LIMITS: Record<ModelGroupId, readonly [fast: number, ok: number]> = {
  edit: [30, 12],
  write: [25, 10],
  structure: [30, 12],
  agent: [40, 15],
  chat: [20, 8],
};

export function speedVerdict(group: ModelGroupId, tokensPerSec: number): SpeedVerdict {
  const [fast, ok] = SPEED_LIMITS[group];
  return tokensPerSec >= fast ? "fast" : tokensPerSec >= ok ? "ok" : "slow";
}

// ---------------------------------------------------------------------------
// Maskinen
// ---------------------------------------------------------------------------

/** Maskinen, bridgen kører på (#100). Kun bridgen kan læse den; browseren kan ikke. */
export interface SystemInfo {
  /** Installeret hukommelse i bytes. */
  totalMemBytes: number;
  /** CPU-arkitektur, fx "arm64" eller "x64". */
  arch: string;
  /** Styresystem, fx "darwin", "win32" eller "linux". */
  platform: string;
  /** Antal logiske kerner. */
  cpus: number;
}

/**
 * En model fylder mere i hukommelsen end på disken: konteksten og værktøjets eget forbrug kommer
 * oveni. 20 % er et skøn, der passer til en almindelig kontekst.
 */
const MEMORY_OVERHEAD = 1.2;
/** Resten af maskinen (styresystem, Office, browser) skal også være der. */
const MEMORY_SHARE = 0.7;

export type MemoryFit = "ok" | "tight" | "too-big";

/**
 * Kan modellen være i maskinens hukommelse? too-big: den fylder mere, end maskinen har. tight:
 * den kan være der, men efterlader for lidt til resten. Grafikkortets hukommelse kendes ikke: på
 * en maskine med et separat grafikkort er det dén, der afgør, om modellen er hurtig.
 */
export function memoryFit(modelBytes: number, totalMemBytes: number): MemoryFit {
  const need = modelBytes * MEMORY_OVERHEAD;
  return need > totalMemBytes ? "too-big" : need > totalMemBytes * MEMORY_SHARE ? "tight" : "ok";
}

/** Den største modelfil (bytes), der kan være på maskinen med plads til resten. */
export function fittingModelBytes(totalMemBytes: number): number {
  return Math.floor((totalMemBytes * MEMORY_SHARE) / MEMORY_OVERHEAD);
}

/** Maskinens hukommelse siger kun noget om modellen, når modelserveren kører på samme maskine. */
export function isLoopbackUrl(baseUrl: string): boolean {
  try {
    const host = new URL(baseUrl).hostname.toLowerCase();
    return host === "localhost" || host === "127.0.0.1" || host === "[::1]" || host === "::1" || host.endsWith(".localhost");
  } catch {
    return false;
  }
}

// ---------------------------------------------------------------------------
// Anbefalinger
// ---------------------------------------------------------------------------

/**
 * Anbefalede modeller pr. opgavetype fra eval-kørslerne (#2, docs/EVAL.md). Tabellen er tom, indtil
 * kørslerne er lavet; så længe vises kun brugerens egne målinger. Navne skrives som i værktøjet
 * (fx "qwen3:8b"); sammenligningen ser bort fra store og små bogstaver og fra ":latest".
 */
export const RECOMMENDED_MODELS: Partial<Record<ModelGroupId, readonly string[]>> = {};

const modelName = (m: string) =>
  m
    .trim()
    .toLowerCase()
    .replace(/:latest$/, "");

export function isRecommended(group: ModelGroupId, model: string, table: Partial<Record<ModelGroupId, readonly string[]>> = RECOMMENDED_MODELS): boolean {
  return (table[group] ?? []).some((m) => modelName(m) === modelName(model));
}
