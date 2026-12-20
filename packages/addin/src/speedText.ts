import { MODEL_GROUPS, speedVerdict, type ModelGroupId, type ModelSpeed } from "@miai/shared";
import type { Lang, T } from "./i18n";

/** Tekster til visningen af modellens hastighed (#100). */

const locale = (lang: Lang) => (lang === "da" ? "da-DK" : "en-GB");

/** Tokens pr. sekund: hele tal fra 10 og op, én decimal under. */
export function formatTps(lang: Lang, tokensPerSec: number): string {
  const digits = tokensPerSec >= 10 ? 0 : 1;
  return tokensPerSec.toLocaleString(locale(lang), { minimumFractionDigits: digits, maximumFractionDigits: digits });
}

/** Sekunder med én decimal (0,6 / 0.6). */
export function formatSeconds(lang: Lang, ms: number): string {
  return (ms / 1000).toLocaleString(locale(lang), { minimumFractionDigits: 1, maximumFractionDigits: 1 });
}

/** Bytes som GB med én decimal under 10 GB (4,7 GB) og hele tal derover (16 GB). */
export function formatGb(lang: Lang, bytes: number): string {
  const gb = bytes / 1024 ** 3;
  const digits = gb >= 10 ? 0 : 1;
  return `${gb.toLocaleString(locale(lang), { minimumFractionDigits: digits, maximumFractionDigits: digits })} GB`;
}

/** "ca. 38 tokens/s (estimat) · første ord efter 0,6 s" – eller undefined, når intet er målt. */
export function speedLine(t: T, lang: Lang, s: ModelSpeed | undefined): string | undefined {
  if (!s) return undefined;
  const parts: string[] = [];
  if (s.tokensPerSec !== undefined) parts.push(t("speedValue", { tps: formatTps(lang, s.tokensPerSec) }) + (s.estimated ? ` (${t("speedEstimated")})` : ""));
  if (s.firstMs !== undefined) parts.push(t("speedFirst", { s: formatSeconds(lang, s.firstMs) }));
  return parts.length ? parts.join(" · ") : undefined;
}

/** "hurtig nok til Ret og omskriv" / "langsom til Chat" for en målt hastighed. */
export function verdictText(t: T, lang: Lang, group: ModelGroupId, tokensPerSec: number): string {
  const label = MODEL_GROUPS.find((g) => g.id === group)!.label[lang];
  return t(`speedVerdict_${speedVerdict(group, tokensPerSec)}`, { group: label });
}

/**
 * Et tidsskøn i runde tal (#102): "ca. 20 sek." eller "ca. 3 min.". Sekunder rundes til nærmeste 5
 * (mindst 5), og fra halvandet minut vises hele minutter – et præcist tal ville love for meget.
 */
export function formatEta(t: T, seconds: number): string {
  if (seconds < 90) return t("etaSeconds", { n: Math.max(5, Math.round(seconds / 5) * 5) });
  return t("etaMinutes", { n: Math.round(seconds / 60) });
}
