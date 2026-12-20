import { CHARS_PER_TOKEN } from "./context.js";

/**
 * Lange samtaler (#106): historikken må kun fylde en del af modellens kontekst. Når den bliver for
 * lang, opsummeres de ældste beskeder til ét resumé (den interne opgave `chat-summary`), som
 * modellen får i systemprompten i stedet for beskederne. Resuméet laves mellem to svar, aldrig midt
 * i et svar, og de nyeste beskeder sendes altid ordret.
 */

export const CHAT_SUMMARY_TASK = "chat-summary";
/** Resuméets længde i tegn (det sendes som parameter, og parametre er højst 4.000 tegn). */
export const CHAT_SUMMARY_MAX_CHARS = 3_000;
/** Så meget af de ældste beskeder sendes højst til opsummering ad gangen. */
export const CHAT_SUMMARY_INPUT_CHARS = 24_000;
/** Historikkens budget, når modellens kontekst ikke kendes (≈ 3.400 tokens). */
export const DEFAULT_HISTORY_CHARS = 12_000;
/** Andel af modellens kontekst, historikken må bruge (resten er systemprompt, dokument og svar). */
const HISTORY_SHARE = 0.25;
/** Højst så mange beskeder sendes ordret (forespørgslens historik er højst 100). */
export const MAX_HISTORY_MESSAGES = 40;
/** De nyeste beskeder sendes altid ordret – mindst så mange. */
export const KEEP_RECENT = 2;

/** Historikkens budget i tegn ud fra modellens kontekst i tokens (#73). */
export function historyBudgetChars(contextTokens?: number): number {
  if (!contextTokens) return DEFAULT_HISTORY_CHARS;
  return Math.max(4_000, Math.min(60_000, Math.floor(contextTokens * HISTORY_SHARE * CHARS_PER_TOKEN)));
}

export interface HistoryPlan {
  /** Første besked, der sendes ordret (de før er dækket af resuméet eller udeladt). */
  start: number;
  /** Beskederne [from, to) skal lægges ind i resuméet, før der sendes. */
  summarize?: { from: number; to: number };
}

/**
 * Hvilke beskeder der sendes ordret, og om nogen skal opsummeres først. `covers` er, hvor mange
 * af de første beskeder et eksisterende resumé dækker, og `summaryChars` dets længde. Passer resten
 * i budgettet, sker intet; ellers opsummeres de ældste, så de nyeste fylder højst halvdelen.
 */
export function planHistory(contents: { content: string }[], budget: number, covers = 0, summaryChars = 0, maxMessages = MAX_HISTORY_MESSAGES): HistoryPlan {
  const size = (from: number) => contents.slice(from).reduce((n, m) => n + m.content.length + 8, 0);
  const start = Math.min(covers, contents.length);
  if (size(start) + summaryChars <= budget && contents.length - start <= maxMessages) return { start };
  let keep = contents.length;
  while (keep > start && size(keep - 1) <= budget / 2 && contents.length - keep < maxMessages / 2) keep--;
  keep = Math.min(keep, contents.length - KEEP_RECENT);
  if (keep <= start) return { start };
  return { start: keep, summarize: { from: start, to: keep } };
}

/** Beskederne som tekst til opsummeringen. Er der for meget, kommer de nyeste med. */
export function transcript(messages: { role: string; content: string }[], maxChars = CHAT_SUMMARY_INPUT_CHARS): string {
  const lines = messages.map((m) => `${m.role === "user" ? "User" : "Assistant"}: ${m.content}`);
  let out = lines.join("\n\n");
  if (out.length > maxChars) out = `[…]\n${out.slice(out.length - maxChars)}`;
  return out;
}
