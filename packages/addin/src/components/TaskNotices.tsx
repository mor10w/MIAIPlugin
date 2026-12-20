import { Caption1, MessageBar, MessageBarBody, MessageBarTitle, makeStyles, tokens } from "@fluentui/react-components";
import { MIN_AGENT_CONTEXT, type DocContext, type ModelServer } from "@miai/shared";
import { describeError } from "../errorText";
import { useI18n, type T } from "../i18n";
import { formatEta } from "../speedText";
import type { TaskState } from "../useTask";

const useStyles = makeStyles({
  list: { display: "flex", flexDirection: "column", gap: tokens.spacingVerticalS },
  detail: { display: "block", marginTop: tokens.spacingVerticalXXS, overflowWrap: "anywhere" },
});

// Flyttet til errorText.ts, så ren logik (fx forbindelsestjekket, #101) kan bruge den uden React.
export { describeError };

/** Hvordan konteksten gøres større i værktøjet (#73). */
export function contextFixText(t: T, server: ModelServer | undefined): string {
  return t(server === "ollama" ? "fixOllama" : server === "lmstudio" ? "fixLmStudio" : "fixGeneric");
}

/**
 * Fælles beskeder under et resultat: fejl, afkortet dokument, uddrag af et langt dokument (#105), kontekstgrænse, afbrudt svar
 * og fremskridt ved opdeling. Bruges af både Handlinger og Chat.
 */
export function TaskNotices({ state, ctx, inputError }: { state: TaskState; ctx?: DocContext | null; inputError?: string }) {
  const { t, lang } = useI18n();
  const s = useStyles();
  const nf = new Intl.NumberFormat(lang === "da" ? "da-DK" : "en-GB");
  const title = state.error ? describeError(t, state.errorCode, state.errorStatus) : undefined;
  const done = state.status === "done";

  return (
    <div className={s.list}>
      {state.status === "running" && state.step && (
        <Caption1>
          {t("chunkProgress", { done: Math.min(state.step.done + 1, state.step.total), total: state.step.total })}
          {state.remainingSeconds !== undefined && state.remainingSeconds >= 5 && ` ${t("chunkRemaining", { time: formatEta(t, state.remainingSeconds) })}`}
        </Caption1>
      )}
      {/* Tidsestimat (#102): et skøn ud fra modellens målte hastighed, og besked, når modellen først skal indlæses. */}
      {state.status === "running" && (state.etaSeconds !== undefined || state.modelLoading) && (
        <Caption1 data-testid="task-eta">
          {[state.etaSeconds !== undefined ? t("etaExpected", { time: formatEta(t, state.etaSeconds) }) : "", state.modelLoading ? t("etaLoading") : ""]
            .filter(Boolean)
            .join(" ")}
        </Caption1>
      )}
      {ctx?.truncated && (state.status === "running" || done) && (
        <MessageBar intent="warning">
          <MessageBarBody>
            {t("docTruncated", { sent: nf.format(ctx.text.replace(/\n\[… afkortet\]$/, "").length), total: nf.format(ctx.originalChars ?? ctx.text.length) })}
          </MessageBarBody>
        </MessageBar>
      )}
      {ctx?.excerpt && ctx.excerpt.method !== "start" && state.status === "running" && (
        <MessageBar intent="info" data-testid="doc-excerpts">
          <MessageBarBody>{t("docExcerpts", { shown: nf.format(ctx.excerpt.shown), total: nf.format(ctx.excerpt.paragraphs) })}</MessageBarBody>
        </MessageBar>
      )}
      {(inputError || state.error) && (
        <MessageBar intent="error">
          <MessageBarBody>
            {title && <MessageBarTitle>{title}</MessageBarTitle>}
            <span className={title ? s.detail : undefined}>{inputError ?? state.error}</span>
          </MessageBarBody>
        </MessageBar>
      )}
      {done && state.warnings?.includes("input-truncated") && (
        <MessageBar intent="warning">
          <MessageBarBody>{t("warnInputTruncated")}</MessageBarBody>
        </MessageBar>
      )}
      {done && state.warnings?.includes("output-truncated") && (
        <MessageBar intent="warning">
          <MessageBarBody>{t("warnOutputTruncated")}</MessageBarBody>
        </MessageBar>
      )}
      {done && state.warnings?.includes("thinking-ignored") && (
        <MessageBar intent="warning">
          <MessageBarBody>{t("warnThinkingIgnored")}</MessageBarBody>
        </MessageBar>
      )}
      {done && state.warnings?.includes("small-context") && state.context && (
        <MessageBar intent="warning">
          <MessageBarBody>
            {t("warnSmallContext", { n: nf.format(state.context.tokens), min: nf.format(MIN_AGENT_CONTEXT) })} {contextFixText(t, state.context.server)}
          </MessageBarBody>
        </MessageBar>
      )}
      {done && state.stopReason === "repetition" && (
        <MessageBar intent="warning">
          <MessageBarBody>{t("stoppedRepetition")}</MessageBarBody>
        </MessageBar>
      )}
    </div>
  );
}
