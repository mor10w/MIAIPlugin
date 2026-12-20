import { Button, Caption1, Spinner, Text, Textarea, makeStyles, tokens } from "@fluentui/react-components";
import {
  CheckmarkCircle16Filled,
  Copy16Regular,
  ErrorCircle16Filled,
  Info16Regular,
  Stethoscope20Regular,
  SubtractCircle16Regular,
} from "@fluentui/react-icons";
import type { HostKind } from "@miai/shared";
import { useEffect, useRef, useState } from "react";
import { useBackend } from "../backend";
import { cellRuntime, functionsDeclared } from "../cell/functions";
import { diagnose, diagnosisSteps, firstFailure, formatReport, type DiagStatus, type DiagStep } from "../diagnose";
import { useI18n } from "../i18n";

const useStyles = makeStyles({
  root: { display: "flex", flexDirection: "column", gap: tokens.spacingVerticalS, minWidth: 0 },
  row: { display: "flex", gap: tokens.spacingHorizontalS, alignItems: "center", flexWrap: "wrap" },
  muted: { color: tokens.colorNeutralForeground3 },
  list: { display: "flex", flexDirection: "column", gap: tokens.spacingVerticalS, margin: 0, padding: 0, listStyleType: "none" },
  step: { display: "flex", gap: tokens.spacingHorizontalS, alignItems: "flex-start", minWidth: 0 },
  // Ikonet står ud for trinnets første linje.
  icon: { display: "flex", alignItems: "center", height: tokens.lineHeightBase300, flexShrink: 0 },
  body: { display: "flex", flexDirection: "column", gap: tokens.spacingVerticalXXS, minWidth: 0, overflowWrap: "anywhere" },
  ok: { color: tokens.colorPaletteGreenForeground1 },
  fail: { color: tokens.colorPaletteRedForeground1 },
  neutral: { color: tokens.colorNeutralForeground3 },
  report: { width: "100%" },
});

/** Bridgens token står i panelets adresse; det må aldrig komme med i den kopierede tekst. */
function tokenInAddress(): string {
  try {
    return new URLSearchParams(window.location.search).get("token") ?? "";
  } catch {
    return "";
  }
}

/**
 * Indstillinger → Forbindelse → "Fejlsøg forbindelsen" (#101): kører forbindelsestjekket og viser
 * hvert trin, mens det sker – hvad der blev fundet, og hvad man gør ved det første, der fejler.
 */
export function ConnectionCheck({ host }: { host: HostKind }) {
  const { t, lang } = useI18n();
  const s = useStyles();
  const api = useBackend();
  const [steps, setSteps] = useState<DiagStep[]>([]);
  const [running, setRunning] = useState(false);
  const [done, setDone] = useState<{ report: string } | null>(null);
  const [copied, setCopied] = useState<"yes" | "manual" | null>(null);
  const abort = useRef<AbortController | null>(null);

  // Forlades fanen midt i et tjek, skal modelkaldet ikke køre videre.
  useEffect(() => () => abort.current?.abort(), []);

  const run = async () => {
    const ctrl = new AbortController();
    abort.current = ctrl;
    const location = window.location.origin + window.location.pathname;
    setDone(null);
    setCopied(null);
    setSteps(diagnosisSteps(api.mode, host).map((id) => ({ id, status: "skipped" })));
    setRunning(true);
    const { steps: result, secrets } = await diagnose({
      backend: api,
      t,
      lang,
      host,
      location,
      functions: host === "excel" ? { declared: functionsDeclared(), runtime: cellRuntime() } : undefined,
      signal: ctrl.signal,
      onStep: (step) => setSteps((all) => all.map((x) => (x.id === step.id ? step : x))),
    });
    if (abort.current !== ctrl) return;
    setSteps(result);
    setRunning(false);
    setDone({
      report: formatReport(result, { t, mode: api.mode, location, userAgent: navigator.userAgent, when: new Date(), secrets: [...secrets, tokenInAddress()] }),
    });
  };

  const copy = async () => {
    if (!done) return;
    try {
      await navigator.clipboard.writeText(done.report);
      setCopied("yes");
    } catch {
      // Office-webviews kan nægte adgang til udklipsholderen: vis teksten, så den kan kopieres i hånden.
      setCopied("manual");
    }
  };

  const icon = (status: DiagStatus) => {
    const label = t(`diagStatus_${status}`);
    if (status === "running") return <Spinner size="extra-tiny" aria-label={label} />;
    if (status === "ok") return <CheckmarkCircle16Filled className={s.ok} aria-label={label} />;
    if (status === "fail") return <ErrorCircle16Filled className={s.fail} aria-label={label} />;
    if (status === "info") return <Info16Regular className={s.neutral} aria-label={label} />;
    return <SubtractCircle16Regular className={s.neutral} aria-label={label} />;
  };

  const failed = firstFailure(steps);
  const stopped = !running && steps.some((x) => x.status === "skipped") && !failed;

  return (
    <div className={s.root} data-testid="diag">
      <div className={s.row}>
        <Button icon={<Stethoscope20Regular />} onClick={() => void run()} disabled={running}>
          {t("diagRun")}
        </Button>
        {running && (
          <Button size="small" onClick={() => abort.current?.abort()}>
            {t("stop")}
          </Button>
        )}
      </div>
      {steps.length > 0 && (
        <>
          <Caption1 className={s.muted}>{t("diagIntro")}</Caption1>
          <ol className={s.list} aria-live="polite">
            {steps.map((step) => (
              <li key={step.id} className={s.step} data-step={step.id} data-status={step.status}>
                <span className={s.icon}>{icon(step.status)}</span>
                <div className={s.body}>
                  <Text weight="semibold">{t(`diagStep_${step.id}`)}</Text>
                  {step.text && <Text>{step.text}</Text>}
                  {step.detail && <Caption1 className={s.muted}>{step.detail}</Caption1>}
                  {step.hint && <Caption1>{step.hint}</Caption1>}
                </div>
              </li>
            ))}
          </ol>
        </>
      )}
      {done && !stopped && (
        <Text weight="semibold" data-testid="diag-summary">
          {failed ? t("diagSummaryFail", { step: t(`diagStep_${failed.id}`) }) : t("diagSummaryOk")}
        </Text>
      )}
      {done && (
        <div className={s.row}>
          <Button size="small" icon={<Copy16Regular />} onClick={() => void copy()}>
            {t(copied === "yes" ? "copied" : "diagCopy")}
          </Button>
        </div>
      )}
      {done && copied === "manual" && (
        <>
          <Caption1>{t("diagCopyManual")}</Caption1>
          <Textarea className={s.report} readOnly rows={8} value={done.report} aria-label={t("diagCopy")} onFocus={(e) => e.currentTarget.select()} />
        </>
      )}
    </div>
  );
}
