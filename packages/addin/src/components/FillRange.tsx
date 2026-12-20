import { useCallback, useEffect, useMemo, useRef, useState } from "react";
import {
  Button,
  Caption1,
  Dropdown,
  Field,
  MessageBar,
  MessageBarBody,
  Option,
  ProgressBar,
  Spinner,
  Switch,
  Text,
  Textarea,
  makeStyles,
  tokens,
} from "@fluentui/react-components";
import { ArrowSync20Regular, ArrowUndo16Regular, Checkmark20Regular, Eye20Regular, Stop20Regular } from "@fluentui/react-icons";
import {
  activeEndpoint,
  checkFillBatch,
  FILL_BATCH_ROWS,
  FILL_PREVIEW_ROWS,
  FILL_RANGE_TASK,
  fillRowLimit,
  type FillCell,
  type FillRow,
  type FillSkip,
  type SettingsView,
  type TaskView,
} from "@miai/shared";
import { useBackend } from "../backend";
import { defaultInputs, defaultTarget, fillBatches, fillColumns, fillRemainingSeconds, fillRequest, guessHeader, planFill, rowList } from "../fillRange";
import type { HostAdapter } from "../hosts";
import type { FillOutcome, FillSource } from "../hosts/types";
import { useI18n, type T } from "../i18n";
import { ui } from "../theme";

/**
 * Udfyld efter eksempel (#103): brugeren markerer et område, vælger den kolonne, der skal udfyldes,
 * og godkender en forhåndsvisning af de første rækker. Resten køres i portioner med fremdrift og
 * stop. Værdierne skrives først, når kørslen er færdig eller stoppet – i ét fortryd-trin.
 */

/** Så mange rækker af markeringen læses højst. Loftet over en kørsel er politikkens og er lavere. */
const READ_MAX_ROWS = 20_000;
/** Giver så mange portioner i træk ikke et gyldigt svar, stoppes kørslen: så er det modellen, ikke rækkerne. */
const MAX_FAILED_BATCHES = 3;

const useStyles = makeStyles({
  root: { display: "flex", flexDirection: "column", gap: tokens.spacingVerticalM },
  muted: { color: tokens.colorNeutralForeground3 },
  row: { display: "flex", gap: tokens.spacingHorizontalS, alignItems: "center", flexWrap: "wrap" },
  grow: { flex: 1 },
  tableWrap: { overflowX: "auto", maxHeight: ui.codeMaxHeight, overflowY: "auto" },
  table: {
    borderCollapse: "collapse",
    width: "100%",
    fontSize: tokens.fontSizeBase200,
    "& th, & td": {
      border: `${tokens.strokeWidthThin} solid ${tokens.colorNeutralStroke2}`,
      padding: `${tokens.spacingVerticalXXS} ${tokens.spacingHorizontalXS}`,
      textAlign: "left",
      verticalAlign: "top",
    },
    "& th": { backgroundColor: tokens.colorNeutralBackground3, fontWeight: tokens.fontWeightSemibold },
  },
  input: { maxWidth: ui.chipNameMax, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" },
  value: { fontWeight: tokens.fontWeightSemibold },
  skipped: { color: tokens.colorPaletteDarkOrangeForeground1, fontStyle: "italic" },
});

type Phase = "setup" | "previewing" | "preview" | "running" | "writing" | "done";

interface Outcome {
  fill?: FillOutcome;
  /** Rækker, der ikke fik en værdi (ugyldigt svar, mangler, kunne ikke afgøres). */
  skipped: number[];
  /** Rækker, kørslen ikke nåede, fordi den blev stoppet. */
  notRun: number;
  failed?: boolean;
  undone?: boolean;
}

const SKIP_KEY: Record<FillSkip, Parameters<T>[0]> = {
  invalid: "fillSkipInvalid",
  missing: "fillSkipMissing",
  empty: "fillSkipEmpty",
  duplicate: "fillSkipDuplicate",
  "too-long": "fillSkipTooLong",
};

const duration = (t: T, seconds: number) =>
  seconds < 90 ? t("fillSeconds", { n: Math.max(5, Math.round(seconds / 5) * 5) }) : t("fillMinutes", { n: Math.round(seconds / 60) });

export function FillRange({ adapter, task }: { adapter: HostAdapter; task: TaskView }) {
  const { t, lang } = useI18n();
  const s = useStyles();
  const api = useBackend();

  const [view, setView] = useState<SettingsView>();
  const [source, setSource] = useState<FillSource | null>();
  const [hasHeader, setHasHeader] = useState(true);
  const [target, setTarget] = useState(-1);
  const [inputs, setInputs] = useState<number[]>([]);
  const [prompt, setPrompt] = useState("");
  const [phase, setPhase] = useState<Phase>("setup");
  const [cells, setCells] = useState<FillCell[]>([]);
  const [progress, setProgress] = useState<{ done: number; total: number; remaining?: number }>();
  const [perRowMs, setPerRowMs] = useState<number>();
  const [error, setError] = useState<string>();
  const [outcome, setOutcome] = useState<Outcome>();
  const [marked, setMarked] = useState(false);
  const [busy, setBusy] = useState(false);
  const abortRef = useRef<AbortController | null>(null);

  useEffect(() => {
    api.settings().then(setView, () => setView(undefined));
  }, [api]);

  const load = useCallback(async () => {
    setError(undefined);
    setSource(undefined);
    setOutcome(undefined);
    setCells([]);
    setPhase("setup");
    try {
      const src = (await adapter.readFillSource?.(READ_MAX_ROWS)) ?? null;
      setSource(src);
      if (!src) return;
      const header = guessHeader(src);
      const cols = fillColumns(src, header);
      const tgt = defaultTarget(cols);
      setHasHeader(header);
      setTarget(tgt);
      setInputs(defaultInputs(cols, tgt));
    } catch (err) {
      setSource(null);
      setError((err as Error).message);
    }
  }, [adapter]);
  useEffect(() => {
    void load();
    return () => abortRef.current?.abort();
  }, [load]);

  const columns = useMemo(() => (source ? fillColumns(source, hasHeader) : []), [source, hasHeader]);
  const columnName = (i: number) => (columns[i]?.header ? `${columns[i].letter} · ${columns[i].header}` : `${t("fillColumn")} ${columns[i]?.letter ?? ""}`);
  const plan = useMemo(
    () => (source && target >= 0 ? planFill(source, { hasHeader, target, inputs: inputs.filter((i) => i !== target) }, t("fillColumn")) : undefined),
    [source, hasHeader, target, inputs, t],
  );

  const limit = view ? fillRowLimit(view.policy) : 0;
  const noJson = view ? activeEndpoint(view.settings).structuredOutput === "none" : false;
  const rows: FillRow[] = useMemo(() => (plan ? plan.todo.slice(0, Math.max(0, limit)) : []), [plan, limit]);
  const needHint = !!plan && !prompt.trim() && plan.examples.length === 0;
  const canRun = !!source && !!plan && rows.length > 0 && inputs.length > 0 && !noJson && limit > 0 && !needHint;

  /** Kører én portion. Et ugyldigt svar giver en portion uden værdier; andre fejl stopper kørslen. */
  const runBatch = async (batch: FillRow[], signal: AbortSignal): Promise<{ cells: FillCell[]; fatal?: string; invalid?: boolean }> => {
    const numbers = batch.map((r) => r.row);
    let result: unknown;
    let failure: { message: string; code?: string } | undefined;
    try {
      await api.runTask(
        FILL_RANGE_TASK,
        fillRequest(source!, plan!, batch, { total: rows.length, prompt, lang }),
        (e) => {
          if (e.type === "result") result = e.data;
          else if (e.type === "error") failure = { message: e.message, code: e.code };
        },
        signal,
      );
    } catch (err) {
      failure = { message: (err as Error).message };
    }
    if (signal.aborted) return { cells: [] };
    if (failure) {
      // Modellen svarede, men ikke med gyldigt JSON (også efter motorens genforsøg): rækkerne springes over.
      if (failure.code === "UPSTREAM_PROTOCOL") return { cells: numbers.map((row) => ({ row, skip: "invalid" as const })), invalid: true };
      return { cells: [], fatal: failure.message };
    }
    const checked = checkFillBatch(numbers, result, plan!.numeric);
    return { cells: checked, invalid: checked.every((c) => c.skip === "invalid") };
  };

  const preview = async () => {
    if (!canRun) return;
    setError(undefined);
    setOutcome(undefined);
    setPhase("previewing");
    const abort = new AbortController();
    abortRef.current = abort;
    const batch = rows.slice(0, FILL_PREVIEW_ROWS);
    const started = Date.now();
    const out = await runBatch(batch, abort.signal);
    if (abort.signal.aborted) return setPhase("setup");
    if (out.fatal) {
      setError(out.fatal);
      return setPhase("setup");
    }
    setPerRowMs((Date.now() - started) / batch.length);
    setCells(out.cells);
    setPhase("preview");
  };

  const write = async (all: FillCell[], notRun: number, failed = false) => {
    const values = all.flatMap((c) => (c.value !== undefined ? [{ row: c.row, value: c.value }] : []));
    const skipped = all.filter((c) => c.skip).map((c) => c.row);
    if (!values.length) {
      setOutcome({ skipped, notRun, failed });
      return setPhase("done");
    }
    setPhase("writing");
    try {
      const fill = await adapter.applyFill!(source!, target, values, { onUnmarked: () => setMarked(false) });
      setMarked(!!fill.unmark);
      setOutcome({ fill, skipped, notRun, failed });
    } catch (err) {
      setError((err as Error).message);
      setOutcome({ skipped, notRun, failed });
    }
    setPhase("done");
  };

  const approve = async () => {
    const abort = new AbortController();
    abortRef.current = abort;
    const all = [...cells];
    const rest = rows.slice(all.length);
    setPhase("running");
    setProgress({ done: all.length, total: rows.length, remaining: perRowMs !== undefined ? Math.round((perRowMs * rest.length) / 1000) : undefined });
    const started = Date.now();
    let failedInARow = 0;
    let fatal: string | undefined;
    for (const batch of fillBatches(rest, FILL_BATCH_ROWS)) {
      const out = await runBatch(batch, abort.signal);
      if (abort.signal.aborted) break;
      if (out.fatal) {
        fatal = out.fatal;
        break;
      }
      all.push(...out.cells);
      setCells([...all]);
      const doneNow = all.length - cells.length;
      setProgress({ done: all.length, total: rows.length, remaining: fillRemainingSeconds(doneNow, rest.length, Date.now() - started) });
      failedInARow = out.invalid ? failedInARow + 1 : 0;
      if (failedInARow >= MAX_FAILED_BATCHES) break;
    }
    if (fatal) setError(fatal);
    // Stoppet eller afbrudt af en fejl: det, der er nået, skrives alligevel – i ét fortryd-trin.
    await write(all, rows.length - all.length, failedInARow >= MAX_FAILED_BATCHES);
  };

  const stop = () => abortRef.current?.abort();

  const undo = async () => {
    if (!outcome?.fill) return;
    setBusy(true);
    try {
      await outcome.fill.undo();
      setMarked(false);
      setOutcome({ ...outcome, fill: undefined, undone: true });
    } catch (err) {
      setError((err as Error).message);
    } finally {
      setBusy(false);
    }
  };

  const unmark = async () => {
    setBusy(true);
    await outcome?.fill?.unmark?.().catch(() => {});
    setMarked(false);
    setBusy(false);
  };

  if (source === undefined) return <Spinner size="tiny" label={t("fillReading")} />;

  const reread = (
    <Button icon={<ArrowSync20Regular />} onClick={() => void load()} disabled={phase === "previewing" || phase === "running" || phase === "writing"}>
      {t("fillReread")}
    </Button>
  );

  if (source === null)
    return (
      <div className={s.root}>
        <Text>{t("fillNoSelection")}</Text>
        {error && (
          <MessageBar intent="error">
            <MessageBarBody>{error}</MessageBarBody>
          </MessageBar>
        )}
        <div className={s.row}>{reread}</div>
      </div>
    );

  const editable = phase === "setup";
  const param = task.params.find((p) => p.name === "prompt");
  const firstInput = inputs.find((i) => i !== target);
  const inputOf = (row: number) => (firstInput === undefined ? "" : String(source.values[row - source.row0]?.[firstInput] ?? ""));
  const restRows = rows.length - cells.length;

  return (
    <div className={s.root}>
      <Caption1 className={s.muted} data-testid="fill-source">
        {t("fillSource", { address: `${source.sheet}!${source.address}`, rows: source.values.length - (hasHeader ? 1 : 0) })}
      </Caption1>
      {source.truncated && (
        <MessageBar intent="warning">
          <MessageBarBody>{t("fillTruncated", { rows: source.values.length, cols: columns.length })}</MessageBarBody>
        </MessageBar>
      )}

      <Switch label={t("fillHeader")} checked={hasHeader} disabled={!editable} onChange={(_, d) => setHasHeader(d.checked)} />

      <Field label={t("fillTarget")}>
        <Dropdown
          data-testid="fill-target"
          disabled={!editable}
          value={target >= 0 ? columnName(target) : ""}
          selectedOptions={target >= 0 ? [String(target)] : []}
          onOptionSelect={(_, d) => {
            const next = Number(d.optionValue);
            setTarget(next);
            setInputs(defaultInputs(columns, next));
          }}
        >
          {columns.map((c) => (
            <Option key={c.index} value={String(c.index)} text={columnName(c.index)}>
              {columnName(c.index)}
            </Option>
          ))}
        </Dropdown>
      </Field>

      <Field label={t("fillInputs")}>
        <Dropdown
          data-testid="fill-inputs"
          multiselect
          disabled={!editable}
          value={inputs
            .filter((i) => i !== target)
            .map(columnName)
            .join(", ")}
          selectedOptions={inputs.filter((i) => i !== target).map(String)}
          onOptionSelect={(_, d) => setInputs(d.selectedOptions.map(Number).sort((a, b) => a - b))}
        >
          {columns
            .filter((c) => c.index !== target)
            .map((c) => (
              <Option key={c.index} value={String(c.index)} text={columnName(c.index)}>
                {columnName(c.index)}
              </Option>
            ))}
        </Dropdown>
      </Field>

      <Field label={param?.label[lang]}>
        <Textarea
          resize="vertical"
          rows={2}
          disabled={!editable}
          placeholder={param?.placeholder?.[lang]}
          value={prompt}
          onChange={(_, d) => setPrompt(d.value)}
        />
      </Field>

      {plan && (
        <Caption1 className={s.muted} data-testid="fill-summary">
          {plan.todo.length > 0 ? t("fillSummary", { todo: plan.todo.length, examples: plan.examples.length, filled: plan.filled }) : t("fillNothing")}
        </Caption1>
      )}
      {editable && noJson && (
        <MessageBar intent="warning">
          <MessageBarBody>{t("fillNoJson")}</MessageBarBody>
        </MessageBar>
      )}
      {editable && view && limit <= 0 && (
        <MessageBar intent="warning">
          <MessageBarBody>{t("fillDisabled")}</MessageBarBody>
        </MessageBar>
      )}
      {editable && plan && limit > 0 && plan.todo.length > limit && (
        <MessageBar intent="info">
          <MessageBarBody>{t("fillOverLimit", { limit, n: plan.todo.length })}</MessageBarBody>
        </MessageBar>
      )}
      {editable && needHint && plan && plan.todo.length > 0 && <Caption1 className={s.muted}>{t("fillNeedHint")}</Caption1>}

      {error && (
        <MessageBar intent="error">
          <MessageBarBody>{error}</MessageBarBody>
        </MessageBar>
      )}

      {phase === "setup" && (
        <div className={s.row}>
          <Button appearance="primary" icon={<Eye20Regular />} disabled={!canRun} onClick={() => void preview()}>
            {t("fillPreview")}
          </Button>
          {reread}
        </div>
      )}

      {phase === "previewing" && (
        <div className={s.row}>
          <Spinner size="tiny" label={t("fillPreviewRunning", { n: Math.min(FILL_PREVIEW_ROWS, rows.length) })} />
          <span className={s.grow} />
          <Button icon={<Stop20Regular />} onClick={stop}>
            {t("stop")}
          </Button>
        </div>
      )}

      {(phase === "preview" || phase === "running" || phase === "writing") && cells.length > 0 && (
        <section aria-label={t("fillPreviewTitle", { n: Math.min(cells.length, FILL_PREVIEW_ROWS) })} className={s.root}>
          <Text weight="semibold">{t("fillPreviewTitle", { n: Math.min(cells.length, FILL_PREVIEW_ROWS) })}</Text>
          <div className={s.tableWrap}>
            <table className={s.table} data-testid="fill-preview">
              <thead>
                <tr>
                  <th>{t("fillColRow")}</th>
                  {firstInput !== undefined && <th>{columns[firstInput]?.header || `${t("fillColumn")} ${columns[firstInput]?.letter}`}</th>}
                  <th>{plan?.target}</th>
                </tr>
              </thead>
              <tbody>
                {cells.slice(0, FILL_PREVIEW_ROWS).map((c) => (
                  <tr key={c.row}>
                    <td>{c.row}</td>
                    {firstInput !== undefined && (
                      <td className={s.input} title={inputOf(c.row)}>
                        {inputOf(c.row)}
                      </td>
                    )}
                    {c.skip ? <td className={s.skipped}>{t(SKIP_KEY[c.skip])}</td> : <td className={s.value}>{String(c.value)}</td>}
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </section>
      )}

      {phase === "preview" && (
        <>
          <Caption1>{t("fillPreviewHint")}</Caption1>
          {restRows > 0 && (
            <Caption1 className={s.muted} data-testid="fill-rest">
              {t("fillRest", { n: restRows })}
              {perRowMs !== undefined && (perRowMs * restRows) / 1000 >= 5 ? ` · ${duration(t, (perRowMs * restRows) / 1000)}` : ""}
            </Caption1>
          )}
          <div className={s.row}>
            <Button appearance="primary" icon={<Checkmark20Regular />} onClick={() => void approve()}>
              {restRows > 0 ? t("fillApprove") : t("fillApproveOnly")}
            </Button>
            <Button
              onClick={() => {
                setCells([]);
                setPhase("setup");
              }}
            >
              {t("fillDiscard")}
            </Button>
          </div>
        </>
      )}

      {phase === "running" && progress && (
        <div className={s.root} aria-live="polite">
          <ProgressBar value={progress.done} max={progress.total} aria-label={t("fillProgress", { done: progress.done, total: progress.total })} />
          <div className={s.row}>
            <Caption1 data-testid="fill-progress">
              {t("fillProgress", { done: progress.done, total: progress.total })}
              {progress.remaining !== undefined && progress.remaining >= 5 ? ` · ${t("fillRemaining", { time: duration(t, progress.remaining) })}` : ""}
            </Caption1>
            <span className={s.grow} />
            <Button icon={<Stop20Regular />} onClick={stop}>
              {t("stop")}
            </Button>
          </div>
        </div>
      )}

      {phase === "writing" && <Spinner size="tiny" label={t("fillWriting")} />}

      {phase === "done" && outcome && (
        <div className={s.root} data-testid="fill-outcome">
          <MessageBar intent={outcome.undone ? "info" : outcome.fill && !outcome.failed ? "success" : "warning"}>
            <MessageBarBody>
              {outcome.undone
                ? t("undone")
                : outcome.fill
                  ? t("fillDone", { n: outcome.fill.written, col: plan?.targetLetter ?? "" })
                  : t("fillNothingWritten")}
            </MessageBarBody>
          </MessageBar>
          {outcome.failed && <Caption1>{t("fillFailed")}</Caption1>}
          {outcome.notRun > 0 && !outcome.undone && <Caption1>{t("fillStopped", { n: outcome.notRun })}</Caption1>}
          {outcome.skipped.length > 0 && !outcome.undone && (
            <Caption1>{t("fillSkippedRows", { n: outcome.skipped.length, rows: rowList(outcome.skipped) })}</Caption1>
          )}
          {!!outcome.fill?.changed && <Caption1>{t("fillChanged", { n: outcome.fill.changed })}</Caption1>}
          {outcome.fill?.nativeUndo && <Caption1 className={s.muted}>{t("agentUndoNative")}</Caption1>}
          <div className={s.row}>
            {outcome.fill && (
              <Button icon={<ArrowUndo16Regular />} disabled={busy} onClick={() => void undo()}>
                {t("undo")}
              </Button>
            )}
            {outcome.fill && marked && (
              <Button appearance="subtle" disabled={busy} onClick={() => void unmark()}>
                {t("agentUnmark")}
              </Button>
            )}
            <Button appearance="subtle" icon={<ArrowSync20Regular />} disabled={busy} onClick={() => void load()}>
              {t("fillAgain")}
            </Button>
          </div>
        </div>
      )}
    </div>
  );
}
