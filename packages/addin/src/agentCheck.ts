import {
  AGENT_CHECK_MAX_CHARS,
  AGENT_CHECK_TASK,
  AgentCheck,
  normalizeCheck,
  renderSteps,
  type CheckedStep,
  type HostKind,
  type TaskEvent,
} from "@miai/shared";
import type { Backend } from "./backend";
import type { AgentReadBack } from "./hosts/types";

/** Det, kontrollen efter agentens plan (#104) får at vide. */
export interface CheckInput {
  host: HostKind;
  /** Brugerens ønske, som planen skulle opfylde. */
  prompt: string;
  /** Planens egen beskrivelse. */
  summary: string;
  /** De udførte handlinger med udfald. */
  steps: CheckedStep[];
  /** Det, der er læst tilbage efter handlingerne. */
  readBack: AgentReadBack;
  language: string;
}

/**
 * Kontrol efter agentens plan (#104): ét kald til modellen gennem den almindelige backend, med det
 * læste som dokument og handlingerne som data. Ændrer intet. Kaster ved fejl eller et svar, der ikke
 * følger skemaet, så visningen kan sige, at kontrollen ikke kunne gennemføres.
 */
export async function checkAgentResult(backend: Backend, input: CheckInput, signal: AbortSignal): Promise<AgentCheck> {
  let result: unknown;
  let failed: string | undefined;
  await backend.runTask(
    AGENT_CHECK_TASK,
    {
      context: { host: input.host, text: input.readBack.text.slice(0, AGENT_CHECK_MAX_CHARS + 200) },
      params: {
        prompt: input.prompt.slice(0, 4_000),
        summary: input.summary.slice(0, 1_000),
        steps: renderSteps(input.steps).slice(0, 4_000),
        scope: input.readBack.scope.slice(0, 400),
        language: input.language,
      },
    },
    (e: TaskEvent) => {
      if (e.type === "result") result = e.data;
      else if (e.type === "error") failed = e.message;
    },
    signal,
  );
  if (failed) throw new Error(failed);
  const parsed = AgentCheck.safeParse(result);
  if (!parsed.success) throw new Error("Modellen svarede ikke i det forventede format.");
  return normalizeCheck(parsed.data);
}
