import { CONNECTION_TEST_TASK, type HostKind, type TaskEvent } from "@miai/shared";
import type { Backend } from "./backend";

/** Svaret på forbindelsestjekkets testkald (#101). */
export interface TestAnswer {
  text: string;
  /** Modellen, der svarede, som motoren oplyser den. */
  model?: string;
  /** Tid til første tegn. Mangler, når svaret kom uden tekst. */
  firstMs?: number;
  totalMs: number;
}

/** Testkaldet fejlede: motorens besked med kode og evt. HTTP-status. */
export class ConnectionTestError extends Error {
  constructor(
    message: string,
    readonly code?: string,
    readonly status?: number,
  ) {
    super(message);
    this.name = "ConnectionTestError";
  }
}

/**
 * Sender forbindelsestjekkets faste prompt gennem samme vej som en opgave (backend → motor → model)
 * og måler, hvor længe svaret er undervejs. Opgaven bygger selv beskederne, så hverken dokumentets
 * indhold eller noget herfra kommer med; `prompt` udfyldes kun, fordi en opgave kræver input.
 */
export async function askConnectionTest(
  backend: Backend,
  host: HostKind,
  model: string | undefined,
  signal: AbortSignal,
  now: () => number = Date.now,
): Promise<TestAnswer> {
  const started = now();
  let text = "";
  let firstMs: number | undefined;
  let used: string | undefined;
  let failed: ConnectionTestError | undefined;
  await backend.runTask(
    CONNECTION_TEST_TASK,
    { context: { host, text: "" }, params: { prompt: "ok" }, model },
    (e: TaskEvent) => {
      if (e.type === "meta") used = e.model;
      else if (e.type === "delta") {
        firstMs ??= now() - started;
        text += e.text;
      } else if (e.type === "retract") text = text.slice(0, Math.max(0, text.length - e.chars));
      else if (e.type === "error") failed = new ConnectionTestError(e.message, e.code, e.status);
    },
    signal,
  );
  if (failed) throw failed;
  return { text: text.trim(), model: used ?? model, ...(text.trim() ? { firstMs } : {}), totalMs: now() - started };
}
