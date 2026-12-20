import { isAgentRead, MAX_READ_ROUNDS, readLabel, readRequests, type AgentPlan, type DocContext, type TaskRequest } from "@miai/shared";
import type { HostAdapter } from "./hosts";
import type { TaskState } from "./useTask";

type Start = (id: string, req: TaskRequest) => Promise<TaskState>;

/**
 * Agent i flere trin (#20): kører agent-opgaven og lader modellen læse i dokumentet, før den laver
 * sin plan. Returnerer planen med læsninger, henter add-in'et det, der bedes om (ingen ændringer,
 * ingen bekræftelse – det er samme slags data som markeringen), og spørger igen med det. Efter
 * MAX_READ_ROUNDS runder får modellen ikke flere læsninger og skal lave planen.
 *
 * Excel: celler (`readRange`) og formelsporing (#76: `tracePrecedents` og `traceDependents`, kun
 * når værten kan spore). Word og PowerPoint (#104): afsnit (`readParagraphs`) og slides
 * (`readSlide`). Afsnit, der fortsætter det viste dokument, og slides med hele deres tekst bliver en
 * del af konteksten; derfor returneres konteksten, planen skal vises og udføres med.
 *
 * Alle skrivende handlinger vises stadig for brugeren og udføres først efter godkendelse.
 */
export async function planWithReads(
  start: Start,
  adapter: HostAdapter,
  req: { context: DocContext; params: Record<string, string>; history?: TaskRequest["history"]; attachments?: TaskRequest["attachments"] },
  onRead?: (what: string[] | null) => void,
): Promise<TaskState & { planContext: DocContext }> {
  let observations = "";
  let base = req.context;
  const traces = adapter.readForAgent ? (adapter.traces?.() ?? []) : [];
  try {
    for (let round = 0; ; round++) {
      const canRead = !!adapter.readForAgent && round < MAX_READ_ROUNDS;
      const context = observations ? { ...base, observations: observations.slice(0, 40_000) } : base;
      const final = await start("agent", {
        context,
        params: { ...req.params, agentReads: canRead ? "on" : "", agentTrace: canRead ? traces.join(",") : "" },
        history: req.history,
        attachments: req.attachments,
      });
      const plan = final.result as AgentPlan | undefined;
      if (final.status !== "done" || !plan) return { ...final, planContext: base };
      const reads = readRequests(plan, base, traces);
      if (!plan.actions.some(isAgentRead)) return { ...final, planContext: base };
      // Sidste runde, eller læsninger, der ikke kan udføres: vis resten af planen uden dem.
      if (!canRead || !reads.length) return { ...final, result: { ...plan, actions: plan.actions.filter((a) => !isAgentRead(a)) }, planContext: base };
      onRead?.(reads.map(readLabel));
      const got = await adapter.readForAgent!(reads, base).catch(
        (e: unknown) => `Could not read ${reads.map(readLabel).join(", ")}: ${e instanceof Error ? e.message : String(e)}`,
      );
      const text = typeof got === "string" ? got : got.text;
      if (typeof got !== "string" && got.context) base = got.context;
      if (text) observations += (observations ? "\n\n" : "") + text;
    }
  } finally {
    onRead?.(null);
  }
}
