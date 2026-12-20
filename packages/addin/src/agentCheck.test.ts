import { describe, expect, it } from "vitest";
import type { TaskEvent, TaskRequest } from "@miai/shared";
import type { Backend } from "./backend";
import { checkAgentResult, type CheckInput } from "./agentCheck";

/** Kontrollen efter agentens plan (#104): ét kald gennem backend'en, svaret valideres mod skemaet. */

const fake = (events: TaskEvent[], seen: { id?: string; req?: TaskRequest } = {}) =>
  ({
    runTask: async (id: string, req: TaskRequest, onEvent: (e: TaskEvent) => void) => {
      seen.id = id;
      seen.req = req;
      events.forEach(onEvent);
    },
  }) as unknown as Backend;

const input: CheckInput = {
  host: "word",
  prompt: "Ret kunder til klienter",
  summary: "Retter.",
  steps: [{ action: { action: "replace", find: "kunder", replace: "klienter", reason: "" }, ok: true }],
  readBack: { text: "¶1 [Normal] Vi har klienter.", scope: "the whole document" },
  language: "Danish",
};

describe("checkAgentResult", () => {
  it("sender ønsket, handlingerne og det læste til opgaven agent-check", async () => {
    const seen: { id?: string; req?: TaskRequest } = {};
    const r = await checkAgentResult(fake([{ type: "result", data: { ok: false, problems: ["Mangler ¶2."] } }], seen), input, new AbortController().signal);
    expect(r).toEqual({ ok: false, problems: ["Mangler ¶2."] });
    expect(seen.id).toBe("agent-check");
    expect(seen.req).toMatchObject({
      context: { host: "word", text: "¶1 [Normal] Vi har klienter." },
      params: { prompt: "Ret kunder til klienter", summary: "Retter.", scope: "the whole document", language: "Danish" },
    });
    expect(seen.req!.params!.steps).toBe('- {"action":"replace","find":"kunder","replace":"klienter"} → done');
  });

  it("kaster ved fejl og ved et svar uden for skemaet", async () => {
    await expect(checkAgentResult(fake([{ type: "error", message: "Modellen svarer ikke" }]), input, new AbortController().signal)).rejects.toThrow(
      "Modellen svarer ikke",
    );
    await expect(checkAgentResult(fake([{ type: "result", data: { fine: true } }]), input, new AbortController().signal)).rejects.toThrow(
      "Modellen svarede ikke i det forventede format.",
    );
  });
});
