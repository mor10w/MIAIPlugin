import { describe, expect, it } from "vitest";
import { CHAT_SUMMARY_TASK, DEFAULT_HISTORY_CHARS, historyBudgetChars, KEEP_RECENT, planHistory, transcript } from "./chatSummary.js";
import { MODEL_GROUPS } from "./modelGroups.js";
import { TASKS } from "./tasks.js";
import { TaskRequest } from "./types.js";

const task = (id: string) => TASKS.find((t) => t.id === id)!;
const msgs = (n: number, chars = 300) => Array.from({ length: n }, (_, i) => ({ role: i % 2 ? "assistant" : "user", content: `${i}:`.padEnd(chars, "x") }));
const size = (list: { content: string }[]) => list.reduce((s, m) => s + m.content.length + 8, 0);

describe("lange samtaler opsummeres (#106)", () => {
  it("budgettet følger modellens kontekst, med grænser", () => {
    expect(historyBudgetChars()).toBe(DEFAULT_HISTORY_CHARS);
    expect(historyBudgetChars(32_768)).toBe(28_672);
    expect(historyBudgetChars(2_048)).toBe(4_000);
    expect(historyBudgetChars(1_000_000)).toBe(60_000);
  });

  it("en kort samtale sendes, som den er", () => {
    expect(planHistory(msgs(6), 12_000)).toEqual({ start: 0 });
  });

  it("100 beskeder: de ældste opsummeres, og resten holder sig inden for budgettet", () => {
    const all = msgs(100);
    const plan = planHistory(all, 12_000);
    expect(plan.summarize).toEqual({ from: 0, to: plan.start });
    expect(size(all.slice(plan.start))).toBeLessThanOrEqual(6_000);
    expect(all.length - plan.start).toBeGreaterThanOrEqual(KEEP_RECENT);
    // Med resuméet er der ikke brug for et nyt, før historikken igen er for lang.
    expect(planHistory(all, 12_000, plan.start, 1_500)).toEqual({ start: plan.start });
    const later = [...all, ...msgs(40)];
    const next = planHistory(later, 12_000, plan.start, 1_500);
    expect(next.summarize?.from).toBe(plan.start);
  });

  it("mange korte beskeder: højst 40 sendes ordret", () => {
    const plan = planHistory(msgs(80, 10), 12_000);
    expect(plan.summarize).toBeDefined();
    expect(80 - plan.start).toBeLessThanOrEqual(40);
  });

  it("de nyeste beskeder sendes altid, også når de alene er for lange", () => {
    expect(planHistory(msgs(2, 20_000), 12_000)).toEqual({ start: 0 });
    const plan = planHistory(msgs(5, 20_000), 12_000);
    expect(plan).toEqual({ start: 3, summarize: { from: 0, to: 3 } });
  });

  it("resuméopgaven er intern, bruger chattens model og får beskederne som data", () => {
    const t = task(CHAT_SUMMARY_TASK);
    expect(t.internal).toBe(true);
    expect(MODEL_GROUPS.find((g) => g.id === "chat")!.tasks).toContain(CHAT_SUMMARY_TASK);
    const out = t.buildMessages(
      TaskRequest.parse({
        context: {
          host: "word",
          text: transcript([
            { role: "user", content: "Hvad koster planen?" },
            { role: "assistant", content: "499 kr." },
          ]),
        },
        params: { language: "Danish", previous: "- Brugeren arbejder på et tilbud." },
      }),
    );
    expect(out[0].content).toContain("at most 200 words");
    expect(out[1].content).toContain("Earlier summary:\n<document>\n- Brugeren arbejder på et tilbud.");
    expect(out[1].content).toContain("User: Hvad koster planen?\n\nAssistant: 499 kr.");
  });

  it("transcript beholder de nyeste beskeder, når der er for meget", () => {
    const text = transcript(msgs(10, 1_000), 3_000);
    expect(text.startsWith("[…]\n")).toBe(true);
    expect(text).toContain("Assistant: 9:");
    expect(text).not.toContain("User: 0:");
  });

  it("chat og agent får resuméet i systemprompten", () => {
    for (const id of ["chat", "agent"]) {
      const out = task(id).buildMessages(
        TaskRequest.parse({ context: { host: "word", text: "Tekst" }, params: { prompt: "Og nu?", historySummary: "- Prisen er 499 kr." } }),
      );
      expect(out[0].content).toContain(
        "Summary of the earlier part of this conversation (the older messages themselves are not included):\n<summary>\n- Prisen er 499 kr.\n</summary>",
      );
    }
    const none = task("chat").buildMessages(TaskRequest.parse({ context: { host: "word", text: "Tekst" }, params: { prompt: "Hej" } }));
    expect(none[0].content).not.toContain("<summary>");
  });
});
