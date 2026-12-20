import { describe, expect, it } from "vitest";
import { AgentPlan, MAX_READ_PARAGRAPHS, readLabel, readRequests, renderParagraphs, renderSlides, type AgentAction } from "./agent.js";
import { AGENT_CHECK_TASK, AgentCheck, normalizeCheck, renderSteps, writtenRanges } from "./agentCheck.js";
import { TaskRequest, type DocContext } from "./types.js";
import { TASKS } from "./tasks.js";

/** Agenten læser og kontrollerer (#104): læsninger i Word og PowerPoint og kontrollen efter planen. */

const agent = TASKS.find((t) => t.id === "agent")!;
const check = TASKS.find((t) => t.id === AGENT_CHECK_TASK)!;
const plan = (actions: unknown[]) => AgentPlan.parse({ summary: "", actions });
const text = (ctx: Partial<DocContext>, params: Record<string, string> = {}) => {
  const m = agent.buildMessages(TaskRequest.parse({ context: { host: "word", text: "", ...ctx }, params: { prompt: "Ret", ...params } }));
  return { system: m[0].content, user: m.at(-1)!.content };
};
const paras = (n: number) => Array.from({ length: n }, (_, i) => ({ text: `Afsnit ${i + 1}`, style: "Normal" }));

describe("læsninger i Word og PowerPoint", () => {
  it("Word: afsnit skæres ned til loftet og til dokumentets længde; afsnit efter det sidste læses ikke", () => {
    const reads = readRequests(
      plan([
        { action: "readParagraphs", from: 1, to: 500 },
        { action: "readParagraphs", from: 90, to: 200 },
        { action: "readParagraphs", from: 300, to: 310 },
        { action: "readParagraphs", from: 5, to: 2 },
      ]),
      { host: "word", docParagraphs: 120 },
    );
    expect(reads.map(readLabel)).toEqual([`¶1–${MAX_READ_PARAGRAPHS}`, "¶90–120"]);
  });

  it("Word: højst fire læsninger pr. runde, og et enkelt afsnit vises som ét nummer", () => {
    const reads = readRequests(plan(Array.from({ length: 6 }, (_, i) => ({ action: "readParagraphs", from: i + 1, to: i + 1 }))), { host: "word" });
    expect(reads.map(readLabel)).toEqual(["¶1", "¶2", "¶3", "¶4"]);
  });

  it("PowerPoint: kun slides, der findes", () => {
    const slides = [
      { layout: "A", shapes: [] },
      { layout: "A", shapes: [] },
    ];
    const reads = readRequests(
      plan([
        { action: "readSlide", slide: 2 },
        { action: "readSlide", slide: 7 },
      ]),
      { host: "powerpoint", slides },
    );
    expect(reads.map(readLabel)).toEqual(["slide 2"]);
  });

  it("læsninger fra en anden vært udføres ikke", () => {
    expect(readRequests(plan([{ action: "readSlide", slide: 1 }]), { host: "word" })).toEqual([]);
    expect(readRequests(plan([{ action: "readParagraphs", from: 1, to: 2 }]), { host: "excel" })).toEqual([]);
  });

  it("tekst, der ikke er med, markeres i præsentationen; afsnit kan vises med dokumentets numre", () => {
    expect(renderSlides([{ layout: "A", shapes: [{ name: "Body", kind: "body", text: "", cut: true }] }])).toContain(
      "1.1 [body] Body: (text not shown – the presentation is long)",
    );
    expect(renderParagraphs(paras(2), 40, "#")).toBe("#40 [Normal] Afsnit 1\n#41 [Normal] Afsnit 2");
  });
});

describe("agentens prompt", () => {
  it("Word: et afkortet dokument siger, hvor meget der er vist, og tilbyder readParagraphs", () => {
    const p = text({ isWholeDocument: true, paragraphs: paras(3), docParagraphs: 50, firstParagraph: 1 }, { agentReads: "on" });
    expect(p.user).toContain("Only ¶1–¶3 of the document's 50 paragraphs are shown.");
    expect(p.system).toContain("- readParagraphs {from, to}: LOOK at paragraphs you cannot see");
  });

  it("Word: en markering siger, hvor i dokumentet den står; det læste er kun til orientering", () => {
    const p = text(
      { paragraphs: paras(2), docParagraphs: 30, firstParagraph: 11, observations: "Document paragraphs 1–2:\n#1 [Normal] X" },
      { agentReads: "on" },
    );
    expect(p.user).toContain("The selection is paragraphs 11–12 of the document's 30 paragraphs");
    expect(p.user).toContain("Paragraphs you asked to read (read-only: you can only change the ¶ paragraphs above):\n<document>\nDocument paragraphs 1–2:");
  });

  it("Word: er hele dokumentet vist, eller er læsning ikke slået til, nævnes readParagraphs ikke i vejledningen", () => {
    expect(text({ isWholeDocument: true, paragraphs: paras(3), docParagraphs: 3 }, { agentReads: "on" }).system).not.toContain("LOOK at paragraphs");
    expect(text({ isWholeDocument: true, paragraphs: paras(3), docParagraphs: 50 }).system).not.toContain("LOOK at paragraphs");
    expect(text({ isWholeDocument: true, paragraphs: paras(3) }).user).not.toContain("paragraphs are shown");
  });

  it("PowerPoint: readSlide tilbydes kun, når tekst mangler", () => {
    const deck = (cut: boolean) => [{ layout: "A", shapes: [{ name: "Body", kind: "body" as const, text: cut ? "" : "Hej", ...(cut ? { cut } : {}) }] }];
    expect(text({ host: "powerpoint", slides: deck(true) }, { agentReads: "on" }).system).toContain("- readSlide {slide}");
    expect(text({ host: "powerpoint", slides: deck(false) }, { agentReads: "on" }).system).not.toContain("- readSlide {slide}");
  });

  it("en rettelse efter kontrollen beder kun om det, der skal rettes", () => {
    const p = text({ text: "Hej" }, { previousError: "- Der står stadig 'kunder'.", previousCode: "[]", previousCheck: "true" });
    expect(p.user).toContain("A check of the result found these problems:\n- Der står stadig 'kunder'.\nReturn ONLY actions that fix these problems.");
  });
});

describe("kontrollen efter planen", () => {
  it("prompten har ønsket, handlingerne med udfald og dokumentet som data", () => {
    const m = check.buildMessages(
      TaskRequest.parse({
        context: { host: "word", text: "¶1 [Normal] Vi har mange klienter." },
        params: { prompt: "Ret kunder", summary: "Retter.", steps: "- x → done", scope: "the whole document", language: "Danish" },
      }),
    );
    expect(m[0].content).toContain("You check the result of edits");
    expect(m[0].content).toContain("Write problems in Danish.");
    expect(m[1].content).toContain(
      "Request: Ret kunder\n\nThe plan, as the assistant described it: Retter.\n\nActions that ran, with their result:\n- x → done",
    );
    expect(m[1].content).toContain("The document now (the whole document):\n<document>\n¶1 [Normal] Vi har mange klienter.\n</document>");
    expect(check.internal).toBe(true);
    expect(check.output).toMatchObject({ kind: "json", schemaName: "agent_check" });
  });

  it("et svar uden problemer er ok; ok med problemer tæller som ok", () => {
    expect(normalizeCheck(AgentCheck.parse({ ok: false, problems: [" ", ""] }))).toEqual({ ok: true, problems: [] });
    expect(normalizeCheck(AgentCheck.parse({ ok: true, problems: ["x"] }))).toEqual({ ok: true, problems: [] });
    expect(normalizeCheck(AgentCheck.parse({ ok: false, problems: [" Mangler ¶2 "] }))).toEqual({ ok: false, problems: ["Mangler ¶2"] });
  });

  it("handlingerne vises uden begrundelse og med udfald", () => {
    const a = { action: "replace", find: "a", replace: "b", reason: "Fordi" } as AgentAction;
    expect(
      renderSteps([
        { action: a, ok: true },
        { action: a, ok: false, error: "not-found" },
      ]),
    ).toBe('- {"action":"replace","find":"a","replace":"b"} → done\n- {"action":"replace","find":"a","replace":"b"} → FAILED (not-found)');
  });

  it("Excel: de skrevne områder læses tilbage – formatering ikke", () => {
    const ctx = { excel: { tables: [{ name: "Salg", address: "Ark1!A1:C4", headers: ["A", "B", "C"] }], columnFormats: [] } };
    const actions = [
      { action: "setValues", address: "D2", values: [[1, 2, 3], [4]] },
      { action: "setValues", address: "'Mit ark'!B2", values: [["x"]] },
      { action: "setFormula", address: "Data!F2", formula: "=1" },
      { action: "clear", address: "A10:B11" },
      { action: "appendRows", table: "Salg", values: [[1, 2, 3]] },
      { action: "formatTable", target: "Salg", style: "TableStyleMedium2" },
      { action: "autofitColumns", address: "A1:C4" },
    ] as AgentAction[];
    expect(writtenRanges(actions, ctx)).toEqual(["D2:F3", "'Mit ark'!B2", "Data!F2", "A10:B11", "Ark1!A1:C5"]);
  });

  it("Excel: højst så mange celler, som en læsning må have", () => {
    const big = { action: "clear", address: "A1:Z1000" } as AgentAction;
    expect(writtenRanges([big, { action: "setFormula", address: "B2", formula: "=1" } as AgentAction], { excel: undefined })).toEqual(["B2"]);
  });
});
