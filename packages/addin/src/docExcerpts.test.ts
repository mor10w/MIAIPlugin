import { beforeEach, describe, expect, it } from "vitest";
import { agentExcerpts, excerptContext, findExcerpts, resetDocIndex, searchQuery, type DocEmbedder } from "./docExcerpts";

const p = (text: string, style = "Normal") => ({ text, style });

/** 200 afsnit fyld i kapitler; svaret står sidst og deler ingen ord med spørgsmålet. */
function doc(answer = "Bestyrelsen anbefaler, at overskuddet udbetales til ejerne.") {
  const paras = [p("Rapport", "Title")];
  for (let ch = 1; ch <= 5; ch++) {
    paras.push(p(`Kapitel ${ch}`, "Heading1"));
    for (let k = 0; k < 40; k++) paras.push(p(`Rutinebeskrivelse nummer ${paras.length + 1} af drift og vedligehold i afdelingen.`));
  }
  paras.push(p(answer));
  return paras;
}

/** Embeddings, hvor "udbytte" og "overskuddet udbetales" ligner hinanden – uden fælles ord. */
function fakeEmbedder() {
  const calls: { texts: string[]; kind: string }[] = [];
  const embedder: DocEmbedder = {
    model: "bge-m3",
    embed: async (texts, kind) => {
      calls.push({ texts, kind });
      return texts.map((t) => (/udbytte|udbetal/i.test(t) ? [1, 0] : [0, 1]));
    },
  };
  return { embedder, calls };
}

beforeEach(() => resetDocIndex());

describe("uddrag af et langt Word-dokument (#105)", () => {
  it("embeddings finder svaret uden fælles ord, og kun ændrede blokke får nye embeddings", async () => {
    const { embedder, calls } = fakeEmbedder();
    const paras = doc();
    const found = await findExcerpts("Hvor stort bliver udbyttet?", paras, 3_000, embedder);
    expect(found.method).toBe("embeddings");
    expect(found.paragraphs.some((x) => x.n === paras.length && x.text.includes("overskuddet udbetales"))).toBe(true);
    const first = calls.filter((c) => c.kind === "document").flatMap((c) => c.texts).length;
    expect(first).toBeGreaterThan(5);

    // Et afsnit ændres: kun dets blok sendes igen.
    calls.length = 0;
    const changed = doc("Bestyrelsen anbefaler, at overskuddet udbetales til ejerne i maj.");
    await findExcerpts("Hvor stort bliver udbyttet?", changed, 3_000, embedder);
    const again = calls.filter((c) => c.kind === "document").flatMap((c) => c.texts);
    expect(again).toHaveLength(1);
    expect(again[0]).toContain("i maj");
  });

  it("uden embeddings, eller når de fejler, søges der på nøgleord", async () => {
    const paras = doc("Udbyttet bliver 12 kr. pr. aktie.");
    expect((await findExcerpts("Hvor stort bliver udbyttet?", paras, 3_000)).method).toBe("keywords");
    const failing: DocEmbedder = { model: "x", embed: () => Promise.reject(new Error("404")) };
    const found = await findExcerpts("Hvor stort bliver udbyttet?", paras, 3_000, failing);
    expect(found.method).toBe("keywords");
    expect(found.paragraphs.at(-1)).toMatchObject({ n: paras.length, text: "Udbyttet bliver 12 kr. pr. aktie." });
  });

  it("konteksten får uddragene, dokumentets antal afsnit og ingen afkortning", async () => {
    const paras = doc("Udbyttet bliver 12 kr. pr. aktie.");
    const found = await findExcerpts("udbyttet", paras, 3_000);
    const ctx = excerptContext({ host: "word", text: "…", isWholeDocument: true, truncated: true, originalChars: 99_000 }, paras, found);
    expect(ctx.truncated).toBeUndefined();
    expect(ctx.originalChars).toBeUndefined();
    expect(ctx.excerpt).toEqual({ paragraphs: paras.length, shown: found.shown, method: "keywords" });
    expect(ctx.text).toContain("Kapitel 5\n[…]\n");
    expect(ctx.text.endsWith("Udbyttet bliver 12 kr. pr. aktie.")).toBe(true);
  });

  it("agenten får de fundne dele længere nede som læsestof med dokumentets numre", async () => {
    const paras = doc("Udbyttet bliver 12 kr. pr. aktie.");
    const ctx = { host: "word" as const, text: "…", isWholeDocument: true, paragraphs: paras.slice(0, 50) };
    const out = await agentExcerpts(ctx, "Skriv udbyttet ind i indledningen", paras);
    expect(out.searchExcerpts).toContain(`¶${paras.length} Udbyttet bliver 12 kr. pr. aktie.`);
    // Afsnit, agenten allerede ser, gentages ikke.
    expect(out.searchExcerpts).not.toMatch(/¶([1-9]|[1-4]\d|50) /);
    // Ser agenten hele dokumentet, ændres intet.
    expect(await agentExcerpts({ ...ctx, paragraphs: paras }, "udbyttet", paras)).toEqual({ ...ctx, paragraphs: paras });
  });

  it("en kort opfølgning søger også med det forrige spørgsmål", () => {
    const earlier = [
      { role: "user", content: "Hvor stort er udbyttet?" },
      { role: "assistant", content: "12 kr." },
    ];
    expect(searchQuery("Og i 2025?", earlier)).toBe("Hvor stort er udbyttet?\nOg i 2025?");
    expect(searchQuery("Hvad skriver rapporten om udbyttet for regnskabsåret 2025?", earlier)).toBe(
      "Hvad skriver rapporten om udbyttet for regnskabsåret 2025?",
    );
    expect(searchQuery("Udbytte?", [])).toBe("Udbytte?");
  });
});
