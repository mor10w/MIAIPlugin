import { describe, expect, it } from "vitest";
import { docBlocks, keywordScores, rankBlocks, searchTerms, selectExcerpts } from "./docSearch.js";
import { paragraphByNumber, renderCitableParagraphs } from "./paragraphRefs.js";
import { TASKS } from "./tasks.js";
import { TaskRequest } from "./types.js";

const task = (id: string) => TASKS.find((t) => t.id === id)!;

const p = (text: string, style = "Normal") => ({ text, style });
const filler = (n: number) => `Afsnit ${n} handler om almindelige forhold i projektet og gentager sig selv for at fylde op i dokumentet.`;

/** Et langt dokument: overskrifter for hvert kapitel og fyldtekst, med svaret i sidste kapitel. */
function report() {
  const paras = [p("Årsrapport 2026", "Title")];
  for (let ch = 1; ch <= 10; ch++) {
    paras.push(p(`Kapitel ${ch}`, "Heading1"));
    for (let k = 0; k < 30; k++) paras.push(p(filler(paras.length + 1)));
  }
  paras.push(p("Konklusion", "Heading1"));
  paras.push(p("Omsætningen steg til 48,5 mio. kr., og bestyrelsen foreslår et udbytte på 12 kr. pr. aktie."));
  paras.push(p(""));
  paras.push(p("Tak for et godt år."));
  return paras;
}

describe("søgning i et langt Word-dokument (#105)", () => {
  it("ord stemmes, så bøjninger mødes, og fyldord springes over", () => {
    expect(searchTerms("Hvad var omsætningen i 2026?")).toEqual(["omsætn", "2026"]);
    expect(searchTerms("omsætning")).toEqual(["omsætn"]);
    expect(searchTerms("Udbytte pr. aktie: 12,5 kr")).toContain("12,5");
  });

  it("blokke begynder ved overskrifter og holder sig omkring mållængden", () => {
    const blocks = docBlocks(report(), 1_000);
    expect(blocks[0]).toMatchObject({ from: 1, to: 1, text: "Årsrapport 2026" });
    const last = blocks.at(-1)!;
    expect(last.heading).toBe("Konklusion");
    expect(last.text).toContain("Omsætningen steg");
    // Alle afsnit er med i præcis én blok.
    const covered = blocks.flatMap((b) => Array.from({ length: b.to - b.from + 1 }, (_, i) => b.from + i));
    expect(covered).toEqual(Array.from({ length: report().length }, (_, i) => i + 1));
    expect(Math.max(...blocks.map((b) => b.text.length))).toBeLessThan(1_300);
  });

  it("en tabelrække deles ikke mellem to blokke", () => {
    const cell = (row: number, col: number, text: string) => ({ text, style: "Normal", table: true, cell: { table: 1, row, col } });
    // Efter "Plan" er blokken fuld, men "Pris" står i samme række og kommer med.
    const paras = [p("x".repeat(996)), cell(1, 1, "Plan"), cell(1, 2, "Pris"), cell(2, 1, "Basis"), cell(2, 2, "499 kr")];
    const blocks = docBlocks(paras, 1_000);
    expect(blocks.map((b) => [b.from, b.to])).toEqual([
      [1, 3],
      [4, 5],
    ]);
  });

  it("nøgleord finder svaret i sidste kapitel, og uddragene har dokumentets numre", () => {
    const paras = report();
    const blocks = docBlocks(paras);
    const ranking = rankBlocks(keywordScores("Hvor stor var omsætningen, og hvad er udbyttet?", blocks));
    expect(blocks[ranking[0]].text).toContain("Omsætningen steg");
    const found = selectExcerpts(paras, blocks, ranking, 4_000, "keywords");
    expect(found.method).toBe("keywords");
    const answer = paras.findIndex((x) => x.text.startsWith("Omsætningen")) + 1;
    expect(paragraphByNumber(found.paragraphs, answer)?.text).toContain("48,5 mio. kr.");
    // Overskrifterne er med som disposition.
    expect(found.paragraphs.filter((x) => x.style === "Heading1")).toHaveLength(11);
    const text = renderCitableParagraphs(found.paragraphs);
    expect(text).toContain(`[¶${answer}] Omsætningen steg`);
    expect(text).toContain("[¶2] Kapitel 1\n[…]\n");
    expect(text.length).toBeLessThan(4_200);
    // Det tomme afsnit mellem svaret og slutningen giver ikke et hul.
    expect(text).toContain(
      `[¶${answer}] Omsætningen steg til 48,5 mio. kr., og bestyrelsen foreslår et udbytte på 12 kr. pr. aktie.\n[¶${answer + 2}] Tak for et godt år.`,
    );
  });

  it("embeddings finder en blok uden fælles ord, og rangeringerne lægges sammen", () => {
    // Blok 2 har søgeordet; blok 0 ligner spørgsmålet efter embedding-modellen.
    expect(rankBlocks([0, 0, 3])).toEqual([2]);
    expect(rankBlocks([0, 0, 3], [0.9, 0.1, 0.5])).toEqual([2, 0, 1]);
  });

  it("finder søgningen intet, sendes begyndelsen", () => {
    const paras = report();
    const blocks = docBlocks(paras);
    const found = selectExcerpts(paras, blocks, rankBlocks(keywordScores("Hvem er formand?", blocks)), 2_000, "keywords");
    expect(found.method).toBe("start");
    expect(found.paragraphs[0]).toMatchObject({ n: 1, text: "Årsrapport 2026" });
    expect(found.paragraphs.every((x, i) => x.n === i + 1)).toBe(true);
  });

  it("chatten får at vide, at den kun ser uddrag, og må ikke gætte resten", () => {
    const paras = report();
    const blocks = docBlocks(paras);
    const found = selectExcerpts(paras, blocks, rankBlocks(keywordScores("udbytte", blocks)), 4_000, "keywords");
    const msgs = task("chat").buildMessages(
      TaskRequest.parse({
        context: {
          host: "word",
          text: "…",
          isWholeDocument: true,
          paragraphs: found.paragraphs,
          excerpt: { paragraphs: 314, shown: found.shown, method: "keywords" },
        },
        params: { prompt: "Hvad er udbyttet?" },
      }),
    );
    const sys = msgs[0].content as string;
    expect(sys).toContain("The user's current document is long (314 paragraphs), so you see only its headings and the parts a search found");
    expect(sys).toContain("never guess what the rest says");
    expect(sys).toContain("cite the paragraph by its marker");
    expect(sys).not.toContain("[… afkortet]");
  });

  it("agenten får delene længere nede som læsestof", () => {
    const msgs = task("agent").buildMessages(
      TaskRequest.parse({
        context: { host: "word", text: "…", isWholeDocument: true, paragraphs: [p("Indledning")], searchExcerpts: "[…]\n¶320 Omsætningen steg." },
        params: { prompt: "Skriv konklusionen ind i indledningen" },
      }),
    );
    const user = msgs.at(-1)!.content as string;
    expect(user).toContain("as numbered paragraphs (only the first 1 – the document is long)");
    expect(user).toContain("Parts further down the document that match the request, found by search");
    expect(user).toContain("¶320 Omsætningen steg.");
  });
});
