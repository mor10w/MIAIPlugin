import { describe, expect, it } from "vitest";
import { defaultInputs, defaultTarget, fillBatches, fillColumns, fillRemainingSeconds, fillRequest, guessHeader, planFill, rowList } from "./fillRange";
import type { FillSource } from "./hosts/types";

/** Udfyld efter eksempel (#103): hvad der læses ud af markeringen, og hvad der sendes pr. portion. */

const source = (values: unknown[][], over: Partial<FillSource> = {}): FillSource => ({ sheet: "Ark1", address: "A1:C7", row0: 1, col0: 0, values, ...over });

const SHEET = source([
  ["Tekst", "Beløb", "Kategori"],
  ["Rema 1000", 132, "Mad"],
  ["Movia", 440, "Transport"],
  ["Netto", 99, "Mad"],
  ["DSB", 398, ""],
  ["", "", ""],
  ["Føtex", 250, ""],
]);

describe("kolonnerne i markeringen", () => {
  it("overskrifter genkendes, og kolonnen med flest tomme celler foreslås som mål", () => {
    expect(guessHeader(SHEET)).toBe(true);
    const cols = fillColumns(SHEET, true);
    expect(cols.map((c) => [c.letter, c.header, c.filled, c.empty])).toEqual([
      ["A", "Tekst", 5, 1],
      ["B", "Beløb", 5, 1],
      ["C", "Kategori", 3, 3],
    ]);
    expect(defaultTarget(cols)).toBe(2);
    expect(defaultInputs(cols, 2)).toEqual([0, 1]);
  });

  it("tal i første række er ikke overskrifter; kolonnerne får så bogstaver som navn", () => {
    const s = source(
      [
        ["Rema 1000", 132, "Mad"],
        ["DSB", 398, ""],
      ],
      { col0: 3, row0: 10 },
    );
    expect(guessHeader(s)).toBe(false);
    expect(fillColumns(s, false).map((c) => c.letter)).toEqual(["D", "E", "F"]);
    const plan = planFill(s, { hasHeader: false, target: 2, inputs: [0, 1] });
    expect(plan.headers).toEqual(["Kolonne D", "Kolonne E"]);
    expect(plan.target).toBe("Kolonne F");
    expect(plan.todo).toEqual([{ row: 11, cells: ["DSB", 398] }]);
  });

  it("uden tomme celler vælges den sidste kolonne, så brugeren kan få at vide, at der intet er at udfylde", () => {
    expect(
      defaultTarget(
        fillColumns(
          source([
            ["A", "B"],
            ["x", "y"],
          ]),
          true,
        ),
      ),
    ).toBe(1);
    expect(defaultTarget([])).toBe(-1);
  });

  it("ved lighed vælges kolonnen længst til højre", () => {
    const cols = fillColumns(
      source([
        ["A", "B", "C"],
        ["x", "", ""],
        ["y", "", ""],
      ]),
      true,
    );
    expect(defaultTarget(cols)).toBe(2);
  });
});

describe("planen", () => {
  const plan = planFill(SHEET, { hasHeader: true, target: 2, inputs: [0, 1] });

  it("udfyldte rækker bliver eksempler, tomme rækker udfyldes, og helt tomme rækker springes over", () => {
    expect(plan.headers).toEqual(["Tekst", "Beløb"]);
    expect(plan.target).toBe("Kategori");
    expect(plan.targetLetter).toBe("C");
    expect(plan.filled).toBe(3);
    // Rækkenumrene er arkets egne (række 1 er overskriften).
    expect(plan.todo).toEqual([
      { row: 5, cells: ["DSB", 398] },
      { row: 7, cells: ["Føtex", 250] },
    ]);
    expect(plan.numeric).toBe(false);
  });

  it("eksempler med forskellige værdier kommer først, så modellen ser flest mulige udfald", () => {
    expect(plan.examples.map((e) => e.value)).toEqual(["Mad", "Transport", "Mad"]);
    const many = source([["T", "K"], ...Array.from({ length: 8 }, (_, i) => [`t${i}`, i < 6 ? "Mad" : i === 6 ? "Bolig" : "Transport"]), ["ny", ""]]);
    expect(planFill(many, { hasHeader: true, target: 1, inputs: [0] }).examples.map((e) => e.value)).toEqual(["Mad", "Bolig", "Transport", "Mad", "Mad"]);
  });

  it("er eksemplerne tal, mærkes kolonnen som tal", () => {
    const s = source([
      ["Tekst", "Timer"],
      ["5 timer", 5],
      ["2 timer", 2],
      ["3 timer", ""],
    ]);
    expect(planFill(s, { hasHeader: true, target: 1, inputs: [0] }).numeric).toBe(true);
  });

  it("to kolonner med samme overskrift får forskellige navne", () => {
    const s = source([
      ["Navn", "Navn", "Navn"],
      ["a", "b", ""],
    ]);
    const p = planFill(s, { hasHeader: true, target: 2, inputs: [0, 1] });
    expect(new Set([p.target, ...p.headers]).size).toBe(3);
    expect(p.headers).toEqual(["Navn (A)", "Navn (B)"]);
  });
});

describe("forespørgslen pr. portion", () => {
  const plan = planFill(SHEET, { hasHeader: true, target: 2, inputs: [0, 1] });

  it("har rækkerne, målet, eksemplerne og antallet i hele kørslen", () => {
    const req = fillRequest(SHEET, plan, plan.todo, { total: 2, prompt: "  Kategorisér  ", lang: "da" });
    expect(req.context).toEqual({ host: "excel", text: "", address: "Ark1!A1:C7", table: "row\tTekst\tBeløb\n5\tDSB\t398\n7\tFøtex\t250" });
    expect(req.params).toEqual({
      target: "Kategori",
      total: "2",
      language: "Danish",
      prompt: "Kategorisér",
      examples: "Tekst\tBeløb\tKategori\nRema 1000\t132\tMad\nMovia\t440\tTransport\nNetto\t99\tMad",
    });
  });

  it("uden instruktion og eksempler sendes de ikke", () => {
    const s = source([
      ["Tekst", "Kategori"],
      ["DSB", ""],
    ]);
    const p = planFill(s, { hasHeader: true, target: 1, inputs: [0] });
    expect(Object.keys(fillRequest(s, p, p.todo, { total: 1, prompt: " ", lang: "en" }).params ?? {}).sort()).toEqual(["language", "target", "total"]);
  });

  it("portioner og resttid", () => {
    const rows = Array.from({ length: 45 }, (_, i) => ({ row: i + 2, cells: ["x"] }));
    expect(fillBatches(rows, 20).map((b) => b.length)).toEqual([20, 20, 5]);
    expect(fillBatches([], 20)).toEqual([]);
    // 20 rækker på 10 sekunder: 25 rækker tilbage er ca. 13 sekunder.
    expect(fillRemainingSeconds(20, 45, 10_000)).toBe(13);
    expect(fillRemainingSeconds(0, 45, 10_000)).toBeUndefined();
    expect(fillRemainingSeconds(45, 45, 10_000)).toBeUndefined();
  });

  it("rækkelisten afkortes", () => {
    expect(rowList([4, 5, 9])).toBe("4, 5, 9");
    expect(
      rowList(
        Array.from({ length: 20 }, (_, i) => i + 1),
        3,
      ),
    ).toBe("1, 2, 3 …");
  });
});
