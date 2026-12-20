import { describe, expect, it } from "vitest";
import type { ModelSpeed } from "@miai/shared";
import { modelOptionLabel } from "./components/TaskModels";
import { makeT } from "./i18n";
import { formatGb, formatSeconds, formatTps, speedLine, verdictText } from "./speedText";

/** Teksterne til modellens hastighed (#100) på dansk og engelsk. */

const da = makeT("da");
const en = makeT("en");
const URL = "http://127.0.0.1:11434/v1";
const speed = (s: Partial<ModelSpeed> = {}): ModelSpeed => ({
  baseUrl: URL,
  model: "qwen3:8b",
  tokensPerSec: 38.4,
  speedSamples: 12,
  firstMs: 640,
  firstSamples: 9,
  lastAt: 1,
  ...s,
});

describe("tal", () => {
  it("tokens pr. sekund: hele tal fra 10, én decimal under", () => {
    expect(formatTps("da", 38.4)).toBe("38");
    expect(formatTps("da", 9.96)).toBe("10,0");
    expect(formatTps("da", 4.25)).toBe("4,3");
    expect(formatTps("en", 4.25)).toBe("4.3");
    expect(formatTps("da", 1234.5)).toBe("1.235");
  });

  it("sekunder og gigabyte på brugerens sprog", () => {
    expect(formatSeconds("da", 640)).toBe("0,6");
    expect(formatSeconds("en", 12_340)).toBe("12.3");
    expect(formatGb("da", 4_683_075_271)).toBe("4,4 GB");
    expect(formatGb("en", 4_683_075_271)).toBe("4.4 GB");
    expect(formatGb("da", 16 * 1024 ** 3)).toBe("16 GB");
  });
});

describe("linjen ved modelvalget", () => {
  it("hastighed og tid til første ord", () => {
    expect(speedLine(da, "da", speed())).toBe("ca. 38 tokens/s · første ord efter 0,6 s");
    expect(speedLine(en, "en", speed())).toBe("approx. 38 tokens/s · first word after 0.6 s");
  });

  it("et estimat mærkes, og det, der ikke er målt, udelades", () => {
    expect(speedLine(da, "da", speed({ estimated: true, firstMs: undefined }))).toBe("ca. 38 tokens/s (estimat)");
    expect(speedLine(en, "en", speed({ estimated: true, firstMs: undefined }))).toBe("approx. 38 tokens/s (estimate)");
    expect(speedLine(da, "da", speed({ tokensPerSec: undefined }))).toBe("første ord efter 0,6 s");
    expect(speedLine(da, "da", speed({ tokensPerSec: undefined, firstMs: undefined }))).toBeUndefined();
    expect(speedLine(da, "da", undefined)).toBeUndefined();
  });

  it("vurderingen nævner opgavetypen", () => {
    expect(verdictText(da, "da", "edit", 38)).toBe("hurtig nok til Ret og omskriv");
    expect(verdictText(da, "da", "agent", 20)).toBe("brugbar til Agent");
    expect(verdictText(da, "da", "chat", 5)).toBe("langsom til Chat");
    expect(verdictText(en, "en", "chat", 5)).toBe("slow for Chat");
  });

  it("rullemenuen: hastigheden står ud for målte modeller på samme adresse", () => {
    const speeds = [speed()];
    expect(modelOptionLabel(da, "da", speeds, `${URL}/`, "qwen3:8b")).toBe("qwen3:8b · ca. 38 tokens/s");
    expect(modelOptionLabel(da, "da", speeds, URL, "gemma3:4b")).toBe("gemma3:4b");
    // Samme modelnavn på en anden server er en anden måling.
    expect(modelOptionLabel(da, "da", speeds, "http://127.0.0.1:1234/v1", "qwen3:8b")).toBe("qwen3:8b");
    // Ingen anbefalinger, før eval-kørslerne (#2) har givet en tabel.
    expect(modelOptionLabel(da, "da", speeds, URL, "qwen3:8b", "edit")).toBe("qwen3:8b · ca. 38 tokens/s");
  });
});
