import { describe, expect, it, vi } from "vitest";
import { chunkRemainingSeconds } from "./useTask";
import { keepWarm, REWARM_MS } from "./warm";

/** Hvornår panelet beder om forvarmning (#102). Om der må forvarmes, afgør backenden. */

function setup() {
  let time = 1_000_000;
  const listeners = new Map<string, () => void>();
  const target = {
    addEventListener: (type: string, fn: () => void) => void listeners.set(type, fn),
    removeEventListener: (type: string) => void listeners.delete(type),
  } as unknown as Pick<Window, "addEventListener" | "removeEventListener">;
  const doc = {
    visibilityState: "visible" as DocumentVisibilityState,
    addEventListener: target.addEventListener,
    removeEventListener: target.removeEventListener,
  };
  const warm = vi.fn(() => Promise.resolve({ status: "already" as const, model: "m" }));
  const keeper = keepWarm({ warm }, { now: () => time, target, doc: doc as unknown as Document });
  return { keeper, warm, doc, listeners, advance: (ms: number) => (time += ms) };
}

describe("forvarmning fra panelet", () => {
  it("forvarmer straks, når panelet åbnes, og igen, når indstillingerne er gemt", () => {
    const { keeper, warm } = setup();
    keeper.now();
    keeper.now();
    expect(warm).toHaveBeenCalledTimes(2);
  });

  it("når brugeren vender tilbage: kun efter en pause, der er lang nok til, at modellen kan være faldet ud", () => {
    const { keeper, warm, listeners, advance } = setup();
    keeper.now();
    advance(REWARM_MS - 1);
    listeners.get("focus")!();
    expect(warm).toHaveBeenCalledTimes(1);
    advance(1);
    listeners.get("focus")!();
    expect(warm).toHaveBeenCalledTimes(2);
    // Lige efter et forsøg spørges der ikke igen, selv om panelet får fokus flere gange.
    listeners.get("visibilitychange")!();
    listeners.get("focus")!();
    expect(warm).toHaveBeenCalledTimes(2);
  });

  it("et skjult panel forvarmer ikke", () => {
    const { keeper, warm, doc, listeners, advance } = setup();
    keeper.now();
    advance(REWARM_MS * 3);
    doc.visibilityState = "hidden";
    listeners.get("visibilitychange")!();
    expect(warm).toHaveBeenCalledTimes(1);
    doc.visibilityState = "visible";
    listeners.get("visibilitychange")!();
    expect(warm).toHaveBeenCalledTimes(2);
  });

  it("en forvarmning, der fejler, giver ingen fejl i panelet – og lytterne fjernes igen", async () => {
    const { listeners } = setup();
    const failing = keepWarm(
      { warm: () => Promise.reject(new Error("bridgen svarer ikke")) },
      {
        now: () => 0,
        target: { addEventListener: () => {}, removeEventListener: () => {} },
        doc: { visibilityState: "visible", addEventListener: () => {}, removeEventListener: () => {} },
      },
    );
    expect(() => failing.now()).not.toThrow();
    await Promise.resolve();
    const { keeper, listeners: own } = setup();
    expect(own.size).toBe(2);
    keeper.dispose();
    expect(own.size).toBe(0);
    expect(listeners.size).toBe(2);
  });
});

describe("resttid ved opdeling af en lang tekst", () => {
  it("regnes ud fra de færdige dele, med den afsluttende kørsel som en del", () => {
    // 2 af 6 dele på 20 sekunder: 10 sekunder pr. del, 4 dele og den afsluttende kørsel tilbage.
    expect(chunkRemainingSeconds({ done: 2, total: 6 }, 20_000)).toBe(50);
    expect(chunkRemainingSeconds({ done: 6, total: 6 }, 60_000)).toBe(10);
  });

  it("uden en færdig del er der intet at regne med", () => {
    expect(chunkRemainingSeconds({ done: 0, total: 6 }, 5_000)).toBeUndefined();
  });
});
