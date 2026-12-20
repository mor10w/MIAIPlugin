import type { Backend } from "./backend";

/**
 * Holder standardmodellen varm (#102): den indlæses, når panelet åbnes, når indstillingerne er
 * gemt (fx en ny model), og når brugeren vender tilbage til panelet efter en pause. Modelserveren
 * smider typisk modellen ud efter nogle minutter uden brug (Ollama: 5), så uden det sidste ville
 * det første svar efter en pause vente på indlæsningen.
 *
 * Backenden afgør, om der må forvarmes (indstilling, politik, kun maskinen selv som standard), og
 * spørger værktøjet, om modellen allerede er inde, før den sender noget. Her styres kun hvornår.
 */

/**
 * Efter så lang tid uden et forsøg spørges der igen, når brugeren vender tilbage. Lidt under
 * Ollamas 5 minutter, så en model, der er ved at falde ud, når at blive indlæst igen.
 */
export const REWARM_MS = 4 * 60_000;

export interface WarmKeeper {
  /** Forvarm nu, uanset hvornår det sidst skete (panelet er åbnet, eller indstillingerne er gemt). */
  now(): void;
  /** Brugeren er tilbage ved panelet: forvarm, hvis det er længe nok siden. */
  returned(): void;
  dispose(): void;
}

export function keepWarm(
  api: Pick<Backend, "warm">,
  env: {
    now?: () => number;
    target?: Pick<Window, "addEventListener" | "removeEventListener">;
    doc?: Pick<Document, "visibilityState" | "addEventListener" | "removeEventListener">;
  } = {},
): WarmKeeper {
  const clock = env.now ?? Date.now;
  const target = env.target ?? window;
  const doc = env.doc ?? document;
  let last = -Infinity;

  const warm = () => {
    last = clock();
    // Forvarmning er en hjælp: lykkes den ikke, indlæser den første opgave selv modellen.
    api.warm().catch(() => {});
  };
  const returned = () => {
    if (doc.visibilityState === "hidden") return;
    if (clock() - last >= REWARM_MS) warm();
  };

  target.addEventListener("focus", returned);
  doc.addEventListener("visibilitychange", returned);
  return {
    now: warm,
    returned,
    dispose() {
      target.removeEventListener("focus", returned);
      doc.removeEventListener("visibilitychange", returned);
    },
  };
}
