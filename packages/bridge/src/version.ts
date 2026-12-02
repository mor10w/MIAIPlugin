import { readFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";

/**
 * MIAI's version står ét sted: `version` i packages/app/package.json, som auto-release.yml bumper
 * (og dev-build.yml midlertidigt sætter til <version>-dev.<kørselsnummer>). Bridgen læser den
 * derfra ved start, så tallet følger pakken i udvikling (tsx), i tests, i `npm start` og i
 * MIAI App – uden et byggetrin, der kan blive glemt.
 */
const APP_PACKAGE = "@miai/app";

/** Vises kun, hvis appens package.json ikke findes (bridgen kopieret ud af repoet og appen). */
export const UNKNOWN_VERSION = "0.0.0";

function appVersion(file: string): string | undefined {
  try {
    const pkg = JSON.parse(readFileSync(file, "utf8")) as { name?: unknown; version?: unknown };
    return pkg.name === APP_PACKAGE && typeof pkg.version === "string" && pkg.version ? pkg.version : undefined;
  } catch {
    return undefined; // findes ikke, eller er ikke JSON
  }
}

/**
 * Leder opad fra `from` efter appens package.json. De to steder, bridgen kører fra:
 *  - repoet: packages/bridge/{src,dist} → packages/app/package.json
 *  - MIAI App: <app>/node_modules/@miai/bridge/dist → <app>/package.json
 * Navnet tjekkes, så en tilfældig package.json højere oppe ikke giver et forkert tal.
 */
export function findVersion(from: string): string | undefined {
  // dirname() af roden er roden selv – så er der ikke mere at lede i.
  for (let dir = from, last = ""; dir !== last; last = dir, dir = dirname(dir)) {
    const found = appVersion(join(dir, "package.json")) ?? appVersion(join(dir, "app", "package.json"));
    if (found) return found;
  }
  return undefined;
}

export const VERSION = findVersion(dirname(fileURLToPath(import.meta.url))) ?? UNKNOWN_VERSION;
