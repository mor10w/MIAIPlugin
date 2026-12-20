import { existsSync, readFileSync, renameSync, rmSync, writeFileSync } from "node:fs";
import { arch, cpus, platform, totalmem } from "node:os";
import { join } from "node:path";
import { parseSpeeds, recordSpeed, type CallTiming, type ModelSpeed, type SpeedRun, type SystemInfo } from "@miai/shared";

/**
 * Modellernes målte hastighed (#100): speed.json i konfigurationsmappen. Kun adresse, modelnavn
 * og tal – aldrig indhold. Filen bliver på maskinen og kan slettes fra Indstillinger.
 */

export function speedFile(configDir: string): string {
  return join(configDir, "speed.json");
}

export function readSpeeds(configDir: string): ModelSpeed[] {
  const file = speedFile(configDir);
  if (!existsSync(file)) return [];
  try {
    return parseSpeeds(JSON.parse(readFileSync(file, "utf8")));
  } catch (err) {
    console.warn(`[miai] Kunne ikke læse ${file}: ${(err as Error).message}`);
    return [];
  }
}

/** Lægger en kørsels måling til gennemsnittet for modellen. Må aldrig bryde selve opgavekørslen. */
export function recordTaskSpeed(configDir: string, baseUrl: string, model: string, timing: CallTiming, at = Date.now(), run?: SpeedRun): void {
  const file = speedFile(configDir);
  try {
    const next = recordSpeed(readSpeeds(configDir), baseUrl, model, timing, at, run);
    // Skriv ved siden af og omdøb, så en afbrudt skrivning ikke efterlader en halv fil.
    writeFileSync(`${file}.tmp`, JSON.stringify(next, null, 2));
    renameSync(`${file}.tmp`, file);
  } catch (err) {
    console.warn(`[miai] Kunne ikke gemme hastighedsmålingen: ${(err as Error).message}`);
  }
}

export function resetSpeeds(configDir: string): void {
  rmSync(speedFile(configDir), { force: true });
}

/** Maskinen, bridgen kører på. Grafikkortets hukommelse kan ikke læses herfra. */
export function systemInfo(): SystemInfo {
  return { totalMemBytes: totalmem(), arch: arch(), platform: platform(), cpus: cpus().length };
}
