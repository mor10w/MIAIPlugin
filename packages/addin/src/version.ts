/** Sat ind af Vite fra `version` i packages/app/package.json (se `define` i vite.config.ts). */
declare const __MIAI_VERSION__: string;

/**
 * MIAI's version, som den direkte backend oplyser i health(). I bridge-tilstand kommer tallet fra
 * bridgen selv (packages/bridge/src/version.ts), som læser den samme package.json.
 */
export const VERSION: string = __MIAI_VERSION__;
