/**
 * Heuristik: lyder en chat-forespørgsel om at *ændre* dokumentet?
 * Hvis ja, foreslår chatten agent-tilstanden, så redigeringen sker i
 * dokumentet i stedet for at blive liggende som chat-tekst.
 *
 * JavaScripts \b kender kun a–z, så "Ændr" eller "Opdatér" ville aldrig matche. Ordgrænser er
 * derfor skrevet med Unicode-bogstaver (\p{L}) og flaget `u`.
 */

/** Ordstart og ordslut, der også virker for æ, ø, å og accenter. */
const W0 = "(?<![\\p{L}\\p{N}])";
const W1 = "(?![\\p{L}\\p{N}])";

// Dansk: bydeform og infinitiv af tydelige redigeringsverber (ikke "ret", der også betyder "temmelig").
const DA_VERBS = [
  "tilføj(?:e|er)?",
  "indsæt(?:te|ter)?",
  "ændr(?:e|er)?",
  "slet(?:te|ter)?",
  "fjern(?:e|er)?",
  "opdat[eé]r(?:e)?",
  "udvid(?:e|er)?",
  "forkort(?:e|er)?",
  "omskriv(?:e|er)?",
  "omformuler(?:e)?",
  "supplér|supplere?",
  "erstat(?:te|ter)?",
  "flyt(?:te|ter)?",
  "korrigér|korrigere?",
  "rediger(?:e)?",
  // Formatering og opbygning (især Excel og PowerPoint).
  // Også med dobbelt t ("formattere"), som mange skriver.
  "formatt?ér|formatt?er(?:e)?",
  "sortér|sorter(?:e)?",
  "fremhæv(?:e|er)?",
  "konvertér|konverter(?:e)?",
  "ryd\\s+op",
  // Omlægning af data (Excel): "transponer data", "pivoter dataene".
  "transponér|transponer(?:e|et)?",
  "pivotér|pivoter(?:e|et)?",
];
// Danske vendinger: "gør teksten kortere", "skriv … ind i dokumentet", "lav afsnit 2 om til …", "ret … til …".
const DA_PHRASES = [
  "gør\\s+[\\p{L}\\s]{0,30}?(?:kortere|længere|enklere|tydeligere|mere\\s+\\p{L}+|mindre\\s+\\p{L}+|til\\s+(?:en\\s+)?(?:overskrift|punkt|liste|tabel))",
  // "Gør tabellen pæn", "gør arket mere overskueligt", "giv tabellen et moderne layout".
  "gør\\s+[\\p{L}\\s]{0,30}?(?:pæn(?:t|e|ere)?|flot(?:t|te|tere)?|moderne|overskuelig(?:t|e)?|læsbar(?:t|e)?|lækker(?:t|e)?|professionel(?:t|e)?)(?![\\p{L}])",
  "giv\\s+[\\p{L}\\s]{0,30}?(?:et\\s+|en\\s+)?(?:moderne|nyt|pænt|flot|bedre|andet)\\s+(?:layout|look|udseende|design|format)",
  "skriv\\s+[^?]{0,60}?(?:i|ind\\s+i|til)\\s+(?:dokumentet|teksten|rapporten|afsnittet)",
  "lav\\s+[^?]{0,40}?\\s+om(?:\\s+til)?",
  "ret\\s+[^?]{0,60}?\\s+til\\s+",
  // "… mangler en konklusion – skriv den"
  "skriv\\s+(?:den|det|dem)(?![\\p{L}])",
  // "… vendt, så rækker bliver til kolonner", "byt om på rækker og kolonner".
  "rækker(?:ne)?\\s+[^?]{0,30}?til\\s+kolonner|kolonner(?:ne)?\\s+[^?]{0,30}?til\\s+rækker",
  "byt(?:te)?\\s+(?:om\\s+på\\s+)?rækker(?:ne)?\\s+og\\s+kolonner",
  // "… så det bliver spredt (rundt) på flere rækker og kolonner", "fordel tallene i hver sin kolonne", "del teksten op i kolonner".
  // Ikke "fordelt" eller "kolonnerne": "Hvordan er tallene fordelt i kolonnerne?" er et spørgsmål.
  "(?:spred(?:t|te|e|er)?|fordel(?:e|er)?)\\s+[^?]{0,40}?(?:på|i|over)\\s+(?:flere\\s+|hver\\s+sin\\s+|hver\\s+sine\\s+|separate\\s+|forskellige\\s+|egne\\s+)?(?:række|kolonne|celle)r?(?![\\p{L}])",
  "del\\s+[^?]{0,30}?op\\s+i\\s+(?:flere\\s+|separate\\s+|hver\\s+sin\\s+)?(?:rækker|kolonner|celler)",
  // "Sæt tabellen ind i arket", "skriv tallene i cellerne".
  "sæt\\s+[^?]{0,40}?\\s+ind\\s+i\\s+(?:arket|regnearket|cellerne|dokumentet)",
  "skriv\\s+[^?]{0,60}?(?:i|ind\\s+i)\\s+(?:arket|regnearket|cellerne)",
];
const EN = [
  "add(?:s|ed|ing)?",
  "insert(?:s|ed|ing)?",
  "edit(?:s|ed|ing)?",
  "remov(?:e|es|ed|ing)",
  "delet(?:e|es|ed|ing)",
  "rewrit(?:e|es|ing)|rewritten",
  "rephras(?:e|es|ed|ing)",
  "shorten(?:s|ed|ing)?",
  "replac(?:e|es|ed|ing)",
  "format(?:s|ted|ting)?\\s+(?:the|this|that|it|my|our|all|every|as)",
  "sort(?:s|ed|ing)?\\s+(?:the|this|by)",
  "(?:tidy|clean)\\s+up",
  "transpos(?:e|es|ed|ing)",
  "pivot\\s+(?:the|this|that|it|my|these)",
  "rows\\s+(?:in)?to\\s+columns|columns\\s+(?:in)?to\\s+rows",
  "(?:spread|split)\\s+[^?]{0,40}?(?:across|over|into)\\s+(?:multiple\\s+|separate\\s+|several\\s+)?(?:rows|columns|cells)",
  "put\\s+[^?]{0,40}?(?:in|into)\\s+the\\s+(?:sheet|spreadsheet|cells|workbook)",
  "make\\s+[\\p{L}\\s]{0,30}?(?:shorter|longer|simpler|clearer|nicer|prettier|modern|readable|a\\s+(?:heading|bullet|list|table))",
];

const DA_RE = new RegExp(`${W0}(?:${DA_VERBS.join("|")})${W1}|${W0}(?:${DA_PHRASES.join("|")})`, "iu");
// "change"/"update" kun som verbum foran et objekt ("change the …", "update this …"), ikke "climate change" eller "latest update".
const EN_RE = new RegExp(`${W0}(?:${EN.join("|")})${W1}|${W0}(?:change|update|expand)\\s+(?:the|this|that|it|my|our|all|every)${W1}`, "iu");

/**
 * @returns true, hvis teksten indeholder et verbum eller en vending, der tydeligt peger på en dokumentændring.
 */
export function looksLikeEditRequest(prompt: string): boolean {
  return DA_RE.test(prompt) || EN_RE.test(prompt);
}

// --- Opslag på nettet ---------------------------------------------------------------------------
// Agenten kan ikke søge på nettet (ADR-0012). Et ønske som "slå valutakurserne op og sæt dem i
// arket" lyder som en ændring, men sendt direkte til agenten kom der ingen søgning – chatten skal
// finde tallene først, og knapperne under svaret tager dem videre til dokumentet.

/** Udtryk, der i sig selv peger på nettet. */
const WEB = [
  "på\\s+(?:nettet|internettet|webbet|webben)",
  "fra\\s+(?:nettet|internettet|webbet|webben)",
  "online",
  "google",
  "websøg\\p{L}*",
  "(?:on|from)\\s+the\\s+(?:web|internet)",
  "web\\s+search",
];
/** At finde eller hente noget – kun et opslag, når det, der skal findes, ligger uden for dokumentet. */
const FETCH = [
  "find(?:e|er)?",
  "hent(?:e|er)?",
  "søg(?!\\s+og\\s+erstat)(?:e|er)?",
  "slå\\s+[^?]{0,60}?op",
  "look\\s+(?:[^?]{0,40}?\\s+)?up",
  "search",
  "fetch",
];
/** Oplysninger, der ændrer sig og findes på nettet, ikke i dokumentet. */
const EXTERNAL = [
  "dagens",
  "i\\s+dag",
  "i\\s+morgen",
  "vejr\\p{L}*",
  "prognose\\p{L}*",
  "aktie\\p{L}*",
  "kurs(?:en|er|erne)?",
  "valuta\\p{L}*",
  "elpris\\p{L}*",
  "nyhed\\p{L}*",
  "befolkning\\p{L}*",
  "indbygger\\p{L}*",
  "inflation\\p{L}*",
  "rente(?:n|r|rne)?",
  "today'?s?",
  "tomorrow",
  "weather",
  "forecast\\p{L}*",
  "stock\\s+prices?",
  "share\\s+prices?",
  "exchange\\s+rates?",
  "news",
  "population",
  "inflation",
  "interest\\s+rates?",
];

const WEB_RE = new RegExp(`${W0}(?:${WEB.join("|")})${W1}`, "iu");
const FETCH_RE = new RegExp(`${W0}(?:${FETCH.join("|")})${W1}`, "iu");
const EXTERNAL_RE = new RegExp(`${W0}(?:${EXTERNAL.join("|")})${W1}`, "iu");

/**
 * @returns true, hvis ønsket kræver et opslag på nettet: det nævner nettet, eller det beder om at
 * finde/hente/slå op og handler om oplysninger, der ikke står i dokumentet (vejr, kurser, nyheder …).
 */
export function looksLikeLookup(prompt: string): boolean {
  return WEB_RE.test(prompt) || (FETCH_RE.test(prompt) && EXTERNAL_RE.test(prompt));
}
