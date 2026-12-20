import { describe, expect, it } from "vitest";
import { looksLikeEditRequest, looksLikeLookup } from "./editIntent.js";

describe("looksLikeEditRequest", () => {
  it("genkender danske ændringsord med fleksion", () => {
    for (const p of [
      "Tilføj et afsnit om leveringsbetingelser",
      "Kan du indsætte en overskrift i toppen?",
      "Ret alle forekomster af 'kunde' til 'klient'",
      "Slet den sidste sektion",
      "Opdater prislisten i dokumentet",
      "Dokumentet mangler en konklusion – skriv den",
    ]) {
      expect(looksLikeEditRequest(p), p).toBe(true);
    }
  });

  it("genkender engelske ændringsord med fleksion", () => {
    for (const p of ["Add a conclusion to the document", "Please edit the pricing section", "Remove the outdated appendix"]) {
      expect(looksLikeEditRequest(p), p).toBe(true);
    }
  });

  it("returnerer false på ren research og almindelig tale", () => {
    for (const p of ["Laver du research om konkurrenterne?", "Fortæl mig mere om markedet", "Hvad er den bedste model til danske tekster?"]) {
      expect(looksLikeEditRequest(p), p).toBe(false);
    }
  });

  it("æ, ø og å i starten af ordet og danske vendinger (regression: \\b kender kun a–z)", () => {
    for (const p of [
      "Ændr overskriften til Resumé",
      "Ændre tonen i afsnittet",
      "Opdatér prislisten",
      "Gør teksten kortere",
      "Gør afsnittet til en overskrift",
      "Skriv en konklusion til dokumentet",
      "Lav afsnit 2 om til punktform",
      "Ret 'kunde' til 'klient' overalt",
      "Make the intro shorter",
      "Change the title to Q3",
    ]) {
      expect(looksLikeEditRequest(p), p).toBe(true);
    }
  });

  it("tvetydige ord udløser ikke forslaget", () => {
    for (const p of [
      "Hvad mangler vi for at vinde markedet?",
      "Det er ret godt skrevet, ikke?",
      "Hvad er din email address?",
      "Hvad betyder climate change for os?",
      "What is the latest update on the project?",
      "Hvad er en tilføjelse til en kontrakt?",
    ]) {
      expect(looksLikeEditRequest(p), p).toBe(false);
    }
  });

  it("formatering og oprydning (regression: 'Gør tabellen pæn' gav kun en vejledning)", () => {
    for (const p of [
      "Gør tabellen du nævner pæn, med en moderne layout",
      "Gør arket mere overskueligt",
      "Giv tabellen et moderne look",
      "Formatér tallene som kroner",
      "Sortér tabellen efter dato",
      "Fjern de tomme rækker i tabellen",
      "Ryd op i arket",
      "Format the table as currency",
      "Make the table nicer",
      "Clean up the sheet",
    ]) {
      expect(looksLikeEditRequest(p), p).toBe(true);
    }
    for (const p of ["Hvilket format bruger I til datoer?", "What format should dates use?", "Hvad er et pænt resultat for kvartalet?"]) {
      expect(looksLikeEditRequest(p), p).toBe(false);
    }
  });

  it("en tabel spredt på rækker og kolonner (regression: 'formattere' med dobbelt t blev ikke genkendt)", () => {
    for (const p of [
      "Kan du formattere det så der bliver spredt rundt på flere rækker og kolonner?",
      "Formattér tabellen",
      "Fordel tallene i hver sin kolonne",
      "Del teksten op i kolonner",
      "Sæt tabellen ind i arket",
      "Skriv tallene i cellerne",
      "Spread the values across separate columns",
      "Put the table into the sheet",
    ]) {
      expect(looksLikeEditRequest(p), p).toBe(true);
    }
    for (const p of [
      "Hvordan er tallene fordelt i kolonnerne?",
      "Hvor mange rækker og kolonner er der i arket?",
      "Lav en tabel der viser en 5 døgns vejrudsigt for Bornholm",
    ]) {
      expect(looksLikeEditRequest(p), p).toBe(false);
    }
  });

  it("returnerer false på tom tekst", () => {
    expect(looksLikeEditRequest("")).toBe(false);
  });
});

describe("omlægning af data (Excel)", () => {
  it.each([
    "Transponer data",
    "Pivoter dataene",
    "Jeg vill blot have de markerede data vendt så rækker blev til kolonner og kolonner blev til rækker",
    "Byt om på rækker og kolonner",
    "Transpose the selected range",
    "Turn the rows into columns",
  ])("genkender %s som et ønske om en ændring", (prompt) => {
    expect(looksLikeEditRequest(prompt)).toBe(true);
  });

  it.each(["Hvad er en pivottabel?", "Hvor mange rækker og kolonner er der?", "What is a pivot table?"])("lader spørgsmålet %s være", (prompt) => {
    expect(looksLikeEditRequest(prompt)).toBe(false);
  });
});

describe("looksLikeLookup", () => {
  it("opslag på nettet – også når de skal ind i dokumentet (regression: de gik til agenten, som ikke kan søge)", () => {
    for (const p of [
      "Slå valutakurserne op og sæt dem ind i arket",
      "Find befolkningstallet for de 5 største byer og skriv tallene i arket",
      "Find vejrudsigten for Rønne og skriv den i arket",
      "Hent de seneste aktiekurser for Novo og skriv dem i cellerne",
      "Søg efter dagens elpriser og skriv dem ind i regnearket",
      "Find priser på nettet og indsæt dem i tabellen",
      "Tjek online, hvad en ny bil koster, og skriv det i dokumentet",
      "Look up the exchange rates and put them into the sheet",
      "Search for today's news and add a summary",
    ]) {
      expect(looksLikeLookup(p), p).toBe(true);
    }
  });

  it("arbejde i dokumentet er ikke et opslag", () => {
    for (const p of [
      "Find fejlen i formlen i B7",
      "Find dubletterne i kolonne A og slet dem",
      "Søg og erstat 'kunde' med 'klient'",
      "Ændr overskriften til Resumé",
      "Formatér tallene som kroner",
      "Indsæt en total-række under tabellen",
    ]) {
      expect(looksLikeLookup(p), p).toBe(false);
    }
  });
});
