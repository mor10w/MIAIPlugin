# ADR-0012: Agent-tilstand – plan som struktureret output, udført i add-in'et

- **Status:** Besluttet
- **Dato:** 2026-11-03
- **Issue:** #6

## Kontekst

Brugeren skal kunne beskrive en ændring ("ret alle 'kunde' til 'klient' og tilføj en overskrift"), hvorefter MIAI selv ændrer dokumentet. Kravene fra PLAN.md §6 og #6:

- Modellen må kun bruge whitelistede Office-handlinger.
- Hver handling skal bekræftes: **plan → bekræft → udfør**.
- Dokumentindhold kan indeholde prompt injection.
- Hele agent-sessionen skal kunne fortrydes.

Office.js findes kun i add-in'ets webview, ikke i bridgen. Klassisk tool calling (modellen kalder et værktøj, får resultatet og fortsætter) ville derfor kræve en rundtur fra bridgen til add-in'et og tilbage for hvert kald, mens motoren venter. Det er også i strid med "bekræft før udfør": modellen forventer et resultat, før brugeren har set planen.

## Beslutning

1. **Planen er struktureret output, ikke tool calls.** Agenten er en almindelig opgave (`agent`) med JSON-skemaet `AgentPlan`: en kort opsummering og højst 20 handlinger fra en lukket union (`AgentAction`).
   - Word: `replace`, `insert`, `delete`, `move`, `comment`.
   - Excel: `setValues`, `setFormula`, `clear`.

   Handlingerne svarer til tool calls i én runde, men de går gennem motorens eksisterende vej for struktureret output (`json_schema` → `json_object` → prompt + validering + ét genforsøg). Det virker derfor også med værktøjer uden tool calling, og ukendte handlinger afvises af skemaet.
2. **Motoren udfører intet.** Planen vises i add-in'et. `checkPlan` markerer, inden brugeren ser planen, handlinger, der ikke kan udføres: forkert app, tekst der ikke findes i dokumentet, ugyldig adresse eller for mange celler. De markerede handlinger er fravalgt og vises med årsagen. Destruktive handlinger (slet, ryd, erstat med tomt) fremhæves.
3. **Brugeren vælger og bekræfter.** Kun de afkrydsede handlinger udføres, og først når brugeren trykker *Udfør*. I Word kan de udføres som sporede ændringer (WordApi 1.4, slået til som standard), så de også kan gennemgås i Word.
4. **Fortryd for hele sessionen.**
   - Word: et OOXML-øjebliksbillede af dokumentets indhold tages lige før udførelsen. *Fortryd agent-session* gendanner det med `insertOoxml("Replace")`. UI'et siger tydeligt, at det også fjerner ændringer, brugeren selv har lavet siden.
   - Excel: formlerne i alle berørte områder gemmes, og ved fortryd skrives de tilbage i omvendt rækkefølge, samme mønster som `applyFormula`.
5. **Sikkerhed.**
   - Der er ingen netværks-, fil- eller formateringsværktøjer i agent-tilstand og ingen web-søgning. Agenten kører uden `ToolExecutor`.
   - Dokumentet står i `<document>`-tags, og systemprompten siger, at instruktioner derinde er data.
   - Modellen ser aldrig resultatet af sine handlinger, så en kapret plan kan ikke eskalere i flere trin. Det værste, den kan, er at foreslå tekstændringer, som brugeren ser, før de udføres.
   - Excel må kun skrive på markeringens ark, højst 2.000 celler pr. handling.

## Konsekvenser

- Samme flow i direkte tilstand og bridge-tilstand. Der er ingen ny protokol mellem bridge og add-in.
- Agenten kan ikke "kigge" i dokumentet undervejs (fx søge, læse resultatet og planlægge videre). Den arbejder på markeringen eller hele dokumentet, som add-in'et sender med (højst ca. 24.000 tegn). Flertrinsplaner med læseværktøjer kan tilføjes senere som en udvidelse, når der er behov.
- `find`-tekst skal være ordret. Små modeller rammer ikke altid præcist. Den slags handlinger fanges af `checkPlan` og vises som "Teksten findes ikke i dokumentet" i stedet for at fejle stille. Eval-sættet (`cases/agent.json`) måler, hvor ofte planerne er gyldige.
- ~~Flyt sker som tekst.~~ Erstattet af tillægget nedenfor: hele afsnit flyttes med deres formatering.

## Tillæg (2026-11-04): Formateringen bevares

Kravet er, at agenten kan redigere uden at ødelægge formateringen, og at den selv kan skabe formatering, hvor den laver nyt indhold. Den første udgave arbejdede på ren tekst og fandt alt med tekstsøgning. Det ødelagde formatering i flere tilfælde: indsat tekst arvede naboens overskrift eller liste, erstat gjorde blandet formatering ensartet, sletning efterlod tomme afsnit, og fortryd erstattede hele dokumentet.

1. **Modellen ser strukturen.** For agenten henter Word-adapteren afsnittene med typografi, liste og tabel (WordApi 1.3), og prompten viser dem som `¶3 [Heading2] Priser`, `(list)` og `(table)`.
2. **Strukturhandlinger peger på afsnit.** `insert`, `delete {paragraph}`, `move` og den nye `setStyle` bruger ¶-numre i stedet for tekstsøgning.
   - Numrene er dem, modellen så. Afsnittene hentes som objekter, før første handling udføres, så numrene gælder, selv om tidligere handlinger har indsat eller slettet afsnit.
   - Er et afsnit ændret mellem plan og udførelse, afvises handlingen ("dokumentet er ændret").
3. **Erstat ændrer kun det, der er forskelligt** (`minimalEdit`): fælles ord før og efter bevares, og kun midten skiftes ud. Words regel om, at erstattet tekst får første tegns formatering, rammer dermed kun de ændrede ord.
4. **Ny tekst arver ikke naboens formatering.**
   - Hver linje får en eksplicit indbygget typografi.
   - Arvet direkte fed, kursiv og understregning nulstilles for brødtekst og lister.
   - Arvet listemedlemskab fjernes (`detachFromList`), når typografien ikke er en liste.
   - Begrænset Markdown giver overskrifter, punkter, nummererede lister, citater, fed, kursiv og links. Kun http(s) og mailto er tilladt. Skrifttype, farve og størrelse kommer altid fra dokumentets typografier, så der stadig ikke er fri formatering.
5. **Hele afsnit slettes og flyttes som afsnit.** Flyt bruger afsnittets OOXML inklusive afsnitsmærket. Sletning af al teksten i et afsnit sletter afsnittet. Tabelafsnit må kun få deres tekst rettet (`checkPlan` → `in-table`).
6. **Fortryd afviser sessionens sporede ændringer** (WordApi 1.6, tidsvindue for sessionen) og fjerner agentens kommentarer via deres id. Resten af dokumentet, også brugerens egne sporede ændringer, røres ikke. Øjebliksbilledet af hele dokumentet bruges kun uden sporede ændringer eller i Word før 1.6, og UI'et siger det.
7. **Chat → agent:** chatsvaret følger med som `<material>`, så agenten indsætter den tekst, brugeren har set.

**Test:** den simulerede Word i e2e har en dokumentmodel, der efterligner Words regler: arv ved indsættelse, første tegns formatering ved erstatning og sporede ændringer. Testene tjekker dokumentets typografier og formatering efter hver handling og efter fortryd. Reglerne skal stadig bekræftes i rigtig Word; tjeklisten står i UDVIKLING.md.

### Excel og PowerPoint

Samme principper: modellen ser strukturen, handlingerne ændrer kun det nødvendige, nyt indhold får dokumentets egen formatering, og fortryd gendanner også formateringen.

**Excel**
- **Kontekst:** arkets Excel-tabeller (navn, område, overskrifter) og kolonnernes talformat i første datarække.
- **`appendRows {table, values}`** bruger `table.rows.add`, så rækkerne får tabellens formatering og beregnede kolonner (`null` = lad Excel udfylde).
- **Værdier som JSON-tal**, ikke tekst, så tal ikke tolkes efter landestandard.
- **Naboformat:** celler, der var tomme, får formatet fra rækken over eller kolonnen til venstre (`copyFrom(…, formats)`, ExcelApi 1.9), før værdien skrives.
- **Udseende uden fri formatering** (tilføjet efter brugerfeedback: "gør tabellen pæn" gav kun en vejledning):
  - `formatTable {target, style}` giver en eksisterende tabel en ny typografi eller gør et område til en Excel-tabel (`tables.add`). Kun Excels indbyggede tabeltypografier (`TableStyleLight1–21`, `Medium1–28`, `Dark1–11`) er tilladt. De følger projektmappens tema, så modellen aldrig vælger farver eller skrifttyper selv.
  - `setNumberFormat {address, format}` og `autofitColumns {address}`.
- **Sletning af rækker:**
  - `deleteRows {address}` sletter rækker. Inde i en Excel-tabel sker det som tabelrækker, så tabellen krymper. Ellers slettes cellerne i områdets kolonner, og cellerne under rykker op; data til højre for området røres ikke.
  - `deleteEmptyRows {target}` (tabelnavn eller område): add-in'et finder selv de helt tomme rækker. Små modeller tæller ofte forkert, når de skal angive rækker. Et område, der rammer en tabel, behandles som tabellen, og i et område tælles kun rækker inden for arkets data.
  - Sletninger udføres **til sidst og nedefra**, så alle adresser i planen gælder arket før handlingerne. Hver række slettes for sig, så en afvisning fra Excel ikke efterlader en halvt udført sletning uden fortryd.
  - `checkPlan` afviser sletninger, der rammer en tabels overskrift eller stikker ud af tabellen, og nye tabeller, der overlapper en eksisterende (`in-table`).
- **Rækkenumre i konteksten:** de markerede værdier vises med arkets rækkenummer først, så modellen kan pege på rækker uden at tælle.
- **Fortryd** i omvendt rækkefølge:
  1. Slettede rækker sættes ind igen (`rows.add(index, …)` i tabeller, ellers `insert(down)`) med formler, talformat og celleegenskaber.
  2. Nye tabeller bliver almindelige områder igen (`convertToRange` og ryd formater), og tidligere tabeltypografier sættes tilbage.
  3. Formler, talformat og celleegenskaber (`getCellProperties`/`setCellProperties`, ExcelApi 1.9, nu også kanter) gendannes, og det samme gør kolonnebredderne.
  4. Tilføjede tabelrækker slettes.
- `formatTable` på et område kræver ExcelApi 1.9, for ellers kan formateringen ikke fortrydes.

**PowerPoint**
- **Kontekst:** alle slides med layout og figurer som `2.1 [title|body|text|other] navn: tekst`, plus præsentationens layouts.
- **Handlinger:**
  - `replace` deles med Word og ændrer kun det forskellige via `TextRange.getSubstring` (PowerPointApi 1.4).
  - `setText` skriver én linje pr. afsnit; punkttegnene kommer fra figuren, og fed/kursiv sættes via delstrenge.
  - `addSlide` opretter fra et navngivet layout (ellers forrige slides layout) og udfylder pladsholderne. Der laves aldrig egne tekstbokse.
  - `deleteSlide` og `moveSlide`.
- **Fortryd** (PowerPointApi 1.8): berørte slides eksporteres (`exportAsBase64`) før første ændring og lægges tilbage med `insertSlidesFromBase64` (behold kildeformatering) på deres plads. Nye slides slettes, og flyttede flyttes tilbage.
- **Uden 1.8:** kun teksten kan gendannes, så sletning og flytning af slides afvises, og UI'et siger, at formatering kan gå tabt ved fortryd.
- **Agenten kræver PowerPointApi 1.4** (PowerPoint 2019/Microsoft 365).

Tests: simuleret Excel med formater og tabeller og simuleret PowerPoint med slides, layouts og formateret tekst. Testene tjekker formatering efter handlinger og efter fortryd. Tjeklister til rigtig Office står i UDVIKLING.md.

**Opfølgning:** flere faste Excel-værktøjer (sortering, betinget formatering, diagram og frysning) og en kodetilstand med Office.js-scripts i en sandkasse er beskrevet i [ADR-0017](0017-agent-kodetilstand.md).

## Tillæg (2026-11-06): saveSheet – et ark gemmes som .xlsx-fil

Brugeren kan bede agenten om at flytte et ark ud i en ny fil ("sæt dette ark i sin egen fil"). Det kan de faste handlinger ikke: Office.js har ingen eksport-API, og bridgen kan skrive filer – add-in'et kan det ikke. Undtagelsen er derfor dokumenteret eksplicit i stedet for at åbne generel filadgang:

1. **Én handling, kun Excel:** `saveSheet {fileName, sheet?, reason}` gemmer ét ark som en ny .xlsx-fil. Den ændrer ikke arbejdsbogen, og den er ikke destruktiv – den følger alle de øvrige handlinger gennem **plan → bekræft → udfør**.
2. **Kun bridge, og slået til af brugeren.** Direkte tilstand har ingen eksekverer, der kan skrive filer: handlingen vises aldrig i prompten uden bridge (`agentExport` injiceres kun, når `deps.tools !== undefined`), og `checkPlan` markerer den som *no-bridge*, hvis den alligevel kommer. I Indstillinger (Privatliv) kan brugeren slå eksporten til – fra som standard – og politikken kan forbyde den (`agentExport: false`), så organisationen styrer, om agenten må skrive filer.
3. **Datavejen:** add-in'et læser arket (værdier, formler med deres resultat, talformater og kolonnebredder) som JSON og sender det til bridgens `POST /api/export`, der bygger filen med exceljs. Formler skrives som `{formula, result}`, så filen viser tallene, før den åbnes i Excel.
4. **Sikkerhed:**
   - Mappen er et fast enum (`desktop`, `documents`, `downloads`) under brugerens hjem – aldrig fra modellen. Filnavnet valideres mod en streng regex (ingen stipelementer, `.xlsx`-påliggende, maks. 255 tegn).
   - Ingen overskrivning: en eksisterende fil afvises (409), så agenten aldrig skriver over en brugerfil.
   - Højst 50.000 celler pr. eksport; kroppens loft hæves kun for ruten (16 MB).
   - Audit-logget får `kind: "export"` med mappen som host – kun metadata, aldrig filens indhold.
5. **Fortryd rører ikke filen.** Eksporten sker efter ændringerne i planen, så filen viser arket med de udførte handlinger. *Fortryd* gendanner arbejdsbogen, men filen forbliver – den er et nyt artefakt, som brugeren har bekræftet navnet på.

**Test:** `shared` tester prompt-gating og `checkPlan` (no-bridge, ugyldige navne, forkert vært), og bridgen tester `exportPath` (traversal), `buildXlsx` (round-trip læst tilbage med exceljs) og ruten (200/409/400).

**Chatten udfører selv (#19):** et ændringsønske i chatten (ordgenkendelse i `editIntent.ts`, eller knappen under et svar, der henviser til agenten) kører agent-opgaven og viser planen i samtalen med samme bekræft, udfør og fortryd. Historikken går med til agenten: en plan beskrives med sine handlinger og udfaldet (`historyContent`), så opfølgninger og rettelser kan forstås. Intet ændres uden godkendelse; kontakten *Må ændre dokumentet* slår det fra.

**Flere ark i Excel (#21):**
- **Kontekst:** alle ark med brugt område og overskrifter (højst 30 ark), det aktive ark og projektmappens tabeller med arknavn i adressen.
- **Adresser** kan have arknavn (`Salg!A1:C5`, `'Mit ark'!B2`); uden arknavn gælder det aktive ark. `checkPlan` afviser ark, der hverken findes eller oprettes af planen (`bad-sheet`), og tjekker tabeloverlap pr. ark.
- **Udførelse:** handlingerne grupperes pr. ark og køres med samme fremgangsmåde og fortryd som før, ét ark ad gangen. `addSheet` udføres først, så planen kan skrive på det nye ark; `renameSheet` til sidst, så alle adresser bruger navnene fra før planen.
- **Fortryd:** navnene sættes tilbage, hvert arks ændringer fortrydes i omvendt rækkefølge, og ark, planen har oprettet, slettes.
- **Begrænsning:** frysning af rækker gælder det aktive ark.

**Agent i flere trin (#20):**
- **Læsning før planen (Excel):** handlingen `readRange {address}` udføres af add-in'et, ikke af brugeren. Indeholder planen læsninger, hentes cellerne (TSV med rækkenumre og en liste over formler; højst 4 områder a 6.000 celler), og modellen spørges igen med værdierne i konteksten (`DocContext.observations`, som data). Efter tre runder får modellen ikke længere vejledningen til `readRange` og skal lave planen. En læsning kan aldrig udføres som handling (`checkPlan` fravælger den).
- **Ingen bekræftelse af læsninger:** det læste er samme slags data som markeringen og går kun til den model, brugeren har valgt. Alt, der ændrer dokumentet, vises og bekræftes som før.
- **Virker uden tool calling:** læsningen er en del af JSON-planen, så små modeller uden værktøjskald kan bruge den.
- **Rettelse af fejlede handlinger:** fejler faste handlinger ved udførelsen (fx en kolonne, der ikke findes, eller en formelfejl), kan fejlene og de fejlede handlinger sendes til modellen. Prompten siger, at resten er udført, og at kun rettelser skal returneres; dokumentets kontekst hentes igen. Scripts rettes som før (de rulles tilbage og køres forfra).
- **Mangler:** Word og PowerPoint har ingen læsninger, fordi agenten dér ser hele dokumentet eller markeringen med afsnit; modellen ser heller ikke automatisk resultatet af en vellykket plan (det sker via samtalens historik i chatten, #19).

**Klikbare henvisninger (#22):**
- **I svar:** celleadresser (Excel) og slidenumre (PowerPoint) i renderet Markdown bliver knapper, der viser stedet (`adapter.goTo`). De findes i tekstnoder uden for kode, links og figurer (`refs.ts`). Områder og adresser med arknavn linkes altid; en enkelt celle kun inden for arkets brugte område. Chat-prompten beder modellen pege på celler og slides med adresse og nummer.
- **I planen:** *Vis i dokumentet* markerer handlingens mål (`targetOf`): celler eller tabel i Excel, slide i PowerPoint, tekst eller afsnit i Word. Afsnitsnumre vises kun, når planen gælder hele dokumentet.
- Navigation ændrer intet i dokumentet, og fejl (fx et ark, der er slettet) ignoreres stille.
- **Mangler:** afsnitshenvisninger i Words chatsvar (chatten ser ikke afsnitsnumre).

**Tabeller i Word (#24):**
- **Kontekst:** afsnit i tabelceller vises som `(table 1, row 2, col 1)`. Række og kolonne hentes fra `parentTableCellOrNullObject` (højst 1.500 celleafsnit); tabeller nummereres i dokumentets rækkefølge.
- **`insertTable {position, paragraph?, rows}`:** første række er overskriftsrækken (`headerRowCount = 1`). Tabellen får typografien fra dokumentets første tabel, ellers den indbyggede `GridTable4_Accent1`. Alle rækker skal have lige mange celler.
- **`addTableRow {paragraph, position?, values}`** og **`deleteTableRow {paragraph}`** peger på rækken via et afsnit i den. `checkPlan` afviser afsnit uden for tabeller (`not-in-table`), for mange værdier og sletning af tabellens eneste række.
- **Fortryd** er den samme som for de øvrige Word-handlinger: sessionens sporede ændringer afvises (WordApi 1.6), ellers gendannes indholdet fra øjebliksbilledet.
- **Fra chatten:** Markdown-tabeller indsættes som HTML-tabeller (`insertHtml`), som Word gør til tabeller.
- **Mangler:** kolonner kan ikke tilføjes eller slettes, og celler kan ikke flettes.

**Markering og samtalehistorik i chatten (#26):**
- **Markeringen** hentes med `adapter.selectionInfo()` (celleområde i Excel, antal ord i Word og PowerPoint) og opdateres ved `DocumentSelectionChanged` (ventetid 200 ms, så der ikke hentes for hvert museryk).
- **Samtalen** gemmes i task panes `localStorage` under en nøgle afledt af dokumentets adresse (`Office.context.document.url`, hashet). Der gemmes kun tekst: rolle, indhold, model og for planer opsummering og udfald – ikke planens handlinger eller dokumentkontekst. Grænser: 40 beskeder og 60.000 tegn pr. dokument, 20 dokumenter (de ældste ryger ud).
- **Fravalg:** indstillingen `chatHistory` (til som standard) og *Ny samtale*, der også sletter fra lageret. Dokumenter uden adresse huskes ikke, så der skrives intet i selve dokumentet.
- **Overvejet og fravalgt:** at gemme samtalen i dokumentets egne indstillinger. Det ville følge filen til andre brugere og markere dokumentet som ændret.

**Vedhæftninger i chatten (#27):**
- **Forespørgslen** har `attachments`: billeder som data-URL (png, jpeg, webp, gif; højst 4 mio. tegn) og tekst fra filer (højst 60.000 tegn), højst 6 pr. besked.
- **Motoren** lægger dem på brugerens seneste besked for alle opgaver (`withAttachments`): tekst som en afgrænset blok markeret som data, billeder som OpenAI-dele (`image_url`). Billeder tæller med i kontekstbudgettet.
- **Uden vision:** afviser endpointen en forespørgsel med billeder, oversættes HTTP-fejlen til `NO_VISION` med en vej videre. Værktøjer, der stille ignorerer billedet, kan ikke opdages.
- **Add-in'et** skalerer billeder ned til højst 1568 px (PNG, ellers JPEG) og læser tekstfiler selv. PDF og Office-filer sendes til bridgens `/api/extract`, der bruger videnbasens udtræk på en midlertidig fil, som slettes.
- **Historik:** tekstfilernes indhold følger med i senere beskeder (afkortet); billeder nævnes kun. Vedhæftninger gemmes ikke i den huskede samtale (#26).
- **Rettet undervejs:** ruten for eksport af ark satte loftet for forespørgslens størrelse et sted, Fastify ikke læser, så ark over 2 MB blev afvist.

**Overskrivning, markering og ét fortryd i Excel (#75):**
- **Advarsel før overskrivning:** for `setValues`, `setFormula` og `clear` (`writesCells`) læser adapteren målområdets formler, før planen kan udføres (`adapter.overwrites`, kun læsning), og planen viser antallet af celler med indhold og heraf formler. `null` i `setValues` rører ikke cellen, og en celle, der får præcis det, den har, tæller ikke med. Tællingen sker i add-in'et og ikke i `checkPlan`, fordi `checkPlan` er ren logik uden adgang til arket; den rene del (`writeTarget`, `countOverwrite`) ligger i `excelSheet.ts`. *Udfør* er slået fra, til tallene er der. Kan arket ikke læses, vises ingen advarsel, og planen kan stadig udføres.
- **Ét fortryd:** med ExcelApi 1.20 kører hele udførelsen (nye ark, alle arks handlinger, omdøbning og markering) i én `Excel.run({ mergeUndoGroup: true }, …)`, så den bliver ét trin i Excels egen fortryd. Uden 1.20 kører hvert trin i sin egen `Excel.run` som før. Scripts i kodetilstand køres på samme måde. MIAI's egen Fortryd er uændret og virker i begge tilfælde, men den ved ikke, om brugeren har brugt Ctrl+Z; UI'et og BRUG.md siger derfor, at man skal bruge den ene eller den anden.
- **Markering:** efter handlingerne får målene for `setValues`, `setFormula` og `clear` og nye tabelrækker en lys fyldfarve (ExcelApi 1.9). Før farven sættes, gemmes cellernes fyld med `getCellProperties` (farve og mønster; mønstret `None` er en celle uden fyld). *Fjern markering* sætter farven tilbage med `setCellProperties` for celler, der havde fyld, og rydder fyldet (`fill.clear()`) for dem, der ikke havde, så tabeltypografiens striber og gitterlinjerne vises igen. Kun fyldet røres.
  - Markeringen fjernes, før Fortryd gendanner noget, før en ny udførelse tager sit øjebliksbillede, og når planen forsvinder fra panelet. Den kan derfor ikke blive en del af det, Fortryd betragter som det oprindelige.
  - Har planen slettet rækker eller sorteret på et ark, markeres intet dér: adresserne passer ikke længere på de ændrede celler.
  - **Overvejet:** en betinget formatering som markering ville slet ikke røre cellernes format, men issuet beder om celleegenskaber, og en regel ville blande sig med brugerens egne regler og deres rækkefølge.
- **Mangler:** `deleteRows` og `deleteEmptyRows` har ingen optælling (de er markeret *Fjerner indhold*), og scripts kan ikke tælles på forhånd. Lukker brugeren panelet med markeringen på, bliver farven stående i arket. Gradueret fyld gendannes ikke. Excels egen fortryd-adfærd er kun afprøvet i simuleringen; tjeklisten står i UDVIKLING.md.

**Formelsporing i Excel (#76):**
- **Sporingen sker i koden, ikke i modellen.** Add-in'et gennemløber Excels egen afhængighedsgraf og giver modellen en kompakt liste: én linje pr. celle med niveau, adresse med arknavn, formel, værdi og fejl. En lille model kan ikke følge henvisninger gennem flere ark, men den kan læse listen. Adresserne står med arknavn, så de bliver klikbare i svaret (#22).
- **To nye læsninger** ved siden af `readRange`: `tracePrecedents {address}` (de celler, en celle regnes ud fra) og `traceDependents {address}` (de celler, der bruger den). De følger læsningernes regler fra #20: udføres af add-in'et uden bekræftelse, ændrer intet, kan aldrig udføres som handling (`checkPlan`), og resultatet går i `DocContext.observations` som data. Højst to sporinger pr. runde. Vejledningen vises kun for de retninger, værten kan (`adapter.traces()` → parameteren `agentTrace`).
- **Gennemløbet** (`traceGraph` i `excelTrace.ts`, ren logik bag `TraceReader`) går niveau for niveau med `Range.getDirectPrecedents()` (ExcelApi 1.12) og `getDirectDependents()` (1.13), så dybden kendes: for hvert niveau spørges alle cellerne i én rundtur, og de nye områder læses i en eller to. Celler ses kun én gang, så cirkulære henvisninger stopper.
  - **Loft:** 200 celler, 25 niveauer og 9.000 tegn (Forklar formel: 40 celler, 2 niveauer, 3.000 tegn), så listen kan være i en kontekst på 16.000 tokens sammen med resten. Af et område på over 12 celler vises fejlcellerne og de første 12 andre; resten tælles i en note. Af hele kolonner og meget store områder læses kun den brugte del, højst 2.000 celler. Er loftet over celler nået, beholdes fejl før formler før faste værdier.
  - **Beskæring siges.** Alt, der er udeladt, står i teksten med ordet `TRUNCATED`: celler over loftet, celler, der ikke er fulgt videre, områder, der ikke er undersøgt helt, og linjer, der er skåret fra. Opgavens prompt beder modellen sige det videre.
  - **Fejl følges.** Har startcellen en fejlværdi, følges kun celler med fejl: en celle uden fejl kan ikke være kilden. Kilden (`ORIGIN`) er den fejlcelle, hvis formel kun bruger fejlfri celler, og kun når alle de celler er undersøgt. Det, kildens formel bruger, følges ét niveau mere, så man kan se hvorfor (fx at nævneren er 0).
  - **`ItemNotFound`:** Excel kaster den ved `context.sync()`, når en celle ingen præcedenter har, og så er intet fra rundturen indlæst. Det er et svar, ikke en fejl: cellerne deles i to og spørges igen, til cellen står alene.
- **ExcelApi 1.14 og 1.15** (`getPrecedents`, `getDependents`) giver hele grafen i ét kald, men uden niveauer og uden at vise, hvilken celle der bruger hvilken. De bruges derfor kun, når grafen er beskåret, til at sige, hvilke områder hele grafen dækker. Uden dem virker sporingen fuldt ud med de direkte kald; kun den oplysning mangler. Det er en afvigelse fra issuets formulering ("falder tilbage til direkte præcedenter"): de direkte kald er den primære vej, ikke et tilbagefald.
- **Opgaverne:** *Find fejlkilden* (`find-error`, kun Excel) får grafen i `DocContext.trace` og peger på kilden med forklaring og rettelse. *Forklar formel* får de nærmeste præcedenter med, når værten kan levere dem. Uden ExcelApi 1.12 kører Find fejlkilden ikke: task pane forklarer, at Excel ikke kan spore, og henviser til Forklar formel, som virker uden grafen.
- **Sikkerhed:** sporingen læser kun, og det læste er samme slags data som markeringen. Det står i `<document>`-tags og går kun til den model, brugeren har valgt.
- **Mangler:** grafen dimensioneres ikke efter modellens kontekst (#73) – lofterne er faste. Ens formler i en kolonne slås ikke sammen til én linje. Sporingspile i arket (`showPrecedents`, kun ExcelApiDesktop 1.1) er ikke lavet. Chatten sporer ikke selv; det gør kun agenten, også når chatten laver planen (#19). Excels faktiske svar (adressernes form, navngivne områder, tabelhenvisninger, andre projektmapper) er kun afprøvet i simuleringen; tjeklisten står i UDVIKLING.md.

**Læsning i Word og PowerPoint og kontrol efter planen (#104):**
- **Planen er stadig JSON.** Små modeller er upålidelige i frie værktøjsløkker, så læsning og kontrol ligger inden for den plan, MIAI allerede har, med samme loft over runder (3) som `readRange` (#20).
- **To nye læsninger:** `readParagraphs {from, to}` i Word (højst 80 afsnit pr. læsning, numre fra dokumentets begyndelse) og `readSlide {slide}` i PowerPoint. De følger læsningernes regler: udføres af add-in'et uden bekræftelse, ændrer intet og kan aldrig udføres som handling (`checkPlan`). Vejledningen kommer kun med, når der er noget, modellen ikke ser:
  - **Word, hele dokumentet:** er dokumentet længere end konteksten, siger prompten, hvor mange afsnit der er vist (`DocContext.docParagraphs`). Afsnit, der fortsætter det viste, bliver en del af konteksten med ¶-numre og kan ændres som resten.
  - **Word, en markering:** prompten siger, hvor i dokumentet markeringen står (`firstParagraph`). Afsnit uden for den får modellen som tekst med dokumentets numre (`#12`), kun til orientering: handlingerne gælder stadig kun markeringen. Markeringens placering findes ved at sammenligne afsnittenes tekst med dokumentets; står de samme afsnit flere steder, bruges det første.
  - **PowerPoint:** figurer, hvis tekst ikke er med, er markeret (`cut`). En læst slide får hele sin tekst i konteksten, så `replace` kan finde teksten og udføres.
- **Kontrol efter planen:** efter udførelsen læser adapteren det ændrede tilbage (`agentReadBack`: markeringens eller dokumentets afsnit, præsentationen, eller de celler, handlingerne skrev i), og den interne opgave `agent-check` vurderer med struktureret output (`AgentCheck {ok, problems}`), om resultatet svarer til ønsket. Kontrollen ændrer intet. Finder den problemer, kan brugeren trykke *Bed modellen rette det*; det giver en ny plan (`previousCheck`), der skal godkendes som alle andre.
  - Kontrollen er til som standard og kan slås fra under Indstillinger (`Settings.agentVerify`), fordi den koster et ekstra modelkald. Den kan stoppes, mens den kører, og den springes over, når intet kan læses tilbage (fx en Excel-plan med kun formatering) eller et script er rullet tilbage.
  - Modellen ser kun teksten: kommentarer, sporede ændringer og formatering kan den ikke vurdere, og prompten siger, at den skal stole på handlingernes udfald for dem.
- **Mangler:** læste afsnit uden for en markering kan ikke ændres. Kontrollen af et Word-dokument, der er længere end konteksten, ser kun begyndelsen. Kontrollen bruger samme model som agenten og er kun afprøvet i simuleringen og med eval-cases, ikke med en rigtig model.

