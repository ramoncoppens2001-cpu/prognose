# Prognose – instructies voor Claude Code

## Wat dit is
`Prognose-dashboard.html` is een dashboard voor het prognosebestand van Savills, in één HTML-bestand (versie 2.1.1, build 8a05c97). Je opent het in Chrome of Edge en sleept het Excel-bestand erin. Het werkt zonder internet en zonder installatie. De stappen: Data → Overzicht → Pijplijn → Teams & klanten → Wijzigingen → Regels → Rapport. Op de Data-stap staat ook een Foutzoeker.

De gebruiker spreekt Nederlands en is geen ontwikkelaar. Leg wijzigingen uit in gewone woorden en lever altijd weer één werkend HTML-bestand op.

## Harde regels
1. **Eén zelfstandig bestand.** Geen CDN, geen `fetch` naar internet, geen bibliotheken van buiten. De enige externe code is pako 1.0.11 (inflate, MIT-licentie), en die staat al in het bestand.
2. **Vertrouwelijke data.** Het echte prognosebestand (`*.xlsx` in deze map) bevat clientnamen, adressen en bedragen.
   - Open of lees het alleen als de gebruiker daar expliciet om vraagt.
   - Stuur er nooit iets van naar buiten.
   - Neem er nooit gegevens uit over in code, voorbeelden, tests of commits.
   - Test met de knop **Voorbeelddata**: die is fictief en staat in `const VOORBEELD`.
   - Zet `.xlsx`-bestanden nooit in git; gebruik een `.gitignore`.
3. **Rekenregels niet stilletjes veranderen.** Raakt een wijziging de cijfers, vraag het dan eerst aan de gebruiker (zie Rekenregels).
4. **localStorage-sleutels niet hernoemen** zonder migratie:
   - `prognoseDashboard.laatste.v1`: het laatst ingelezen bestand;
   - `prognoseDashboard.versies.v1`: de vorige versie, voor Wijzigingen;
   - `prognoseDashboard.rapport.v1`: de rapportkeuzes.

   Lees en schrijf altijd via `leesOpslag`/`schrijfOpslag`: die vangen een volle of geblokkeerde opslag op.
5. **Elke wijziging krijgt een versie.**
   - Hoog `VERSIE.nr` en `VERSIE.datum` op en zet een regel in `VERSIE.nieuw`. Die lijst toont het venster "Over Prognose".
   - Vervang `BUILD` (staat in het script met `VOORBEELD`) door een nieuwe korte code, bijvoorbeeld `20261105a`.
   - De Foutzoeker toont versie en build, zodat bij een gemeld probleem duidelijk is welke versie de gebruiker draait.
6. **Maak een kopie** van het bestand voor een grote wijziging, bijvoorbeeld `Prognose-dashboard (v2.1.1).html`.

## Werken in het bestand
Er is geen bouwstap: je bewerkt het HTML-bestand zelf. Moderne JavaScript is prima, want het draait in Chrome en Edge.

Het bestand is ongeveer 470 kB. Lees gericht: zoek een functienaam of sectiekop met Grep en lees alleen dat stuk. Gebruik geen regelnummers als houvast; die verschuiven.

**Niet lezen en niet wijzigen**, het zijn enorme regels:
- de favicons als base64 in `<head>`;
- het pako-script (één regel);
- `const VOORBEELD = {…}` (één regel van ongeveer 85 kB).

**Volgorde in het bestand:**
1. `<head>` met favicons en `<style>`. De CSS staat in blokken met kopjes: basis, knoppen en kop, `DATA`, `OVERZICHT EN DE ANDERE STAPPEN`, `RAPPORT`, `FOUTZOEKER`, smal scherm, print en `@supports (text-box…)`.
2. `<body>` met het skelet:
   - de kop met de stappen in `#stappen`;
   - de schermen `#s-data` … `#s-rapport`, met de inhoudsvakken `#dataBlad`, `#ovBlad`, `#pijpBlad`, `#teamBlad`, `#wijzBlad`, `#regelBlad`, `#stKeuzes` en `#pdfFrame`;
   - verder `#pop`, `#vensters`, `#tip`, `#sleepvlak`, `#melding` en `#bestandInvoer`.
3. `<script>` met pako.
4. `<script>` met `VOORBEELD`, `LOGO_SVG` en `BUILD`.
5. `<script>` met de app, in secties. Zoek op het kopje:

| Sectie | Wat erin staat |
|---|---|
| `1. HULPFUNCTIES & OPMAAK` | `$`, `$$`, `esc`, `eur`, `eurK`, `pct`, `plus`, `MND`/`MNDL`, `Hoofd`, `leesDatum`, `leesMaand`, `leesBedrag`, `leesStatus` |
| `2. XLSX LEZEN` | `openZip`, `leesXlsx` geeft `{bestand, tijd, tabs:[{naam, verborgen, rijen}]}`. Excel-rij *n* is `rijen[n-1]`. |
| `3. TABBLADEN HERKENNEN & MODEL OPBOUWEN` | `KOLOMREGELS`, `VELDNAMEN`, `vindKoprij`, `leesHistorie`, `bouwModel(wb, voorkeurTab)` geeft het model `m` |
| `4. CONTROLES, OPTELLEN, INZICHTEN, VERSIES VERGELIJKEN` | `CHECKS`, `IMPACT_MIST`/`IMPACT_MAAND`, `adviesVoor`, `controles`, `optellen`, `groepeer`, `maakInzichten`, `momentopname`/`vergelijk`, `kerncijfers`, `controleGroepen`, `controleLijst`, `aansluiting` |
| `5. GRAFIEKEN` | `KLEUR`, `maandSvg`/`maandGrafiek`, `lijnSvg`/`lijnGrafiek`, `miniKolommen`, `staven`, `jaarbalkHtml`, `tip` |
| `5b. EXCEL EXPORTEREN` | eigen xlsx-schrijver (`xlWerkboek`, `maakZip` met STORE en CRC32), `exportBladen`, `exporteerExcel`. De nummers in `XL_STIJL` volgen de volgorde van `cellXfs` in `xlStijlen()`: wijzig die twee altijd samen. |
| `6. RAPPORT` | studio (`ONDERDELEN`, `PROFIELEN`, `SJABLONEN`, staat `R`, `tekenStudio`, `koppelRapport`), `bouwRapport` (A4-HTML voor de iframe), `rapportCss`, `pagineer` |
| `8. FOUTZOEKER` | `DIAG`, `diagLog`, `diagFout`, `celVorm`, `pseudoniem`, `verklaarVerschil`, `diagRegels`, `diagRij`, `tekenFoutzoeker`, `diagOpdracht` |
| `7. INTERFACE` | `VERSIE`, staat `S`, `render()`, de schermen `pData`, `pOverzicht`, `pPijplijn`, `pTeams`, `pWijz` en `pRegels`, de keuzevensters (`openPop`), de vensters (`openVenster`, `toonDetail`, `toonOver`), het laden (`laadBestand`, `start`, `bewaar`) en `bediening()` |

**Valkuilen:**
- De secties staan achter elkaar in één script. Een `const` op het hoogste niveau moet bestaan voordat hij bij het laden wordt gebruikt. `bediening()` wordt op de laatste regel aangeroepen. `"use strict"` geldt voor het hele script.
- Schrijf in het script nooit letterlijk de tekst waarmee een scripttag sluit. In het rapport staat hij daarom met een backslash ervoor (`<\/script>`).
- `pagineer()` wordt via `toString()` in het rapport gezet en draait in de iframe. Die functie moet op zichzelf staan: alleen `VOETTEKST`, `MET_VOET` en `LOOP` zijn daar bekend, verder niets uit de app.
- Alles wat uit het bestand of van de gebruiker komt, gaat via `esc()` de HTML in.

## Hoe de app werkt
- De staat staat in `S` (`wb`, `m`, `ctrl`, `team`, `peil`, `lopend`, `stap`, `weergave`, …). Na een wijziging tekent `render()` het actieve scherm opnieuw, met `innerHTML` uit template strings. `S.stap` is een van de waarden in `STAPPEN`.
- Er is één klikhandler, in `bediening()`, op `document`. Die werkt met `data-*`-attributen, zoals `data-stap-naar`, `data-team`, `data-o`, `data-pop`, `data-toon`, `data-excel`, `data-diag` en `data-foutzoeker`. Geef een nieuwe knop een eigen data-attribuut en voeg daar een tak toe. De rapportstudio (`#stKeuzes`) heeft eigen handlers in `koppelRapport()`.
- Een fout in een scherm wordt in `render()` opgevangen: de gebruiker ziet een melding, en `diagFout()` legt de fout vast voor de Foutzoeker. Gebruik `diagLog()` voor gebeurtenissen die het vastleggen waard zijn, altijd zonder namen of bedragen.
- Een regel uit `m.regels` heeft deze velden: `rij` (de Excel-rij), `id`, `client`, `team`, `purpose`, `type`, `soort`, `object`, `statusTekst`, `cat` (`inv`, `sec`, `acc`, `uit`, `overig` of `leeg`), `maandTekst`, `secured`, `invoiced`, `factuurnr`, `factuurdatum`, `telt`, `mnd` (1–12), `bedrag` en `issues`.

## Rekenregels (afgesproken met de gebruiker)
- **Regels-tab:** het tabblad met een koprij waarin onder meer Client, Team, Instruction status, Secured Fee en Invoiced amount staan. Kolommen worden op naam herkend, de volgorde maakt niet uit. Voorkeur voor een tab met het jaar in de naam (zoals `<<<2026>>>`), het nieuwste jaar met regels.
- **Status:**
  - Invoiced is gefactureerd;
  - Running is secured;
  - Accrual (FS of YE) is accrual;
  - Cancelled, Lost, On hold en dergelijke tellen bewust niet mee;
  - een andere status is niet herkend: telt niet mee en wordt een controlepunt.
- **Gefactureerd** = Invoiced amount, in de maand van de Invoice date. Die datum moet in het boekjaar vallen.
- **Secured en accrual** = Secured Fee, in de Projected month. Negatieve accruals verlagen de prognose.
- **Totalen:** Nog te factureren = secured + accruals. Verwacht (I+F) = gefactureerd + nog te factureren.
- **Overgeslagen rijen:** lege rijen, de totaalregel, de controleregel ("correct") en de sjabloonregel "DEZE REGEL KOPIEREN". Concreet: rijen zonder client en status, of zonder status, bedrag en maand.
- **Bedragen als tekst** (zoals "1.234,50") worden omgezet. "-" of "," telt als leeg.
- **Forecast en vorige jaren:** de rij met een jaartal en daarnaast het woord Forecast. Daaronder de rijen Invoiced en verder, met de maanden in de kop erboven. In het echte bestand heet die tab nu "History", eerder "Old" of "old history". De forecast is er alleen voor alle teams samen.
- **Huidige maand** = vandaag (`S.peil`, `S.lopend`). Eerdere maanden zijn realisatie, latere zijn prognose.
- **Aansluiting:** gefactureerd per maand, vergeleken met de rij Invoiced van het jaar in de forecast-tab.
- **Open vraag (29 okt 2026):** History telt een Invoiced amount met factuurdatum mee als gefactureerd, ook bij de status Running, Accrual of een onbekende status. De tool doet dat niet: die volgt de status. Niet aanpassen zonder akkoord van de gebruiker.

## Het echte prognosebestand (alleen de structuur)
- Tabbladen: Dashboard, Grafiek2, Grafiek1, History, dropdowns, `<<<2026>>>`, Framework Agreements.
- In `<<<2026>>>`:
  - de koprij staat op rij 2;
  - de 15 kolommen A–O lopen van FLOW ID tot Client in Dynamics?;
  - P–AA (Jan–Dec) en AB–AN (datums als kop) zijn hulpkolommen van Excel en worden niet gebruikt;
  - onder de laatste regel volgen de totaalregel en een controleregel, helemaal onderaan staat de sjabloonregel.
- In History: 2026 met forecast op rij 2 en Invoiced op rij 3, 2025 op rij 14/15, 2024 op rij 26/27. De maanden staan in C–N.

## Foutzoeker en privacy
- In het verslag mogen nooit staan:
  - clientnamen: gebruik de pseudoniemen `client-001` enz. via `pseudoniem()`;
  - adressen of de property;
  - FLOW ID, factuur- en opportunitynummers;
  - de bestandsnaam en mappen, ingekort met `kortPad()`;
  - bedragen, behalve als de gebruiker "Bedragen meesturen" aanzet (`fmtBedrag`, `zonderBedragen`).
- Wel toegestaan: rijnummers, kolomletters, kolomkoppen, tabbladnamen, statussen, teams, maanden, en bij een bekeken rij ook purpose en type.
- Een nieuwe regel in het verslag toont de vorm van een cel (`celVorm`), niet de inhoud. Detailregels krijgen `bij` = true, zodat het filter "Alleen afwijkingen" ze bij hun hoofdregel houdt.
- **Een geplakt verslag van de gebruiker lezen:**
  - rijnummers zijn Excel-rijen in de regels-tab;
  - "build" is de versie die de gebruiker draait;
  - "Excel hoger" of "tool hoger" komt uit de aansluiting, met een verklaring van `verklaarVerschil`;
  - controlecodes staan in `CHECKS`.

## Vormgeving
Het bestand volgt de Referentie Tool en de Portefeuille Tool, in de Savills-huisstijl. Staan die in deze map, gebruik ze dan als stijlvoorbeeld.

**Kleuren** (tokens in `:root`):
- navy `#25273A`;
- geel `#FFDF00`, alleen voor "hier ga je verder": de knop `.k.cta`, de huidige maand en de hoofdtegel;
- achtergrond cream `#EEE8E3`;
- witte panelen met een zachte schaduw en afgeronde hoeken van 12–16 px;
- Excel-groen `#107C41` voor alles wat uit het werkboek komt.

**Grafiekkleuren** (`KLEUR`):
- gefactureerd: teal `#008A9C`;
- nog te factureren: licht teal `#BDD9DE`;
- accrual en correctie: oranje `#EF6B00`;
- forecast: een navy streep;
- vorig jaar: een navy open rondje.

**Bouwstenen** (zie de CSS):
- `.paneel`, `.grafkaart` (met `.gkop`, `.legenda`);
- `.tegel` (met `.hoofd`, `.nu`, `.klik`), `.dchip`, `.cchip`, `.st`;
- `.segment`, `.popknop` met `#pop`, `.venster`/`.vdoos`;
- `.k` (met `.vol`, `.stil`, `.cta`, `.waarschuw`), `.mini`;
- `.mtabel`, `.datatabel` (met een vaste kop en de kolom `.nr`), `.aandacht`.

**Verder:**
- Iconen zijn SVG op een raster van 24, via `svgP()`, met lijndikte 2 en optisch gecentreerd.
- Knoppen en chips centreren hun tekst met `text-box: trim-both cap alphabetic` in het `@supports`-blok. Een nieuwe knop- of chipklasse moet daar ook bij, met padding via `calc` zoals de rest.
- Getallen in nl-NL: `eur()` geeft € 12.345, `eurK()` geeft € 12k of € 1,23 mln, en `pct()` een percentage.
- Alles moet werken vanaf 400 px breed, zonder horizontaal scrollen.

## Schrijfstijl in de interface
- Nederlands, korte zinnen, actief, en spreek de lezer aan met "je".
- Gewone woorden: gefactureerd, nog te factureren, verwacht, huidige maand.
- Engels alleen voor de kolomnamen en statussen uit Excel, zoals Invoiced, Running en Secured Fee.
- Een foutmelding zegt wat er gebeurde en wat de gebruiker nu kan doen.

## Testen na een wijziging
1. **Syntax.** Zet dit in `controleer.js` (buiten deze map of in een map `tools/`) en draai `node controleer.js Prognose-dashboard.html`:
   ```js
   // Controleert de JavaScript in alle <script>-blokken op syntaxfouten.
   const fs = require('fs'), vm = require('vm');
   const html = fs.readFileSync(process.argv[2] || 'Prognose-dashboard.html', 'utf8');
   const blokken = [...html.matchAll(/<script>([\s\S]*?)<\/script>/g)].map(m => m[1]);
   let fout = 0;
   blokken.forEach((code, i) => { try { new vm.Script(code, {filename: `script ${i + 1}`}); } catch (e) { fout++; console.error(`script ${i + 1}: ${e.message}`); } });
   console.log(`${blokken.length} scriptblokken, ${fout} met fouten`);
   process.exitCode = fout ? 1 : 0;
   ```
   Verwacht: `3 scriptblokken, 0 met fouten`.
2. **In Chrome, met Voorbeelddata.** Loop alle stappen langs:
   - Data;
   - Overzicht, met Per maand, Cumulatief en Tabel;
   - Pijplijn en Teams & klanten;
   - Wijzigingen;
   - Regels: zoeken en sorteren;
   - Rapport: het voorbeeld, staand en liggend, en Afdrukken / PDF;
   - Excel exporteren: het bestand moet in Excel opengaan;
   - de Foutzoeker: "Fouten op de pagina" moet "Geen fouten opgevangen" tonen.
3. **Console en breedte.** De console in DevTools toont geen fouten. Op 400 px breed is er geen horizontale scrollbalk.
4. **Vaste uitkomsten van de voorbeelddata** (die is fictief). Wijkt een van deze af, dan is er een rekenregel veranderd:
   - 519 regels;
   - gefactureerd € 2.270.670,72;
   - secured € 1.044.512;
   - accrual −€ 32.617,50;
   - verwacht (I+F) € 3.282.565,22;
   - aansluiting met Old: alle 12 maanden gelijk;
   - één aandachtspunt: `inv_bij_ander`, rij 375 en 393.
