# Prognose – instructies voor Claude Code

## Wat dit is
`index.html` is een dashboard voor het prognosebestand van Savills, in één HTML-bestand (versie 2.8.2, build 20261216c). Je opent het in Chrome of Edge, of als HTML-pagina in SharePoint (zie SharePoint hieronder), en leest het Excel-bestand in. Het werkt zonder internet en zonder installatie. Sinds 2.7 is het **alleen een dashboard**: er is geen rapport, geen Excel-export en niets meer om te downloaden.
- **Startscherm** (geen bestand; het scherm `data` zonder `S.m`): één kaart met de knop **Prognose openen** (`data-open-bron`, `openBron()`). Die kopieert het pad uit `<meta name="prognose-bestand">` bovenin `<head>` (`BRON_PAD`) met `kopieerTekst()` en opent `#bestandInvoer`; de gebruiker drukt Ctrl+V en Enter. Echt automatisch inlezen kan niet: een pagina mag zelf geen bestand van schijf openen. De gebruiker past het pad zelf aan in die meta-regel.
- Na het inlezen ga je meteen naar het **Overzicht**. De stappen in de kop: Overzicht → Pijplijn → Teams & klanten → Raamovereenkomsten → Regels. Raamovereenkomsten verschijnt alleen als het bestand die tab heeft; de stappen zijn verborgen zolang er geen bestand is.
- **Instellingen** is het knopje rechtsboven (`#knopInst`, met het aantal aandachtspunten uit de controle in `#instTeller`). Het opent het scherm `S.stap === 'data'`: het werkboek, ander bestand of voorbeelddata, de Controle, het paneel Vorige jaren en forecast (de historie), de Foutzoeker en Over Prognose. Nog een keer klikken gaat terug naar `S.instTerug`.
- **Wijzigingen** is een knopje rechtsboven (`#knopWijz`, teller `#wijzTeller`), alleen als er een vorige versie is. Het scherm is `S.stap === 'wijzigingen'`; terug naar `S.wijzTerug`.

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
   - `prognoseDashboard.rapport.v1`: de rapportkeuzes (sinds 2.7 niet meer gebruikt; niet opnieuw voor iets anders gebruiken);
   - `prognoseDashboard.blokken.v1`: de gekozen extra blokken onder het Overzicht;
   - `prognoseDashboard.historie.v1`: de historie (vorige jaren per maand en per team, en de forecast per jaar). "Opnieuw beginnen" wist deze niet; dat doet de knop Wissen in het paneel.

   Lees en schrijf altijd via `leesOpslag`/`schrijfOpslag`: die vangen een volle of geblokkeerde opslag op. `AFGESCHERMD` is true als de opslag helemaal dicht is (SharePoint); meld dat dan als "wordt hier niet onthouden", niet als "opslag vol".
5. **Elke wijziging krijgt een versie.**
   - Hoog `VERSIE.nr` en `VERSIE.datum` op en zet een regel in `VERSIE.nieuw`. Die lijst toont het venster "Over Prognose".
   - Vervang `BUILD` (staat in het script met `VOORBEELD`) door een nieuwe korte code, bijvoorbeeld `20261105a`.
   - De Foutzoeker toont versie en build, zodat bij een gemeld probleem duidelijk is welke versie de gebruiker draait.
   - **Houd de handleiding bij.** `toonHandleiding()` (het boekje rechtsboven) beschrijft de rekenregels, de kolommen, de tabbladen en de werkwijze. Verandert daar iets aan, pas dan ook die tekst aan. Dat geldt ook voor het tabblad Lees mij in het opzetbestand (`tools/proef/maak-opzet.ps1`).
6. **Maak een kopie** van het bestand voor een grote wijziging, bijvoorbeeld `Prognose-dashboard (v2.1.1).html`.

## Werken in het bestand
Er is geen bouwstap: je bewerkt het HTML-bestand zelf. Moderne JavaScript is prima, want het draait in Chrome en Edge.

Het bestand is ongeveer 500 kB. Lees gericht: zoek een functienaam of sectiekop met Grep en lees alleen dat stuk. Gebruik geen regelnummers als houvast; die verschuiven.

**Niet lezen en niet wijzigen**, het zijn enorme regels:
- de favicons als base64 in `<head>`;
- het pako-script (één regel);
- `const VOORBEELD = {…}` (één regel van ongeveer 85 kB).

**Volgorde in het bestand:**
1. `<head>` met bovenaan `<meta name="prognose-bestand" content="…">` (het pad voor Prognose openen; de gebruiker past dit zelf aan), dan de favicons en `<style>`. De CSS staat in blokken met kopjes: basis, knoppen en kop, `DATA` (met het startscherm, `.start`/`.startkaart`), `OVERZICHT EN DE ANDERE STAPPEN`, `FOUTZOEKER`, smal scherm, print en `@supports (text-box…)`.
2. `<body>` met het skelet:
   - de kop met de stappen in `#stappen` en rechtsboven `#knopWijz`, `#knopHulp` en `#knopInst`;
   - de schermen `#s-data` (startscherm en Instellingen) … `#s-regels`, met de inhoudsvakken `#dataBlad`, `#ovBlad`, `#pijpBlad`, `#teamBlad`, `#raamBlad`, `#wijzBlad` en `#regelBlad`;
   - verder `#pop`, `#vensters`, `#tip`, `#sleepvlak`, `#melding` en `#bestandInvoer`.
3. `<script>` met pako.
4. `<script>` met `VOORBEELD`, `LOGO_SVG` en `BUILD`.
5. `<script>` met de app, in secties. Zoek op het kopje:

| Sectie | Wat erin staat |
|---|---|
| `1. HULPFUNCTIES & OPMAAK` | `$`, `$$`, `esc`, `eur`, `eurK`, `pct`, `plus`, `MND`/`MNDL`, `Hoofd`, `leesDatum`, `leesMaand`, `leesBedrag`, `leesStatus`. Na sectie 5 staan nog `kort` en `xlDatum` (vroeger bij rapport en export; de foutzoeker en `voorbeeldRaam` gebruiken ze). |
| `2. XLSX LEZEN` | `openZip`, `leesXlsx` geeft `{bestand, tijd, tabs:[{naam, verborgen, rijen}]}`. Excel-rij *n* is `rijen[n-1]`. |
| `3. TABBLADEN HERKENNEN & MODEL OPBOUWEN` | `KOLOMREGELS`, `VELDNAMEN`, `vindKoprij`, `leesHistorie`, de historie (`eigenBlok`, `jaarSamenvatting`, `histInv`, `mengHistorie`, `leesHistorieBestand`), de raamovereenkomsten (`RAAMREGELS`, `leesRaam`, `raamStatus`, `raamKoppeling`), `bouwModel(wb, voorkeurTab, H)` geeft het model `m`. `H` is de onthouden historie (`S.hist`); geef `null` mee om een bestand op zichzelf te lezen. |
| `4. CONTROLES, OPTELLEN, INZICHTEN, VERSIES VERGELIJKEN` | `CHECKS`, `IMPACT_MIST`/`IMPACT_MAAND`, `adviesVoor`, `controles`, `optellen`, `groepeer`, `maakInzichten`, `momentopname`/`vergelijk`, `kerncijfers`, `controleGroepen`, `controleLijst`, `aansluiting` |
| `5. GRAFIEKEN` | `KLEUR`, `maandSvg`/`maandGrafiek`, `lijnSvg`/`lijnGrafiek`, `miniKolommen`, `staven`, `jaarbalkHtml`, `tip` |
| `8. FOUTZOEKER` | `DIAG`, `diagLog`, `diagFout`, `celVorm`, `pseudoniem`, `verklaarVerschil`, `diagRegels`, `diagRij`, `tekenFoutzoeker`, `diagOpdracht` |
| `7. INTERFACE` | `VERSIE`, `BRON_PAD`/`BRON_BESTAND`/`BRON_MAP`, `kopieerTekst`, `openBron`, staat `S`, `render()`, de schermen `pData`, `pOverzicht`, `pPijplijn`, `pTeams`, `pRaam`, `pWijz` en `pRegels`, de keuzevensters (`openPop`, ook `popGefactureerd`: het i-knopje `.tinfo` op de tegel Gefactureerd, met uitleg over Accrual - YE), de vensters (`openVenster`, `toonDetail`, `toonRaam`, `toonHistJaar`, `toonOver`, `toonHandleiding` met `HL_SECTIES`), het laden (`AFGESCHERMD`, `leesOpslag`/`schrijfOpslag`, `laadBestanden`, `laadBestand`, `start`, `bewaar`), de historie (`histPaneel`, `laadHistorie`, `histVerwerk`, `histVoegToe`, `histNaWijziging`), `voorbeeldRaam` en `bediening()` |

**Valkuilen:**
- De secties staan achter elkaar in één script. Een `const` op het hoogste niveau moet bestaan voordat hij bij het laden wordt gebruikt. `bediening()` wordt op de laatste regel aangeroepen. `"use strict"` geldt voor het hele script.
- Schrijf in het script nooit letterlijk de tekst waarmee een scripttag sluit; zet er zo nodig een backslash voor (`<\/script>`).
- Functies die in SharePoint niet werken, voeg je niet toe: downloads, `print()`, `window.open`, `alert`/`confirm`, volledig scherm, de clipboard-API (gebruik `kopieerTekst`), een iframe uitlezen en alles met opslag zonder terugval. Zie SharePoint hieronder.
- Alles wat uit het bestand of van de gebruiker komt, gaat via `esc()` de HTML in.

## Hoe de app werkt
- De staat staat in `S` (`wb`, `m`, `ctrl`, `team`, `peil`, `lopend`, `stap`, `weergave`, …). Na een wijziging tekent `render()` het actieve scherm opnieuw, met `innerHTML` uit template strings. `S.stap` is een van de waarden in `STAPPEN`.
- Er is één klikhandler, in `bediening()`, op `document`. Die werkt met `data-*`-attributen, zoals `data-stap-naar`, `data-team`, `data-o`, `data-pop`, `data-toon`, `data-open-bron`, `data-over`, `data-diag` en `data-foutzoeker`. Geef een nieuwe knop een eigen data-attribuut en voeg daar een tak toe.
- Een fout in een scherm wordt in `render()` opgevangen: de gebruiker ziet een melding, en `diagFout()` legt de fout vast voor de Foutzoeker. Gebruik `diagLog()` voor gebeurtenissen die het vastleggen waard zijn, altijd zonder namen of bedragen.
- Een regel uit `m.regels` heeft deze velden: `rij` (de Excel-rij), `id`, `client`, `team`, `purpose`, `type`, `soort`, `object`, `statusTekst`, `cat` (`inv`, `sec`, `acc`, `uit`, `overig` of `leeg`), `maandTekst`, `secured`, `invoiced`, `factuurnr`, `factuurdatum`, `telt`, `mnd` (1–12), `bedrag` en `issues`.

## Rekenregels (afgesproken met de gebruiker)
- **Regels-tab:** het tabblad met een koprij waarin onder meer Client, Team, Instruction status, Secured Fee en Invoiced amount staan. Kolommen worden op naam herkend, de volgorde maakt niet uit. Voorkeur voor een tab met het jaar in de naam (zoals `<<<2026>>>`), het nieuwste jaar met regels.
- **Status:**
  - Invoiced is gefactureerd;
  - Accrual - YE is ook gefactureerd (sinds 2.8.1, akkoord 16 dec 2026): `leesStatus` geeft `inv`, dus telt het overal mee als gefactureerd, ook per team, in de pijplijn en in de historie. Alleen het Invoiced amount telt, in de maand van de Invoice date; een Secured Fee bij YE telt niet (zonder factuurbedrag wordt het een controlepunt);
  - Running is secured;
  - Accrual - FS (fee share, in Excel negatief) en een accrual zonder YE (zoals "Accrual" in 2024) is accrual: de Secured Fee gaat bij nog te factureren, zoals in Excel. (Een tussenversie van 2.8.2 trok FS af van gefactureerd; dat is teruggedraaid omdat het niet aansloot op Excel.)
  - Cancelled, Lost, On hold en dergelijke tellen bewust niet mee;
  - een andere status is niet herkend: telt niet mee en wordt een controlepunt.
- **Gefactureerd** = Invoiced amount (bij Invoiced en Accrual - YE), in de maand van de Invoice date. Die datum moet in het boekjaar vallen. **Sinds 2.8.2 (akkoord 16 dec 2026): bij elke status**, zoals de kolommen Invoiced in Excel: gefactureerd = de som van de kolom Invoiced amount. Bij een andere status dan `inv` staat het bedrag in `o.invExtra` met de maand in `o.invExtraMnd`; `optellen`, `groepeer` en `raamKoppeling` tellen dat bij `inv` op, ook als de regel zelf niet meetelt (Cancelled). De Secured Fee van zo'n regel telt daarnaast gewoon bij nog te factureren, net als in Excel. De controle `inv_bij_ander` telt alleen nog als aandachtspunt als de factuurdatum ontbreekt of buiten het jaar valt.
- **Secured en accrual** = Secured Fee, in de Projected month. Negatieve accruals verlagen de prognose.
- **Totalen:** Nog te factureren = secured + accruals. Verwacht (I+F) = gefactureerd + nog te factureren.
- **Overgeslagen rijen:** lege rijen, de totaalregel, de controleregel ("correct") en de sjabloonregel "DEZE REGEL KOPIEREN". Concreet: rijen zonder client en status, of zonder status, bedrag en maand.
- **Bedragen als tekst** (zoals "1.234,50") worden omgezet. "-" of "," telt als leeg.
- **Forecast en vorige jaren:** de rij met een jaartal en daarnaast het woord Forecast. Daaronder de rijen Invoiced en verder, met de maanden in de kop erboven. In het echte bestand heet die tab nu "History", eerder "Old" of "old history". De forecast is er alleen voor alle teams samen.
- **Huidige maand** = vandaag (`S.peil`, `S.lopend`). Eerdere maanden zijn realisatie, latere zijn prognose.
- **Aansluiting:** gefactureerd per maand, vergeleken met de rij Invoiced van het jaar in de forecast-tab.
- **Opgelost (16 dec 2026):** de open vraag of een Invoiced amount bij Running, Accrual - FS of een onbekende status meetelt: ja, sinds 2.8.2, zodat gefactureerd gelijk is aan Excel. Nog wel verschillend: Excel telt de Secured Fee ook bij Cancelled; de tool niet.
- **Historie (sinds 2.4, 10 nov 2026):** vorige jaren en de forecast hoeven niet meer uit een History-tab te komen.
  - De gebruiker voegt oude prognosebestanden toe; per jaar onthoudt de tool gefactureerd per maand en per team (`S.hist`). Gefactureerd = status gefactureerd, in de maand van de factuurdatum.
  - Een factuurbedrag met een factuurdatum in het jaar bij een andere status (zoals Accrual - FS, of "Accrual" in 2024; Accrual - YE niet, dat is sinds 2.8.1 gewoon gefactureerd) staat apart als `extra`. Het vinkje in het paneel (`metExtra`, standaard aan) bepaalt of het meetelt. Met het vinkje aan sluiten 2024 en 2025 aan op de rij Invoiced in het oude bestand. **De standaard is nog niet bevestigd door de gebruiker.**
  - Vorige jaren komen eerst uit de historie. Voor het jaar van het bestand zelf gaat het bestand voor: zijn eigen forecast, en zijn eigen rij Invoiced voor de aansluiting.
  - Is er geen forecast voor een toegevoegd jaar, dan neemt de tool de rij Budget (t/m 2025) of Forecast uit dat oude bestand over.
  - Het historiebestand (`Prognose historie.xlsx`) heeft de tabbladen Forecast (Jaar, Soort, Jan–Dec) en Historie (Jaar, Team, Soort, Jan–Dec). De tool herkent het aan die koprijen en alleen als er geen tab met regels in staat. Dezelfde tabbladen in een prognosebestand worden ook gelezen. Sinds 2.7 kan de tool het historiebestand niet meer maken (Historie downloaden is weg); een bestaand historiebestand lezen kan nog wel. In SharePoint wordt de historie niet onthouden: daar horen de vorige jaren op de tabbladen Forecast en Historie van het prognosebestand zelf.
  - **Forecast-blad met Soort (sinds 2.6, akkoord 11 nov 2026):** Soort "Forecast" (of leeg, of geen kolom Soort) is de forecast van dat jaar. Soort "Gefactureerd" is wat er in een vorig jaar per maand is gefactureerd, voor alle teams samen: ter vergelijking bij het invullen, en voor de tool een terugval (`uitForecast`). Die rij telt alleen voor een jaar dat niet op het tabblad Historie en niet in de onthouden historie staat, en nooit voor het jaar van het bestand zelf.
  - De forecast is er alleen voor alle teams samen. Vergelijken met vorig jaar per team is nog niet gebouwd; de gegevens per team staan wel in de historie.
- **Raamovereenkomsten (sinds 2.3):** de tab met Client, Valid until en Q1–Q4 of Total Fee. Staat los van de prognose: de geplande fees tellen nergens in mee.
  - Status op de dag van vandaag: verlopen, verloopt binnen 90 dagen, actief, doorlopend (tekst zoals Continuous of Tot verkocht) of onbekend (leeg of niet leesbaar).
  - Fee (akkoord 11 nov 2026): `a.bruto` = som van Q1–Q4; `a.feeshare` = bruto × Feeshare % (meestal negatief); `a.fee` = bruto + feeshare. De tool toont overal `a.fee`, het bedrag ná feeshare, gelijk aan de Excel-kolom Total Fee. Per kwartaal is dat `a.qNa`.
  - De tool rekent zelf vanuit de kwartalen en leest Total Fee alleen ter controle: wijkt Excel € 1 of meer af, dan krijgt de afspraak de opmerking "Total Fee in Excel wijkt af" (`a.totAfwijkt`). Zijn alle kwartalen leeg of 0 en staat er wel een Total Fee, dan telt die Total Fee (`a.uitTotaal`, met de feeshare uit de kolom Total Fee Share); in de kwartaaltabel staat dat bedrag onder "Niet verdeeld".
  - Koppelen met de regels gaat op de clientnaam, dus per klant en niet per afspraak. "Nog niets in de regels" = een geplande fee boven nul zonder meetellende regels met die clientnaam.
  - Rijen met alleen een client en verder niets zijn losse notities en worden overgeslagen.

## Het echte prognosebestand (alleen de structuur)
- Tabbladen: Dashboard, Grafiek2, Grafiek1, History, dropdowns, `<<<2026>>>`, Framework Agreements.
- In `<<<2026>>>`:
  - de koprij staat op rij 2;
  - de 15 kolommen A–O lopen van FLOW ID tot Client in Dynamics?;
  - P–AA (Jan–Dec) en AB–AN (datums als kop) zijn hulpkolommen van Excel en worden niet gebruikt;
  - onder de laatste regel volgen de totaalregel en een controleregel, helemaal onderaan staat de sjabloonregel.
- In History: 2026 met forecast op rij 2 en Invoiced op rij 3, 2025 op rij 14/15, 2024 op rij 26/27. De maanden staan in C–N.
- In Framework Agreements: koprij op rij 1, kolommen A–O: Client, Asset, Valid until, Status, Type, Team, Planning, Total Fee 2026, Total Fee Share, Q1–Q4, Feeshare %, Fee(share) info. Onderaan staan losse notities.
- De oude jaarbestanden (in `voorbeelden/` staan geanonimiseerde kopieën, niet in git):
  - 2022 en 2023: tab `2022`/`2023`, koprij op rij 8, Nederlandse kolommen (Opdrachtgever, Maand (prognose), Fee (potentieel), Status opdracht, Gefactureerd (100%), Factuurnr., d.d.), geen Team en geen FLOW ID;
  - 2024 en 2025: tab `2024`/`<<<2025>>>`, koprij op rij 7, met Client, Team, Purpose en verder dezelfde Nederlandse bedrag- en statuskolommen;
  - statussen: Gefactureerd, Lopend, Afgerond, Prospect, Accrual (- YE/FS), Geannuleerd;
  - onderaan de regels staat een blok met de maanden en de rijen Budget, Invoiced, Forecast en I+F (`eigenBlok`).
- Het bestand voor 2027 komt uit een SharePoint-lijst (een lijst per jaar) met dezelfde 15 kolommen als `<<<2026>>>`, zonder History-tab, totaalregel of sjabloonregel.
- Het opzetbestand (`tools/proef/maak-opzet.ps1`) haalt sinds 11 nov 2026 de regels zelf uit SharePoint:
  - de querytekst staat in `tools/proef/query-2027.pq` (niet in git: het adres van de site staat erin). Het script zet hem als query `Werklijst (2027)` in het werkboek en laadt de tabel `Regels2027` op `<<<2027>>>` vanaf B7, in de tabelstijl Savills, met "vernieuwen bij openen" aan;
  - de query kiest 15 kolommen uit de lijst (interne namen zoals `flowid`, `opdrachtgever`, `prognosemaand`, `fee`, `prognosestatus`, `factuurdatum`) en hernoemt ze naar de 15 kolomnamen van `<<<2026>>>`. Type en Team zijn in SharePoint meerkeuzevelden; de query maakt er één tekst van, met een komma ertussen;
  - het bestand dat het script dan maakt bevat echte regels en is vertrouwelijk. Met `-Voorbeeld` (of zonder querytekst) komen er acht verzonnen regels in en het oude stappenplan in Lees mij;
  - het script draait Excel onzichtbaar en gebruikt de SharePoint-aanmelding die Excel al kent. Na het laden meldt het alleen de vorm: aantal regels, getal/tekst/leeg per kolom, en welke maanden, statussen en teams voorkomen;
  - Projected month komt uit SharePoint in het Engels (bijvoorbeeld `Oct`); het blad Per maand telt beide schrijfwijzen mee (verborgen rij 4).
- Het opzetbestand heeft sinds 11 nov 2026 ook een blad **Per maand**: de hulpkolommen P–AM van 2026 op een eigen blad, met de formules van 2026 (Secured - NOT invoiced: elke status behalve Invoiced en Accrual - YE, in de Projected month; Invoiced: Invoiced amount in de maand van de Invoice date, bij elke status). Dat is de rekenwijze van het oude Excel, niet die van de tool: bij een Accrual - YE of een Cancelled-regel met fee en maand kunnen de totalen verschillen. Het blad haalt elke kolom op naam uit rij 7 van het regelsblad, op hetzelfde rijnummer (maximaal 2000 regels), zodat de query niets verplaatst. `bouwModel` slaat een tab met de naam "Per maand" over als kandidaat voor de regels.

## SharePoint (gemeten 2 dec 2026)
- De gebruiker zet `index.html` in SharePoint via Site Pages → "Upload HTML page". SharePoint toont de pagina dan in een **afgeschermd kader** (iframe met sandbox, origin "null").
- Gemeten met `tools/proef/sharepoint-test.html`. **Werkt niet:** localStorage, sessionStorage, IndexedDB en cookies; downloads (blob- en data-links, zonder melding); `print()`, ook uit een srcdoc-kader; `window.open`; `alert`/`confirm`; volledig scherm; `navigator.clipboard`; de inhoud van een srcdoc-iframe uitlezen. **Werkt wel:** scripts, een bestand kiezen of slepen, Blob-links maken, `new Function`, `DecompressionStream` en kopiëren met `execCommand('copy')` na een klik.
- Daarom zijn rapport, export en downloads in 2.7 weggehaald. Het dashboard herkent het kader zelf (`AFGESCHERMD`) en zegt dan dat er niets onthouden wordt.
- Na elke maand past de gebruiker het pad in `<meta name="prognose-bestand">` aan en uploadt de HTML opnieuw.
- Draai de testpagina opnieuw als Microsoft iets aan "Upload HTML page" verandert.

## Live uit SharePoint (sinds 2.8, 3 dec 2026)
- Bovenin `<head>` staat een **live-data-manifest** (`<script type="application/json" class="ka-livedata-manifest">`) voor de lijst Werklijst (2027): site Valuation, `/sites/Valuation/Lists/2027werkplanning`, listId `147f48e2-67cf-4626-b316-4b24dc0ab6a8`, met een `select` van de 17 kolommen die nodig zijn. Als HTML-pagina in SharePoint haalt SharePoint de lijst bij het openen op (met de rechten van de bezoeker, alleen lezen) en zet hem in `window.__LD_RESULTS__`. Buiten SharePoint gebeurt er niets en werkt alles zoals vroeger.
- De sectie "Live uit SharePoint" in het script (`VAN_LIJST`, `LIVE`, `liveNaarWerkboek`, `startLive`) zet de lijst om naar een **nagebootst tabblad** `<<<jaar>>>` met de 15 kolomnamen van het prognosebestand (dezelfde koppeling als `tools/proef/query-2027.pq`). Daarna werken `bouwModel`, de rekenregels en de controles ongewijzigd; `bron` is dan `'live'`.
  - Bedragen worden getallen via `leesBedrag`; `factuurdatum` wordt een Excel-serienummer (`12/3/2026` = maand/dag, `3-12-2026` = dag-maand, ISO kan ook; heeft de kolom een eerste getal boven 12, dan is het dag/maand); `dynamicsclient` Yes/Ja wordt `Y`; meerkeuze (`; `) wordt `, `.
  - Het jaar komt uit het label van het manifest ("Werklijst (2027)").
  - `wb.live.ids` koppelt het rijnummer in het nagebootste tabblad aan het ID in de lijst. In tabellen staat live het **ID** (`rijKop`/`rijNr`), en `toonRegel` heeft een link "Openen in SharePoint" naar `DispForm.aspx?ID=…`.
- Bij live wordt niets onthouden en is er geen Wijzigingen (er is geen vorige versie). De knop Vernieuwen (`#knopVernieuw`, alleen zichtbaar met een manifest-resultaat) stuurt `parent.postMessage({type:'ka-html-viewer-refresh'}, '*')`; SharePoint laadt de pagina dan opnieuw (hooguit eens per 5 s).
- Lukt het ophalen niet (`errorCode` zoals `access-denied`), dan toont het startscherm de uitleg, "Opnieuw proberen" en de gewone bestandskeuze.
- **Nog niet live:** forecast, historie en raamovereenkomsten. Die komen later uit een Excel-bestand in SharePoint (bestandslocatie nog nodig).
- Nieuw jaar met een nieuwe lijst: pas in het manifest `spItemUrl`, `listId`, `listServerRelativeUrl` en `label` aan.
- **Alleen ASCII in SharePoint:** een pagina met een manifest wordt in SharePoint niet als UTF-8 gelezen. De uploadversie is daarom `..\Sharepoint\sites\prognose.html`, gemaakt met `..\Sharepoint\basis\zet-prognose.ps1` (kopie + `maak-ascii.ps1`). Pas altijd `index.html` aan en draai daarna dat script; bewerk `prognose.html` nooit zelf.
- Testen: zet in een kader `window.__LD_RESULTS__` vooraf met de Voorbeelddata omgezet naar lijstvorm (Amerikaanse datums als tekst, `Yes`/`No`, kale bedragen) en lees de pagina in als windows-1252. Met het label op 2026 moeten de vaste uitkomsten van de Voorbeelddata terugkomen; met 2027 is gefactureerd € 0 (de factuurdatums liggen in 2026).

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
- forecast: een dikke navy streep die buiten een licht vlak (`KLEUR.fcvlak`) uitsteekt;
- vorig jaar: een lichtgrijs streepje (`KLEUR.vjStreep`) naast de staaf.

**De grafiek Per maand** (`maandSvg`) heeft twee stijlen in `S.maandStijl`, te wisselen met de knoppen Naast elkaar en Doelstreep (`data-mstijl`). **Naast elkaar** is de standaard (sinds 2.7.3, gekozen door de gebruiker op 2 dec 2026): per maand links een grijze kolom voor de forecast (`KLEUR.fckolom`), rechts de staaf voor verwacht, met het bedrag boven elke kolom vanaf 46 px per maand. **Doelstreep** (2.7.1–2.7.2) is een doel-staaf. De forecast is een dikke navy streep (3,5 px, over de staaf heen) boven een licht vlak, met het woord "forecast" onder de streep in de maand met de meeste ruimte (sinds 2.7.2). De smalle staaf is verwacht (gefactureerd, daarboven nog te factureren = secured + accruals). Boven elke maand het verwachte bedrag met daaronder klein "van" en de forecast, eronder het percentage van de forecast als chip (groen vanaf 100%, grijs 80–100%, oranje onder 80%; `PCT_KLEUR`). Maand voorbij en nog te factureren: oranje rand. Negatief nog te factureren staat oranje onder nul. De huidige maand is een geel label op de maandnaam (`maandNaam`), geen gele streep boven de grafiek; dat geldt ook voor Cumulatief, en bij de kleine kolommen per team is het een geel rondje om de letter.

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
1. **Syntax.** Zet dit in `controleer.js` (buiten deze map of in een map `tools/`) en draai `node controleer.js index.html`:
   ```js
   // Controleert de JavaScript in alle <script>-blokken op syntaxfouten.
   const fs = require('fs'), vm = require('vm');
   const html = fs.readFileSync(process.argv[2] || 'index.html', 'utf8');
   const blokken = [...html.matchAll(/<script>([\s\S]*?)<\/script>/g)].map(m => m[1]);
   let fout = 0;
   blokken.forEach((code, i) => { try { new vm.Script(code, {filename: `script ${i + 1}`}); } catch (e) { fout++; console.error(`script ${i + 1}: ${e.message}`); } });
   console.log(`${blokken.length} scriptblokken, ${fout} met fouten`);
   process.exitCode = fout ? 1 : 0;
   ```
   Verwacht: `3 scriptblokken, 0 met fouten`. Staat node niet op de pc, draai dan `tools/proef/draai.ps1 -Test <script.js>` met `hulp.js` ervoor (bijvoorbeeld `t12.js`): "paginafouten: []" betekent dat het script zonder syntaxfout laadt.
2. **In Chrome, met Voorbeelddata.** Loop alle stappen langs:
   - het startscherm: de knop Prognose openen met de bestandsnaam uit de meta-regel;
   - Instellingen (het knopje rechtsboven), en nog een keer klikken om terug te gaan;
   - Overzicht, met Per maand, Cumulatief en Tabel;
   - Pijplijn en Teams & klanten;
   - Wijzigingen;
   - Regels: zoeken en sorteren;
   - de Foutzoeker: "Fouten op de pagina" moet "Geen fouten opgevangen" tonen;
   - ook een keer in een kader met `sandbox="allow-scripts"`, zoals SharePoint: geen fouten, en de melding "wordt hier niet onthouden".
   - en live: zie "Live uit SharePoint" hierboven. Draai daarna `..\Sharepoint\basis\zet-prognose.ps1`.
3. **Console en breedte.** De console in DevTools toont geen fouten. Op 400 px breed is er geen horizontale scrollbalk.
4. **Vaste uitkomsten van de voorbeelddata** (die is fictief). Wijkt een van deze af, dan is er een rekenregel veranderd:
   - 519 regels;
   - gefactureerd € 2.306.350,72 (sinds 2.8.1: rij 375 is Accrual - YE met −€ 2.500; sinds 2.8.2 telt het Invoiced amount van rij 393, Running, € 38.180 mee). Dat is gelijk aan de som van de kolom Invoiced amount;
   - secured € 1.044.512;
   - accrual −€ 32.617,50;
   - verwacht (I+F) € 3.318.245,22;
   - aansluiting met Old: 10 maanden gelijk, februari −€ 2.500 en juli +€ 38.180 (de fictieve Old is van voor 2.8.1);
   - geen aandachtspunten;
   - raamovereenkomsten (`voorbeeldRaam`, datums schuiven mee met vandaag): 12 afspraken en 1 notitie, waarvan 2 "Nog niets in de regels" (rij 11 en 12).
5. **Vaste uitkomsten van de geanonimiseerde bestanden in `voorbeelden/`:**
   - 2026: 694 regels, gefactureerd € 3.356.330 (gelijk aan de som van de kolom; aansluiting 12 maanden gelijk), 49 raamovereenkomsten en 3 notities;
   - historie, gefactureerd per jaar: 2022 € 3.736.685, 2023 € 3.848.840, 2024 € 4.898.735 (zonder accruals € 4.298.645; de status heet daar gewoon Accrual, dus het vinkje bepaalt het), 2025 € 5.267.795 (Accrual - YE telt sinds 2.8.1 altijd mee, dus ook zonder vinkje). Met accruals sluit elk jaar per maand aan op de rij Invoiced in het bestand.
