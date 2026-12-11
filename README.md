# Treetanix – Projektutforskaren

En lokal React/TypeScript baserad hierarkisk projektutforskare som läser och skriver Excel-arbetsböcker direkt i webbläsaren – ingen backend, ingen databas, ingen installation av servertjänster.

## Vad är Treetanix?

Treetanix är ett lokalt verktyg för att utforska och redigera hierarkiska projektstrukturer – i första hand ämnesfrågor i Excel-arbetsböcker. Verktyget läser en .xlsx-fil, visar sakfrågor som ett träd baserat på Förälders sekvensnummer, och låter dig redigera sakfrågor och lägga till uppdateringar.

Allt sker i webbläsaren. Ingen data skickas till någon server.

### Funktioner

    * Hierarkiskt träd – föräldrarelationer styr strukturen. Tomt värde = rotnod.
    * Detaljpanel – visar hela underträdet, uppdateringar och relaterade sakfrågor.
    * Sökning – omfattar arbetsobjektens fält och uppdateringstext.
    * Redigering – ändra sakfrågor och lägg till uppdateringar/kommentarer.
    * Excel-import och -export – öppna en befintlig .xlsx och spara en ny med ändringarna.
    * Anpassningsbara fält – lägg till projektgemensamma fält som följer med vid export.
    * Prioritetsgrupper – Kritisk, Hög, Medel, Låg och Vilande med färgmarkering.
    * Start- och slutdatum – frivilliga datumfält per sakfråga, sparade som Excel-datum.
    * Gantt-vy – växla mellan hierarki och tidsplan. Rotobjekt får egna grupper och underliggande sakfrågor sorteras kronologiskt med hierarkiskt indrag.

### Excelmodell

Tre blad används:

    * 'Projektnamnet' – en rad per sakfråga. Kolumnen Förälders sekvensnummer kopplar barnet till föräldern. Startdatum och Slutdatum läggs till automatiskt om de saknas. Taggar läggs till vid export om den saknas. Projektnamnet tas från första Excel-bladnamnet.
    * Uppdateringar eller Kommentarer – Sek.nr, Datum, Typ, Information, Författare.
    * Ansvariga – personlista.

Vid export skrivs de tre bladen om. Excel-formatering, formler och makron bevaras inte.
Använd därför den exporterade filen som datakälla, inte som en formateringsmässigt
identisk kopia av originalet.

## Starta lokalt

Kräver Node.js 20 eller senare och npm. Från projektroten kan man skriva:
```bash
npm install
npm run build
npm run dev
```
eller
```
npm install treetanix
```
eller för att installera senaste tillgängliga versionen eller
```
npm install treetanix@0.9.9
```
för att installera en specifik version från npm.

För att köra exekvera
```
npx treetanix
```
du kanske behöver ändra rättighetsinställningar i PowerShell på Windows
```
Set-ExecutionPolicy -ExecutionPolicy RemoteSigned -Scope CurrentUser
```
För att använda applikationen så öppnar du adressen som Vite skriver ut (normalt http://localhost:4173).

Du kan också ange en annan port:
```bash
PORT=8080 npx treetanix
```
Alternativt
```bash
npx exec treetanix
```

## Användning

- Exempelarbetsboken läses automatiskt från `public/`.
- **Öppna Excel** läser in en annan `.xlsx`-fil.
- **Spara Excel** laddar ned en ny arbetsbok med ändringarna. Webbläsaren skriver inte direkt över originalfilen.
- Förälders sekvensnummer styr hierarkin. Tomt värde betyder rotnod.
- Kort visar titel, sekvensnummer, prioritet och status.
- Sökningen omfattar arbetsobjektens fält och uppdateringstext.
- Välj ett kort för att öppna detaljpanelen med hela underträdet och uppdateringar.
- Växla mellan flikarna **Hierarki** och **Gantt** ovanför arbetsytan.
- Startdatum och slutdatum anges i sakfrågans redigeringspanel. Ett datum ger en milstolpe; två datum ger ett tidsblock.
- I Gantt-vyn visas varje rotnod som en egen grupp. Underliggande sakfrågor sorteras efter datum inom gruppen, med indrag som visar hierarkiskt djup.

## Excelmodell

Tre blad används:
1. `Projektnamnet` – en rad per sakfråga. Kolumnen `Förälders sekvensnummer` kopplar barnet till föräldern. `Taggar` läggs till vid export om den saknas. Titeln till projektet tas från första arbetsbladet.
2. `Uppdateringar eller Kommentarer` – `Sek.nr`, `Datum`, `Typ`, `Information`, `Författare`.
3. `Ansvariga` – personlista.

Vid export skrivs de tre bladen om. Excel-formatering, formler och makron bevaras inte. Använd därför prototypens exporterade fil som datakälla, inte som en formateringsmässigt identisk kopia av originalet.


## Treetanix-fält och relationer

Vid import normaliseras vissa rubriker och exporteras med generella namn

`Relaterat sekvensnummer` är en separat, icke-hierarkisk relation. Den ritas inte i trädet och används inte i sökning. En sakfråga kan länkas till en annan sakfråga, men inte till sig själv eller en förfader i den egna grenen. När sakfrågan öppnas visas även det relaterade projektträdet i detaljpanelen.

## Version 2.3.0 – Personöversikt

Den fjärde projektvyn, **Personer**, sammanställer huvudansvariga och delansvariga från sakfrågorna samt personer som finns i bladet `Ansvariga`. Varje personkort visar kontaktuppgifter, roll/organisation, antal huvud- och delansvar, planerade arbetsdagar (vardagar), unika samarbetspartner och de tre huvudfrågor som har störst planerad tidsåtgång.

Personuppgifter kan redigeras eller läggas till direkt i vyn. `Ansvariga`-bladet skrivs vid export med kolumnerna `PersonID`, `Namn`, `Kontakt`, `BildURL`, `Roll`, `Organisation`, `Telefon`, `Område`, `E-post` och `Kommentar`. Äldre arbetsböcker med de tidigare kolumnerna `Huvudansvarig`, `Område` och `E-post` kan fortfarande läsas.
