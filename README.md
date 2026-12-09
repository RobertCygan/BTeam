# Bolig Team Steigen

Nettapp for kommunale boliger i Steigen: hver bolig er et kort med leietaker, datoer og frister.
**Alt ligger i én fil: `index.html`.** Åpne den i nettleseren og logg inn — ingen installasjon,
ingen server og ingen Excel-fil å velge.

## Innlogging og sikkerhet

- Appen åpner med en innloggingsside (bruker og passord oppgis separat — de står ikke i denne filen).
- Dataene i `index.html` er **kryptert** (AES-256-GCM, nøkkel fra PBKDF2-SHA256 med 600 000 iterasjoner).
  Uten riktig bruker og passord kan dataene ikke leses — heller ikke i kildekoden.
- Innloggingen huskes i fanen til den lukkes. **⋯ → Logg ut** logger ut med en gang.
- Endringer som lagres i nettleseren, er også kryptert.

## Funksjoner

- **Kort** med adresse (eller initialer, navn, Kundenr./Abb.nr. — velg under «Vis på kortene»).
- **Tre datoer på hvert kort**: Inn (innflytting), Ut (kontraktslutt) og Reg. (neste KPI-regulering).
- **Fargekoder for kontraktslutt** (hele kortet): 🟥 under 1 måned, 🟧 1–2 måneder, 🟨 2–3 måneder,
  skravert med mørkerød kant = utløpt. KPI-reguleringen har de samme fristene som merkelapp ved datoen.
- **Frister** øverst, med antall i parentes, f.eks. «under 1 md. (ant. 1)». Klikk for å filtrere.
- **Alle boliger / Etter gate** — i gatevisningen er det ett kort per gate; klikk for å se boligene der.
- **Redigering** med blyanten på hvert kort: alle felt kan endres. **Marker som ledig** tømmer
  leietakerens data med ett klikk. **Ny bolig** oppretter én eller flere boliger på samme adresse.
  Alle endringer kan angres.
- **Kjønn** (♀/♂) — fra kolonnen «Kjønn», ellers antatt ut fra fornavnet; kan endres med blyanten.
- **Søk** i alle felt samtidig.
- **Lyst / mørkt tema** — knappen ☀/☾ øverst til høyre (også på innloggingssiden). Uten valg følger
  appen innstillingen på datamaskinen.

## Sende appen til andre

`index.html` er helt selvstendig: den trenger ingen andre filer og ingen internettforbindelse.
Filen kan kopieres eller sendes og åpnes i Chrome, Edge, Firefox eller Safari på en annen datamaskin.

- Lagre filen og åpne den i nettleseren. Forhåndsvisning i e-post, Teams eller OneDrive kjører ikke appen.
- Noen e-postsystemer blokkerer `.html`-vedlegg — pakk filen i en `.zip` ved behov.
- Den andre datamaskinen starter med dataene som er bygget inn i filen. Endringer gjort i nettleseren
  her følger ikke med — flytt dem med «Eksporter til Excel» og «⋯ → Last inn Excel-fil».

## Hvor lagres endringene?

- Endringer lagres automatisk (kryptert) **i nettleseren** på denne datamaskinen.
- **Eksporter til Excel** laster ned alle data som `.xlsx` (samme kolonner som originalen + «Kjønn» og
  «Merknad»). Bruk den som sikkerhetskopi og når dataene skal deles. En oransje prikk på knappen betyr at
  det finnes endringer som ikke er eksportert.
- **⋯ → Last inn Excel-fil** erstatter dataene i appen med en Excel-fil.
- **⋯ → Tilbakestill til innebygde data** forkaster endringene i nettleseren.

## Vannmålerstand — `vann.html`

En egen app i samme stil for avlesning av vannmålere: én fil som åpnes direkte i nettleseren, **uten innlogging**.
Dataene ligger derfor ukryptert i `vann.html`, og filen legges ikke i dette (offentlige) repositoriet — se
«Personopplysninger» nedenfor.
Excel-filen (f.eks. `DATA.xlsm`) har faste kolonner A–T: Avtalenr., Punktnr., Gnr, Bnr, Fnr, Snr, G/B/F/S,
Måleradresse, Hus Nr., vann%, % avløp, Eier navn, Mobil.nr., Kilde., Forrige forbruk, Forrige stand, Ny stand,
Nytt forbruk, Saldo, Avlest.

- **Søk** etter eier (navn), mobilnr., avtalenr., Gnr, Bnr, Fnr, Snr eller Gnr/Bnr/Fnr/Snr samlet (f.eks. `21/151`).
  Velg feltet i «Søk i» for nøyaktig søk; «Alle felt» søker overalt.
- **Ny målerstand** skrives rett på kortet og godkjennes med ✓ eller Enter. Kortet blir **grønt** når standen er
  registrert; **uavleste** kort er **røde**. Rask arbeidsflyt: søk → Enter → skriv stand → Enter → neste søk.
- **Kontroll**: negativt forbruk (lavere enn forrige stand) eller uvanlig høyt forbruk må bekreftes med ✓ en gang
  til, og vises under «Kontroll» (også «Uendret» = null forbruk).
- **Det åpne kortet** viser eier, måleradresse og mobilnr. (klikkbart) på én linje, deretter rutene
  Gnr/Bnr/Fnr/Snr, avtalenr., punktnr., vann %, avløp % og forrige stand, forrige forbruk, ny stand,
  nytt forbruk, saldo, avlest (med kilde), og merknaden nederst.
- **Blyanten** på hvert kort redigerer alle data (eier, mobilnr., adresse, numre, andeler, avlesninger, saldo,
  kilde, merknad). Ved ny eier noteres den tidligere eieren automatisk i merknaden.
- **Etter vei** grupperer målerne per vei med fremdrift; **Skjul avleste** viser bare det som gjenstår.
- **Tilbake**: «‹ Tilbake» over kortene, «Tilbake til listen» i det åpne kortet, Esc, ✕ i søkefeltet og
  nettleserens tilbake-knapp (også tilbake-bevegelsen på mobil) går ett steg tilbake; «Vis alle» viser hele listen.
- **Last opp Excel** oppdaterer dataene automatisk fra en ny fil med samme kolonner: målerne kjennes igjen på
  punktnr., eiere/adresser oppdateres, nye målere legges til og målere som ikke finnes i filen, fjernes.
  Avlesninger som er registrert i appen, beholdes når filen gjelder samme periode (samme «Forrige stand»).
  Alt kan angres. Når `vann.html` bygges med en ny liste, oppdateres de lagrede dataene på samme måte ved åpning.
- **Eksporter** laster ned en Excel-fil med kolonnene A–T (Nytt forbruk og Avlest fylles ut) pluss «Merknad».
  Filen kan lastes opp igjen.
- **Lagring**: hver avlesning og endring lagres straks i nettleseren og er der også etter at fanen er lukket og
  maskinen startet på nytt — i samme nettleser på samme maskin (ikke i privat modus, og ikke hvis
  nettleserdataene slettes). Selve filen endres ikke, så andre maskiner ser ikke avlesningene; bruk
  «Eksporter» for å ta vare på dem eller flytte dem. Er filen åpen i flere faner, holdes fanene oppdatert.
  Endringer fra den tidligere utgaven med innlogging hentes inn automatisk første gang.

## For utviklere: bygge `index.html`

Kildekoden ligger i `src/` (vannmålerappen i `src/vann/`). `tools/build.py` setter alt sammen til én fil
med dataene fra Excel-filen og skriver `index.html` (kryptert) eller `vann.html` (ukryptert):

```bash
pip install openpyxl cryptography
python3 tools/build.py --data Data.xlsx                 # index.html — spør etter passordet
python3 tools/build.py vann --data sti/til/DATA.xlsm      # vann.html — ingen passord
```

| Fil | Innhold |
| --- | --- |
| `src/template.html` | sidens oppbygning (innlogging, verktøylinje, panel, redigering) |
| `src/style.css` | utseende (lyst og mørkt tema, mobil) |
| `src/app.js` | kort, frister, søk, redigering, gater, lagring, eksport |
| `src/login.js` | innlogging og kryptering (bare `index.html`) |
| `src/navn-kjonn.js` | fornavn → antatt kjønn |
| `src/xlsx-reader.js`, `src/xlsx-writer.js` | lese og skrive `.xlsx` uten eksterne biblioteker |
| `src/vann/` | vannmålerappen (`template.html`, `app.js`, `vann.css`) |
| `tools/build.py` | bygger `index.html` og `vann.html` |

Salt og iterasjoner gjenbrukes fra forrige `index.html`, slik at endringer som er lagret i nettleseren,
fortsatt kan åpnes etter en ny bygging (så lenge bruker og passord er de samme).

## Personopplysninger

`index.html` inneholder bare krypterte data. `vann.html` inneholder navn, adresser og mobilnumre i klartekst
og står derfor i `.gitignore` — bygg den lokalt og del den bare med dem som skal bruke den.
`Data.xlsx` inneholder også personopplysninger i klartekst,
og dette repositoriet er **offentlig** — fjern filen fra repositoriet og git-historikken, eller gjør
repositoriet privat.
