# Archiveren naar Teams — Outlook-knop

Een knop "Naar Teams" in Outlook (nieuwe Outlook, klassieke Outlook en Outlook op het web).
Je selecteert een mail, klikt op de knop en er opent een paneel dat:

- het projectnummer herkent (bv. `JU26-21`) en het bijhorende team voorstelt;
- de mail en elke bijlage apart toont, met voorgestelde documenttypes (offerte, plan, factuur …);
- de onderaannemer herkent aan het mailadres of de naam;
- jou alles laat aanpassen, per bestand laat kiezen of het mee moet, en dan opslaat in het Teams-kanaal met de metadata ingevuld.

De eerste keer dat je opslaat in een team, worden de metadatakolommen in dat team automatisch aangemaakt:
**Documenttype, Projectnummer, Onderaannemer, Afzender, Ontvangen, Opmerking**.

---

## Inhoud van de map

| Bestand | Wat |
|---|---|
| `manifest.xml` | Beschrijving van de knop voor Outlook |
| `taskpane.html`, `taskpane.css` | Het paneel |
| `js/classify.js` | De herkenning (projectnummer, types, onderaannemer) |
| `js/extract.js` | Tekst uit PDF, Word, Excel halen |
| `js/graph.js` | Aanmelden en opslaan in Teams/SharePoint |
| `js/app.js` | Het paneel zelf |
| `zoeken.html`, `zoeken.css`, `js/zoeken.js` | De zoekpagina (browser, Teams, knop in Outlook) |
| `config.json` | **Jouw instellingen**: trefwoorden, categorieën, onderaannemers |
| `assets/` | Iconen |

---

## Installatie (eenmalig, ±30 minuten)

### Stap 1 — De bestanden online zetten (hosting)

Een Outlook-invoegtoepassing moet op een HTTPS-adres staan. De eenvoudigste gratis optie is GitHub Pages:

1. Maak een account op github.com (gratis).
2. Klik op **New repository**, naam bv. `teams-archief`, kies **Public**, vink "Add a README" aan, en klik op **Create**.
3. Klik op **Add file → Upload files** en sleep de volledige inhoud van deze map erin (dus `manifest.xml`, `taskpane.html`, de mappen `js` en `assets` …). Klik op **Commit changes**.
4. Ga naar **Settings → Pages**. Kies bij "Branch" **main** en **/ (root)** en klik op **Save**.
5. Na een minuut staat je adres bovenaan, bv. `https://jouwnaam.github.io/teams-archief/`.

Noteer:
- **HOSTING** = `jouwnaam.github.io/teams-archief` (zonder https:// en zonder slash op het einde)
- **DOMEIN** = `jouwnaam.github.io` (enkel het domein)

> Let op: een publieke repository betekent dat iedereen de code en `config.json` (met de lijst onderaannemers) kan lezen. Geen wachtwoorden of klantgegevens, maar wil je dat liever niet, dan kan het ook op Azure Static Web Apps met een privé-repository. Vraag het me, dan schrijf ik die stappen uit.

### Stap 2 — App registreren in Microsoft Entra ID

1. Ga naar https://entra.microsoft.com → **Identiteit → Toepassingen → App-registraties → Nieuwe registratie**.
2. Naam: `Archiveren naar Teams`. Accounttype: **Alleen accounts in deze organisatiemap**.
3. Omleidings-URI: kies **Toepassing met één pagina (SPA)** en vul in: `brk-multihub://DOMEIN` (bv. `brk-multihub://jouwnaam.github.io`). Klik op **Registreren**.
4. Op de overzichtspagina noteer je:
   - **Toepassings-id (client-id)**
   - **Map-id (tenant-id)**
5. Ga naar **Verificatie → URI toevoegen** (onder SPA) en voeg ook toe: `https://HOSTING/taskpane.html`. Sla op.
6. Ga naar **API-machtigingen → Een machtiging toevoegen → Microsoft Graph → Gedelegeerde machtigingen** en vink aan:
   - `User.Read`
   - `Mail.Read`
   - `Team.ReadBasic.All`
   - `Channel.ReadBasic.All`
   - `Files.ReadWrite.All`
   - `Sites.Manage.All`
7. Voeg nog een machtiging toe: **SharePoint → Gedelegeerde machtigingen → `AllSites.Manage`**. Daarmee worden de nieuwe kolommen meteen zichtbaar gezet in het tabblad Bestanden.
8. Klik op **Beheerderstoestemming verlenen voor [jouw organisatie]** en bevestig.

### Stap 3 — Configuratie invullen

1. Open `config.json` (op GitHub: klik op het bestand en dan op het potloodje).
2. Vul `clientId` en `tenantId` in met de waarden uit stap 2.4.
3. Vul bij `aanbestedingsTeams` de exacte naam in van het team met de kanalen per dossier.
4. Sla op (**Commit changes**).

### Stap 4 — Manifest aanpassen

1. Open `manifest.xml` en vervang **elke** `JOUW-HOSTING` door je HOSTING-waarde, bv. `jouwnaam.github.io/teams-archief`.
   - Uitzondering: in de regel `<AppDomain>https://JOUW-HOSTING</AppDomain>` komt enkel het DOMEIN, dus `<AppDomain>https://jouwnaam.github.io</AppDomain>`.
2. Sla op. Download het aangepaste `manifest.xml` ook naar je pc; dat heb je in de volgende stap nodig.

### Stap 5 — Knop installeren in Outlook

**Om eerst zelf te testen** (alleen voor jou, werkt meteen):
1. Open Outlook op het web (outlook.office.com) en ga naar https://aka.ms/olksideload.
2. Kies **Mijn invoegtoepassingen → Aangepaste invoegtoepassingen → Toevoegen uit bestand** en kies `manifest.xml`.
3. De knop verschijnt in Outlook op het web, de nieuwe Outlook en de klassieke Outlook (daar soms pas na een herstart).

**Voor alle collega's**:
1. Ga naar https://admin.microsoft.com → **Instellingen → Geïntegreerde apps → Aangepaste apps uploaden**.
2. Kies het type **Office-invoegtoepassing**, upload `manifest.xml` en wijs de gebruikers of groepen toe.
3. Het kan enkele uren (tot 24 uur) duren voor de knop bij iedereen verschijnt.

---

## Gebruik

1. Selecteer een mail en klik in het lint op **Naar Teams**. Bij nieuwe Outlook staat de knop soms onder **…** of **Apps**.
2. Controleer de bestemming (team + kanaal). Die wordt voorgesteld op basis van het projectnummer.
3. Per item:
   - vinkje aan/uit: opslaan of niet (afbeeldingen uit handtekeningen worden weggelaten; "toch tonen" haalt ze terug);
   - bestandsnaam aanpassen;
   - documenttypes: klik op × om te verwijderen, typ of kies in het veld om toe te voegen (ook nieuwe types die niet in de lijst staan);
   - **Metadata van mail overnemen**: kopieert projectnummer, onderaannemer en types van de mail (zonder "briefwisseling").
4. Klik op **Opslaan in Teams**. Je krijgt een lijst met links naar de opgeslagen bestanden.

Tip: met het speldje bovenaan het paneel zet je het vast. Dan analyseert het paneel automatisch elke mail die je aanklikt.

De mail zelf wordt opgeslagen als `.eml`-bestand. Dat opent gewoon in Outlook, met de bijlagen erin.

---

## Herkenning bijsturen (`config.json`)

- **`categorieen`**: per documenttype de trefwoorden.
  - `"plan"` = exact het woord *plan* (dus **niet** "planning").
  - `"offerte*"` = alles wat met *offerte* begint (offertes, offertevraag …).
  - Hoofdletters en accenten maken niet uit. Underscores en streepjes in bestandsnamen tellen als spaties.
- **`drempel`**: hoe zeker de herkenning moet zijn (standaard 3).
  - Een treffer in de bestandsnaam of het onderwerp telt 3.
  - Een treffer in de hoofding van een document telt 2.
  - Elke treffer verder in de tekst telt 1 (maximum 3).
- **`planExtensies`**: bestanden met deze extensie zijn altijd een plan (dwg, dxf, ifc …). Ook een PDF groter dan A3 telt als plan.
- **`onderaannemerVariant`**: als er een onderaannemer herkend is, wordt "vorderingsstaat" automatisch "vorderingsstaat OA".
- **`onderaannemers`**: lijst met
  - `naam`: zoals het in de metadata moet komen;
  - `aliassen`: andere schrijfwijzen;
  - `domeinen`: het mailadres-domein, bv. `peeters-dak.be`.
- **`projectnummerPatroon`**: het formaat van het projectnummer. Het standaardpatroon herkent `JU26-21` (2 letters, 2 cijfers, streepje, 2 of 3 cijfers).
- **`submappen`**: de lijst "documenttype → submap". Het paneel vult de submap hiermee automatisch in:
  ```json
  "submappen": {
    "briefwisseling":     "Briefwisseling",
    "werfverslag":        "Werfverslag",
    "vorderingsstaat OA": "Vorderingsstaat OA",
    "offerte":            "Offerte"
  }
  ```
  - **De volgorde is de voorrang.** Heeft een bestand meerdere types, dan telt het type dat het hoogst in de lijst staat. Omdat `briefwisseling` bovenaan staat, gaat een mail met de types "briefwisseling + offerte" naar **Briefwisseling**, en de offerte-bijlage (type "offerte") naar **Offerte**.
  - Een type dat niet in de lijst staat, krijgt geen submap: dat bestand komt rechtstreeks in de kanaalmap.
  - Een map in een map kan met een schuine streep: `"factuur": "Financieel/Facturen"`.
  - Ontbrekende mappen worden bij het opslaan aangemaakt.
  - In het paneel kun je een andere bestaande of nieuwe map kiezen. Wat je zelf kiest, blijft staan, ook als je daarna types wijzigt.
  - Een nieuw documenttype toevoegen (zoals `werfverslag`): zet het in `categorieen` met zijn trefwoorden **en** in `submappen` met zijn map.

Na een wijziging: opslaan op GitHub, een minuut wachten en het paneel opnieuw openen.

---

## Goed om te weten

- **Kolommen aanmaken** in een nieuw team mag enkel een **eigenaar** van dat team. De eerste keer opslaan in een nieuw projectteam moet dus door een eigenaar gebeuren (of door jou als beheerder). Daarna kan elk teamlid opslaan.
- Komen de kolommen niet vanzelf in beeld in het tabblad Bestanden? Klik daar dan op **+ Kolom toevoegen → Kolommen weergeven of verbergen**.
- **Gescande PDF's** (een foto zonder tekstlaag) worden enkel op bestandsnaam herkend. Daarvoor is tekstherkenning (OCR) nodig, een mogelijke uitbreiding.
- **Gedeelde mailboxen** worden in deze versie niet ondersteund, enkel je eigen mailbox.
- Bestaat er al een bestand met dezelfde naam, dan wordt het nieuwe bestand automatisch hernoemd (bv. `offerte 1.pdf`). Er wordt nooit iets overschreven.

## Zoeken in het archief

De zoekpagina doorzoekt de bestanden in je teams op de metadata: zoekterm, projectnummer, documenttype, submap, onderaannemer, team en datum.
Ze werkt op drie plaatsen, telkens met dezelfde pagina:

| Waar | Hoe |
|---|---|
| **Outlook** | Knop **🔍 Zoeken in archief** bovenaan het paneel. Het projectnummer van de geselecteerde mail wordt meteen ingevuld. |
| **Teams** | App **Archief zoeken** in de linkerbalk, of als tabblad in een kanaal (dan staat het filter standaard op dat team). |
| **Bureaublad / Verkenner** | Snelkoppeling `Zoeken in Teams-archief.url`. Die opent de pagina in je browser. |

**Waarom geen zoekknop ín Verkenner zelf?** Verkenner kan de SharePoint-kolommen (Documenttype, Projectnummer …) niet lezen, ook niet in gesynchroniseerde Teams-mappen. Het zoekvak van Verkenner vindt dus enkel bestandsnamen. Daarom opent de snelkoppeling de zoekpagina. Vanuit de resultaten open je het bestand, of de map in SharePoint.

### Installatie zoekpagina (eenmalig, ±10 minuten)

1. **Bestanden online zetten**: upload naar GitHub, in de map `outlook-addin`, de nieuwe bestanden `zoeken.html`, `zoeken.css` en `js/zoeken.js`, en de gewijzigde bestanden `js/app.js`, `js/graph.js`, `js/classify.js`, `taskpane.html`, `taskpane.css` en `config.json`.
2. **Omleidings-URI toevoegen** in de app-registratie (Entra → App-registraties → *Archiveren naar Teams* → **Verificatie**), onder **Toepassing met één pagina (SPA)**:
   `https://geertjanssen-lang.github.io/Archiveren-teams/outlook-addin/zoeken.html`
   Sla op. (De URI `brk-multihub://geertjanssen-lang.github.io` staat er al. Die zorgt ervoor dat de aanmelding ook in Teams werkt.)
3. **Test in je browser**: open het adres uit stap 2. De eerste keer meld je je aan.
4. **Teams-app installeren** met `Archief-zoeken-Teams-app.zip` (niet uitpakken):
   - Alleen voor jezelf, om te testen: in Teams **Apps → Je apps beheren → Een app uploaden → Een aangepaste app uploaden**.
   - Voor iedereen: https://admin.teams.microsoft.com → **Teams-apps → Apps beheren → Uploaden**. Zet de app eventueel vast in de linkerbalk via **Teams-apps → Installatiebeleid**.
   - Als tabblad in een kanaal: in het kanaal op **+** klikken, **Archief zoeken** kiezen en dan **Opslaan**.
5. **Snelkoppeling**: kopieer `Zoeken in Teams-archief.url` naar je bureaublad. Of open de pagina in Edge en kies **⋯ → Apps → Deze site als app installeren**. Dan krijg je een eigen icoon dat je aan de taakbalk vastmaakt.

### Gebruik

- Vul één of meer filters in en druk op **Enter** of **Zoeken**. Alle woorden van de zoekterm moeten voorkomen, in eender welke volgorde.
- Met **Alle teams** worden bij de eerste zoekopdracht alle bestanden van je teams opgehaald. Dat kan bij veel teams even duren. Daarna filtert de pagina meteen. Met **Vernieuwen** haal je de bestanden opnieuw op, bijvoorbeeld als er intussen nieuwe bestanden opgeslagen zijn.
- Vul je een projectnummer in en staat het team op "alle teams", dan doorzoekt de pagina enkel het team met dat nummer in de naam (plus het aanbestedingsteam). Dat gaat veel sneller.
- Per resultaat: **Openen** (in de browser), **Openen in Word/Excel/PowerPoint** (de app op je pc) en **Map openen** (de map in SharePoint).
- Teams zonder metadatakolommen worden ook doorzocht, maar daar vind je enkel iets op bestandsnaam en map.
- **Niet doorzocht**: privé- en gedeelde kanalen. Die hebben een eigen opslagplaats.

## Problemen

| Melding | Oplossing |
|---|---|
| "ondersteunt de aanmelding niet" | Werk Outlook bij, of gebruik de nieuwe Outlook / Outlook op het web. |
| Fout met `AADSTS50011` of "redirect URI" | De omleidings-URI's van stap 2.3 en 2.5 kloppen niet exact met je hosting. |
| Fout met `AADSTS65001` of "consent" | De beheerderstoestemming (stap 2.8) is nog niet gegeven. |
| `403` bij opslaan | Je bent geen lid van dat team, of je bent geen eigenaar bij de eerste keer (kolommen aanmaken). |
| Niets herkend | Kijk naar de regel "Herkend: …" onder elk item en voeg trefwoorden toe in `config.json`. |
| Zoekpagina: `AADSTS50011` | De omleidings-URI van de zoekpagina (Zoeken in het archief, stap 2) ontbreekt of is niet exact. |
| Zoekpagina in Teams blijft hangen op "Aanmelden…" | Kijk of `brk-multihub://geertjanssen-lang.github.io` als SPA-URI in de app-registratie staat. |
| Submap wordt niet ingevuld | Het documenttype staat niet in `submappen`, of de schrijfwijze verschilt van die in `categorieen`. |

Krijg je een andere fout? Kopieer de volledige rode melding bovenaan het paneel en bezorg ze aan Claude.
