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
   - vinkje aan/uit: opslaan of niet (afbeeldingen uit handtekeningen staan standaard uit);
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
- **`submappen`**: optioneel, om per type in een submap te zetten. Bijvoorbeeld:
  ```json
  "submappen": { "offerte": "Offertes", "plan": "Plannen", "factuur": "Facturen" }
  ```
  Ontbrekende mappen worden aangemaakt.

Na een wijziging: opslaan op GitHub, een minuut wachten en het paneel opnieuw openen.

---

## Goed om te weten

- **Kolommen aanmaken** in een nieuw team mag enkel een **eigenaar** van dat team. De eerste keer opslaan in een nieuw projectteam moet dus door een eigenaar gebeuren (of door jou als beheerder). Daarna kan elk teamlid opslaan.
- Komen de kolommen niet vanzelf in beeld in het tabblad Bestanden? Klik daar dan op **+ Kolom toevoegen → Kolommen weergeven of verbergen**.
- **Gescande PDF's** (een foto zonder tekstlaag) worden enkel op bestandsnaam herkend. Daarvoor is tekstherkenning (OCR) nodig, een mogelijke uitbreiding.
- **Gedeelde mailboxen** worden in deze versie niet ondersteund, enkel je eigen mailbox.
- Bestaat er al een bestand met dezelfde naam, dan wordt het nieuwe bestand automatisch hernoemd (bv. `offerte 1.pdf`). Er wordt nooit iets overschreven.

## Problemen

| Melding | Oplossing |
|---|---|
| "ondersteunt de aanmelding niet" | Werk Outlook bij, of gebruik de nieuwe Outlook / Outlook op het web. |
| Fout met `AADSTS50011` of "redirect URI" | De omleidings-URI's van stap 2.3 en 2.5 kloppen niet exact met je hosting. |
| Fout met `AADSTS65001` of "consent" | De beheerderstoestemming (stap 2.8) is nog niet gegeven. |
| `403` bij opslaan | Je bent geen lid van dat team, of je bent geen eigenaar bij de eerste keer (kolommen aanmaken). |
| Niets herkend | Kijk naar de regel "Herkend: …" onder elk item en voeg trefwoorden toe in `config.json`. |

Krijg je een andere fout? Kopieer de volledige rode melding bovenaan het paneel en bezorg ze aan Claude.
