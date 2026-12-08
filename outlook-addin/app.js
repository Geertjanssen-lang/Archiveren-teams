export const VERSIE = "1.9.7";

// Onderdelen laden met hetzelfde versienummer als dit bestand (geen oude kopieën uit de cache)
const V = new URL(import.meta.url).search;
const g = await import("./graph.js" + V);
const { stelMetadataVoor, stelBestemmingVoor, stelSubmapVoor, veiligeBestandsnaam, zoekProjectnummers, zonderGeschiedenis, zoekOpNaam } = await import("./classify.js" + V);
const { haalTekst, extensieVan } = await import("./extract.js" + V);

const MAX_ANALYSE = 30 * 1024 * 1024; // grotere bijlagen: enkel op naam herkennen
const $ = (id) => document.getElementById(id);

let config;
let teams = [];
let bekendeCodes = [];
const kanaalCache = new Map();
let huidig = null; // { restId, mail, items: [...] }
let laadTeller = 0;

function status(tekst, fout = false) {
  $("status").textContent = tekst;
  $("status").classList.toggle("fout", fout);
}

// Sleepvenster (drop.html, buiten Outlook) of paneel in Outlook?
const SLEEPMODUS = document.documentElement.dataset.modus === "sleep";
if (SLEEPMODUS) start().catch(toonFout);
else Office.onReady(() => start().catch(toonFout));

// Het Windows-venster rond drop.html laten weten hoe groot het moet zijn
function meldGrootte(grootte) {
  // Klein venster: enkel de sleepzone, zonder titel en statusregel
  document.documentElement.classList.toggle("compact", grootte === "klein");
  try { window.chrome?.webview?.postMessage("grootte:" + grootte); } catch {}
}

// Opmaak van het compacte sleepvenster (hier, zodat taskpane.css niet mee moet veranderen)
if (document.documentElement.dataset.modus === "sleep") {
  document.head.insertAdjacentHTML("beforeend", `<style>
    html.compact, html.compact body { height: 100%; overflow: hidden; }
    html.compact header { display: none; }
    html.compact main { padding: 4px; height: 100%; }
    html.compact .sleepzone { height: 100%; margin: 0; padding: 6px 10px; gap: 8px; justify-content: center;
      flex-wrap: nowrap; position: relative; overflow: hidden; }
    html.compact .sleeppijl { font-size: 22px; }
    html.compact .sleeptekst b { font-size: 13px; white-space: nowrap; }
    html.compact .sleeptekst .reden { white-space: nowrap; }
    html.compact .sleepzone .kies { display: inline; margin: 0; }
    html.compact .sleepzone .laatste { position: absolute; left: 8px; right: 8px; bottom: 2px; font-size: 10px;
      white-space: nowrap; overflow: hidden; text-overflow: ellipsis; text-align: center; }
    html.compact body.sleept main { outline: none; background: none; }
    html.compact body.sleept::after { content: none; }
  </style>`);
}

function toonFout(e) {
  console.error(e);
  document.documentElement.classList.remove("compact"); // foutmelding moet zichtbaar zijn
  status("Fout: " + (e.message || e), true);
}

// De server kan nog een oudere taskpane.html leveren dan deze app.js.
// Ontbrekende schermonderdelen worden daarom hier aangemaakt, zodat elke combinatie werkt.
function vulSchermAan() {
  const bestemming = $("team")?.closest("section");
  if (bestemming && !$("modusOd")) {
    bestemming.querySelector(".schakelaar")?.remove();
    $("spKeuze")?.remove();
    let teamsKeuze = $("teamsKeuze");
    if (!teamsKeuze) {
      teamsKeuze = document.createElement("div");
      teamsKeuze.id = "teamsKeuze";
      $("team").closest("label").before(teamsKeuze);
      teamsKeuze.append($("team").closest("label"), $("kanaal").closest("label"));
    }
    teamsKeuze.insertAdjacentHTML("beforebegin",
      `<div class="schakelaar" role="tablist" aria-label="Soort bestemming">
         <button type="button" id="modusTeams" role="tab" class="actief">Teams</button>
         <button type="button" id="modusOd" role="tab">OneDrive</button>
       </div>`);
    teamsKeuze.insertAdjacentHTML("afterend",
      `<div id="odKeuze" hidden><label>Map in je OneDrive
         <select id="odMap"><option value="">Mappen laden…</option></select></label></div>`);
  }
  if (!$("klaar")) {
    $("inhoud").insertAdjacentHTML("afterbegin",
      `<section id="klaar" class="klaar" hidden><div class="vinkje">✓</div><h2 id="klaarTitel">Opgeslagen</h2>
       <div id="klaarBestemming" class="reden"></div><div id="klaarLijst"></div>
       <p class="reden">Selecteer een andere mail om verder te archiveren.</p></section>`);
  }
  if (!$("formulier")) {
    const f = document.createElement("div");
    f.id = "formulier";
    [...$("inhoud").children].filter((c) => c.id !== "klaar").forEach((c) => f.appendChild(c));
    $("inhoud").appendChild(f);
  }
}

async function start() {
  vulSchermAan();
  document.querySelector("h1").insertAdjacentHTML("beforeend", ` <span class="versie">v${VERSIE}</span>`);
  status("Configuratie laden…");
  config = await (await fetch("config.json", { cache: "no-store" })).json();

  if (SLEEPMODUS) {
    status("Aanmelden…");
    await g.initAuth(config.clientId, config.tenantId, undefined, { inOutlook: false });
  } else {
    if (!Office.context.requirements.isSetSupported("NestedAppAuth", "1.1")) {
      throw new Error("Deze Outlook-versie ondersteunt de aanmelding niet. Werk Outlook bij of gebruik de nieuwe Outlook / Outlook op het web.");
    }
    await g.initAuth(config.clientId, config.tenantId, Office.context.mailbox.userProfile.emailAddress);
  }

  status("Teams ophalen…");
  teams = (await g.mijnTeams()).sort((a, b) => a.displayName.localeCompare(b.displayName, "nl"));
  const aanbesteding = (config.aanbestedingsTeams || []).map((n) => n.toLowerCase());
  await Promise.all(
    teams
      .filter((t) => aanbesteding.includes(t.displayName.toLowerCase()))
      .map(async (t) => { t.kanalen = await laadKanalen(t.id); })
  );

  $("team").innerHTML = `<option value="">— kies een team —</option>` +
    teams.map((t) => `<option value="${t.id}">${esc(t.displayName)}</option>`).join("");

  // Projectnummers die bij een bestaand team of aanbestedingskanaal horen
  bekendeCodes = [...new Set(teams.flatMap((t) => [
    ...zoekProjectnummers(t.displayName, config),
    ...(t.kanalen || []).flatMap((k) => zoekProjectnummers(k.displayName, config)),
  ]))];
  $("team").addEventListener("change", () => kiesTeam($("team").value, null).catch(toonFout));
  $("kanaal").addEventListener("change", () => laadMappen().catch(toonFout));
  $("modusTeams").addEventListener("click", () => zetModus("teams").catch(toonFout));
  $("modusOd").addEventListener("click", () => zetModus("onedrive").catch(toonFout));
  $("odMap").addEventListener("change", () => laadMappen().catch(toonFout));
  let vorigeModus = "teams";
  try { vorigeModus = localStorage.getItem("teamsArchief.modus") || "teams"; } catch {}
  if (vorigeModus === "onedrive") await zetModus("onedrive", { bewaar: false });
  $("opslaan").addEventListener("click", () => opslaan().catch(toonFout));

  $("lijstCategorieen").innerHTML = Object.keys(config.categorieen).map((c) => `<option value="${esc(c)}">`).join("");
  $("lijstOnderaannemers").innerHTML = (config.onderaannemers || []).map((o) => `<option value="${esc(o.naam)}">`).join("");

  if (SLEEPMODUS) {
    richtSleepvensterIn();
    $("inhoud").hidden = false;
    toonSleepzone();
    return;
  }

  // Zoeken in het archief: opent de zoekpagina in een browservenster, met het projectnummer van de mail
  $("zoeken")?.addEventListener("click", () => {
    const project = huidig?.items?.[0]?.el.querySelector(".projectnummer").value.trim() || "";
    const url = new URL("zoeken.html", location.href).href.split("?")[0] + (project ? "?project=" + encodeURIComponent(project) : "");
    try { Office.context.ui.openBrowserWindow(url); } catch { window.open(url, "_blank"); }
  });

  // Bij een vastgezet paneel: nieuwe mail geselecteerd → opnieuw analyseren
  // Beide gebeurtenissen kunnen tegelijk komen: even wachten en dan één keer laden
  let wachter;
  const herlaad = () => { clearTimeout(wachter); wachter = setTimeout(() => laadMail().catch(toonFout), 400); };
  Office.context.mailbox.addHandlerAsync(Office.EventType.ItemChanged, herlaad);
  // Meerdere mails geselecteerd (Ctrl+klik) → opnieuw analyseren
  if (Office.EventType.SelectedItemsChanged) {
    Office.context.mailbox.addHandlerAsync(Office.EventType.SelectedItemsChanged, herlaad);
  }

  $("inhoud").hidden = false;
  await laadMail();
}

async function laadKanalen(teamId) {
  if (!kanaalCache.has(teamId)) {
    const k = (await g.kanalen(teamId)).sort((a, b) =>
      a.displayName === "General" ? -1 : b.displayName === "General" ? 1 : a.displayName.localeCompare(b.displayName, "nl"));
    kanaalCache.set(teamId, k);
  }
  return kanaalCache.get(teamId);
}

async function kiesTeam(teamId, kanaalId) {
  $("team").value = teamId || "";
  if (!teamId) { $("kanaal").innerHTML = ""; return; }
  const k = await laadKanalen(teamId);
  $("kanaal").innerHTML = k
    .map((c) => `<option value="${c.id}">${c.displayName === "General" ? "Algemeen" : esc(c.displayName)}</option>`)
    .join("");
  if (kanaalId && k.some((c) => c.id === kanaalId)) $("kanaal").value = kanaalId;
  await laadMappen();
}

// ---------- Submappen van het gekozen kanaal ----------

const NIEUW = "__nieuw__";
const DIEPTE_SUBMAPPEN = 8; // tot op welk niveau submappen getoond worden (praktisch: tot op het laagste niveau)
const kanaalMapCache = new Map();
let mappen = [];
let mappenTeller = 0;

async function kanaalMapVan(teamId, kanaalId) {
  const sleutel = teamId + "|" + kanaalId;
  if (!kanaalMapCache.has(sleutel)) {
    try {
      kanaalMapCache.set(sleutel, await g.kanaalMap(teamId, kanaalId));
    } catch (e) {
      // Nieuw team: Teams koppelt de kanaalmap pas als iemand het tabblad "Bestanden" opent.
      // Dan zelf de map met de naam van het kanaal zoeken (of aanmaken) in de documentbibliotheek van het team.
      if (e.status !== 404 && !/site isn't available|not available/i.test(e.message || "")) throw e;
      const kanaal = (await laadKanalen(teamId)).find((k) => k.id === kanaalId);
      if (!kanaal || (kanaal.membershipType && kanaal.membershipType !== "standard")) {
        throw new Error("De bestandsopslag van dit kanaal bestaat nog niet. Open in Teams één keer het tabblad " +
          "'Bestanden' van dit kanaal, wacht een minuut en klik dan opnieuw op Opslaan.");
      }
      console.warn("Kanaalmap nog niet gekoppeld in Teams; map zoeken/aanmaken in de documentbibliotheek", e);
      kanaalMapCache.set(sleutel, await g.kanaalMapViaBibliotheek(teamId, kanaal.displayName));
    }
  }
  return kanaalMapCache.get(sleutel);
}

// ---------- Bestemming: Teams-kanaal of map in eigen OneDrive ----------

let modus = "teams";
let oneDrive = null;   // {driveId, itemId}
let odMappen = null;   // mappen bovenaan in OneDrive: [{id, name}]

function keuzeCompleet() {
  return modus === "teams" ? !!($("team").value && $("kanaal").value) : !!oneDrive;
}

async function bestemmingsMap() {
  if (modus === "teams") return kanaalMapVan($("team").value, $("kanaal").value);
  const v = $("odMap").value;
  if (!v) return { driveId: oneDrive.driveId, itemId: oneDrive.itemId };
  const [driveId, itemId] = v.split("|");
  return { driveId, itemId };
}

function bestemmingsLabel() {
  const tekst = (id) => $(id).selectedOptions[0]?.textContent || "";
  return modus === "teams" ? `${tekst("team")} › ${tekst("kanaal")}` : `OneDrive › ${tekst("odMap")}`;
}

async function zetModus(nieuw, { bewaar = true } = {}) {
  const reden = $("bestemmingReden");
  if (modus === "teams" && nieuw === "onedrive") { reden.dataset.teams = reden.textContent; reden.textContent = ""; }
  if (modus === "onedrive" && nieuw === "teams") reden.textContent = reden.dataset.teams || "";
  modus = nieuw;
  $("modusTeams").classList.toggle("actief", modus === "teams");
  $("modusOd").classList.toggle("actief", modus === "onedrive");
  $("teamsKeuze").hidden = modus !== "teams";
  $("odKeuze").hidden = modus !== "onedrive";
  if (bewaar) try { localStorage.setItem("teamsArchief.modus", modus); } catch {}
  if (modus === "onedrive") {
    if (!oneDrive) await laadOneDrive();
    await stelOdMapVoor();
  }
  await laadMappen();
}

async function laadOneDrive() {
  $("odMap").innerHTML = `<option value="">Mappen laden…</option>`;
  oneDrive = await g.mijnOneDrive();
  odMappen = await g.oneDriveMappen(oneDrive.driveId, oneDrive.itemId, oneDrive.webUrl);
  const groep = (soort, titel) => {
    const m = odMappen.filter((x) => x.soort === soort);
    if (!m.length) return "";
    return `<optgroup label="${titel}">` + m.map((x) =>
      `<option value="${esc(x.waarde)}">${esc(x.name)}${x.door ? " — " + esc(x.door) : ""}</option>`).join("") + `</optgroup>`;
  };
  $("odMap").innerHTML = `<option value="">(bovenaan in mijn OneDrive)</option>` +
    groep("eigen", "Mijn mappen") + groep("gedeeld", "Gedeelde mappen (snelkoppeling)") + groep("metmij", "Gedeeld met mij");
  let vorig = null;
  try { vorig = localStorage.getItem("teamsArchief.vorigeOd"); } catch {}
  if (vorig && odMappen.some((m) => m.waarde === vorig)) $("odMap").value = vorig;
}

// Map in OneDrive voorstellen op naam (bv. map "Kortenaken" bij een mail over Kortenaken)
async function stelOdMapVoor() {
  const eerste = huidig?.eerste;
  if (!eerste || !odMappen) return;
  const odBest = zoekOpNaam(odMappen.map((m) => ({ id: m.waarde, displayName: m.name })), [
    [eerste.mail.subject, ...eerste.geanalyseerd.map((b) => b.naam)],
    [zonderGeschiedenis(eerste.mail.body?.content || "")],
  ], config);
  if (odBest) {
    $("odMap").value = odBest.teamId;
    $("bestemmingReden").textContent = "OneDrive-map voorgesteld: " + odBest.reden;
  } else {
    $("bestemmingReden").textContent = $("odMap").value ? "OneDrive: laatst gebruikte map." : "Kies een map in je OneDrive.";
  }
}

function bewaarVorigeOd() {
  try { localStorage.setItem("teamsArchief.vorigeOd", $("odMap").value); } catch {}
}

async function laadMappen() {
  const mijn = ++mappenTeller;
  const items = huidig?.items || [];
  // Huidige keuze bewaren; automatische voorstellen opnieuw berekenen (hangen af van Teams/OneDrive)
  const keuzes = new Map(items.map((it) => {
    const auto = it.werkMapVoorstelBij?.({ tekenen: false });
    return [it, auto ?? leesSubmap(it.el)];
  }));
  mappen = [];
  if (keuzeCompleet()) {
    zetMapLaden(true);
    try {
      const map = await bestemmingsMap();
      const paden = await g.submappen(map.driveId, map.itemId, DIEPTE_SUBMAPPEN);
      if (mijn !== mappenTeller) return; // intussen ander kanaal gekozen
      mappen = paden;
    } catch (e) {
      console.warn("Submappen ophalen mislukt", e);
    }
  }
  if (mijn !== mappenTeller) return;
  for (const it of items) vulSubmapKeuze(it.el, keuzes.get(it));
}

function zetMapLaden(bezig) {
  for (const it of huidig?.items || []) {
    const sel = it.el.querySelector(".submapKeuze");
    if (bezig) sel.innerHTML = `<option value="">Mappen laden…</option>`;
  }
}

function vulSubmapKeuze(el, gewenst) {
  const sel = el.querySelector(".submapKeuze");
  const invoer = el.querySelector(".nieuweMap");
  const waarde = (gewenst || "").trim().replace(/^\/+|\/+$/g, "");
  sel.innerHTML =
    `<option value="">(rechtstreeks in kanaalmap)</option>` +
    mappen.map((p) => {
      // Inspringen per niveau, zodat de mapstructuur zichtbaar blijft
      const delen = p.split("/");
      const label = delen.length > 1 ? "   ".repeat(delen.length - 1) + "└ " + delen[delen.length - 1] : p;
      return `<option value="${esc(p)}" title="${esc(p)}">${esc(label)}</option>`;
    }).join("") +
    `<option value="${NIEUW}">+ Nieuwe map…</option>`;
  const bestaand = mappen.find((p) => p.toLowerCase() === waarde.toLowerCase());
  if (!waarde) { sel.value = ""; invoer.hidden = true; }
  else if (bestaand) { sel.value = bestaand; invoer.hidden = true; }
  else { sel.value = NIEUW; invoer.hidden = false; invoer.value = waarde; }
}

function leesSubmap(el) {
  const sel = el.querySelector(".submapKeuze");
  if (sel.value === NIEUW) return el.querySelector(".nieuweMap").value.trim();
  if (sel.options.length <= 1 && sel.dataset.voorstel) return sel.dataset.voorstel; // nog niet geladen
  return sel.value;
}

// ---------- Mail(s) analyseren ----------

const MAX_MAILS = 10;

// Welke mails zijn geselecteerd? Meerdere (Ctrl+klik) als Outlook dat ondersteunt, anders de ene open mail.
async function geselecteerdeMails() {
  const mb = Office.context.mailbox;
  if (Office.context.requirements.isSetSupported("Mailbox", "1.13") && mb.getSelectedItemsAsync) {
    // Vereist de toestemming "ReadWriteMailbox" in de manifest; ontbreekt die (of nog niet doorgekomen),
    // dan gewoon verder met de ene geopende mail.
    let lijst = null;
    try {
      lijst = await new Promise((ok) => mb.getSelectedItemsAsync((r) => ok(r.status === "succeeded" ? r.value : null)));
    } catch (e) {
      console.warn("Meervoudige selectie niet beschikbaar:", e.message);
    }
    if (lijst && lijst.length) {
      return lijst
        .filter((i) => !i.itemType || i.itemType === "message" || i.itemType === Office.MailboxEnums.ItemType.Message)
        .map((i) => i.itemId);
    }
  }
  return mb.item ? [mb.item.itemId] : [];
}

async function analyseerMail(ewsId) {
  return analyseerMailRest(Office.context.mailbox.convertToRestId(ewsId, Office.MailboxEnums.RestVersion.v2_0));
}

// Ook gebruikt door het sleepvenster (mail uit de nieuwe Outlook gesleept)
async function analyseerMailRest(restId) {
  const { mail, bijlagen } = await g.haalMail(restId);
  const bruikbaar = bijlagen.filter((b) => b["@odata.type"] !== "#microsoft.graph.referenceAttachment");
  const geanalyseerd = await Promise.all(bruikbaar.map(async (b) => {
    const isItem = b["@odata.type"] === "#microsoft.graph.itemAttachment";
    const naam = isItem && !/\.(eml|msg)$/i.test(b.name) ? b.name + ".eml" : b.name;
    const res = { id: b.id, naam, extensie: extensieVan(naam), grootte: b.size, isInline: b.isInline, contentType: b.contentType, inhoud: "", grootFormaat: false, buffer: null };
    if (b.size <= MAX_ANALYSE && !isItem) {
      try {
        res.buffer = await g.haalBijlage(restId, b.id);
        Object.assign(res, await haalTekst(naam, res.buffer));
      } catch (e) { console.warn("Bijlage niet geanalyseerd", naam, e); }
    }
    return res;
  }));
  const afzenderEmail = mail.from?.emailAddress?.address || "";
  const voorstel = stelMetadataVoor(
    { onderwerp: mail.subject, inhoud: mail.body?.content || "", afzenderEmail },
    geanalyseerd, config, bekendeCodes
  );
  const bestemming = stelBestemmingVoor(voorstel.mail.projectnummer, teams, [
    [mail.subject, ...geanalyseerd.map((b) => b.naam)],
    [zonderGeschiedenis(mail.body?.content || "")],
  ], config);
  return { restId, mail, geanalyseerd, voorstel, bestemming, afzenderEmail };
}

async function laadMail(gegevenRestIds = null) {
  const mijnLading = ++laadTeller;
  toonFormulier();
  if (SLEEPMODUS) { clearTimeout(klaarTimer); $("sleepzone").hidden = true; meldGrootte("groot"); }
  $("resultaat").innerHTML = "";
  $("items").innerHTML = "";
  huidig = null;

  let ids = gegevenRestIds || await geselecteerdeMails();
  if (!ids.length) { status("Selecteer een e-mail."); return; }
  const teVeel = ids.length > MAX_MAILS;
  ids = ids.slice(0, MAX_MAILS);

  status(ids.length > 1 ? `${ids.length} e-mails lezen en analyseren…` : "E-mail lezen en bijlagen analyseren…");
  const analyses = [];
  for (const [n, id] of ids.entries()) {
    if (ids.length > 1) status(`E-mail ${n + 1}/${ids.length} analyseren…`);
    analyses.push(gegevenRestIds ? await analyseerMailRest(id) : await analyseerMail(id));
    if (mijnLading !== laadTeller) return; // intussen andere selectie
  }

  huidig = { items: [], groepen: [] };
  for (const [n, a] of analyses.entries()) toonMailGroep(a, n, analyses.length);

  // Bestemming: het voorstel dat het vaakst voorkomt (bij één mail: dat van die mail)
  const tel = new Map();
  for (const a of analyses) {
    if (!a.bestemming) continue;
    const k = a.bestemming.teamId + "|" + (a.bestemming.kanaalId || "");
    tel.set(k, { b: a.bestemming, n: (tel.get(k)?.n || 0) + 1 });
  }
  const best = [...tel.values()].sort((x, y) => y.n - x.n)[0]?.b;
  const eerste = analyses[0];

  await pasBestemmingToe(best, eerste.voorstel.mail.projectnummer,
    tel.size > 1 ? " · let op: niet alle mails wijzen naar hetzelfde team" : "");
  huidig.eerste = eerste;
  if (modus === "onedrive") await stelOdMapVoor();
  const oa = analyses.length === 1 && eerste.voorstel.mail.onderaannemerReden
    ? ` · onderaannemer herkend (${eerste.voorstel.mail.onderaannemerReden})` : "";
  const meer = teVeel ? ` · enkel de eerste ${MAX_MAILS} geselecteerde mails worden getoond` : "";
  status((analyses.length > 1 ? `${analyses.length} e-mails klaar om op te slaan.` : "Klaar om op te slaan.") +
    " Controleer de voorstellen." + oa + meer, teVeel);
}

async function pasBestemmingToe(best, projectnummer, extra = "") {
  if (best) {
    await kiesTeam(best.teamId, best.kanaalId);
    $("bestemmingReden").textContent = "Voorgesteld: " + best.reden + extra;
    // Team op naam gevonden maar geen projectnummer: nummer uit team-/kanaalnaam overnemen
    const team = teams.find((t) => t.id === best.teamId);
    const kanaal = (team?.kanalen || []).find((k) => k.id === best.kanaalId);
    const code = zoekProjectnummers(kanaal?.displayName || team?.displayName || "", config)[0];
    if (code) {
      for (const it of huidig.items) {
        const veld = it.el.querySelector(".projectnummer");
        if (!veld.value) veld.value = code;
      }
    }
  } else {
    await kiesTeam("", null);
    $("bestemmingReden").textContent = projectnummer
      ? `Geen team gevonden voor ${projectnummer} — kies zelf.`
      : "Geen projectnummer van een bestaand team gevonden — kies zelf.";
  }
}

// ---------- Sleepvenster: bestanden in plaats van een mail ----------

let klaarTimer;

function richtSleepvensterIn() {
  // Overal in het venster mag je loslaten
  let teller = 0;
  document.addEventListener("dragenter", (e) => { e.preventDefault(); teller++; document.body.classList.add("sleept"); });
  document.addEventListener("dragleave", () => { if (--teller <= 0) { teller = 0; document.body.classList.remove("sleept"); } });
  // Outlook laat een mail vaak enkel "verplaatsen" toe (effectAllowed = "move"). Vraagt het venster dan
  // "kopiëren", dan weigert Windows het loslaten (verbodsteken). Daarom het effect kiezen dat de bron toelaat.
  // Er wordt niets verplaatst of verwijderd in Outlook: het venster leest enkel de gegevens.
  document.addEventListener("dragover", (e) => { e.preventDefault(); e.dataTransfer.dropEffect = sleepEffect(e.dataTransfer); });
  document.addEventListener("drop", (e) => {
    e.preventDefault();
    teller = 0;
    document.body.classList.remove("sleept");
    const bestanden = [...(e.dataTransfer?.files || [])];
    if (!bestanden.length) {
      // Nieuwe Outlook / Outlook op het web: geen bestand, wel de ID's van de mail of bijlage
      const outlook = leesOutlookSleep(e.dataTransfer);
      if (outlook) { verwerkOutlookSleep(outlook).catch(toonFout); return; }
      const soorten = [...(e.dataTransfer?.types || [])].join(", ") || "geen";
      status(`Dit kon niet gelezen worden. Sleep een bestand, een mail of een bijlage uit Outlook. (ontvangen: ${soorten})`, true);
      return;
    }
    laadBestanden(bestanden).catch(toonFout);
  });
  $("kiesBestanden").addEventListener("change", (e) => {
    const bestanden = [...e.target.files];
    e.target.value = "";
    if (bestanden.length) laadBestanden(bestanden).catch(toonFout);
  });
  $("annuleren").hidden = false;
  $("annuleren").addEventListener("click", () => toonSleepzone());
}

// Wat de nieuwe Outlook meegeeft bij slepen:
//  - mail(s):  type "maillistrow" met itemIds
//  - bijlage:  type "attachment" met attachmentItemId en de ID van de mail (sourceItemIds)
// Die ID's zijn Exchange-ID's; Microsoft Graph aanvaardt ze na omzetting naar "URL-veilige" tekens.
function sleepEffect(dt) {
  const toegelaten = (dt?.effectAllowed || "all").toLowerCase();
  if (toegelaten === "all" || toegelaten === "uninitialized" || toegelaten.includes("copy")) return "copy";
  if (toegelaten.includes("link")) return "link";
  if (toegelaten.includes("move")) return "move";
  return "copy";
}

// Leest alle meegegeven gegevens (niet enkel de gekende namen), zodat het blijft werken als Outlook
// de naam van een gegevenstype wijzigt (bv. bij slepen vanuit het leesvenster of een geopende mail).
function leesOutlookSleep(dt) {
  if (!dt) return null;
  const pakketten = [];
  for (const t of dt.types || []) {
    if (t === "Files") continue;
    let v = "";
    try { v = dt.getData(t); } catch { v = ""; }
    if (!v || !/^\s*[\[{]/.test(v)) continue;
    try { pakketten.push({ type: t, data: JSON.parse(v) }); } catch { /* geen JSON */ }
  }
  const postbusVan = (d) => d?.mailboxInfos?.[0]?.mailboxSmtpAddress || d?.mailboxInfo?.mailboxSmtpAddress || "";

  // Eerst bijlagen (een bijlage-pakket bevat ook de ID van de mail, dus die volgorde is belangrijk)
  for (const { data } of pakketten) {
    const d = Array.isArray(data) ? data[0] : data;
    const bestanden = d?.attachmentFiles || (d?.attachmentItemId ? [d] : null);
    if (bestanden?.length) {
      return { soort: "bijlage", bestanden, mailIds: d.sourceItemIds || (d.sourceItemId ? [d.sourceItemId] : []), postbus: postbusVan(d) };
    }
  }
  for (const { data } of pakketten) {
    const d = Array.isArray(data) ? data[0] : data;
    const ids = (d?.latestItemIds?.length ? d.latestItemIds : d?.itemIds) || (d?.itemId ? [d.itemId] : null);
    if (ids?.length) return { soort: "mail", ids, postbus: postbusVan(d) };
  }
  return null;
}

const naarRestId = (id) => (id || "").replace(/\//g, "-").replace(/\+/g, "_");

async function verwerkOutlookSleep(o) {
  // Aanmeldnaam en e-mailadres kunnen verschillen (alias); enkel bij een fout melden dat het om een andere postbus gaat
  const ik = (g.aangemeldAls?.() || "").toLowerCase();
  const anderePostbus = o.postbus && ik && o.postbus.toLowerCase() !== ik;
  try {
    return await verwerkOutlookSleepIntern(o);
  } catch (e) {
    if (anderePostbus) {
      throw new Error(`Kon dit niet ophalen uit de postbus ${o.postbus}. Gedeelde postbussen worden (nog) niet ondersteund. (${e.message || e})`);
    }
    throw e;
  }
}

async function verwerkOutlookSleepIntern(o) {
  if (o.soort === "bijlage") {
    if (!o.mailIds.length) throw new Error("De mail van deze bijlage werd niet gevonden. Sleep de mail zelf in het venster.");
    const mailId = naarRestId(o.mailIds[0]);
    const bestanden = [];
    for (const [n, b] of o.bestanden.entries()) {
      status(`Bijlage ${n + 1}/${o.bestanden.length} ophalen uit Outlook…`);
      const buf = await g.haalBijlage(mailId, naarRestId(b.attachmentItemId));
      let naam = b.name || "bijlage";
      if (/rfc822/i.test(b.ContentType || "") && !/\.(eml|msg)$/i.test(naam)) naam += ".eml";
      bestanden.push(new File([buf], naam, { type: b.ContentType || "" }));
    }
    return laadBestanden(bestanden);
  }
  if (!o.ids.length) throw new Error("Geen mail gevonden in wat je sleepte.");
  return laadMail(o.ids.slice(0, MAX_MAILS).map(naarRestId));
}

function toonSleepzone(laatste = "") {
  clearTimeout(klaarTimer);
  laadTeller++;
  huidig = null;
  $("items").innerHTML = "";
  $("resultaat").innerHTML = "";
  $("formulier").hidden = true;
  $("klaar").hidden = true;
  $("sleepzone").hidden = false;
  if (laatste) $("laatste").textContent = laatste;
  status(laatste ? "Klaar voor de volgende bestanden." : "Sleep bestanden in dit venster.");
  meldGrootte("klein");
}

async function laadBestanden(lijst) {
  clearTimeout(klaarTimer);
  const mijnLading = ++laadTeller;
  const nieuw = !huidig || !$("klaar").hidden || !$("sleepzone").hidden;
  if (nieuw) {
    huidig = { items: [], groepen: [{ restId: null, mailItem: null, bijlagen: [] }], eerste: null };
    $("items").innerHTML = "";
    $("resultaat").innerHTML = "";
  }
  $("sleepzone").hidden = true;
  $("klaar").hidden = true;
  $("formulier").hidden = false;
  meldGrootte("groot");

  const geanalyseerd = [];
  for (const [n, f] of lijst.entries()) {
    status(`Bestand ${n + 1}/${lijst.length} lezen en analyseren…`);
    const buffer = await f.arrayBuffer();
    const res = { naam: f.name, extensie: extensieVan(f.name), grootte: f.size, inhoud: "", grootFormaat: false, buffer };
    if (f.size <= MAX_ANALYSE) Object.assign(res, await haalTekst(f.name, buffer));
    res.buffer = buffer;
    geanalyseerd.push(res);
    if (mijnLading !== laadTeller) return;
  }

  const voorstel = stelMetadataVoor({ onderwerp: "", inhoud: "", afzenderEmail: "" }, geanalyseerd, config, bekendeCodes);
  const groep = huidig.groepen[0];
  geanalyseerd.forEach((b, i) => {
    const it = maakItem({
      soort: "bestand", bron: b, groep, naam: veiligeBestandsnaam(b.naam), aan: true,
      voorstel: voorstel.bijlagen[i], gemeen: { afzender: "", ontvangen: null },
    });
    groep.bijlagen.push(it);
    huidig.items.push(it);
  });

  // Bestemming enkel voorstellen bij de eerste lading; latere bestanden komen erbij
  if (!huidig.eerste) {
    const projectnummer = voorstel.mail.projectnummer;
    const best = stelBestemmingVoor(projectnummer, teams, [
      geanalyseerd.map((b) => b.naam),
      [geanalyseerd.map((b) => (b.inhoud || "").slice(0, 3000)).join(" ")],
    ], config);
    await pasBestemmingToe(best, projectnummer);
    huidig.eerste = { mail: { subject: geanalyseerd.map((b) => b.naam).join(" "), body: { content: "" } }, geanalyseerd };
    if (modus === "onedrive") await stelOdMapVoor();
  } else {
    for (const it of groep.bijlagen) vulSubmapKeuze(it.el, leesSubmap(it.el));
    await laadMappen();
  }
  status(`${groep.bijlagen.length} bestand(en) klaar om op te slaan. Controleer de voorstellen.`);
}

function toonMailGroep(a, n, totaal) {
  const { restId, mail, geanalyseerd, voorstel, afzenderEmail } = a;
  const afzender = [mail.from?.emailAddress?.name, afzenderEmail && `<${afzenderEmail}>`].filter(Boolean).join(" ");
  const datum = lokaleDatum(mail.receivedDateTime);
  const gemeen = { afzender, ontvangen: datum ? datum + "T12:00:00Z" : null };

  // Bij meerdere mails: elke mail in een eigen, inklapbaar blok
  let doel = $("items");
  if (totaal > 1) {
    const blok = document.createElement("details");
    blok.className = "mailgroep";
    blok.open = true;
    blok.innerHTML = `<summary><span class="nr">${n + 1}</span> ${esc(mail.subject || "(geen onderwerp)")}` +
      `<span class="reden"> — ${esc(mail.from?.emailAddress?.name || afzenderEmail)}, ${esc(datum)}</span></summary>`;
    $("items").appendChild(blok);
    doel = blok;
  }

  const groep = { restId, mailItem: null, bijlagen: [] };
  huidig.groepen.push(groep);

  groep.mailItem = maakItem({
    soort: "mail", restId, groep,
    naam: veiligeBestandsnaam(`${datum} ${mail.subject || "(geen onderwerp)"}`) + ".eml",
    aan: true, voorstel: voorstel.mail, gemeen, doel,
  });
  huidig.items.push(groep.mailItem);

  // Afbeeldingen uit handtekeningen (logo's, sociale media-iconen) apart en dichtgeklapt
  let beeldenGroep = null;
  geanalyseerd.forEach((b, i) => {
    const handtekeningBeeld = b.isInline || (/^image\//.test(b.contentType || "") && b.grootte < 30000);
    if (handtekeningBeeld && !beeldenGroep) {
      beeldenGroep = document.createElement("details");
      beeldenGroep.className = "beelden";
      beeldenGroep.innerHTML = "<summary></summary>";
    }
    const it = maakItem({
      soort: "bijlage", bron: b, restId, groep,
      naam: veiligeBestandsnaam(b.naam),
      aan: !handtekeningBeeld,
      voorstel: voorstel.bijlagen[i],
      gemeen,
      doel: handtekeningBeeld ? beeldenGroep : doel,
    });
    groep.bijlagen.push(it);
    huidig.items.push(it);
  });
  if (beeldenGroep) {
    beeldenGroep.querySelector("summary").textContent =
      `Afbeeldingen uit handtekening (${beeldenGroep.querySelectorAll(".item").length}) — niet opgeslagen`;
    doel.appendChild(beeldenGroep);
  }
}

function maakItem({ soort, bron, naam, aan, voorstel, gemeen, doel, restId, groep }) {
  const el = $("itemSjabloon").content.firstElementChild.cloneNode(true);
  const types = [...(voorstel.documenttype || [])];
  const q = (s) => el.querySelector(s);
  // Oudere schermopbouw (bv. drop.html) zonder veld voor de reden van de submap: zelf aanmaken
  if (!q(".submapReden")) q(".submapKeuze")?.closest("label")?.querySelector(".lbl")?.insertAdjacentHTML("beforeend", ' <span class="submapReden"></span>');

  q(".icoon").textContent = soort === "mail" ? "✉️" : soort === "bestand" ? "📄" : "📎";
  q(".bestandsnaam").value = naam;
  q(".aan").checked = aan;
  el.classList.toggle("uit", !aan);
  q(".aan").addEventListener("change", () => el.classList.toggle("uit", !q(".aan").checked));
  q(".projectnummer").value = voorstel.projectnummer || "";
  q(".onderaannemer").value = voorstel.onderaannemer || "";
  // Submap: voorstel uit de lijst config.submappen (documenttype → submap, volgorde = voorrang).
  // Enkel bij opslaan in Teams (de genummerde projectmappen). Volgt de documenttypes, tot je zelf een map kiest.
  let mapZelfGekozen = false;
  const werkMapVoorstelBij = ({ tekenen = true } = {}) => {
    if (mapZelfGekozen) return null;
    const voorstelMap = modus === "teams" ? stelSubmapVoor(types, config) : "";
    q(".submapKeuze").dataset.voorstel = voorstelMap;
    q(".submapKeuze").dataset.auto = voorstelMap;
    if (tekenen) vulSubmapKeuze(el, voorstelMap);
    q(".submapReden").textContent = voorstelMap ? "automatisch op basis van documenttype" : "";
    return voorstelMap;
  };
  werkMapVoorstelBij();
  q(".submapKeuze").addEventListener("change", () => {
    mapZelfGekozen = true;
    q(".submapReden").textContent = "zelf gekozen";
    const nieuw = q(".submapKeuze").value === NIEUW;
    q(".nieuweMap").hidden = !nieuw;
    if (nieuw) q(".nieuweMap").focus();
    if (soort === "bijlage") item.mapHandmatig = true; // zelf gekozen: niet meer overschrijven
    else if (soort === "mail") { if (!nieuw) geefSubmapDoor(groep); }
    else { item.mapHandmatig = true; if (!nieuw) geefSubmapDoorVanBestand(item); }
  });
  // Nieuwe mapnaam bij de mail: ook doorgeven aan de bijlagen
  q(".nieuweMap").addEventListener("input", () => {
    mapZelfGekozen = true;
    if (soort === "bijlage") item.mapHandmatig = true;
    else if (soort === "mail") geefSubmapDoor(groep);
    else { item.mapHandmatig = true; geefSubmapDoorVanBestand(item); }
  });
  q(".reden").textContent =
    (voorstel.redenen?.length ? "Herkend: " + voorstel.redenen.join(" · ") : "") +
    (voorstel.bron === "overgenomen van mail" ? " (niets eigens herkend, overgenomen van mail)" : "");

  const tekenChips = () => {
    werkMapVoorstelBij();
    q(".chips").innerHTML = "";
    for (const t of types) {
      const chip = document.createElement("span");
      chip.className = "chip";
      chip.textContent = t;
      const x = document.createElement("button");
      x.type = "button";
      x.title = "Verwijderen";
      x.textContent = "×";
      x.onclick = () => { types.splice(types.indexOf(t), 1); tekenChips(); };
      chip.appendChild(x);
      q(".chips").appendChild(chip);
    }
  };
  const voegTypeToe = () => {
    const v = q(".nieuwType").value.trim();
    if (v && !types.includes(v)) { types.push(v); tekenChips(); }
    q(".nieuwType").value = "";
  };
  q(".nieuwType").addEventListener("change", voegTypeToe);
  q(".nieuwType").addEventListener("keydown", (e) => { if (e.key === "Enter") { e.preventDefault(); voegTypeToe(); } });
  tekenChips();

  const item = { soort, bron, el, types, gemeen, restId, groep, mapHandmatig: false, werkMapVoorstelBij };
  if (soort === "mail" || !groep?.mailItem) {
    q(".kopieer").remove();
  } else {
    q(".kopieer").addEventListener("click", () => {
      const m = groep.mailItem;
      types.splice(0, types.length, ...m.types.filter((t) => t !== config.mailCategorie));
      q(".projectnummer").value = m.el.querySelector(".projectnummer").value;
      q(".onderaannemer").value = m.el.querySelector(".onderaannemer").value;
      item.mapHandmatig = false;
      mapZelfGekozen = false;
      tekenChips(); // submap volgt de overgenomen types
    });
  }
  (doel || $("items")).appendChild(el);
  return item;
}

// Sleepvenster: de submap die je bij een bestand kiest, geldt ook voor de bestanden die je nog niet zelf aanpaste
function geefSubmapDoorVanBestand(bron) {
  const waarde = leesSubmap(bron.el);
  for (const b of bron.groep?.bijlagen || []) {
    if (b !== bron && !b.mapHandmatig) vulSubmapKeuze(b.el, waarde);
  }
}

// Submap van de mail overnemen in de bijlagen van dezelfde mail (behalve die je zelf aanpaste)
function geefSubmapDoor(groep) {
  if (!groep?.mailItem) return;
  const waarde = leesSubmap(groep.mailItem.el);
  for (const b of groep.bijlagen) {
    if (!b.mapHandmatig) vulSubmapKeuze(b.el, waarde);
  }
}

// ---------- Opslaan ----------

async function opslaan() {
  if (!huidig) return;
  if (!keuzeCompleet()) {
    status(modus === "teams" ? "Kies eerst een team en kanaal." : "OneDrive is nog niet geladen.", true);
    return;
  }
  const gekozen = huidig.items.filter((i) => i.el.querySelector(".aan").checked);
  if (!gekozen.length) { status("Niets aangevinkt om op te slaan.", true); return; }

  $("opslaan").disabled = true;
  const verslag = [];
  try {
    status("Bestemming voorbereiden…");
    const map = await bestemmingsMap();
    const categorieen = [...new Set([config.mailCategorie, ...Object.keys(config.categorieen)])];
    let kolommen = null;
    let kolomFout = "";
    try {
      kolommen = await g.zorgVoorKolommen(map.driveId, categorieen);
    } catch (e) {
      // bv. geen eigenaar van het team, of OneDrive laat geen kolommen toe: bestanden toch opslaan
      kolomFout = e.status === 403
        ? "metadata niet gezet: geen rechten om metadatakolommen aan te maken op deze plek (bij een team: laat een eigenaar één keer opslaan)"
        : "metadata niet gezet: " + e.message;
      console.warn("Kolommen aanmaken mislukt", e);
    }

    for (const [n, item] of gekozen.entries()) {
      const q = (s) => item.el.querySelector(s);
      const naam = veiligeBestandsnaam(q(".bestandsnaam").value);
      status(`Opslaan ${n + 1}/${gekozen.length}: ${naam}`);
      try {
        const buffer = item.soort === "mail"
          ? await g.haalMailMime(item.restId)
          : item.bron.buffer || await g.haalBijlage(item.restId, item.bron.id);
        const mapId = await g.zorgVoorMap(map.driveId, map.itemId, leesSubmap(item.el));
        const bestand = await g.upload(map.driveId, mapId, naam, buffer);
        try {
          if (!kolommen) throw new Error(kolomFout);
          await g.zetMetadata(map.driveId, bestand.id, kolommen, {
            documenttype: item.types,
            projectnummer: q(".projectnummer").value.trim(),
            onderaannemer: q(".onderaannemer").value.trim(),
            opmerking: q(".opmerking").value.trim(),
            ...item.gemeen,
          });
          verslag.push({ ok: true, item, naam: bestand.name, url: bestand.webUrl, map: leesSubmap(item.el) });
        } catch (e) {
          verslag.push({ ok: false, item, naam: bestand.name, url: bestand.webUrl, fout: "opgeslagen, maar " + (kolommen ? "metadata niet gezet: " + e.message : kolomFout) });
        }
      } catch (e) {
        verslag.push({ ok: false, item, naam, fout: e.message });
      }
    }
    if (modus === "teams") bewaarVorige($("team").value, $("kanaal").value);
    else bewaarVorigeOd();
  } finally {
    $("opslaan").disabled = false;
  }

  const lijst = (rijen) => "<ul>" + rijen.map((v) =>
    `<li class="${v.ok ? "ok" : "fout"}">${v.url ? `<a href="${esc(v.url)}" target="_blank">${esc(v.naam)}</a>` : esc(v.naam)}` +
    `${v.map ? ` <span class="reden">(${esc(v.map)})</span>` : ""}${v.fout ? " — " + esc(v.fout) : ""}</li>`
  ).join("") + "</ul>";

  // "Opgeslagen maar zonder metadata" telt als opgeslagen (opnieuw opslaan zou een dubbel bestand geven)
  const fouten = verslag.filter((v) => !v.url);
  const goed = verslag.filter((v) => v.url);
  const label = bestemmingsLabel();

  if (!fouten.length) {
    // Alles gelukt: formulier leegmaken en bevestiging tonen
    toonKlaar(goed, label, lijst);
    return;
  }
  // Deels mislukt: gelukte items uit het formulier halen, mislukte laten staan om opnieuw te proberen
  for (const v of goed) {
    v.item.el.remove();
    huidig.items = huidig.items.filter((i) => i !== v.item);
  }
  status(`${goed.length} opgeslagen, ${fouten.length} met problemen — zie hieronder.`, true);
  $("resultaat").innerHTML = lijst(verslag);
}

function toonKlaar(goed, label, lijst) {
  $("formulier").hidden = true;
  $("items").innerHTML = "";
  $("resultaat").innerHTML = "";
  huidig = null;
  $("klaarTitel").textContent = goed.length === 1 ? "1 bestand opgeslagen" : `${goed.length} bestanden opgeslagen`;
  const zonderMeta = goed.filter((v) => !v.ok).length;
  if (zonderMeta) $("klaarTitel").textContent += ` (${zonderMeta} zonder metadata)`;
  $("klaarBestemming").textContent = `in ${label}`;
  $("klaarLijst").innerHTML = lijst(goed);
  $("klaar").hidden = false;
  status("Klaar.");
  if (SLEEPMODUS) {
    $("klaar").querySelector("p.reden").textContent = "Sleep nieuwe bestanden in dit venster.";
    const samenvatting = `✓ Laatst: ${$("klaarTitel").textContent} in ${label}`;
    klaarTimer = setTimeout(() => toonSleepzone(samenvatting), 6000);
  }
}

function toonFormulier() {
  $("klaar").hidden = true;
  $("formulier").hidden = false;
}

// ---------- Hulpjes ----------

function lokaleDatum(iso) {
  if (!iso) return "";
  const d = new Date(iso);
  const p = (x) => String(x).padStart(2, "0");
  return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())}`;
}

function leesVorige() {
  try { return JSON.parse(localStorage.getItem("teamsArchief.vorige") || "null"); } catch { return null; }
}
function bewaarVorige(teamId, kanaalId) {
  try { localStorage.setItem("teamsArchief.vorige", JSON.stringify({ teamId, kanaalId })); } catch {}
}

function esc(s) {
  return String(s ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
}
