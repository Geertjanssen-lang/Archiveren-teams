export const VERSIE = "2.6.0";

// Onderdelen laden met hetzelfde versienummer als dit bestand (geen oude kopieën uit de cache)
const V = new URL(import.meta.url).search;
const g = await import("./graph.js" + V);
const { stelMetadataVoor, stelBestemmingVoor, stelSubmapVoor, veiligeBestandsnaam, zoekProjectnummers, zonderGeschiedenis, zoekOpNaam } = await import("./classify.js" + V);
const { haalTekst, extensieVan } = await import("./extract.js" + V);
const { maakBoom } = await import("./boom.js" + V);
const H = await import("./herken.js" + V);
const S = await import("./handtekening.js" + V);

const MAX_ANALYSE = 12 * 1024 * 1024; // grotere bijlagen: enkel op naam herkennen (downloaden duurt te lang)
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

// Opmaak van de mappenboom (hier, zodat taskpane.css niet mee moet veranderen)
document.head.insertAdjacentHTML("beforeend", `<style>
  .verborgenKeuze { display: none !important; }
  select.submapKeuze.verborgen { display: none; }
  .padKnop { display: flex; width: 100%; text-align: left; gap: 6px; align-items: center; padding: 6px 8px; margin-top: 2px;
    border: 1px solid var(--rand, #d6d6d6); border-radius: 4px; background: #fff; font: inherit; cursor: pointer; color: inherit; }
  .padKnop:hover { border-color: var(--accent, #5b5fc7); }
  .padKnop .pad { flex: 1; min-width: 0; overflow-wrap: anywhere; }
  .padKnop .wijzig { color: var(--accent, #5b5fc7); font-size: 12px; white-space: nowrap; }
  .boomPaneel { border: 1px solid var(--rand, #d6d6d6); border-radius: 6px; margin: 4px 0 10px; padding: 6px;
    max-height: 360px; overflow: auto; background: #fafafa; }
  .boom ul { list-style: none; margin: 0; padding-left: 14px; }
  .boom > ul { padding-left: 0; }
  .boom li[hidden] { display: none; }
  .boomRij { display: flex; align-items: center; gap: 2px; }
  .boomPijl { width: 20px; flex: none; border: 0; background: none; cursor: pointer; color: #616161; padding: 2px 0; font-size: 12px; }
  .boomNaam { border: 0; background: none; text-align: left; padding: 3px 5px; border-radius: 4px; cursor: pointer; font: inherit;
    color: inherit; flex: 1; min-width: 0; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
  .boomNaam:hover { background: #ebebf8; }
  .boomRij.gekozen > .boomNaam { background: #dcdcf5; font-weight: 600; }
  .boomSub { color: #616161; font-size: 11px; font-weight: 400; }
  .boomLaden, .boomLeeg { color: #616161; font-size: 12px; padding: 2px 24px; }
  .boomZoek { position: sticky; top: -6px; z-index: 1; width: 100%; margin-bottom: 6px; padding: 5px 7px; border: 1px solid var(--rand, #d6d6d6); border-radius: 4px; font: inherit; }
  .nieuweMapRij { display: flex; gap: 6px; margin-top: 6px; border-top: 1px solid var(--rand, #d6d6d6); padding-top: 6px; }
  .nieuweMapRij input { flex: 1; }
  .nieuweMapRij button { padding: 4px 10px; }
  .bezig { color: #616161; font-size: 11px; }
  .boomNieuw { flex: none; border: 1px solid transparent; background: none; color: var(--accent, #5b5fc7); font-weight: 700;
    width: 24px; height: 22px; border-radius: 4px; cursor: pointer; visibility: hidden; }
  .boomRij:hover .boomNieuw, .boomRij.gekozen .boomNieuw { visibility: visible; }
  .boomNieuw:hover { border-color: var(--accent, #5b5fc7); background: #fff; }
  .boomNieuwRij { display: flex; gap: 4px; margin: 2px 0 4px 22px; }
  .boomNieuwRij input { flex: 1; padding: 3px 6px; font: inherit; }
  .boomNieuwRij button { padding: 2px 8px; }
  .alleBijlagen { display: flex; align-items: center; gap: 8px; margin: 2px 0 8px; padding: 6px 10px; border-radius: 6px;
    background: #f0f0fa; font-weight: 600; cursor: pointer; }
  .alleBijlagen input { width: 16px; height: 16px; margin: 0; }
  .alleBijlagen .reden { font-weight: 400; }
  .naarClaude { margin-top: 10px; padding: 8px 10px; border: 1px solid var(--rand, #d6d6d6); border-radius: 6px; background: #faf7f2; }
  .naarClaude .rij { display: flex; gap: 6px; align-items: center; margin-top: 6px; }
  .naarClaude .rij[hidden] { display: none; }
  .naarClaude #claudeStuur { flex: none; width: auto; margin: 0; padding: 6px 18px; }
  .naarClaude .rij > select, .naarClaude .rij > input { flex: 1; min-width: 0; }
  .naarClaude b { font-size: 13px; }
  .naarClaude .reden { margin-top: 4px; }
</style>`);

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

// ---------- Mail ontvangen via een link (knop in Outlook of in het bedrijfsportaal) ----------
//  - op de pc:       teamsarchief://mail/<Graph-id>  → het Windows-venster geeft hier "mail:<id>" door
//  - in de browser:  drop.html?mail=<Graph-id>
// Meerdere mails: ID's gescheiden door een komma. Daarna loopt alles zoals na slepen (laadMail).

const LINK_SLEUTEL = "teamsArchief.linkMail";
function leesLinkIds(tekst) {
  const ids = String(tekst || "").split(",").map((s) => naarRestId(s.trim().replace(/ /g, "+"))).filter(Boolean);
  return ids.length && ids.every((i) => /^[A-Za-z0-9_=-]{20,}$/.test(i)) ? ids.slice(0, MAX_MAILS) : null;
}

// Vóór het aanmelden bewaren: de aanmelding verlaat de pagina en komt zonder ?mail= terug
if (SLEEPMODUS) {
  const p = new URLSearchParams(location.search).get("mail");
  if (p) {
    try { sessionStorage.setItem(LINK_SLEUTEL, p); history.replaceState(null, "", location.pathname); } catch {}
  }
}

function neemLinkMail() {
  let p = null;
  try { p = sessionStorage.getItem(LINK_SLEUTEL); sessionStorage.removeItem(LINK_SLEUTEL); } catch {}
  return p;
}

async function openLinkMail(tekst) {
  const ids = leesLinkIds(tekst);
  if (!ids) { toonFout(new Error("De link bevat geen geldige mail.")); meldGrootte("groot"); return; }
  await laadMail(ids);
}

// Het venster staat vaak dagen open: is er intussen een nieuwere versie online, dan eerst herladen.
async function nieuwereVersieOnline() {
  try {
    const tekst = await (await fetch("js/app.js?v=" + Date.now(), { cache: "no-store", signal: AbortSignal.timeout(4000) })).text();
    const v = /VERSIE = "([\d.]+)"/.exec(tekst)?.[1];
    if (!v || v === VERSIE || sessionStorage.getItem("teamsArchief.herladenVoor") === v) return false;
    sessionStorage.setItem("teamsArchief.herladenVoor", v); // per versie één keer, nooit in een lus
    return true;
  } catch { return false; }
}

function luisterNaarVenster() {
  if (!window.chrome?.webview) return;
  window.chrome.webview.addEventListener("message", async (e) => {
    const t = String(e.data || "");
    if (!t.startsWith("mail:")) return;
    if (await nieuwereVersieOnline()) {
      sessionStorage.setItem(LINK_SLEUTEL, t.slice(5));
      location.reload();
      return;
    }
    openLinkMail(t.slice(5)).catch(toonFout);
  });
  window.chrome.webview.postMessage("klaar:mail"); // vanaf nu mag het venster mails doorgeven
  setInterval(async () => {
    const rust = () => !huidig && !$("sleepzone").hidden && !document.body.classList.contains("sleept");
    if (rust() && (await nieuwereVersieOnline()) && rust()) location.reload();
  }, 60 * 60 * 1000);
}

// ---------- Knop in Outlook: de mail doorgeven aan het venster dat al openstaat ----------
// Het venster luistert op deze pc (enkel 127.0.0.1) en aanvaardt enkel verzoeken van deze site.
// Lukt het, dan sluit het paneel in Outlook. Is er geen venster (andere pc, Mac), dan werkt het paneel zelf zoals altijd.
const VENSTER = "http://127.0.0.1:47815/";
const VENSTER_GEKEND = "teamsArchief.vensterGekend"; // op deze pc al eens gelukt
const OP_WINDOWS = /Windows/i.test(navigator.userAgent);

async function vraagVenster(pad, inhoud, ms) {
  try {
    const r = await fetch(VENSTER + pad, { method: "POST", body: inhoud, signal: AbortSignal.timeout(ms), cache: "no-store" });
    return r.ok && (await r.text()) === "ok";
  } catch { return false; }
}

function sluitPaneel() {
  status("Geopend in het venster Archiveren naar Teams.");
  try { Office.context.ui.closeContainer(); } catch (e) { console.warn("Paneel sluiten niet ondersteund", e); }
}

async function geefAanVenster(ids, ms = 30000) { // ruim: de eerste keer vraagt de browser toestemming
  if (!(await vraagVenster("mail", ids.join(","), ms))) return false;
  try { localStorage.setItem(VENSTER_GEKEND, "1"); } catch {}
  sluitPaneel();
  return true;
}

// Venster staat niet open maar is hier wel geïnstalleerd: starten met deze mail en wachten tot het antwoordt
async function startVenster(ids) {
  const a = document.createElement("a");
  a.href = "teamsarchief://mail/" + encodeURIComponent(ids.join(","));
  document.body.appendChild(a);
  a.click();
  a.remove();
  for (let i = 0; i < 15; i++) {
    await new Promise((ok) => setTimeout(ok, 1000));
    if (await vraagVenster("ping", "", 1000)) { sluitPaneel(); return true; }
  }
  return false;
}

// Bij het openen van het paneel. Geeft true als het venster de mail overgenomen heeft.
// Pas nadat "Openen in het venster" één keer gelukt is: wie het venster niet heeft, krijgt zo geen toestemmingsvraag.
async function probeerVenster() {
  let gekend = false;
  try { gekend = localStorage.getItem(VENSTER_GEKEND) === "1"; } catch {}
  if (!OP_WINDOWS || !gekend) return false;
  const ids = await geselecteerdeMails();
  if (!ids.length) return false;
  status("Mail openen in het venster…");
  const poging = geefAanVenster(ids).then((gelukt) => gelukt || startVenster(ids));
  // Niet langer dan 2 s op wachten: intussen laadt het paneel gewoon verder
  return Promise.race([poging, new Promise((ok) => setTimeout(() => ok(false), 2000))]);
}

async function openInSleepvenster() {
  const ids = (huidig?.groepen || []).map((x) => x.restId).filter(Boolean);
  if (!ids.length) { status("Selecteer een e-mail.", true); return; }
  status("Mail openen in het venster… Vraagt de browser toestemming, kies dan Toestaan.");
  if (await geefAanVenster(ids)) return;
  const url = new URL("open.html", location.href).href.split("?")[0] + "?mail=" + encodeURIComponent(ids.join(","));
  try { Office.context.ui.openBrowserWindow(url); } catch { window.open(url, "_blank"); }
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
  // Naar Claude sturen (enkel in het sleepvenster op de pc)
  if (SLEEPMODUS && window.chrome?.webview && !$("naarClaude") && $("opslaan")) {
    $("opslaan").closest(".acties").insertAdjacentHTML("afterend", `<section id="naarClaude" class="naarClaude">
      <b>Naar Claude sturen</b> <span class="reden">(de mail met alle bijlagen, of de gesleepte bestanden)</span>
      <div class="rij"><select id="claudeDoel"></select>
        <button type="button" id="claudeStuur" class="primair">Versturen</button>
        <button type="button" id="claudeWeg" class="secundair" title="Uit de lijst halen" hidden>✕</button></div>
      <div class="rij" id="claudeNieuwRij" hidden>
        <input type="text" id="claudeLink" placeholder="Plak de link van de chat of het project (claude.ai/chat/… of claude.ai/project/…)" />
      </div>
      <div class="rij" id="claudeNaamRij" hidden>
        <input type="text" id="claudeNaam" placeholder="Naam in deze lijst, bv. Droneport of Calculatie" />
        <button type="button" id="claudeBewaar" class="secundair">Bewaar</button>
      </div>
      <div id="claudeUitleg" class="reden"></div>
    </section>`);
  }

  // In Outlook zelf: de mail openen in het sleepvenster, waar "Naar Claude sturen" wel kan
  if (!SLEEPMODUS && /Windows/i.test(navigator.userAgent) && !$("naarVenster") && $("opslaan")) {
    $("opslaan").closest(".acties").insertAdjacentHTML("afterend", `<section class="naarClaude">
      <button type="button" id="naarVenster" class="secundair">Openen in het venster…</button>
      <div class="reden">Opent deze mail met alle bijlagen in het venster op je pc. Daar kan je archiveren of naar Claude sturen. Na de eerste keer gebeurt dat vanzelf.</div>
    </section>`);
  }

  // Derde knop: opslaan op een SharePoint-site (de BED-sites per vennootschap)
  if ($("modusOd") && !$("modusSp")) {
    $("modusOd").insertAdjacentHTML("afterend", `<button type="button" id="modusSp" role="tab">SharePoint</button>`);
    ($("odKeuze") || $("teamsKeuze")).insertAdjacentHTML("afterend",
      `<div id="spKeuzeBed" hidden>
         <label>Site <select id="spSite"><option value="">Sites laden…</option></select></label>
         <label id="spBibLabel" hidden>Bibliotheek <select id="spBib"></select></label>
       </div>`);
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
    if (await probeerVenster().catch((e) => { console.warn(e); return false; })) return;
    await g.initAuth(config.clientId, config.tenantId, Office.context.mailbox.userProfile.emailAddress);
  }

  status("Teams ophalen…");
  teams = (await g.mijnTeams()).sort((a, b) => a.displayName.localeCompare(b.displayName, "nl"));
  const aanbesteding = (config.aanbestedingsTeams || []).map((n) => n.toLowerCase());
  // Teams met een kanaal per dossier (aanbestedingsfase): hun kanaalnamen tellen mee voor de herkenning.
  // Naast de teams uit config.json ook automatisch alle teams "Voorcalculatie_…".
  await Promise.all(
    teams
      .filter((t) => aanbesteding.includes(t.displayName.toLowerCase()) || /^voorcalculatie/i.test(t.displayName))
      .map(async (t) => { t.kanalen = await laadKanalen(t.id).catch(() => []); })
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
  $("modusSp")?.addEventListener("click", () => zetModus("sharepoint").catch(toonFout));
  $("odMap").addEventListener("change", () => laadMappen().catch(toonFout));
  $("spSite")?.addEventListener("change", () => kiesSpSite($("spSite").value).catch(toonFout));
  $("spBib")?.addEventListener("change", () => laadMappen().catch(toonFout));
  let vorigeModus = "teams";
  try { vorigeModus = localStorage.getItem("teamsArchief.modus") || "teams"; } catch {}
  if (vorigeModus === "onedrive" || (vorigeModus === "sharepoint" && $("modusSp"))) await zetModus(vorigeModus, { bewaar: false });
  $("opslaan").addEventListener("click", () => opslaan().catch(toonFout));
  $("bestemmingKnop")?.addEventListener("click", () => openBestemmingBoom());
  if ($("naarClaude")) richtNaarClaudeIn();
  $("naarVenster")?.addEventListener("click", () => openInSleepvenster().catch(toonFout));
  toonBestemming();

  $("lijstCategorieen").innerHTML = Object.keys(config.categorieen).map((c) => `<option value="${esc(c)}">`).join("");
  $("lijstOnderaannemers").innerHTML = (config.onderaannemers || []).map((o) => `<option value="${esc(o.naam)}">`).join("");

  if (SLEEPMODUS) {
    richtSleepvensterIn();
    $("inhoud").hidden = false;
    const linkMail = neemLinkMail();
    luisterNaarVenster();
    if (linkMail) await openLinkMail(linkMail);
    else toonSleepzone();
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
  if (!teamId) { $("kanaal").innerHTML = ""; toonBestemming(); return; }
  const k = await laadKanalen(teamId);
  $("kanaal").innerHTML = k
    .map((c) => `<option value="${c.id}">${c.displayName === "General" ? "Algemeen" : esc(c.displayName)}</option>`)
    .join("");
  if (kanaalId && k.some((c) => c.id === kanaalId)) $("kanaal").value = kanaalId;
  await laadMappen();
}

// ---------- Submappen van het gekozen kanaal ----------

const NIEUW = "__nieuw__";
const kanaalMapCache = new Map();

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
  if (modus === "sharepoint") return !!($("spSite").value && $("spBib").value);
  return modus === "teams" ? !!($("team").value && $("kanaal").value) : !!oneDrive;
}

async function bestemmingsMap() {
  if (modus === "teams") return kanaalMapVan($("team").value, $("kanaal").value);
  if (modus === "sharepoint") return { driveId: $("spBib").value, itemId: "root" };
  const v = $("odMap").value;
  if (!v) return { driveId: oneDrive.driveId, itemId: oneDrive.itemId };
  const [driveId, itemId] = v.split("|");
  return { driveId, itemId };
}

function bestemmingsLabel() {
  const tekst = (id) => $(id).selectedOptions[0]?.textContent || "";
  if (modus === "sharepoint") {
    return `SharePoint › ${tekst("spSite")}` + ($("spBib").options.length > 1 ? ` › ${tekst("spBib")}` : "");
  }
  return modus === "teams" ? `${tekst("team")} › ${tekst("kanaal")}` : `OneDrive › ${tekst("odMap")}`;
}

async function zetModus(nieuw, { bewaar = true, stelVoor = true, laad = true } = {}) {
  const reden = $("bestemmingReden");
  if (modus === "teams" && nieuw !== "teams") { reden.dataset.teams = reden.textContent; reden.textContent = ""; }
  if (modus !== "teams" && nieuw === "teams") reden.textContent = reden.dataset.teams || "";
  modus = nieuw;
  $("modusTeams").classList.toggle("actief", modus === "teams");
  $("modusOd").classList.toggle("actief", modus === "onedrive");
  $("modusSp")?.classList.toggle("actief", modus === "sharepoint");
  $("teamsKeuze").hidden = modus !== "teams";
  $("odKeuze").hidden = modus !== "onedrive";
  if ($("spKeuzeBed")) $("spKeuzeBed").hidden = modus !== "sharepoint";
  if (bewaar) try { localStorage.setItem("teamsArchief.modus", modus); } catch {}
  if (modus === "onedrive") {
    if (!oneDrive) await laadOneDrive();
    if (stelVoor) await stelOdMapVoor();
  }
  if (modus === "sharepoint") {
    if (!spSites) await laadSharePoint();
    reden.textContent = "";
  }
  if (laad) await laadMappen();
}

// ---------- Bestemming kiezen in een boom ----------

let bestemmingHandmatig = false; // zelf gekozen: automatische voorstellen niet meer overschrijven

function toonBestemming() {
  const knop = $("bestemmingKnop");
  if (!knop) return;
  const tekst = keuzeCompleet() ? bestemmingsLabel() : "Kies een bestemming…";
  knop.innerHTML = `<span>${modus === "teams" ? "👥" : "☁️"}</span><span class="pad">${esc(tekst)}</span><span class="wijzig">wijzigen ▾</span>`;
}

function openBestemmingBoom() {
  const paneel = $("bestemmingBoom");
  if (!paneel.hidden) { paneel.hidden = true; return; }
  paneel.hidden = false;
  const odKnoop = (driveId, id, label, sub, padLabel, icoon = "📁") => ({
    label, sub, icoon, kiesbaar: true, waarde: { soort: "onedrive", driveId, itemId: id, label: padLabel },
    kinderen: async () => (await g.mapKinderen(driveId, id)).map((m) => odKnoop(driveId, m.id, m.name, "", padLabel + " › " + m.name)),
  });
  const wortels = [
    {
      label: "Teams", icoon: "👥", open: true,
      kinderen: async () => teams.map((t) => ({
        label: t.displayName, icoon: "👥",
        kinderen: async () => (await laadKanalen(t.id)).map((k) => ({
          label: k.displayName === "General" ? "Algemeen" : k.displayName, icoon: "#", kiesbaar: true,
          waarde: { soort: "teams", teamId: t.id, kanaalId: k.id },
        })),
      })),
    },
    {
      label: "OneDrive", icoon: "☁️", open: modus === "onedrive",
      kinderen: async () => {
        if (!oneDrive) await laadOneDrive();
        return [
          odKnoop(oneDrive.driveId, oneDrive.itemId, "Mijn OneDrive", "", "Mijn OneDrive", "☁️"),
          {
            label: "Gedeeld met mij", icoon: "🤝",
            kinderen: async () => odMappen.filter((m) => m.soort !== "eigen")
              .map((m) => odKnoop(m.driveId, m.id, m.name, m.door ? "— " + m.door : "", m.name)),
          },
        ];
      },
    },
  ];
  const team = teams.find((t) => t.id === $("team").value);
  const pad = modus === "teams" && team ? ["Teams", team.displayName] : [];
  const gekozen = (k) => k.waarde && (k.waarde.soort === "teams"
    ? modus === "teams" && k.waarde.kanaalId === $("kanaal").value
    : modus === "onedrive" && (k.waarde.driveId + "|" + k.waarde.itemId === $("odMap").value ||
        (!$("odMap").value && k.waarde.itemId === oneDrive?.itemId)));
  const { zoekveld } = maakBoom(paneel, {
    wortels, pad, gekozen, filter: true,
    opKies: (k) => kiesBestemming(k.waarde).catch(toonFout),
  });
  zoekveld?.focus();
}

async function kiesBestemming(w) {
  bestemmingHandmatig = true;
  $("bestemmingBoom").hidden = true;
  // Andere bestemming: de submappen van de vorige plaats gelden niet meer, terug naar het automatische voorstel
  for (const it of huidig?.items || []) it.resetMap?.();
  if (w.soort === "teams") {
    await zetModus("teams", { stelVoor: false, laad: false });
    await kiesTeam(w.teamId, w.kanaalId);
  } else {
    await kiesOneDriveMap(w.driveId, w.itemId, w.label, { bewaar: true });
  }
  $("bestemmingReden").textContent = "Zelf gekozen.";
}

// Een map in (gedeelde) OneDrive als bestemming instellen, ook een submap die niet in de lijst stond
async function kiesOneDriveMap(driveId, itemId, label, { bewaar = false } = {}) {
  if (!oneDrive) await laadOneDrive();
  const waarde = driveId === oneDrive.driveId && itemId === oneDrive.itemId ? "" : driveId + "|" + itemId;
  if (waarde && ![...$("odMap").options].some((o) => o.value === waarde)) {
    $("odMap").insertAdjacentHTML("beforeend", `<option value="${esc(waarde)}">${esc(label || "map")}</option>`);
  }
  $("odMap").value = waarde;
  await zetModus("onedrive", { stelVoor: false, bewaar });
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
    [eerste.mail.subject, ...eerste.geanalyseerd.filter((b) => !b.handtekening).map((b) => b.naam)],
    [S.zonderHandtekening(zonderGeschiedenis(eerste.mail.body?.content || ""))],
  ], config);
  if (odBest) {
    $("odMap").value = odBest.teamId;
    $("bestemmingReden").textContent = "OneDrive-map voorgesteld: " + odBest.reden;
  } else {
    $("bestemmingReden").textContent = $("odMap").value ? "OneDrive: laatst gebruikte map." : "Kies een map in je OneDrive.";
  }
}

// ---------- Naar Claude sturen (sleepvenster) ----------
// Nieuwe chat: de bestanden gaan mee in de link. Bestaande chat of project: Claude laat geen bestanden
// meegeven in een link; het venster zet ze op het klembord en je plakt ze met Ctrl+V.

const CLAUDE_SLEUTEL = "teamsArchief.claudeDoelen";
const leesClaudeDoelen = () => { try { return JSON.parse(localStorage.getItem(CLAUDE_SLEUTEL) || "[]"); } catch { return []; } };
const bewaarClaudeDoelen = (l) => { try { localStorage.setItem(CLAUDE_SLEUTEL, JSON.stringify(l)); } catch {} };

function vulClaudeDoelen(kies = null) {
  const doelen = leesClaudeDoelen();
  $("claudeDoel").innerHTML = `<option value="nieuw">Nieuwe chat (bestanden gaan meteen mee)</option>` +
    doelen.map((d, i) => `<option value="${i}">${d.soort === "project" ? "Project" : "Chat"}: ${esc(d.naam)}</option>`).join("") +
    `<option value="toevoegen">+ Bestaande chat of project toevoegen…</option>`;
  $("claudeDoel").value = kies ?? (localStorage.getItem("teamsArchief.claudeLaatste") || "nieuw");
  if (!$("claudeDoel").value) $("claudeDoel").value = "nieuw";
  werkClaudeKeuzeBij();
}

function werkClaudeKeuzeBij() {
  const v = $("claudeDoel").value;
  const toevoegen = v === "toevoegen";
  $("claudeNieuwRij").hidden = !toevoegen;
  $("claudeNaamRij").hidden = !toevoegen;
  $("claudeWeg").hidden = !/^\d+$/.test(v);
  $("claudeStuur").disabled = toevoegen;
  $("claudeUitleg").textContent = v === "nieuw"
    ? "Claude opent een nieuwe chat en verstuurt de bestanden."
    : toevoegen ? "Eenmalig: open de chat of het project in Claude, kopieer de link (Delen › Link kopiëren) en plak die hier."
    : "Claude opent deze chat of dit project en verstuurt de bestanden.";
  try { if (!toevoegen) localStorage.setItem("teamsArchief.claudeLaatste", v); } catch {}
}

// Link uit claude.ai omzetten naar een claude://-link voor Claude Desktop
function claudeLinkVan(tekst) {
  const m = /(chat|project)\/([0-9a-f-]{20,})/i.exec(tekst || "");
  return m ? { soort: m[1].toLowerCase(), link: `claude://claude.ai/${m[1].toLowerCase()}/${m[2]}` } : null;
}

function richtNaarClaudeIn() {
  vulClaudeDoelen();
  $("claudeDoel").addEventListener("change", werkClaudeKeuzeBij);
  $("claudeBewaar").addEventListener("click", () => {
    const l = claudeLinkVan($("claudeLink").value);
    if (!l) { $("claudeUitleg").textContent = "Dat is geen link van een Claude-chat of -project (die bevat /chat/… of /project/…)."; return; }
    const doelen = leesClaudeDoelen();
    doelen.push({ ...l, naam: $("claudeNaam").value.trim() || (l.soort === "project" ? "Project" : "Chat") + " " + (doelen.length + 1) });
    bewaarClaudeDoelen(doelen);
    $("claudeLink").value = ""; $("claudeNaam").value = "";
    vulClaudeDoelen(String(doelen.length - 1));
  });
  $("claudeWeg").addEventListener("click", () => {
    const doelen = leesClaudeDoelen();
    doelen.splice(Number($("claudeDoel").value), 1);
    bewaarClaudeDoelen(doelen);
    vulClaudeDoelen("nieuw");
  });
  $("claudeStuur").addEventListener("click", () => stuurNaarClaude().catch(toonFout));
  window.chrome.webview.addEventListener("message", (e) => {
    const t = String(e.data || "");
    if (!t.startsWith("naarClaude:")) return;
    clearTimeout(claudeWacht);
    $("claudeStuur").disabled = false;
    if (t.startsWith("naarClaude:ok")) {
      const [, , n, wijze] = t.split(":");
      meldClaude(wijze === "plakt"
        ? `Claude wordt geopend; de ${n} bestand(en) worden in het invoerveld geplakt…`
        : `Claude geopend met ${n} bestand(en). Je kan hier nog altijd opslaan.`);
    } else if (t === "naarClaude:verstuurt") {
      meldClaude("Bestanden in Claude geplakt; ze worden zo dadelijk verstuurd. Even niet typen of klikken…");
    } else if (t === "naarClaude:verstuurd") {
      meldClaude("✓ In Claude op verzenden gedrukt. Dit venster wordt zo dadelijk weer klein; klik in het formulier als je ook nog wil opslaan.");
      // Zoals na opslaan: terug naar het kleine venster, tenzij je intussen verder werkt in het formulier
      const terug = klaarTimer = setTimeout(() => { if (klaarTimer === terug) toonSleepzone("✓ Laatst: naar Claude verstuurd"); }, 5000);
      $("formulier").addEventListener("pointerdown", () => clearTimeout(terug), { once: true });
    } else if (t === "naarClaude:niet-verstuurd") {
      meldClaude("De bestanden staan in Claude, maar het automatisch versturen is gestopt omdat je intussen zelf iets deed. Klik in Claude op de verzendknop.", true);
    } else if (t === "naarClaude:geplakt") {
      meldClaude("✓ Bestanden in Claude geplakt. Installeer het venster opnieuw om ze ook automatisch te versturen.");
    } else if (t === "naarClaude:niet-geplakt") {
      meldClaude("Claude kwam niet naar voor. Klik in het invoerveld van Claude en druk Ctrl+V: de bestanden staan op het klembord.", true);
    } else {
      meldClaude("Naar Claude sturen mislukt: " + t.slice("naarClaude:fout:".length), true);
    }
  });
}

let claudeWacht = null;

// Melding naast de knop (en bovenaan)
function meldClaude(tekst, fout = false) {
  $("claudeUitleg").textContent = tekst;
  $("claudeUitleg").style.color = fout ? "#c4314b" : "";
  status(tekst, fout);
}
const naarBase64 = (buffer) => {
  const bytes = new Uint8Array(buffer);
  let s = "";
  for (let i = 0; i < bytes.length; i += 0x8000) s += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000));
  return btoa(s);
};

async function stuurNaarClaude() {
  if (!huidig?.items.length) { meldClaude("Sleep eerst een bestand of mail in het venster.", true); return; }
  // Altijd alles: de mail(s) met alle bijlagen (handtekeningbeelden worden al weggelaten), los van de vinkjes voor opslaan
  const gekozen = huidig.items;
  const v = $("claudeDoel").value;
  const doel = v === "nieuw" ? { soort: "nieuw", link: "" } : leesClaudeDoelen()[Number(v)];
  if (!doel) { meldClaude("Kies een chat of project.", true); return; }
  $("claudeStuur").disabled = true;
  const delen = [];
  let totaal = 0;
  for (const [n, item] of gekozen.entries()) {
    const naam = veiligeBestandsnaam(item.el.querySelector(".bestandsnaam").value);
    meldClaude(`Klaarzetten voor Claude ${n + 1}/${gekozen.length}: ${naam}`);
    const buffer = item.soort === "mail"
      ? await g.haalMailMime(item.restId)
      : item.bron.buffer || await g.haalBijlage(item.restId, item.bron.id);
    totaal += buffer.byteLength;
    if (totaal > 60 * 1024 * 1024) { $("claudeStuur").disabled = false; meldClaude("Samen groter dan 60 MB: te groot om naar Claude te sturen.", true); return; }
    delen.push(naam.replace(/[\t\n]/g, " ") + "\t" + naarBase64(buffer));
  }
  const vraag = "";
  meldClaude("Claude openen…");
  window.chrome.webview.postMessage(["naarClaude", doel.soort === "nieuw" ? "nieuw" : "link", doel.link, vraag, ...delen].join("\n"));
  // Oudere vensters kennen dit bericht niet: dan komt er geen antwoord
  claudeWacht = setTimeout(() => {
    $("claudeStuur").disabled = false;
    meldClaude("Het venster antwoordt niet. Installeer het venster opnieuw (nieuwe versie nodig voor 'Naar Claude').", true);
  }, 15000);
}

// ---------- SharePoint: de BED-sites (één per vennootschap) ----------

let spSites = null; // [{id, naam, webUrl}]

async function laadSharePoint() {
  $("spSite").innerHTML = `<option value="">Sites laden…</option>`;
  const patroon = new RegExp(config.sharepointSitePatroon || "^BED[-_ ]", "i");
  const sites = await g.zoekSites(config.sharepointZoekterm || "BED");
  spSites = sites.filter((s) => patroon.test(s.naam)).sort((a, b) => a.naam.localeCompare(b.naam, "nl"));
  let vorige = "";
  try { vorige = localStorage.getItem("teamsArchief.vorigeSp") || ""; } catch {}
  const standaard = spSites.find((s) => s.id === vorige) || spSites.find((s) => /^BED-Jaraco$/i.test(s.naam)) || spSites[0];
  $("spSite").innerHTML = spSites.length
    ? spSites.map((s) => `<option value="${esc(s.id)}">${esc(s.naam)}</option>`).join("")
    : `<option value="">Geen BED-sites gevonden</option>`;
  if (standaard) await kiesSpSite(standaard.id, { laad: false });
}

async function kiesSpSite(siteId, { laad = true, bibId = null } = {}) {
  $("spSite").value = siteId;
  $("spBib").innerHTML = "";
  if (!siteId) return;
  const bibs = await g.bibliotheken(siteId);
  $("spBib").innerHTML = bibs.map((b) => `<option value="${esc(b.id)}">${esc(b.name)}</option>`).join("");
  const docs = bibs.find((b) => b.id === bibId) || bibs.find((b) => /^(documenten|documents|gedeelde documenten|shared documents)$/i.test(b.name)) || bibs[0];
  if (docs) $("spBib").value = docs.id;
  $("spBibLabel").style.display = bibs.length < 2 ? "none" : ""; // één bibliotheek: keuze niet tonen
  if (laad) await laadMappen();
}

function bewaarVorigeSp() {
  try { localStorage.setItem("teamsArchief.vorigeSp", $("spSite").value); } catch {}
}

function bewaarVorigeOd() {
  try { localStorage.setItem("teamsArchief.vorigeOd", $("odMap").value); } catch {}
}

async function laadMappen() {
  toonBestemming();
  const items = huidig?.items || [];
  // Huidige keuze bewaren; automatische voorstellen opnieuw berekenen (hangen af van Teams/OneDrive)
  const keuzes = new Map(items.map((it) => {
    const auto = it.werkMapVoorstelBij?.({ tekenen: false });
    return [it, auto ?? leesSubmap(it.el)];
  }));
  for (const it of items) {
    vulSubmapKeuze(it.el, keuzes.get(it));
    it.el.querySelector(".submapBoom")?.setAttribute("hidden", "");
  }
  // Kanaalmap alvast opzoeken (bij een nieuw team: aanmaken), zodat de boom en het opslaan meteen klaar zijn
  if (keuzeCompleet()) bestemmingsMap().catch((e) => console.warn("Bestemmingsmap niet gevonden", e));
}

// De submap wordt bijgehouden in de (verborgen) keuzelijst .submapKeuze; de knop toont het pad
function vulSubmapKeuze(el, gewenst) {
  const sel = el.querySelector(".submapKeuze");
  const waarde = (gewenst || "").trim().replace(/^\/+|\/+$/g, "");
  sel.innerHTML = `<option value="${esc(waarde)}"></option>`;
  sel.value = waarde;
  const invoer = el.querySelector(".nieuweMap");
  if (invoer) invoer.hidden = true;
  const knop = el.querySelector(".submapKnop");
  if (knop) {
    const leeg = modus === "teams" ? "(rechtstreeks in de kanaalmap)" : modus === "sharepoint" ? "(rechtstreeks in de bibliotheek)" : "(rechtstreeks in de gekozen map)";
    knop.innerHTML = `<span>📁</span><span class="pad">${waarde ? esc(waarde.split("/").join(" › ")) : `<i>${leeg}</i>`}</span>` +
      `<span class="wijzig">wijzigen ▾</span>`;
  }
}

function leesSubmap(el) {
  return el.querySelector(".submapKeuze").value || "";
}

// Submap kiezen in een boom onder de bestemming; mappen worden pas geladen als je ze openklapt
async function openSubmapBoom(el) {
  const paneel = el.querySelector(".submapBoom");
  if (!paneel.hidden) { paneel.hidden = true; return; }
  if (!keuzeCompleet()) { status("Kies eerst een bestemming.", true); return; }
  paneel.hidden = false;
  paneel.innerHTML = `<div class="bezig">mappen laden…</div>`;
  const basis = await bestemmingsMap();
  const sel = el.querySelector(".submapKeuze");
  const kies = (pad) => {
    paneel.hidden = true;
    vulSubmapKeuze(el, pad);
    sel.dispatchEvent(new Event("change"));
  };
  // Map zonder inhoud: geen ▸ (aantal = aantal items in de map; onbekend bij de bovenste map)
  const knoop = (id, label, pad, aantal = 1) => ({
    label, kiesbaar: true, waarde: pad,
    kinderen: aantal > 0 ? async () => (await g.mapKinderen(basis.driveId, id)).map((m) => knoop(m.id, m.name, pad ? pad + "/" + m.name : m.name, m.aantal)) : null,
  });
  const wortel = { ...knoop(basis.itemId, modus === "teams" ? "(rechtstreeks in de kanaalmap)" : modus === "sharepoint" ? "(rechtstreeks in de bibliotheek)" : "(rechtstreeks in de gekozen map)", ""),
    icoon: "📂", open: true };
  paneel.innerHTML = "";
  const boomHouder = document.createElement("div");
  paneel.appendChild(boomHouder);
  maakBoom(boomHouder, {
    wortels: [wortel],
    pad: [wortel.label, ...leesSubmap(el).split("/").filter(Boolean)],
    gekozen: (k) => k.waarde === leesSubmap(el),
    opKies: (k) => kies(k.waarde),
    // "+" naast een map: nieuwe submap daarin (wordt aangemaakt bij het opslaan)
    nieuweMap: (k, naam) => kies(k.waarde ? k.waarde + "/" + naam : naam),
  });
  paneel.insertAdjacentHTML("beforeend", `<div class="nieuweMapRij">
    <input type="text" class="nieuweMapNaam" placeholder="Nieuwe submap in de huidige keuze (of klik + naast een map)…" />
    <button type="button" class="secundair">Maak</button></div>`);
  const invoer = paneel.querySelector(".nieuweMapNaam");
  const maak = () => {
    const naam = invoer.value.trim().replace(/^\/+|\/+$/g, "");
    if (!naam) return;
    const huidigPad = leesSubmap(el);
    kies(huidigPad ? huidigPad + "/" + naam : naam);
  };
  paneel.querySelector(".nieuweMapRij button").addEventListener("click", maak);
  invoer.addEventListener("keydown", (e) => { if (e.key === "Enter") { e.preventDefault(); maak(); } });
}

// ---------- Mail(s) analyseren ----------

const MAX_MAILS = 10;

// Welke mails zijn geselecteerd? Meerdere (Ctrl+klik) als Outlook dat ondersteunt, anders de ene open mail.
// In de gespreksweergave geeft Outlook (web en nieuwe versie) soms een selectie zonder bruikbare ID terug.
// Dan: de geopende mail, en anders de mail opzoeken via zijn internetMessageId. Geeft Graph-ID's terug.
let selectieUitleg = "";

async function leesSelectie() {
  const mb = Office.context.mailbox;
  if (!Office.context.requirements.isSetSupported("Mailbox", "1.13") || !mb.getSelectedItemsAsync) return { lijst: [], melding: "niet ondersteund" };
  // Vereist de toestemming "ReadWriteMailbox" in de manifest; ontbreekt die, dan verder met de ene geopende mail.
  try {
    return await new Promise((ok) => mb.getSelectedItemsAsync((r) =>
      ok(r.status === "succeeded" ? { lijst: r.value || [], melding: "" } : { lijst: [], melding: r.error?.message || r.status })));
  } catch (e) {
    return { lijst: [], melding: e.message };
  }
}

async function geselecteerdeMailsNu() {
  const mb = Office.context.mailbox;
  const naarRest = (id) => mb.convertToRestId(id, Office.MailboxEnums.RestVersion.v2_0);
  const { lijst, melding } = await leesSelectie();
  const isMail = (i) => !i.itemType || String(i.itemType).toLowerCase() === "message";
  const ids = lijst.filter((i) => isMail(i) && i.itemId).map((i) => naarRest(i.itemId));
  if (ids.length) return ids;
  if (mb.item?.itemId) return [naarRest(mb.item.itemId)];
  const via = [...new Set([...lijst.map((i) => i.internetMessageId), mb.item?.internetMessageId].filter(Boolean))].slice(0, MAX_MAILS);
  const gevonden = (await Promise.all(via.map((m) => g.zoekMailId(m).catch(() => null)))).filter(Boolean);
  selectieUitleg = `selectie: ${lijst.length}${lijst.length ? " (" + [...new Set(lijst.map((i) => i.itemType || "geen type"))].join(", ") + ")" : ""}` +
    `${melding ? ", " + melding : ""}; open mail: ${mb.item ? "zonder ID" : "geen"}`;
  return gevonden;
}

// Net na het openen van het paneel kent Outlook de mail soms nog niet: kort opnieuw proberen
async function geselecteerdeMails(nogGeldig = () => true) {
  for (let poging = 0; ; poging++) {
    const ids = await geselecteerdeMailsNu();
    if (ids.length || poging === 3 || !nogGeldig()) return ids;
    await new Promise((ok) => setTimeout(ok, 700));
  }
}

// Fase 1 (snel): mail en lijst met bijlagen ophalen, voorstel op basis van onderwerp, tekst en bestandsnamen.
// Ook gebruikt door het sleepvenster (mail uit de nieuwe Outlook gesleept).
async function analyseerMailRest(restId) {
  const { mail, bijlagen } = await g.haalMail(restId);
  const bruikbaar = bijlagen.filter((b) => b["@odata.type"] !== "#microsoft.graph.referenceAttachment");
  const geanalyseerd = bruikbaar.map((b) => {
    const isItem = b["@odata.type"] === "#microsoft.graph.itemAttachment";
    const naam = isItem && !/\.(eml|msg)$/i.test(b.name) ? b.name + ".eml" : b.name;
    const handtekening = isHandtekening(b.isInline, b.contentType, b.size, b.name);
    return { id: b.id, naam, contentId: (b.contentId || "").replace(/^<|>$/g, ""), extensie: extensieVan(naam), grootte: b.size, isInline: b.isInline, contentType: b.contentType,
      isItem, handtekening, inhoud: "", grootFormaat: false, buffer: null,
      teLezen: !isItem && !handtekening && b.size <= MAX_ANALYSE && /\.(pdf|docx?m?|dotx|xlsx|xlsm|pptx|txt|csv|eml|html?|xml)$/i.test(naam) };
  });
  // Grote beelden: staan ze in de mail onder de groet, dan zijn het banners uit de handtekening
  const twijfel = geanalyseerd.filter((b) => !b.handtekening && b.contentId && S.isBeeld(b));
  if (twijfel.length) {
    try {
      const inHandtekening = S.beeldenInHandtekening(await g.haalMailHtml(restId), twijfel.map((b) => b.contentId));
      for (const b of twijfel) if (inHandtekening.has(b.contentId.toLowerCase())) { b.handtekening = true; b.teLezen = false; }
    } catch (e) { console.warn("Plaats van de beelden in de mail niet kunnen bepalen", e); }
  }
  const a = { restId, mail, geanalyseerd, afzenderEmail: mail.from?.emailAddress?.address || "" };
  berekenVoorstel(a);
  return a;
}

function berekenVoorstel(a) {
  a.voorstel = stelMetadataVoor(
    { onderwerp: a.mail.subject, inhoud: a.mail.body?.content || "", afzenderEmail: a.afzenderEmail },
    a.geanalyseerd, config, bekendeCodes
  );
  const bezig = a.geanalyseerd.map((b) => b.teLezen && !b.gelezen);
  a.voorstel.bijlagen.forEach((v, i) => { v.bezig = bezig[i]; });
  a.bestemming = bepaalBestemming(a.mail.subject, a.mail.body?.content || "", a.geanalyseerd, a.voorstel);
}

// Team/kanaal voorstellen: projectnummer → dossiernummer → projectnaam of plaats
function bepaalBestemming(onderwerp, inhoud, geanalyseerd, voorstel) {
  // Handtekening (naam, adres, logo's) telt niet mee: anders stuurt de eigen naam of vestigingsplaats het voorstel
  geanalyseerd = geanalyseerd.filter((b) => !b.handtekening);
  const sterk = [onderwerp, ...geanalyseerd.map((b) => b.naam)];
  const zwak = [S.zonderHandtekening(zonderGeschiedenis(inhoud)), ...geanalyseerd.map((b) => (b.inhoud || "").slice(0, 3000))];
  return stelBestemmingVoor(voorstel.mail.projectnummer, teams, [[], []], config) // enkel op projectnummer
    || H.teamMetCode(H.zoekDossiernummers([...sterk, inhoud, ...geanalyseerd.map((b) => b.inhoud || "")].join(" "), config), teams)
    || H.zoekOpUniekeNaam(teams, sterk, zwak, config)
    || zoekOpNaam(teams, [sterk, zwak], config);
}

// Logo's en iconen uit handtekeningen: klein. Foto's die in de mailtekst geplakt zijn (groot) zijn wel bijlagen.
// Ook contactkaarten (.vcf) en beelden met een typische naam (image001.png, facebook_…, linkedin_…, logo…) tellen mee.
const HANDTEKENING_NAAM = /^(image\d{3}\.|outlook-|facebook|linkedin|instagram|twitter|youtube|tiktok|whatsapp|logo|banner|signature|handtekening|icon|110_|vwbouw_|jamec_|jaraco_)/i;
function isHandtekening(inline, contentType, grootte, naam = "") {
  if (/\.vcf$/i.test(naam) || /vcard/i.test(contentType || "")) return true;
  const beeld = /^image\//.test(contentType || "") || /\.(png|jpe?g|gif|bmp|emz|wmz)$/i.test(naam);
  if (beeld && HANDTEKENING_NAAM.test(naam) && grootte < 300000) return true;
  if (beeld && S.heeftHandtekeningNaam(naam)) return true;
  // Banners in handtekeningen kunnen tot ~200 kB zijn; geplakte foto's zijn bijna altijd groter
  return (beeld && grootte < 30000) || (inline && grootte < 300000);
}

// Fase 2: bijlagen downloaden en lezen (gelijktijdig, maximaal 4 tegelijk)
async function leesBijlagen(a) {
  const wachtrij = a.geanalyseerd.filter((b) => b.teLezen && !b.gelezen);
  const werker = async () => {
    for (let b = wachtrij.shift(); b; b = wachtrij.shift()) {
      try {
        b.buffer = await g.haalBijlage(a.restId, b.id);
        Object.assign(b, await haalTekst(b.naam, b.buffer));
      } catch (e) { console.warn("Bijlage niet gelezen", b.naam, e); }
      b.gelezen = true;
    }
  };
  await Promise.all([werker(), werker(), werker(), werker()]);
  berekenVoorstel(a);
}

// ---------- Herkenning via het archief: zelfde mailgesprek of map met het dossiernummer ----------

async function zoekVroegereBestemming({ conversationId, onderwerp, teksten }) {
  // 1. Zelf eerder een mail uit dit gesprek opgeslagen (op deze pc)
  const bewaard = H.leesGesprek(conversationId);
  if (bewaard) return { ...bewaard, reden: "zelfde mailgesprek als een eerder opgeslagen mail" };

  // 2. Iemand anders sloeg een mail uit dit gesprek al op: zoeken op onderwerp
  const kern = H.onderwerpKern(onderwerp || "");
  if (kern.replace(/[^A-Za-z0-9]/g, "").length >= 6) {
    const naam = veiligeBestandsnaam(kern).replace(/"/g, " ");
    const doel = H.normaal(naam);
    const hits = await g.zoekInArchief(`filename:"${naam}" filetype:eml`, 15).catch((e) => { console.warn(e); return []; });
    for (const hit of hits.filter((h) => H.normaal(h.name).includes(doel))) {
      const b = await bestemmingVanUrl(hit, { isMap: false });
      if (b) return { ...b, reden: `zelfde mailgesprek: "${hit.name}" staat al hier` };
    }
  }

  // 3. Map met het dossiernummer (bv. JAR2026048) in een team
  for (const code of H.zoekDossiernummers(teksten.join(" "), config).slice(0, 3)) {
    const hits = await g.zoekInArchief(`IsContainer:true "${code}"`, 15).catch(() => []);
    for (const hit of hits.filter((h) => h.name.toUpperCase().includes(code))) {
      const b = await bestemmingVanUrl(hit, { isMap: true });
      if (b) return { ...b, submap: "", reden: `map met dossiernummer ${code} gevonden` };
    }
  }
  return null;
}

// Webadres van een gevonden bestand/map omzetten naar team + kanaal + submap (of een OneDrive-map)
async function bestemmingVanUrl(hit, { isMap }) {
  let url;
  try { url = decodeURIComponent(hit.webUrl); } catch { url = hit.webUrl; }
  const delen = url.split("/"); // https:, "", host, sites, SITE, BIBLIOTHEEK, ...
  const rest = delen.slice(6);
  const mapDelen = isMap ? rest : rest.slice(0, -1);
  if (/-my\.sharepoint\.com$/i.test(delen[2] || "")) {
    if (!hit.driveId) return null;
    return { soort: "onedrive", driveId: hit.driveId, itemId: isMap ? hit.id : hit.parentId,
      label: mapDelen.slice(-2).join(" › ") || "OneDrive", submap: "" };
  }
  if (!/^(sites|teams)$/i.test(delen[3] || "")) return null;
  const plat = (t) => H.normaal(t).replace(/[^a-z0-9]/g, "");
  const site = plat(delen[4]);
  const kandidaten = teams
    .map((t) => ({ t, n: plat(t.displayName) }))
    .filter((x) => x.n && (x.n === site || x.n.startsWith(site) || site.startsWith(x.n)))
    .sort((a, b) => (b.n === site) - (a.n === site))
    .slice(0, 3);
  const siteUrl = delen.slice(0, 5).join("/").toLowerCase();
  for (const { t } of kandidaten) {
    let echte;
    try { echte = decodeURIComponent(await g.siteVanTeam(t.id)).toLowerCase(); } catch { continue; }
    if (echte !== siteUrl) continue;
    const kanalen = await laadKanalen(t.id);
    const eerste = mapDelen[0] || "";
    const k = kanalen.find((c) => plat(c.displayName) === plat(eerste)) ||
      (/^(general|algemeen)$/i.test(eerste) ? kanalen.find((c) => /^(general|algemeen)$/i.test(c.displayName)) : null);
    return { soort: "teams", teamId: t.id, kanaalId: k?.id || null, submap: k ? mapDelen.slice(1).join("/") : "" };
  }
  return null;
}

async function laadMail(gegevenRestIds = null) {
  const mijnLading = ++laadTeller;
  toonFormulier();
  if (SLEEPMODUS) { clearTimeout(klaarTimer); $("sleepzone").hidden = true; meldGrootte("groot"); }
  $("resultaat").innerHTML = "";
  $("items").innerHTML = "";
  huidig = null;
  bestemmingHandmatig = false;

  let ids = gegevenRestIds || await geselecteerdeMails(() => mijnLading === laadTeller);
  if (mijnLading !== laadTeller) return;
  if (!ids.length) { status(`Selecteer een e-mail. Staat er al een mail open, klik die dan opnieuw aan. (Outlook meldt ${selectieUitleg})`); return; }
  const teVeel = ids.length > MAX_MAILS;
  ids = ids.slice(0, MAX_MAILS);

  // Fase 1: mails ophalen (snel), formulier meteen tonen
  status(ids.length > 1 ? `${ids.length} e-mails ophalen…` : "E-mail ophalen…");
  const analyses = await Promise.all(ids.map(analyseerMailRest));
  if (mijnLading !== laadTeller) return; // intussen andere selectie

  huidig = { items: [], groepen: [] };
  for (const [n, a] of analyses.entries()) toonMailGroep(a, n, analyses.length);
  laatsteAnalyses = analyses;
  const eerste = analyses[0];
  huidig.eerste = eerste;
  await pasMeestVoorkomendeToe(analyses);
  if (modus === "onedrive") await stelOdMapVoor();
  if (mijnLading !== laadTeller) return;

  const teLezen = analyses.reduce((n, a) => n + a.geanalyseerd.filter((b) => b.teLezen).length, 0);
  status((teLezen ? `Bijlagen lezen (${teLezen})… je kan al kiezen of opslaan.` : "Archief doorzoeken…"));

  // Fase 2a: zelfde mailgesprek / dossiermap al in het archief? (gaat voor op de andere voorstellen)
  let vroeger = null;
  try {
    vroeger = await zoekVroegereBestemming({
      conversationId: eerste.mail.conversationId, onderwerp: eerste.mail.subject,
      teksten: [eerste.mail.subject, eerste.mail.body?.content || "", ...eerste.geanalyseerd.map((b) => b.naam)],
    });
  } catch (e) { console.warn("Archief doorzoeken mislukt", e); }
  if (mijnLading !== laadTeller) return;
  if (vroeger && !bestemmingHandmatig) await pasVroegereToe(vroeger, huidig.groepen[0]);

  // Fase 2b: bijlagen lezen en de voorstellen bijwerken (wat je intussen zelf aanpaste blijft staan)
  await Promise.all(analyses.map(async (a, n) => {
    await leesBijlagen(a);
    if (mijnLading !== laadTeller) return;
    const groep = huidig.groepen[n];
    groep.mailItem.werkVoorstelBij(a.voorstel.mail);
    groep.bijlagen.forEach((it, i) => it.werkVoorstelBij(a.voorstel.bijlagen[it.bronIndex ?? i]));
  }));
  if (mijnLading !== laadTeller) return;
  // Nog geen bestemming en nu wel iets herkend in de bijlagen?
  if (!vroeger && !bestemmingHandmatig && !keuzeCompleet()) await pasMeestVoorkomendeToe(analyses);

  const oa = analyses.length === 1 && eerste.voorstel.mail.onderaannemerReden
    ? ` · onderaannemer herkend (${eerste.voorstel.mail.onderaannemerReden})` : "";
  const meer = teVeel ? ` · enkel de eerste ${MAX_MAILS} geselecteerde mails worden getoond` : "";
  status((analyses.length > 1 ? `${analyses.length} e-mails klaar om op te slaan.` : "Klaar om op te slaan.") +
    " Controleer de voorstellen." + oa + meer, teVeel);
}

// De lijst opnieuw tekenen met dezelfde mails (na "toch tonen"); de gekozen bestemming blijft staan
let laatsteAnalyses = [];
async function herteken() {
  const eerste = huidig?.eerste;
  $("items").innerHTML = "";
  huidig = { items: [], groepen: [], eerste };
  for (const [n, a] of laatsteAnalyses.entries()) toonMailGroep(a, n, laatsteAnalyses.length);
  await laadMappen();
}

// Bestemming: het voorstel dat het vaakst voorkomt (bij één mail: dat van die mail)
async function pasMeestVoorkomendeToe(analyses) {
  const tel = new Map();
  for (const a of analyses) {
    if (!a.bestemming) continue;
    const k = a.bestemming.teamId + "|" + (a.bestemming.kanaalId || "");
    tel.set(k, { b: a.bestemming, n: (tel.get(k)?.n || 0) + 1 });
  }
  const best = [...tel.values()].sort((x, y) => y.n - x.n)[0]?.b;
  await pasBestemmingToe(best, analyses[0].voorstel.mail.projectnummer,
    tel.size > 1 ? " · let op: niet alle mails wijzen naar hetzelfde team" : "");
}

// Bestemming uit het archief toepassen (team of OneDrive), met de submap waar het gesprek al stond
async function pasVroegereToe(b, groep) {
  if (b.soort === "sharepoint") {
    if (!$("modusSp")) return;
    await zetModus("sharepoint", { laad: false, bewaar: false });
    if (![...$("spSite").options].some((o) => o.value === b.siteId)) return;
    await kiesSpSite(b.siteId, { bibId: b.driveId });
  } else if (b.soort === "onedrive") {
    await kiesOneDriveMap(b.driveId, b.itemId, b.label);
  } else {
    await zetModus("teams", { stelVoor: false, laad: false, bewaar: false });
    await kiesTeam(b.teamId, b.kanaalId);
    vulProjectnummerVanTeam(b.teamId, b.kanaalId);
  }
  $("bestemmingReden").textContent = "Voorgesteld: " + b.reden;
  if (b.submap && groep?.mailItem && !groep.mailItem.mapHandmatig) {
    groep.mailItem.zetDoorgegeven(b.submap, "zelfde map als eerder in dit gesprek");
    for (const it of groep.bijlagen) if (!it.mapHandmatig) it.zetDoorgegeven(b.submap, "zelfde map als eerder in dit gesprek");
  }
}

function vulProjectnummerVanTeam(teamId, kanaalId) {
  const team = teams.find((t) => t.id === teamId);
  const kanaal = (team?.kanalen || kanaalCache.get(teamId) || []).find((k) => k.id === kanaalId);
  const code = zoekProjectnummers(kanaal?.displayName || "", config)[0] || zoekProjectnummers(team?.displayName || "", config)[0];
  if (!code || !huidig) return;
  for (const it of huidig.items) {
    const veld = it.el.querySelector(".projectnummer");
    if (!veld.value) veld.value = code;
  }
}

async function pasBestemmingToe(best, projectnummer, extra = "") {
  if (best) {
    // Team herkend: naar Teams overschakelen, ook als je de vorige keer in OneDrive opsloeg
    if (modus !== "teams") await zetModus("teams", { stelVoor: false, laad: false, bewaar: false });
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
    if (modus === "sharepoint") $("bestemmingReden").textContent = "SharePoint: laatst gebruikte site.";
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
    bestemmingHandmatig = false;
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
    const best = bepaalBestemming("", "", geanalyseerd, voorstel);
    await pasBestemmingToe(best, projectnummer);
    huidig.eerste = { mail: { subject: geanalyseerd.map((b) => b.naam).join(" "), body: { content: "" } }, geanalyseerd };
    if (modus === "onedrive") await stelOdMapVoor();
    // Geen team herkend: in het archief een map met het dossiernummer zoeken
    if (!best && !bestemmingHandmatig) {
      const vroeger = await zoekVroegereBestemming({ conversationId: "", onderwerp: "",
        teksten: geanalyseerd.map((b) => b.naam + " " + (b.inhoud || "")) }).catch(() => null);
      if (vroeger && mijnLading === laadTeller && !bestemmingHandmatig) await pasVroegereToe(vroeger, null);
    }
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

  const groep = { restId, mailItem: null, bijlagen: [], conversationId: mail.conversationId || "" };
  huidig.groepen.push(groep);

  groep.mailItem = maakItem({
    soort: "mail", restId, groep,
    naam: veiligeBestandsnaam(`${datum} ${mail.subject || "(geen onderwerp)"}`) + ".eml",
    aan: true, voorstel: voorstel.mail, gemeen, doel,
  });
  huidig.items.push(groep.mailItem);

  // Handtekeningen (logo's, sociale media-iconen, contactkaarten) worden niet voorgesteld en niet getoond
  // Achter de vermelding staan de namen, zodat een foto die ten onrechte wegvalt opvalt; "toch tonen" haalt ze terug
  const echte = geanalyseerd.map((b, i) => ({ b, i })).filter(({ b }) => !b.handtekening || a.toonAlles);
  const weggelaten = geanalyseerd.filter((b) => b.handtekening && !a.toonAlles);
  const weg = weggelaten.length;
  const wegTekst = `<span class="reden" title="${esc(weggelaten.map((b) => b.naam).join("\n"))}">· ${weg} handtekeningbeeld(en) weggelaten</span>` +
    ` <button type="button" class="link tochTonen">toch tonen</button>`;

  // Eén vinkje voor alle bijlagen van deze mail; elke bijlage blijft apart aan/uit te zetten
  let alle = null;
  if (echte.length) {
    alle = document.createElement("label");
    alle.className = "alleBijlagen";
    alle.innerHTML = `<input type="checkbox" checked /> Bijlagen opslaan (${echte.length})` +
      (weg ? wegTekst : "");
    doel.appendChild(alle);
  } else if (weg) {
    doel.insertAdjacentHTML("beforeend", `<div class="alleBijlagen geenBijlagen"><span class="reden">Geen bijlagen</span> ${wegTekst}</div>`);
  }
  doel.querySelector(":scope > .alleBijlagen .tochTonen")?.addEventListener("click", (e) => {
    e.preventDefault();
    a.toonAlles = true;
    herteken().catch(toonFout);
  });

  for (const { b, i } of echte) {
    const it = maakItem({
      soort: "bijlage", bron: b, restId, groep,
      naam: veiligeBestandsnaam(b.naam),
      aan: true,
      voorstel: voorstel.bijlagen[i],
      gemeen,
      doel,
    });
    it.bronIndex = i;
    groep.bijlagen.push(it);
    huidig.items.push(it);
  }

  if (alle) {
    const hoofd = alle.querySelector("input");
    const vinkjes = () => groep.bijlagen.map((it) => it.el.querySelector(".aan"));
    const werkBij = () => {
      const aan = vinkjes().filter((v) => v.checked).length;
      hoofd.checked = aan === vinkjes().length;
      hoofd.indeterminate = aan > 0 && aan < vinkjes().length;
    };
    hoofd.addEventListener("change", () => {
      for (const v of vinkjes()) {
        if (v.checked !== hoofd.checked) { v.checked = hoofd.checked; v.dispatchEvent(new Event("change", { bubbles: true })); }
      }
      werkBij();
    });
    for (const v of vinkjes()) v.addEventListener("change", werkBij);
  }
}

function redenTekst(voorstel) {
  return (voorstel.redenen?.length ? "Herkend: " + voorstel.redenen.join(" · ") : "") +
    (voorstel.bron === "overgenomen van mail" ? " (niets eigens herkend, overgenomen van mail)" : "") +
    (voorstel.bezig ? " (bijlage wordt nog gelezen…)" : "");
}

function maakItem({ soort, bron, naam, aan, voorstel, gemeen, doel, restId, groep }) {
  const el = $("itemSjabloon").content.firstElementChild.cloneNode(true);
  const types = [...(voorstel.documenttype || [])];
  const q = (s) => el.querySelector(s);
  // Oudere schermopbouw (bv. drop.html) zonder veld voor de reden van de submap: zelf aanmaken
  if (!q(".submapReden")) q(".submapKeuze")?.closest("label")?.querySelector(".lbl")?.insertAdjacentHTML("beforeend", ' <span class="submapReden"></span>');
  // Submap kiezen via een knop met uitklapbare boom (de keuzelijst zelf blijft verborgen en houdt de waarde bij)
  q(".submapKeuze").classList.add("verborgen");
  q(".submapKeuze").insertAdjacentHTML("afterend", `<button type="button" class="padKnop submapKnop"></button>`);
  q(".submapKeuze").closest("label").insertAdjacentHTML("afterend", `<div class="boomPaneel submapBoom" hidden></div>`);
  q(".submapKnop").addEventListener("click", (e) => { e.preventDefault(); openSubmapBoom(el).catch(toonFout); });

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
  let doorgegeven = null; // submap overgenomen van de mail (of van een ander bestand): gaat voor op het automatische voorstel
  let doorgegevenReden = "";
  const werkMapVoorstelBij = ({ tekenen = true } = {}) => {
    if (mapZelfGekozen) return null;
    if (doorgegeven !== null) {
      q(".submapKeuze").dataset.voorstel = doorgegeven;
      if (tekenen) vulSubmapKeuze(el, doorgegeven);
      q(".submapReden").textContent = doorgegeven ? (doorgegevenReden || (soort === "bijlage" ? "zelfde als mail" : "zelfde als ander bestand")) : "";
      return doorgegeven;
    }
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
  q(".reden").textContent = redenTekst(voorstel);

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
  // Submap doorgeven vanuit de mail: blijft staan, ook als je hierna nog een documenttype toevoegt
  item.resetMap = () => { mapZelfGekozen = false; doorgegeven = null; doorgegevenReden = ""; item.mapHandmatig = false; };
  item.zetDoorgegeven = (waarde, reden = "") => { doorgegeven = waarde || ""; doorgegevenReden = reden; werkMapVoorstelBij(); };

  // Wat je zelf aanpast, wordt niet meer overschreven door de voorstellen die later binnenkomen (bijlagen gelezen)
  const aangeraakt = new Set();
  q(".projectnummer").addEventListener("input", () => aangeraakt.add("project"));
  q(".onderaannemer").addEventListener("input", () => aangeraakt.add("oa"));
  q(".nieuwType").addEventListener("change", () => aangeraakt.add("types"));
  q(".chips").addEventListener("click", () => aangeraakt.add("types"));
  item.werkVoorstelBij = (v) => {
    if (!v) return;
    if (!aangeraakt.has("types")) { types.splice(0, types.length, ...(v.documenttype || [])); tekenChips(); }
    if (!aangeraakt.has("project") && v.projectnummer) q(".projectnummer").value = v.projectnummer;
    if (!aangeraakt.has("oa") && v.onderaannemer) q(".onderaannemer").value = v.onderaannemer;
    q(".reden").textContent = redenTekst(v);
  };
  if (soort === "mail" || !groep?.mailItem) {
    q(".kopieer").remove();
  } else {
    q(".kopieer").addEventListener("click", () => {
      const m = groep.mailItem;
      const v = (sel) => m.el.querySelector(sel).value.trim();
      // Enkel aanvullen: wat je bij de bijlage al invulde blijft staan als de mail dat veld leeg heeft
      for (const t of m.types) if (t !== config.mailCategorie && !types.includes(t)) types.push(t);
      for (const veld of [".projectnummer", ".onderaannemer", ".opmerking"]) if (v(veld)) q(veld).value = v(veld);
      // Submap van de mail overnemen
      item.mapHandmatig = false;
      mapZelfGekozen = false;
      doorgegeven = leesSubmap(m.el);
      tekenChips();
      aangeraakt.add("types"); aangeraakt.add("project"); aangeraakt.add("oa");
      q(".kopieer").textContent = "✓ Metadata van mail overgenomen";
      setTimeout(() => { q(".kopieer").textContent = "Metadata van mail overnemen"; }, 2500);
    });
  }
  (doel || $("items")).appendChild(el);
  return item;
}

// Sleepvenster: de submap die je bij een bestand kiest, geldt ook voor de bestanden die je nog niet zelf aanpaste
function geefSubmapDoorVanBestand(bron) {
  const waarde = leesSubmap(bron.el);
  for (const b of bron.groep?.bijlagen || []) {
    if (b !== bron && !b.mapHandmatig) b.zetDoorgegeven(waarde);
  }
}

// Submap van de mail overnemen in de bijlagen van dezelfde mail (behalve die je zelf aanpaste)
function geefSubmapDoor(groep) {
  if (!groep?.mailItem) return;
  const waarde = leesSubmap(groep.mailItem.el);
  for (const b of groep.bijlagen) {
    if (!b.mapHandmatig) b.zetDoorgegeven(waarde);
  }
}

// ---------- Opslaan ----------

async function opslaan() {
  if (!huidig) return;
  if (!keuzeCompleet()) {
    status(modus === "teams" ? "Kies eerst een team en kanaal." : modus === "sharepoint" ? "Kies eerst een SharePoint-site." : "OneDrive is nog niet geladen.", true);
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
    else if (modus === "sharepoint") bewaarVorigeSp();
    else bewaarVorigeOd();
    // Onthouden waar dit mailgesprek staat: een volgende mail uit hetzelfde gesprek gaat naar dezelfde plaats
    const plek = modus === "teams"
      ? { soort: "teams", teamId: $("team").value, kanaalId: $("kanaal").value }
      : modus === "sharepoint"
      ? { soort: "sharepoint", siteId: $("spSite").value, driveId: map.driveId }
      : { soort: "onedrive", driveId: map.driveId, itemId: map.itemId, label: $("odMap").selectedOptions[0]?.textContent || "OneDrive" };
    for (const groep of huidig.groepen || []) {
      const v = verslag.find((x) => x.item === groep.mailItem && x.url);
      if (v && groep.conversationId) H.bewaarGesprek(groep.conversationId, { ...plek, submap: leesSubmap(groep.mailItem.el) });
    }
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
