// Zoekpagina: bestanden in de Teams-bibliotheken zoeken op metadata.
// Werkt in een gewone browser (snelkoppeling op het bureaublad / in Verkenner),
// als app of tabblad in Teams, en wordt geopend vanuit de Outlook-knop.

import * as g from "./graph.js";
import { normaliseer } from "./classify.js";

const $ = (id) => document.getElementById(id);
const PAGINA = new URL("zoeken.html", location.href).href.split("?")[0];
const MAX_TONEN = 300;

let config;
let teams = [];
const cache = new Map(); // teamId -> {bestanden, heeftMetadata}
let zoekTeller = 0;
let zoekBezig = false;

function status(tekst, fout = false) {
  $("status").textContent = tekst;
  $("status").classList.toggle("fout", fout);
}

function toonFout(e) {
  console.error(e);
  status("Fout: " + (e.message || e), true);
}

start().catch(toonFout);

// ---------- Opstarten ----------

async function inTeamsStarten() {
  const tj = window.microsoftTeams;
  if (!tj || window.self === window.top) return null; // niet in Teams
  try {
    await Promise.race([
      tj.app.initialize(),
      new Promise((_, nee) => setTimeout(() => nee(new Error("time-out")), 4000)),
    ]);
    return await tj.app.getContext();
  } catch {
    return null;
  }
}

async function start() {
  const param = new URLSearchParams(location.search);
  const teamsContext = await inTeamsStarten();

  // Tabblad toevoegen in een kanaal: enkel de configuratiestap tonen
  if (param.has("config") && teamsContext) {
    toonConfiguratie(teamsContext);
    return;
  }

  status("Configuratie laden…");
  config = await (await fetch("config.json", { cache: "no-store" })).json();

  status("Aanmelden…");
  await g.initAuth(config.clientId, config.tenantId, teamsContext?.user?.userPrincipalName, {
    redirectUri: PAGINA,
    interactie: teamsContext ? "popup" : "redirect",
  });

  status("Teams ophalen…");
  teams = (await g.mijnTeams()).sort((a, b) => a.displayName.localeCompare(b.displayName, "nl"));

  vulKeuzelijsten();

  // Voorinvullen vanuit de link (bv. vanuit Outlook of een kanaaltabblad)
  if (param.get("project")) $("fProject").value = param.get("project");
  if (param.get("type")) $("fType").value = param.get("type");
  const teamId = param.get("team") || teamsContext?.team?.groupId;
  if (teamId && teams.some((t) => t.id === teamId)) $("fTeam").value = teamId;

  let wacht;
  $("filters").addEventListener("submit", (e) => { e.preventDefault(); clearTimeout(wacht); zoek().catch(toonFout); });
  $("wissen").addEventListener("click", () => {
    for (const id of ["fTekst", "fProject", "fOA", "fVan", "fTot"]) $(id).value = "";
    $("fType").value = "";
    $("fSubmap").value = "";
    zoek().catch(toonFout);
  });
  $("vernieuwen").addEventListener("click", () => { cache.clear(); zoek().catch(toonFout); });
  // Na het laden filtert elke wijziging meteen (zonder opnieuw op te halen)
  for (const id of ["fType", "fSubmap", "fTeam", "fVan", "fTot"]) $(id).addEventListener("change", () => zoek().catch(toonFout));
  for (const id of ["fTekst", "fProject", "fOA"]) {
    $(id).addEventListener("input", () => { clearTimeout(wacht); wacht = setTimeout(() => zoek(true).catch(toonFout), 350); });
  }

  $("inhoud").hidden = false;
  const iets = ["fTekst", "fProject", "fOA"].some((id) => $(id).value) || $("fTeam").value;
  if (iets) await zoek();
  else status("Vul een of meer filters in en klik op Zoeken. Met \"Alle teams\" duurt de eerste zoekopdracht wat langer.");
}

function vulKeuzelijsten() {
  const types = [...new Set([config.mailCategorie, ...Object.keys(config.categorieen || {})].filter(Boolean))];
  $("fType").innerHTML = `<option value="">— alle types —</option>` +
    types.map((t) => `<option value="${esc(t)}">${esc(t)}</option>`).join("");
  const mappen = [...new Set(Object.values(config.submappen || {}).filter(Boolean))];
  $("fSubmap").innerHTML = `<option value="">— alle mappen —</option>` +
    mappen.map((m) => `<option value="${esc(m)}">${esc(m)}</option>`).join("");
  $("fTeam").innerHTML = `<option value="">— alle teams —</option>` +
    teams.map((t) => `<option value="${t.id}">${esc(t.displayName)}</option>`).join("");
  $("lijstOA").innerHTML = (config.onderaannemers || []).map((o) => `<option value="${esc(o.naam)}">`).join("");
}

// ---------- Zoeken ----------

/** Welke teams moeten doorzocht worden? */
function teZoekenTeams() {
  if ($("fTeam").value) return teams.filter((t) => t.id === $("fTeam").value);
  // Projectnummer ingevuld en er is een team met dat nummer in de naam: enkel dat team
  const code = $("fProject").value.trim().toUpperCase();
  if (code.length >= 4) {
    const passend = teams.filter((t) => t.displayName.toUpperCase().includes(code));
    const aanbesteding = (config.aanbestedingsTeams || []).map((n) => n.toLowerCase());
    const aanb = teams.filter((t) => aanbesteding.includes(t.displayName.toLowerCase()));
    if (passend.length) return [...passend, ...aanb.filter((t) => !passend.includes(t))];
  }
  return teams;
}

async function laadTeam(team) {
  if (cache.has(team.id)) return cache.get(team.id);
  try {
    const bib = await g.teamBibliotheek(team.id);
    const r = await g.bestandenMetMetadata(bib);
    cache.set(team.id, r);
  } catch (e) {
    console.warn("Team niet doorzocht:", team.displayName, e);
    cache.set(team.id, { bestanden: [], heeftMetadata: false, fout: e.message });
  }
  return cache.get(team.id);
}

async function zoek(enkelUitCache = false) {
  const doel = teZoekenTeams();
  const ontbrekend = doel.filter((t) => !cache.has(t.id));

  if (ontbrekend.length && enkelUitCache) {
    // Tijdens het typen niet alles ophalen; dat gebeurt bij Enter of de knop Zoeken.
    // (Geen teller ophogen: een lopende zoekopdracht mag gewoon afwerken.)
    if (!zoekBezig) status(`Druk op Enter of Zoeken om ${ontbrekend.length} team(s) te doorzoeken.`);
    return;
  }
  const mijnZoek = ++zoekTeller;
  zoekBezig = true;
  try {
    await voerZoekUit(mijnZoek, doel, ontbrekend);
  } finally {
    if (mijnZoek === zoekTeller) zoekBezig = false;
  }
}

async function voerZoekUit(mijnZoek, doel, ontbrekend) {

  // Gelijktijdig ophalen, maar niet meer dan 4 teams tegelijk
  let klaar = doel.length - ontbrekend.length;
  const rij = [...ontbrekend];
  const werker = async () => {
    while (rij.length) {
      const t = rij.shift();
      if (mijnZoek === zoekTeller) status(`Bestanden ophalen… team ${klaar + 1} van ${doel.length}: ${t.displayName}`);
      await laadTeam(t);
      klaar++;
    }
  };
  await Promise.all(Array.from({ length: Math.min(4, rij.length) }, werker));
  if (mijnZoek !== zoekTeller) return; // intussen een nieuwe zoekopdracht

  const f = {
    tekst: normaliseer($("fTekst").value).trim(),
    project: $("fProject").value.trim().toUpperCase(),
    type: normaliseer($("fType").value).trim(),
    submap: normaliseer($("fSubmap").value).trim(),
    oa: normaliseer($("fOA").value).trim(),
    van: $("fVan").value,
    tot: $("fTot").value,
  };

  const treffers = [];
  let zonderMetadata = 0;
  for (const t of doel) {
    const r = cache.get(t.id);
    if (!r) continue;
    if (!r.heeftMetadata) zonderMetadata++;
    for (const b of r.bestanden) if (past(b, f)) treffers.push({ ...b, team: t });
  }
  treffers.sort((a, b) => datumVan(b).localeCompare(datumVan(a)));

  toonResultaten(treffers);
  const fouten = doel.filter((t) => cache.get(t.id)?.fout).length;
  status(
    `${doel.length} team(s) doorzocht.` +
    (zonderMetadata ? ` ${zonderMetadata} team(s) hebben nog geen metadatakolommen (daar wordt enkel op naam en map gezocht).` : "") +
    (fouten ? ` ${fouten} team(s) konden niet gelezen worden.` : ""),
    fouten > 0
  );
}

function datumVan(b) {
  return (b.ontvangen || b.gewijzigd || "").slice(0, 10);
}

function past(b, f) {
  if (f.project && !(b.projectnummer || "").toUpperCase().includes(f.project) && !(b.naam || "").toUpperCase().includes(f.project)) return false;
  if (f.type && !b.documenttype.some((t) => normaliseer(t).trim() === f.type)) return false;
  if (f.submap) {
    const delen = normaliseer(b.map).split("/").map((s) => s.trim());
    if (!delen.includes(f.submap) && !normaliseer(b.map).includes(f.submap)) return false;
  }
  if (f.oa && !normaliseer(b.onderaannemer).includes(f.oa)) return false;
  const d = datumVan(b);
  if (f.van && (!d || d < f.van)) return false;
  if (f.tot && (!d || d > f.tot)) return false;
  if (f.tekst) {
    const hooi = normaliseer([b.naam, b.opmerking, b.afzender, b.projectnummer, b.onderaannemer, b.map, b.documenttype.join(" ")].join(" "));
    // alle woorden moeten voorkomen, in eender welke volgorde
    if (!f.tekst.split(" ").every((w) => hooi.includes(w))) return false;
  }
  return true;
}

// ---------- Tonen ----------

const OFFICE = {
  doc: "ms-word", docx: "ms-word", docm: "ms-word",
  xls: "ms-excel", xlsx: "ms-excel", xlsm: "ms-excel",
  ppt: "ms-powerpoint", pptx: "ms-powerpoint",
};

function icoon(naam) {
  const ext = (naam.split(".").pop() || "").toLowerCase();
  if (ext === "pdf") return "📕";
  if (ext === "eml" || ext === "msg") return "✉️";
  if (OFFICE[ext] === "ms-word") return "📘";
  if (OFFICE[ext] === "ms-excel") return "📗";
  if (OFFICE[ext] === "ms-powerpoint") return "📙";
  if (["dwg", "dxf", "ifc", "rvt", "pln", "skp"].includes(ext)) return "📐";
  if (["jpg", "jpeg", "png", "gif", "heic", "jfif"].includes(ext)) return "🖼️";
  return "📄";
}

function toonResultaten(treffers) {
  $("aantal").textContent = treffers.length
    ? `${treffers.length} bestand(en) gevonden${treffers.length > MAX_TONEN ? ` — de eerste ${MAX_TONEN} worden getoond, verfijn je zoekopdracht` : ""}`
    : "Geen bestanden gevonden met deze filters.";

  $("resultaten").innerHTML = treffers.slice(0, MAX_TONEN).map((b) => {
    const ext = (b.naam.split(".").pop() || "").toLowerCase();
    const app = OFFICE[ext] && b.bestandUrl ? `${OFFICE[ext]}:ofe|u|${volledigGecodeerd(b.bestandUrl)}` : "";
    const mapUrl = b.bestandUrl ? b.bestandUrl.slice(0, b.bestandUrl.lastIndexOf("/")) : "";
    const kanaalpad = b.map.replace(/^General(\/|$)/, "Algemeen$1").split("/").filter(Boolean).join(" › ");
    const meta = [
      b.projectnummer && `<span title="Projectnummer">${esc(b.projectnummer)}</span>`,
      b.onderaannemer && `<span title="Onderaannemer">${esc(b.onderaannemer)}</span>`,
      `<span title="Team › map">${esc(b.team.displayName)}${kanaalpad ? " › " + esc(kanaalpad) : ""}</span>`,
      datumVan(b) && `<span title="${b.ontvangen ? "Ontvangen" : "Gewijzigd"}">${esc(datumVan(b).split("-").reverse().join("/"))}</span>`,
    ].filter(Boolean).join(" · ");
    return `<li class="resultaat">
      <div class="rkop">
        <span class="icoon">${icoon(b.naam)}</span>
        <a href="${esc(b.webUrl)}" target="_blank" rel="noopener" class="rnaam">${esc(b.naam)}</a>
      </div>
      ${b.documenttype.length ? `<div class="chips">${b.documenttype.map((t) => `<span class="chip">${esc(t)}</span>`).join("")}</div>` : ""}
      <div class="rmeta">${meta}</div>
      ${b.opmerking ? `<div class="rmeta">💬 ${esc(b.opmerking)}</div>` : ""}
      <div class="racties">
        <a href="${esc(b.webUrl)}" target="_blank" rel="noopener">Openen</a>
        ${app ? `<a href="${esc(app)}">Openen in ${OFFICE[ext].replace("ms-", "").replace("powerpoint", "PowerPoint").replace("word", "Word").replace("excel", "Excel")}</a>` : ""}
        ${mapUrl ? `<a href="${esc(mapUrl)}" target="_blank" rel="noopener">Map openen</a>` : ""}
      </div>
    </li>`;
  }).join("");
}

// ---------- Tabblad in een Teams-kanaal ----------

function toonConfiguratie(context) {
  const tj = window.microsoftTeams;
  $("configuratie").hidden = false;
  status("");
  const teamId = context.team?.groupId || "";
  const url = PAGINA + (teamId ? "?team=" + encodeURIComponent(teamId) : "");
  tj.pages.config.registerOnSaveHandler((event) => {
    tj.pages.config.setConfig({
      entityId: "archief-zoeken",
      contentUrl: url,
      websiteUrl: url,
      suggestedDisplayName: "Archief zoeken",
    }).then(() => event.notifySuccess(), (e) => event.notifyFailure(e.message));
  });
  tj.pages.config.setValidityState(true);
}

function volledigGecodeerd(url) {
  try { return encodeURI(decodeURI(url)); } catch { return url; }
}

function esc(s) {
  return String(s ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
}
