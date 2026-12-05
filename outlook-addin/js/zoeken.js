// Zoekpagina: bestanden in de Teams-bibliotheken zoeken op metadata.
// Werkt in een gewone browser (snelkoppeling op het bureaublad / in Verkenner),
// als app of tabblad in Teams, en wordt geopend vanuit de Outlook-knop.

import * as g from "./graph.js";
import { normaliseer } from "./classify.js";

const $ = (id) => document.getElementById(id);
const PAGINA = new URL("zoeken.html", location.href).href.split("?")[0]; // adres zonder parameters

let config;
let teams = [];
let zoekTeller = 0;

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
  // In Teams: aanmelden via Teams zelf. In een gewone browser: Microsoft-aanmelding (blijft onthouden).
  await g.initAuth(config.clientId, config.tenantId, teamsContext?.user?.userPrincipalName, { inOutlook: !!teamsContext });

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
  // Na het laden filtert elke wijziging meteen (zonder opnieuw op te halen)
  for (const id of ["fType", "fSubmap", "fTeam", "fVan", "fTot"]) $(id).addEventListener("change", () => zoek().catch(toonFout));
  for (const id of ["fTekst", "fProject", "fOA"]) {
    $(id).addEventListener("input", () => { clearTimeout(wacht); wacht = setTimeout(() => zoek().catch(toonFout), 400); });
  }

  $("inhoud").hidden = false;
  const iets = ["fTekst", "fProject", "fOA"].some((id) => $(id).value) || $("fTeam").value;
  if (iets) await zoek();
  else status("Vul een of meer filters in. De resultaten verschijnen terwijl je typt.");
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
// Via de zoekindex van Microsoft 365: één vraag voor alle teams, antwoord meestal binnen een seconde.

const PER_KEER = 100;   // eerst de 100 nieuwste tonen; "Meer tonen" haalt de volgende op
const MAX_FILTER = 500; // bij filters op submap of datum (gebeuren na het ophalen) dieper zoeken

function zoekveld(naam) {
  return (config.zoekvelden || {})[naam] || "";
}

// Tekst veilig in een KQL-vraag zetten
function kqlTekst(s) {
  return '"' + String(s).replace(/"/g, " ").trim() + '"';
}

// Eén zoekterm; met voorvoegsel vindt "dakwerk" ook "dakwerken"
function term(w, voorvoegsel = true) {
  const s = String(w).trim();
  if (/^[\p{L}\p{N}_][\p{L}\p{N}_.-]*$/u.test(s) && !/^(AND|OR|NOT|NEAR|ONEAR|XRANK|WORDS)$/i.test(s)) {
    return voorvoegsel ? s + "*" : s;
  }
  return kqlTekst(s);
}

async function bouwVraag(f) {
  const delen = ["IsDocument:1"];
  if (config.zoekBereik) delen.push(`Path:${kqlTekst(config.zoekBereik)}`);
  if ($("fTeam").value) delen.push(`Path:${kqlTekst(await g.siteVanTeam($("fTeam").value))}`);
  for (const w of f.woorden) delen.push(term(w));
  if (f.project) {
    const v = zoekveld("projectnummer");
    delen.push(v ? `(${v}:${term(f.project)} OR ${term(f.project, false)})` : term(f.project, false));
  }
  if (f.type) {
    const v = zoekveld("documenttype");
    delen.push(v ? `${v}:${kqlTekst(f.type)}` : kqlTekst(f.type));
  }
  if (f.oa) {
    const v = zoekveld("onderaannemer");
    const oa = f.oa.split(/\s+/)[0]; // eerste woord van de naam, als voorvoegsel
    delen.push(v ? `(${v}:${term(oa)} OR ${kqlTekst(f.oa)})` : kqlTekst(f.oa));
  }
  return delen.join(" AND ");
}

function leesVeld(hit, naam) {
  const v = zoekveld(naam);
  return v ? hit.velden[v.toLowerCase()] : undefined;
}

function alsLijst(w) {
  if (!w) return [];
  if (Array.isArray(w)) return w.map(String).filter(Boolean);
  return String(w).split(/;#|;|\n/).map((x) => x.trim()).filter(Boolean);
}

/** Zoekresultaat omzetten naar wat de lijst toont. */
function naarBestand(h) {
  let pad = h.pad;
  try { pad = decodeURI(pad); } catch {}
  let site = h.siteUrl;
  try { site = decodeURI(site); } catch {}
  const rest = site && pad.toLowerCase().startsWith(site.toLowerCase()) ? pad.slice(site.length) : pad;
  const delen = rest.split("/").filter(Boolean);
  delen.shift(); // naam van de documentbibliotheek
  delen.pop();   // bestandsnaam
  const ontvangen = leesVeld(h, "ontvangen");
  const ext = (h.naam.split(".").pop() || "").toLowerCase();
  return {
    naam: h.naam,
    map: delen.join("/"),
    team: { displayName: h.siteNaam || (delen.length ? "" : site) },
    webUrl: OFFICE[ext] ? h.pad + (h.pad.includes("?") ? "&" : "?") + "web=1" : h.webUrl,
    bestandUrl: h.pad,
    gewijzigd: h.gewijzigd || "",
    ontvangen: ontvangen ? String(Array.isArray(ontvangen) ? ontvangen[0] : ontvangen) : "",
    documenttype: alsLijst(leesVeld(h, "documenttype")),
    projectnummer: alsLijst(leesVeld(h, "projectnummer"))[0] || "",
    onderaannemer: alsLijst(leesVeld(h, "onderaannemer"))[0] || "",
    afzender: alsLijst(leesVeld(h, "afzender"))[0] || "",
    opmerking: alsLijst(leesVeld(h, "opmerking"))[0] || "",
  };
}

async function zoek() {
  const mijnZoek = ++zoekTeller;
  const f = {
    woorden: $("fTekst").value.trim().split(/\s+/).filter(Boolean),
    project: $("fProject").value.trim().toUpperCase(),
    type: $("fType").value.trim(),
    submap: normaliseer($("fSubmap").value).trim(),
    oa: $("fOA").value.trim(),
    van: $("fVan").value,
    tot: $("fTot").value,
  };
  if (!f.woorden.length && !f.project && !f.type && !f.oa && !f.submap && !$("fTeam").value && !f.van && !f.tot) {
    $("resultaten").innerHTML = "";
    $("aantal").textContent = "";
    status("Vul een of meer filters in.");
    return;
  }

  status("Zoeken…");
  huidigeZoek = { mijnZoek, f, kql: await bouwVraag(f), gevonden: [], meer: true };
  await haalVolgende(f.submap || f.van || f.tot ? MAX_FILTER : PER_KEER);
}

let huidigeZoek = null;

async function haalVolgende(totAantal) {
  const z = huidigeZoek;
  const extra = Object.values(config.zoekvelden || {}).filter(Boolean);
  while (z.meer && z.gevonden.length < totAantal) {
    const r = await g.zoekBestanden(z.kql, extra, { van: z.gevonden.length, aantal: Math.min(PER_KEER, totAantal - z.gevonden.length) });
    if (z.mijnZoek !== zoekTeller) return; // intussen een nieuwe zoekopdracht
    z.gevonden.push(...r.hits);
    z.meer = r.meer && r.hits.length > 0;
  }
  const treffers = z.gevonden.map(naarBestand).filter((b) => past(b, z.f));
  treffers.sort((a, b) => datumVan(b).localeCompare(datumVan(a)));
  toonResultaten(treffers, z.meer);
  status("");
}

function datumVan(b) {
  return (b.ontvangen || b.gewijzigd || "").slice(0, 10);
}

// Filters die de zoekindex niet zelf kan doen: submap (deel van het pad) en datum
function past(b, f) {
  if (f.submap) {
    const pad = normaliseer(b.map);
    if (!pad.split("/").map((s) => s.trim()).includes(f.submap) && !pad.includes(f.submap)) return false;
  }
  const d = datumVan(b);
  if (f.van && (!d || d < f.van)) return false;
  if (f.tot && (!d || d > f.tot)) return false;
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

function toonResultaten(treffers, meer = false) {
  $("aantal").innerHTML = treffers.length
    ? (meer ? `De ${treffers.length} nieuwste bestanden — <button type="button" id="meerTonen" class="link">meer tonen</button> of verfijn je zoekopdracht`
            : `${treffers.length} bestand(en) gevonden`)
    : "Geen bestanden gevonden met deze filters.";
  $("meerTonen")?.addEventListener("click", () => {
    status("Meer ophalen…");
    haalVolgende(huidigeZoek.gevonden.length + PER_KEER).catch(toonFout);
  });

  $("resultaten").innerHTML = treffers.map((b) => {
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
