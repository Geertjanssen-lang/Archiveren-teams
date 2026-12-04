export const VERSIE = "1.3";

// Onderdelen laden met hetzelfde versienummer als dit bestand (geen oude kopieën uit de cache)
const V = new URL(import.meta.url).search;
const g = await import("./graph.js" + V);
const { stelMetadataVoor, stelBestemmingVoor, veiligeBestandsnaam, zoekProjectnummers, zonderGeschiedenis } = await import("./classify.js" + V);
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

Office.onReady(() => start().catch(toonFout));

function toonFout(e) {
  console.error(e);
  status("Fout: " + (e.message || e), true);
}

async function start() {
  document.querySelector("h1").insertAdjacentHTML("beforeend", ` <span class="versie">v${VERSIE}</span>`);
  status("Configuratie laden…");
  config = await (await fetch("config.json", { cache: "no-store" })).json();

  if (!Office.context.requirements.isSetSupported("NestedAppAuth", "1.1")) {
    throw new Error("Deze Outlook-versie ondersteunt de aanmelding niet. Werk Outlook bij of gebruik de nieuwe Outlook / Outlook op het web.");
  }
  await g.initAuth(config.clientId, config.tenantId, Office.context.mailbox.userProfile.emailAddress);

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
  $("opslaan").addEventListener("click", () => opslaan().catch(toonFout));

  $("lijstCategorieen").innerHTML = Object.keys(config.categorieen).map((c) => `<option value="${esc(c)}">`).join("");
  $("lijstOnderaannemers").innerHTML = (config.onderaannemers || []).map((o) => `<option value="${esc(o.naam)}">`).join("");

  // Bij een vastgezet paneel: nieuwe mail geselecteerd → opnieuw analyseren
  Office.context.mailbox.addHandlerAsync(Office.EventType.ItemChanged, () => laadMail().catch(toonFout));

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
const kanaalMapCache = new Map();
let mappen = [];
let mappenTeller = 0;

async function kanaalMapVan(teamId, kanaalId) {
  const sleutel = teamId + "|" + kanaalId;
  if (!kanaalMapCache.has(sleutel)) kanaalMapCache.set(sleutel, await g.kanaalMap(teamId, kanaalId));
  return kanaalMapCache.get(sleutel);
}

async function laadMappen() {
  const mijn = ++mappenTeller;
  const teamId = $("team").value;
  const kanaalId = $("kanaal").value;
  const items = huidig?.items || [];
  const keuzes = new Map(items.map((it) => [it, leesSubmap(it.el)])); // huidige keuze bewaren
  mappen = [];
  if (teamId && kanaalId) {
    zetMapLaden(true);
    try {
      const map = await kanaalMapVan(teamId, kanaalId);
      const paden = await g.submappen(map.driveId, map.itemId);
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
    mappen.map((p) => `<option value="${esc(p)}">${esc(p.split("/").length > 1 ? "   └ " + p.split("/").pop() : p)}</option>`).join("") +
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

// ---------- Mail analyseren ----------

async function laadMail() {
  const mijnLading = ++laadTeller;
  toonFormulier();
  $("resultaat").innerHTML = "";
  $("items").innerHTML = "";
  const item = Office.context.mailbox.item;
  if (!item) { status("Selecteer een e-mail."); return; }

  status("E-mail lezen…");
  const restId = Office.context.mailbox.convertToRestId(item.itemId, Office.MailboxEnums.RestVersion.v2_0);
  const { mail, bijlagen } = await g.haalMail(restId);

  status(`Bijlagen analyseren (${bijlagen.length})…`);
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
  if (mijnLading !== laadTeller) return; // intussen andere mail geselecteerd

  const afzenderEmail = mail.from?.emailAddress?.address || "";
  const afzender = [mail.from?.emailAddress?.name, afzenderEmail && `<${afzenderEmail}>`].filter(Boolean).join(" ");
  const voorstel = stelMetadataVoor(
    { onderwerp: mail.subject, inhoud: mail.body?.content || "", afzenderEmail },
    geanalyseerd,
    config,
    bekendeCodes
  );

  const datum = lokaleDatum(mail.receivedDateTime);
  const gemeen = { afzender, ontvangen: datum ? datum + "T12:00:00Z" : null };

  huidig = { restId, items: [] };
  huidig.items.push(maakItem({
    soort: "mail",
    naam: veiligeBestandsnaam(`${datum} ${mail.subject || "(geen onderwerp)"}`) + ".eml",
    aan: true,
    voorstel: voorstel.mail,
    gemeen,
  }));
  // Afbeeldingen uit handtekeningen (logo's, sociale media-iconen) apart en dichtgeklapt
  let beeldenGroep = null;
  geanalyseerd.forEach((b, i) => {
    const handtekeningBeeld = b.isInline || (/^image\//.test(b.contentType || "") && b.grootte < 30000);
    if (handtekeningBeeld && !beeldenGroep) {
      beeldenGroep = document.createElement("details");
      beeldenGroep.className = "beelden";
      beeldenGroep.innerHTML = "<summary></summary>";
    }
    huidig.items.push(maakItem({
      soort: "bijlage",
      bron: b,
      naam: veiligeBestandsnaam(b.naam),
      aan: !handtekeningBeeld,
      voorstel: voorstel.bijlagen[i],
      gemeen,
      doel: handtekeningBeeld ? beeldenGroep : null,
    }));
  });
  if (beeldenGroep) {
    beeldenGroep.querySelector("summary").textContent =
      `Afbeeldingen uit handtekening (${beeldenGroep.querySelectorAll(".item").length}) — niet opgeslagen`;
    $("items").appendChild(beeldenGroep);
  }

  // Bestemming voorstellen
  const best = stelBestemmingVoor(voorstel.mail.projectnummer, teams, [
    [mail.subject, ...geanalyseerd.map((b) => b.naam)],
    [zonderGeschiedenis(mail.body?.content || "")],
  ], config);
  if (best) {
    await kiesTeam(best.teamId, best.kanaalId);
    $("bestemmingReden").textContent = "Voorgesteld: " + best.reden;
    // Team gevonden op naam maar geen projectnummer in de mail: neem het nummer uit de team-/kanaalnaam over
    if (!voorstel.mail.projectnummer) {
      const team = teams.find((t) => t.id === best.teamId);
      const kanaal = (team?.kanalen || []).find((k) => k.id === best.kanaalId);
      const code = zoekProjectnummers(kanaal?.displayName || team?.displayName || "", config)[0];
      if (code) {
        for (const it of huidig.items) {
          const veld = it.el.querySelector(".projectnummer");
          if (!veld.value) veld.value = code;
        }
      }
    }
  } else {
    // Geen herkenning: niets vooraf kiezen, om verkeerd opslaan te vermijden
    await kiesTeam("", null);
    $("bestemmingReden").textContent = voorstel.mail.projectnummer
      ? `Geen team gevonden voor ${voorstel.mail.projectnummer} — kies zelf.`
      : "Geen projectnummer van een bestaand team gevonden — kies zelf.";
  }
  const extra = voorstel.mail.onderaannemerReden ? ` · onderaannemer herkend (${voorstel.mail.onderaannemerReden})` : "";
  status(`Klaar om op te slaan. Controleer de voorstellen.${extra}`);
}

function maakItem({ soort, bron, naam, aan, voorstel, gemeen, doel }) {
  const el = $("itemSjabloon").content.firstElementChild.cloneNode(true);
  const types = [...(voorstel.documenttype || [])];
  const q = (s) => el.querySelector(s);

  q(".icoon").textContent = soort === "mail" ? "✉️" : "📎";
  q(".bestandsnaam").value = naam;
  q(".aan").checked = aan;
  el.classList.toggle("uit", !aan);
  q(".aan").addEventListener("change", () => el.classList.toggle("uit", !q(".aan").checked));
  q(".projectnummer").value = voorstel.projectnummer || "";
  q(".onderaannemer").value = voorstel.onderaannemer || "";
  // Submap: voorstel uit config.submappen; keuzelijst wordt gevuld zodra het kanaal gekend is
  const voorstelMap = (config.submappen || {})[types.find((t) => t !== config.mailCategorie)] || "";
  q(".submapKeuze").dataset.voorstel = voorstelMap;
  vulSubmapKeuze(el, voorstelMap);
  q(".submapKeuze").addEventListener("change", () => {
    const nieuw = q(".submapKeuze").value === NIEUW;
    q(".nieuweMap").hidden = !nieuw;
    if (nieuw) q(".nieuweMap").focus();
  });
  q(".reden").textContent =
    (voorstel.redenen?.length ? "Herkend: " + voorstel.redenen.join(" · ") : "") +
    (voorstel.bron === "overgenomen van mail" ? " (niets eigens herkend, overgenomen van mail)" : "");

  const tekenChips = () => {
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

  const item = { soort, bron, el, types, gemeen };
  if (soort === "mail") {
    q(".kopieer").remove();
  } else {
    q(".kopieer").addEventListener("click", () => {
      const m = huidig.items[0];
      types.splice(0, types.length, ...m.types.filter((t) => t !== config.mailCategorie));
      q(".projectnummer").value = m.el.querySelector(".projectnummer").value;
      q(".onderaannemer").value = m.el.querySelector(".onderaannemer").value;
      tekenChips();
    });
  }
  (doel || $("items")).appendChild(el);
  return item;
}

// ---------- Opslaan ----------

async function opslaan() {
  if (!huidig) return;
  const teamId = $("team").value;
  const kanaalId = $("kanaal").value;
  if (!teamId || !kanaalId) { status("Kies eerst een team en kanaal.", true); return; }
  const gekozen = huidig.items.filter((i) => i.el.querySelector(".aan").checked);
  if (!gekozen.length) { status("Niets aangevinkt om op te slaan.", true); return; }

  $("opslaan").disabled = true;
  const verslag = [];
  try {
    status("Bestemming voorbereiden…");
    const map = await kanaalMapVan(teamId, kanaalId);
    const categorieen = [...new Set([config.mailCategorie, ...Object.keys(config.categorieen)])];
    const kolommen = await g.zorgVoorKolommen(map.driveId, categorieen);

    for (const [n, item] of gekozen.entries()) {
      const q = (s) => item.el.querySelector(s);
      const naam = veiligeBestandsnaam(q(".bestandsnaam").value);
      status(`Opslaan ${n + 1}/${gekozen.length}: ${naam}`);
      try {
        const buffer = item.soort === "mail"
          ? await g.haalMailMime(huidig.restId)
          : item.bron.buffer || await g.haalBijlage(huidig.restId, item.bron.id);
        const mapId = await g.zorgVoorMap(map.driveId, map.itemId, leesSubmap(item.el));
        const bestand = await g.upload(map.driveId, mapId, naam, buffer);
        try {
          await g.zetMetadata(map.driveId, bestand.id, kolommen, {
            documenttype: item.types,
            projectnummer: q(".projectnummer").value.trim(),
            onderaannemer: q(".onderaannemer").value.trim(),
            opmerking: q(".opmerking").value.trim(),
            ...item.gemeen,
          });
          verslag.push({ ok: true, item, naam: bestand.name, url: bestand.webUrl, map: leesSubmap(item.el) });
        } catch (e) {
          verslag.push({ ok: false, item, naam: bestand.name, url: bestand.webUrl, fout: "opgeslagen, maar metadata niet gezet: " + e.message });
        }
      } catch (e) {
        verslag.push({ ok: false, item, naam, fout: e.message });
      }
    }
    bewaarVorige(teamId, kanaalId);
  } finally {
    $("opslaan").disabled = false;
  }

  const lijst = (rijen) => "<ul>" + rijen.map((v) =>
    `<li class="${v.ok ? "ok" : "fout"}">${v.url ? `<a href="${esc(v.url)}" target="_blank">${esc(v.naam)}</a>` : esc(v.naam)}` +
    `${v.map ? ` <span class="reden">(${esc(v.map)})</span>` : ""}${v.fout ? " — " + esc(v.fout) : ""}</li>`
  ).join("") + "</ul>";

  const fouten = verslag.filter((v) => !v.ok);
  const goed = verslag.filter((v) => v.ok);
  const teamNaam = $("team").selectedOptions[0]?.textContent || "";
  const kanaalNaam = $("kanaal").selectedOptions[0]?.textContent || "";

  if (!fouten.length) {
    // Alles gelukt: formulier leegmaken en bevestiging tonen
    toonKlaar(goed, teamNaam, kanaalNaam, lijst);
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

function toonKlaar(goed, teamNaam, kanaalNaam, lijst) {
  $("formulier").hidden = true;
  $("items").innerHTML = "";
  $("resultaat").innerHTML = "";
  huidig = null;
  $("klaarTitel").textContent = goed.length === 1 ? "1 bestand opgeslagen" : `${goed.length} bestanden opgeslagen`;
  $("klaarBestemming").textContent = `in ${teamNaam} › ${kanaalNaam}`;
  $("klaarLijst").innerHTML = lijst(goed);
  $("klaar").hidden = false;
  status("Klaar.");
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
