// Aanmelden (nested app authentication) en Microsoft Graph / SharePoint-aanroepen.

import * as msal from "https://cdn.jsdelivr.net/npm/@azure/msal-browser@4/+esm";

const GRAPH = "https://graph.microsoft.com/v1.0";
export const GRAPH_SCOPES = [
  "User.Read",
  "Mail.Read",
  "Team.ReadBasic.All",
  "Channel.ReadBasic.All",
  "Files.ReadWrite.All",
  "Sites.Manage.All",
];

let pca;
let loginHint;
let account = null;
let binnenOutlook = true;

/**
 * Binnen Outlook: aanmelden via Outlook zelf (nested app authentication).
 * Buiten Outlook (sleepvenster): gewone Microsoft-aanmelding met doorverwijzing; blijft onthouden.
 */
export async function initAuth(clientId, tenantId, hint, { inOutlook = true } = {}) {
  loginHint = hint;
  binnenOutlook = inOutlook;
  const auth = { clientId, authority: `https://login.microsoftonline.com/${tenantId || "organizations"}` };
  if (inOutlook) {
    pca = await msal.createNestablePublicClientApplication({ auth });
    return;
  }
  pca = await msal.createStandardPublicClientApplication({
    auth: { ...auth, redirectUri: location.origin + location.pathname },
    cache: { cacheLocation: "localStorage" },
  });
  const terug = await pca.handleRedirectPromise();
  account = terug?.account || pca.getAllAccounts()[0] || null;
  if (!account) {
    await pca.loginRedirect({ scopes: GRAPH_SCOPES });
    await new Promise(() => {}); // pagina gaat naar het aanmeldscherm
  }
  pca.setActiveAccount(account);
}

async function token(scopes) {
  if (!binnenOutlook) {
    try {
      return (await pca.acquireTokenSilent({ scopes, account })).accessToken;
    } catch {
      await pca.acquireTokenRedirect({ scopes, account });
      await new Promise(() => {});
    }
  }
  const req = { scopes, loginHint };
  try {
    return (await pca.acquireTokenSilent(req)).accessToken;
  } catch {
    return (await pca.acquireTokenPopup(req)).accessToken;
  }
}

export const aangemeldAls = () => account?.username || "";

const wacht = (ms) => new Promise((r) => setTimeout(r, ms));

async function verzoek(url, { method = "GET", body, headers = {}, scopes = GRAPH_SCOPES, soort = "json" } = {}) {
  for (let poging = 0; poging < 4; poging++) {
    const h = { Authorization: "Bearer " + (await token(scopes)), ...headers };
    let payload = body;
    if (body && !(body instanceof ArrayBuffer) && !(body instanceof Uint8Array) && typeof body !== "string") {
      h["Content-Type"] = "application/json";
      payload = JSON.stringify(body);
    }
    const res = await fetch(url.startsWith("http") ? url : GRAPH + url, { method, headers: h, body: payload });
    if (res.status === 429 || res.status === 503 || res.status === 504) {
      await wacht((Number(res.headers.get("Retry-After")) || 2 ** poging) * 1000);
      continue;
    }
    if (!res.ok) {
      let detail = "";
      try { detail = (await res.json()).error?.message || ""; } catch {}
      const fout = new Error(`${method} ${url.split("?")[0]} → ${res.status} ${detail}`);
      fout.status = res.status;
      throw fout;
    }
    if (res.status === 204) return null;
    return soort === "buffer" ? res.arrayBuffer() : res.json();
  }
  throw new Error("Microsoft 365 antwoordt niet (te veel verzoeken). Probeer zo dadelijk opnieuw.");
}

async function alles(url) {
  const items = [];
  let volgende = url;
  while (volgende) {
    const r = await verzoek(volgende);
    items.push(...(r.value || []));
    volgende = r["@odata.nextLink"];
  }
  return items;
}

// ---------- Mail ----------

export async function haalMail(restId) {
  const id = encodeURIComponent(restId);
  const mail = await verzoek(`/me/messages/${id}?$select=subject,from,receivedDateTime,body,internetMessageId,conversationId`, {
    headers: { Prefer: 'outlook.body-content-type="text"' },
  });
  const bijlagen = await alles(`/me/messages/${id}/attachments?$select=id,name,size,contentType,isInline,microsoft.graph.fileAttachment/contentId`)
    .catch(() => alles(`/me/messages/${id}/attachments?$select=id,name,size,contentType,isInline`));
  return { mail, bijlagen };
}

// Graph-ID van een mail opzoeken via zijn wereldwijde ID (internetMessageId)
export async function zoekMailId(internetMessageId) {
  const filter = encodeURIComponent(`internetMessageId eq '${internetMessageId.replace(/'/g, "''")}'`);
  return (await verzoek(`/me/messages?$filter=${filter}&$select=id&$top=1`)).value?.[0]?.id || null;
}

// Mailtekst met opmaak: nodig om te zien waar een beeld in de mail staat
export async function haalMailHtml(restId) {
  return (await verzoek(`/me/messages/${encodeURIComponent(restId)}?$select=body`, {
    headers: { Prefer: 'outlook.body-content-type="html"' },
  })).body?.content || "";
}

export const haalMailMime = (restId) =>
  verzoek(`/me/messages/${encodeURIComponent(restId)}/$value`, { soort: "buffer" });

export const haalBijlage = (restId, bijlageId) =>
  verzoek(`/me/messages/${encodeURIComponent(restId)}/attachments/${encodeURIComponent(bijlageId)}/$value`, { soort: "buffer" });

// ---------- Teams ----------

export const mijnTeams = () => alles("/me/joinedTeams?$select=id,displayName");

export const kanalen = (teamId) => alles(`/teams/${teamId}/channels?$select=id,displayName,membershipType`);

export async function kanaalMap(teamId, kanaalId) {
  const f = await verzoek(`/teams/${teamId}/channels/${kanaalId}/filesFolder`);
  return { driveId: f.parentReference.driveId, itemId: f.id, webUrl: f.webUrl };
}

/**
 * Kanaalmap als Teams die nog niet gekoppeld heeft (nieuw team: tabblad "Bestanden" nog nooit geopend).
 * Zoekt in de documentbibliotheek van het team de map met de naam van het kanaal en maakt ze aan als ze ontbreekt.
 * Zo werkt Teams later met dezelfde map verder.
 */
export async function kanaalMapViaBibliotheek(teamId, kanaalNaam) {
  const drive = await verzoek(`/groups/${teamId}/drive?$select=id`);
  const mapId = await zorgVoorMap(drive.id, "root", kanaalNaam);
  const m = await verzoek(`/drives/${drive.id}/items/${mapId}?$select=id,webUrl`);
  return { driveId: drive.id, itemId: m.id, webUrl: m.webUrl };
}

// ---------- OneDrive van de gebruiker ----------

export async function mijnOneDrive() {
  const r = await verzoek("/me/drive/root?$select=id,webUrl,parentReference");
  return { driveId: r.parentReference.driveId, itemId: r.id, webUrl: r.webUrl };
}

/** Mappen in de OneDrive van collega's die met jou gedeeld zijn (via Microsoft Search). */
async function gedeeldeMappenViaZoeken(mijnWebUrl) {
  const m = /^(https:\/\/[^/]+-my\.sharepoint\.com)(\/personal\/[^/]+)/i.exec(mijnWebUrl || "");
  if (!m) return [];
  const [, host, mijnPad] = m;
  // Eigen OneDrive uitsluiten, anders vullen je eigen mappen alle zoekresultaten en zie je geen gedeelde mappen
  const kql = `IsContainer:true path:"${host}/personal/" -path:"${host}${mijnPad}"`;
  const hits = [];
  for (let van = 0; van < 1000; van += 200) {
    const r = await verzoek("/search/query", {
      method: "POST",
      body: { requests: [{ entityTypes: ["driveItem"], query: { queryString: kql }, from: van, size: 200 }] },
    });
    const c = r.value?.[0]?.hitsContainers?.[0] || {};
    hits.push(...(c.hits || []));
    if (!c.moreResultsAvailable || !(c.hits || []).length) break;
  }
  const uniek = new Set();
  const mappen = hits
    .map((h) => h.resource)
    .filter((x) => x?.webUrl && !uniek.has(x.webUrl) && uniek.add(x.webUrl))
    .filter((x) => x?.webUrl && x.parentReference?.driveId && !/\/Forms\//i.test(x.webUrl) &&
      !x.webUrl.toLowerCase().startsWith((host + mijnPad).toLowerCase()));
  // Enkel de bovenste gedeelde map tonen, niet elke submap daarin
  const urls = mappen.map((x) => decodeURI(x.webUrl).toLowerCase());
  const eigenaar = (x) => {
    const naam = x.createdBy?.user?.displayName;
    if (naam) return naam;
    const u = /\/personal\/([^/]+)/i.exec(x.webUrl)?.[1] || "";
    return u.split("_")[0].replace(/^./, (c) => c.toUpperCase());
  };
  return mappen
    .filter((x, i) => !urls.some((u, j) => j !== i && urls[i].startsWith(u + "/")))
    .map((x) => ({ driveId: x.parentReference.driveId, id: x.id, name: x.name, soort: "metmij", door: eigenaar(x) }));
}

/**
 * Mappen bovenaan in OneDrive: eigen mappen, gedeelde mappen die als snelkoppeling in OneDrive staan,
 * en mappen onder "Gedeeld met mij". Resultaat: [{waarde, driveId, id, name, soort, door}]
 */
export async function oneDriveMappen(driveId, rootId, mijnWebUrl = "") {
  const kinderen = await alles(`/drives/${driveId}/items/${rootId}/children?$top=200`);
  const lijst = [];
  for (const x of kinderen) {
    if (x.folder) lijst.push({ driveId, id: x.id, name: x.name, soort: "eigen" });
    else if (x.remoteItem?.folder) {
      lijst.push({ driveId: x.remoteItem.parentReference.driveId, id: x.remoteItem.id, name: x.name, soort: "gedeeld",
        door: x.remoteItem.shared?.owner?.user?.displayName || x.remoteItem.createdBy?.user?.displayName || "" });
    }
  }
  // "Gedeeld met mij": de oude sharedWithMe-functie is door Microsoft afgeschaft (geeft sinds nov. 2026 niets meer).
  // Daarom zoeken we via Microsoft Search naar mappen in de OneDrive van anderen waar je toegang toe hebt.
  try {
    lijst.push(...(await gedeeldeMappenViaZoeken(mijnWebUrl)));
  } catch (e) {
    console.warn("Gedeelde mappen zoeken mislukt", e);
  }
  // Dubbels weg (snelkoppeling én gedeeld-met-mij naar dezelfde map)
  const gezien = new Set();
  return lijst
    .map((m) => ({ ...m, waarde: m.driveId + "|" + m.id }))
    .filter((m) => !gezien.has(m.waarde) && gezien.add(m.waarde))
    .sort((a, b) => a.name.localeCompare(b.name, "nl"));
}

/** Submappen van een kanaalmap, tot 2 niveaus diep, als paden ("Offertes", "Offertes/2026"). */
export async function submappen(driveId, mapId, diepte = 2, voorvoegsel = "") {
  const kinderen = await alles(`/drives/${driveId}/items/${mapId}/children?$select=id,name,folder&$top=200`);
  const mappen = kinderen.filter((k) => k.folder).sort((a, b) => a.name.localeCompare(b.name, "nl"));
  // Onderliggende mappen parallel ophalen (sneller bij veel mappen)
  const onder = await Promise.all(mappen.map((m) =>
    diepte > 1 && m.folder.childCount > 0 ? submappen(driveId, m.id, diepte - 1, voorvoegsel + m.name + "/") : []));
  return mappen.flatMap((m, i) => [voorvoegsel + m.name, ...onder[i]]);
}

// ---------- Kolommen in de documentbibliotheek ----------

const kolomCache = new Map(); // driveId -> {logisch: interneNaam}

function kolomDefinities(categorieen) {
  return [
    { name: "Documenttype", choice: { allowTextEntry: true, choices: categorieen, displayAs: "checkBoxes" } },
    { name: "Projectnummer", text: {} },
    { name: "Onderaannemer", text: {} },
    { name: "Afzender", text: {} },
    { name: "Ontvangen", dateTime: { format: "dateOnly" } },
    { name: "Opmerking", text: {} },
  ];
}

/** Maakt ontbrekende kolommen aan en geeft de interne namen terug. */
export async function zorgVoorKolommen(driveId, categorieen) {
  if (kolomCache.has(driveId)) return kolomCache.get(driveId);

  const lijst = await verzoek(`/drives/${driveId}/list?$select=id,parentReference`);
  const siteId = lijst.parentReference.siteId;
  const basis = `/sites/${siteId}/lists/${lijst.id}/columns`;
  const bestaand = await alles(`${basis}?$select=id,name,displayName,choice`);
  const namen = {};
  const nieuw = [];

  for (const def of kolomDefinities(categorieen)) {
    const k = bestaand.find((c) => c.name === def.name || c.displayName === def.name);
    if (k) {
      namen[def.name] = k.name;
      if (def.choice && k.choice) {
        const ontbrekend = categorieen.filter((c) => !k.choice.choices.includes(c));
        if (ontbrekend.length) {
          await verzoek(`${basis}/${k.id}`, {
            method: "PATCH",
            body: { choice: { ...k.choice, choices: [...k.choice.choices, ...ontbrekend] } },
          }).catch((e) => console.warn("Keuzes bijwerken mislukt", e));
        }
      }
      continue;
    }
    const gemaakt = await verzoek(basis, { method: "POST", body: { displayName: def.name, ...def } });
    namen[def.name] = gemaakt.name;
    nieuw.push(gemaakt.name);
  }

  if (nieuw.length) await toonInStandaardweergave(siteId, lijst.id, nieuw);
  kolomCache.set(driveId, namen);
  return namen;
}

// Nieuwe kolommen zichtbaar maken in het tabblad Bestanden (best effort, via SharePoint REST).
async function toonInStandaardweergave(siteId, lijstId, kolommen) {
  try {
    const site = await verzoek(`/sites/${siteId}?$select=webUrl`);
    const host = new URL(site.webUrl).origin;
    const scopes = [`${host}/AllSites.Manage`];
    for (const k of kolommen) {
      await verzoek(`${site.webUrl}/_api/web/lists(guid'${lijstId}')/DefaultView/ViewFields/addViewField('${k}')`, {
        method: "POST",
        scopes,
        headers: { Accept: "application/json;odata=nometadata" },
      });
    }
  } catch (e) {
    console.warn("Kolommen niet in weergave gezet (geen ramp, kan manueel):", e);
  }
}

// ---------- Uploaden ----------

const KLEIN = 4 * 1024 * 1024;
const BLOK = 320 * 1024 * 16; // 5 MB, veelvoud van 320 KiB zoals Graph vereist

function padDeel(s) {
  return s.split("/").filter(Boolean).map(encodeURIComponent).join("/");
}

/** Zorgt dat submap bestaat (bv. "Offertes/2026") en geeft het item-id terug. */
export async function zorgVoorMap(driveId, ouderId, submap) {
  let huidig = ouderId;
  for (const naam of (submap || "").split("/").map((s) => s.trim()).filter(Boolean)) {
    try {
      const m = await verzoek(`/drives/${driveId}/items/${huidig}:/${encodeURIComponent(naam)}`);
      huidig = m.id;
    } catch (e) {
      if (e.status !== 404) throw e;
      const m = await verzoek(`/drives/${driveId}/items/${huidig}/children`, {
        method: "POST",
        body: { name: naam, folder: {}, "@microsoft.graph.conflictBehavior": "fail" },
      });
      huidig = m.id;
    }
  }
  return huidig;
}

export async function upload(driveId, mapId, bestandsnaam, buffer) {
  const pad = `/drives/${driveId}/items/${mapId}:/${padDeel(bestandsnaam)}:`;
  if (buffer.byteLength <= KLEIN) {
    return verzoek(`${pad}/content?@microsoft.graph.conflictBehavior=rename`, {
      method: "PUT",
      body: buffer,
      headers: { "Content-Type": "application/octet-stream" },
    });
  }
  const sessie = await verzoek(`${pad}/createUploadSession`, {
    method: "POST",
    body: { item: { "@microsoft.graph.conflictBehavior": "rename" } },
  });
  const totaal = buffer.byteLength;
  let resultaat;
  for (let start = 0; start < totaal; start += BLOK) {
    const einde = Math.min(start + BLOK, totaal);
    // uploadUrl is vooraf geautoriseerd: géén Authorization-header meesturen
    const res = await fetch(sessie.uploadUrl, {
      method: "PUT",
      headers: { "Content-Range": `bytes ${start}-${einde - 1}/${totaal}` },
      body: buffer.slice(start, einde),
    });
    if (!res.ok && res.status !== 202) throw new Error(`Upload mislukt (${res.status})`);
    if (res.status === 200 || res.status === 201) resultaat = await res.json();
  }
  return resultaat;
}

export async function zetMetadata(driveId, itemId, kolomNamen, meta) {
  const velden = {};
  const n = kolomNamen;
  if (meta.documenttype?.length) {
    velden[`${n.Documenttype}@odata.type`] = "Collection(Edm.String)";
    velden[n.Documenttype] = meta.documenttype;
  }
  if (meta.projectnummer) velden[n.Projectnummer] = meta.projectnummer;
  if (meta.onderaannemer) velden[n.Onderaannemer] = meta.onderaannemer;
  if (meta.afzender) velden[n.Afzender] = meta.afzender;
  if (meta.ontvangen) velden[n.Ontvangen] = meta.ontvangen;
  if (meta.opmerking) velden[n.Opmerking] = meta.opmerking;
  if (!Object.keys(velden).length) return;
  await verzoek(`/drives/${driveId}/items/${itemId}/listItem/fields`, { method: "PATCH", body: velden });
}

// ---------- Zoeken in het archief (Microsoft Search) ----------
// De metadatakolommen zijn in het SharePoint-zoekschema gekoppeld aan vaste zoekvelden.
// Welke velden dat zijn, staat in config.json onder "zoekvelden".

const siteCache = new Map();

/** Webadres van de SharePoint-site achter een team. */
export async function siteVanTeam(teamId) {
  if (!siteCache.has(teamId)) {
    const s = await verzoek(`/groups/${teamId}/sites/root?$select=webUrl`);
    siteCache.set(teamId, s.webUrl);
  }
  return siteCache.get(teamId);
}

/**
 * Zoekt bestanden met een KQL-zoekvraag. Geeft {hits: [...], meer: bool}.
 * Elke hit: {naam, pad, siteUrl, siteNaam, gewijzigd, velden: {kleine letters → waarde}}
 */
export async function zoekBestanden(kql, extraVelden = [], { van = 0, aantal = 200 } = {}) {
  const body = {
    requests: [{
      entityTypes: ["driveItem"],
      query: { queryString: kql },
      from: van,
      size: aantal,
      fields: ["Filename", "Path", "SPWebUrl", "SiteTitle", "LastModifiedTime", "FileExtension", ...extraVelden],
      sortProperties: [{ name: "LastModifiedTime", isDescending: true }], // nieuwste eerst
      trimDuplicates: false,
    }],
  };
  const r = await verzoek("/search/query", { method: "POST", body });
  const container = r.value?.[0]?.hitsContainers?.[0] || {};
  const hits = (container.hits || []).map((h) => {
    const res = h.resource || {};
    const ruw = res.listItem?.fields || res.fields || {};
    const velden = {};
    for (const [k, v] of Object.entries(ruw)) velden[k.toLowerCase()] = v;
    return {
      naam: velden.filename || res.name || "",
      pad: velden.path || res.webUrl || "",
      webUrl: res.webUrl || velden.path || "",
      siteUrl: velden.spweburl || "",
      siteNaam: velden.sitetitle || "",
      gewijzigd: velden.lastmodifiedtime || res.lastModifiedDateTime || "",
      velden,
    };
  });
  return { hits, meer: !!container.moreResultsAvailable, totaal: container.total || hits.length };
}

// ---------- Mappenboom (laadt één niveau tegelijk) ----------

/** Rechtstreekse submappen van een map: [{id, name, aantal}] (aantal = aantal items erin). */
export async function mapKinderen(driveId, mapId) {
  const kinderen = await alles(`/drives/${driveId}/items/${mapId}/children?$select=id,name,folder&$top=200`);
  return kinderen
    .filter((k) => k.folder)
    .map((k) => ({ id: k.id, name: k.name, aantal: k.folder.childCount || 0 }))
    .sort((a, b) => a.name.localeCompare(b.name, "nl"));
}

// ---------- Herkenning via eerder gearchiveerde bestanden ----------

/**
 * Zoekt eerder gearchiveerde mails (.eml) met dit onderwerp, of mappen met een dossiernummer in de naam.
 * Geeft de ruwe zoekresultaten: [{name, webUrl, driveId, parentId}]
 */
export async function zoekInArchief(kql, aantal = 25) {
  const r = await verzoek("/search/query", {
    method: "POST",
    body: { requests: [{ entityTypes: ["driveItem"], query: { queryString: kql }, from: 0, size: aantal,
      sortProperties: [{ name: "LastModifiedTime", isDescending: true }] }] },
  });
  return (r.value?.[0]?.hitsContainers?.[0]?.hits || []).map((h) => h.resource || {}).filter((x) => x.webUrl).map((x) => ({
    name: x.name || "",
    webUrl: x.webUrl,
    driveId: x.parentReference?.driveId || "",
    parentId: x.parentReference?.id || "",
    id: x.id || "",
  }));
}

// ---------- SharePoint-sites (bv. de BED-sites per vennootschap) ----------

/** Sites die met de zoekterm overeenkomen: [{id, naam, webUrl}] */
export async function zoekSites(zoekterm) {
  const sites = await alles(`/sites?search=${encodeURIComponent(zoekterm)}&$select=id,displayName,webUrl&$top=200`);
  return sites.map((s) => ({ id: s.id, naam: s.displayName || s.webUrl, webUrl: s.webUrl }));
}

/** Documentbibliotheken van een site: [{id, name}] */
export async function bibliotheken(siteId) {
  const r = await verzoek(`/sites/${siteId}/drives?$select=id,name,driveType`);
  return (r.value || []).filter((d) => d.driveType === "documentLibrary" && !/^(teams wiki data|stijlbibliotheek|style library|formulier|form templates)$/i.test(d.name))
    .map((d) => ({ id: d.id, name: d.name }));
}
