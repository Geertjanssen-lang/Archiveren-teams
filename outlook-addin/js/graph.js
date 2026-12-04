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
let interactie = "popup";

/**
 * opties (enkel voor de zoekpagina):
 *   redirectUri  adres van de pagina zelf (moet als SPA-omleidings-URI geregistreerd zijn)
 *   interactie   "popup" (Outlook, Teams) of "redirect" (gewone browser)
 */
export async function initAuth(clientId, tenantId, hint, opties = {}) {
  loginHint = hint;
  interactie = opties.interactie || "popup";
  const auth = { clientId, authority: `https://login.microsoftonline.com/${tenantId || "organizations"}` };
  const msalConfig = { auth };
  if (opties.redirectUri) {
    auth.redirectUri = opties.redirectUri;
    auth.supportsNestedAppAuth = true;
    msalConfig.cache = { cacheLocation: "localStorage" };
  }
  // In Outlook/Teams: aanmelden via de host (NAA). In een gewone browser valt MSAL zelf terug op de standaardaanmelding.
  pca = await msal.createNestablePublicClientApplication(msalConfig);
  if (interactie === "redirect") {
    const r = await pca.handleRedirectPromise();
    if (r?.account) pca.setActiveAccount(r.account);
  }
}

async function token(scopes) {
  const account = pca.getActiveAccount() || pca.getAllAccounts()[0];
  const req = { scopes, loginHint };
  if (account) req.account = account;
  try {
    return (await pca.acquireTokenSilent(req)).accessToken;
  } catch {
    if (interactie === "redirect") {
      await pca.acquireTokenRedirect({ scopes, loginHint }); // pagina gaat naar de aanmelding en komt terug
      return new Promise(() => {});
    }
    return (await pca.acquireTokenPopup(req)).accessToken;
  }
}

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
  const mail = await verzoek(`/me/messages/${id}?$select=subject,from,receivedDateTime,body,internetMessageId`, {
    headers: { Prefer: 'outlook.body-content-type="text"' },
  });
  const bijlagen = await alles(`/me/messages/${id}/attachments?$select=id,name,size,contentType,isInline`);
  return { mail, bijlagen };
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

/** Submappen van een kanaalmap, tot 2 niveaus diep, als paden ("Offertes", "Offertes/2026"). */
export async function submappen(driveId, mapId, diepte = 2, voorvoegsel = "") {
  const kinderen = await alles(`/drives/${driveId}/items/${mapId}/children?$select=id,name,folder&$top=200`);
  const mappen = kinderen.filter((k) => k.folder).sort((a, b) => a.name.localeCompare(b.name, "nl"));
  const paden = [];
  for (const m of mappen) {
    const pad = voorvoegsel + m.name;
    paden.push(pad);
    if (diepte > 1 && m.folder.childCount > 0) {
      paden.push(...(await submappen(driveId, m.id, diepte - 1, pad + "/")));
    }
  }
  return paden;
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

// ---------- Zoeken op metadata ----------

const LOGISCH = ["Documenttype", "Projectnummer", "Onderaannemer", "Afzender", "Ontvangen", "Opmerking"];

/** Standaard-documentbibliotheek van een team (daar staan de mappen van de standaardkanalen). */
export async function teamBibliotheek(teamId) {
  const drive = await verzoek(`/groups/${teamId}/drive?$select=id,webUrl`);
  const lijst = await verzoek(`/drives/${drive.id}/list?$select=id,parentReference`);
  return { driveId: drive.id, siteId: lijst.parentReference.siteId, lijstId: lijst.id, webUrl: drive.webUrl };
}

/** Interne kolomnamen van de metadatakolommen (ontbrekende kolommen worden overgeslagen). */
async function leesKolomnamen(siteId, lijstId) {
  const bestaand = await alles(`/sites/${siteId}/lists/${lijstId}/columns?$select=name,displayName`);
  const namen = {};
  for (const l of LOGISCH) {
    const k = bestaand.find((c) => c.name === l || c.displayName === l);
    if (k) namen[l] = k.name;
  }
  return namen;
}

/**
 * Alle bestanden van een bibliotheek met hun metadata.
 * Geeft [{naam, map, webUrl, bestandUrl, gewijzigd, grootte, documenttype[], projectnummer, ...}]
 */
export async function bestandenMetMetadata(bib, voortgang) {
  const namen = await leesKolomnamen(bib.siteId, bib.lijstId);
  const velden = ["FileLeafRef", ...Object.values(namen)].join(",");
  const basis = `/sites/${bib.siteId}/lists/${bib.lijstId}/items?$top=500&$select=id,webUrl,lastModifiedDateTime,contentType`;
  let url = `${basis}&$expand=fields($select=${velden}),driveItem($select=id,name,webUrl,file,folder,parentReference,size)`;

  const resultaat = [];
  let eerste = true;
  while (url) {
    let r;
    try {
      r = await verzoek(url);
    } catch (e) {
      if (!eerste || e.status !== 400) throw e;
      // Sommige bibliotheken weigeren $select binnen driveItem: zonder opnieuw proberen
      url = `${basis}&$expand=fields($select=${velden}),driveItem`;
      eerste = false;
      continue;
    }
    eerste = false;
    for (const it of r.value || []) {
      const d = it.driveItem || {};
      if (d.folder || it.contentType?.name === "Folder" || (!d.file && !d.name && !it.fields?.FileLeafRef)) continue;
      const f = it.fields || {};
      let pad = (d.parentReference?.path || "").replace(/^.*?root:\/?/, "");
      try { pad = decodeURIComponent(pad); } catch {}
      const types = f[namen.Documenttype];
      resultaat.push({
        naam: d.name || f.FileLeafRef || "",
        map: pad,
        webUrl: d.webUrl || it.webUrl,
        bestandUrl: it.webUrl, // rechtstreeks pad, bruikbaar om in de Office-app te openen
        gewijzigd: it.lastModifiedDateTime || "",
        grootte: d.size || 0,
        documenttype: Array.isArray(types) ? types : types ? [types] : [],
        projectnummer: f[namen.Projectnummer] || "",
        onderaannemer: f[namen.Onderaannemer] || "",
        afzender: f[namen.Afzender] || "",
        ontvangen: f[namen.Ontvangen] || "",
        opmerking: f[namen.Opmerking] || "",
      });
    }
    voortgang?.(resultaat.length);
    url = r["@odata.nextLink"];
  }
  return { bestanden: resultaat, heeftMetadata: !!namen.Documenttype };
}
