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

export async function initAuth(clientId, tenantId, hint) {
  loginHint = hint;
  pca = await msal.createNestablePublicClientApplication({
    auth: { clientId, authority: `https://login.microsoftonline.com/${tenantId || "organizations"}` },
  });
}

async function token(scopes) {
  const req = { scopes, loginHint };
  try {
    return (await pca.acquireTokenSilent(req)).accessToken;
  } catch {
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

// ---------- SharePoint-sites (ook zonder team) ----------

const SYSTEEMBIBLIOTHEKEN = /^(site assets|siteactiva|style library|stijlbibliotheek|form templates|formuliersjablonen|preservation hold library|bibliotheek voor bewaarde items|teams wiki data|teams-wikigegevens)$/i;

/** Alle SharePoint-sites waar de gebruiker toegang toe heeft (zonder persoonlijke OneDrives). */
export async function sharepointSites() {
  const s = await alles("/sites?search=*&$select=id,displayName,name,webUrl&$top=200");
  return s
    .filter((x) => x.webUrl && !/-my\.sharepoint\.com/i.test(x.webUrl) && !/\/personal\//i.test(x.webUrl))
    .map((x) => ({ id: x.id, displayName: x.displayName || x.name || x.webUrl, webUrl: x.webUrl }));
}

/** Documentbibliotheken van een site (zonder systeembibliotheken). */
export async function bibliotheken(siteId) {
  const d = await alles(`/sites/${siteId}/drives?$select=id,name,driveType,webUrl`);
  return d.filter((x) => x.driveType === "documentLibrary" && !SYSTEEMBIBLIOTHEKEN.test(x.name));
}

export async function bibliotheekRoot(driveId) {
  const r = await verzoek(`/drives/${driveId}/root?$select=id,webUrl`);
  return { driveId, itemId: r.id, webUrl: r.webUrl };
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
