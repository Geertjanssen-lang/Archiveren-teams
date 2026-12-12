// Extra herkenning van het dossier/project: dossiernummer, projectnaam of plaats, en hetzelfde mailgesprek.
// Pure functies; de zoekopdrachten in het archief gebeuren in app.js.

const STOP = new Set([
  "team", "teams", "project", "projecten", "algemeen", "general", "werf", "nieuwbouw", "renovatie", "fase",
  "aanbesteding", "aanbestedingen", "offerte", "offertes", "dossier", "kantoor", "nazorg", "uitvoering",
  "bvba", "jaraco", "vwbouw", "jamec", "voor", "naar", "with", "from", "extern", "intern", "bestaand",
  // algemene bedrijfswoorden: zeggen niets over een project
  "verkoop", "aankoop", "calculatie", "planning", "facturatie", "factuur", "facturen", "boekhouding", "personeel",
  "administratie", "directie", "onderhoud", "techniek", "studie", "preventie", "veiligheid", "marketing", "opleiding",
  "opleidingen", "werfleiding", "projectleiding", "logistiek", "materieel", "magazijn", "contract", "contracten", "projectnaam", "plaats", "prijzen",
  "service", "services", "center", "centre", "centrum", "groep", "group", "invest", "bouw", "bouwen", "solutions", "systems",
  "industries", "industrie", "industrial", "construct", "construction", "logistics", "international", "belgium", "belgie",
  "nederland", "holding", "company", "products", "trading", "partners", "consult", "engineering", "management",
  "woning", "woningen", "appartement", "appartementen", "kantoor", "kantoren", "gebouw", "loods", "hal", "magazijn",
]);

// Jaartal van het project uit de naam (JU26-14 → 2026, JAR2023072 → 2023, JAR21166 → 2021): bij twijfel wint het recentste
function projectJaar(naam) {
  const m = /(?<![A-Za-z0-9])[A-Z]{2,4}[-_ ]?(20)?(\d{2})(?=[-_ ]?\d)/i.exec(naam || "");
  return m ? 2000 + Number(m[2]) : 0;
}

export function normaal(t) {
  return (t || "").toString().normalize("NFD").replace(/[̀-ͯ]/g, "").toLowerCase();
}

/** Onderwerp zonder RE:/FW:/Antw:/TR:/WG: en zonder [extern]-labels. */
export function onderwerpKern(onderwerp) {
  let s = (onderwerp || "").trim();
  for (let i = 0; i < 6; i++) {
    const nieuw = s.replace(/^\s*(\[[^\]]{1,30}\]\s*)?((re|fw|fwd|tr|wg|aw|antw|doorst|sv|vs)\s*(\[\d+\])?\s*:\s*)/i, "").trim();
    if (nieuw === s) break;
    s = nieuw;
  }
  return s;
}

/** Dossiernummers zoals JAR2026048 (letters + jaar + volgnummer). Patroon instelbaar in config.json. */
export function zoekDossiernummers(tekst, config) {
  const patroon = config.dossiernummerPatroon || "[A-Z]{2,4}20\\d{2}\\d{3}";
  const r = new RegExp("(?<![A-Za-z0-9])" + patroon + "(?![0-9])", "gi");
  return [...new Set([...(tekst || "").matchAll(r)].map((m) => m[0].toUpperCase()))];
}

/** Team of kanaal waarvan de naam een van deze codes bevat. */
export function teamMetCode(codes, teams) {
  for (const code of codes) {
    for (const t of teams) {
      for (const k of t.kanalen || []) {
        if ((k.displayName || "").toUpperCase().includes(code)) return { teamId: t.id, kanaalId: k.id, reden: "kanaal bevat " + code };
      }
      if ((t.displayName || "").toUpperCase().includes(code)) return { teamId: t.id, kanaalId: null, reden: "teamnaam bevat " + code };
    }
  }
  return null;
}

// Alle woorden en getallen op volgorde (voor het herkennen van een naam als geheel, bv. "Tenkie 5.0")
function tokens(tekst, codePatronen) {
  let t = tekst || "";
  for (const p of codePatronen) t = t.replace(new RegExp(p, "gi"), " ");
  return normaal(t).split(/[^a-z0-9]+/).filter(Boolean);
}

// Langste reeks opeenvolgende woorden uit de naam die ook zo in de tekst staat
function langsteReeks(naamTokens, tekstTokens) {
  let beste = [];
  for (let i = 0; i < naamTokens.length; i++) {
    for (let j = 0; j < tekstTokens.length; j++) {
      let n = 0;
      while (i + n < naamTokens.length && j + n < tekstTokens.length && naamTokens[i + n] === tekstTokens[j + n]) n++;
      if (n > beste.length) beste = naamTokens.slice(i, i + n);
    }
  }
  return beste;
}

function woorden(tekst, codePatronen) {
  let t = tekst || "";
  for (const p of codePatronen) t = t.replace(new RegExp(p, "gi"), " ");
  return normaal(t).split(/[^a-z0-9]+/).filter((w) => w.length >= 4 && !/^\d+$/.test(w) && !STOP.has(w));
}

/**
 * Projectnaam of plaats: een woord dat maar in één team- of kanaalnaam voorkomt (bv. "Goodman", "Tisselt")
 * en dat in het onderwerp of een bestandsnaam staat (sterk), of in de mailtekst (zwak, enkel woorden van 6+ letters).
 * sterk / zwak: arrays van teksten. Geeft {teamId, kanaalId, reden} of null.
 */
export function zoekOpUniekeNaam(teams, sterk, zwak, config) {
  const patronen = [config.projectnummerPatroon, config.dossiernummerPatroon || "[A-Z]{2,4}20\\d{5}"].filter(Boolean);
  // Hoe vaak komt elk woord voor over alle teams/kanalen?
  const doelen = [];
  for (const t of teams) {
    doelen.push({ teamId: t.id, kanaalId: null, naam: t.displayName });
    for (const k of t.kanalen || []) doelen.push({ teamId: t.id, kanaalId: k.id, naam: k.displayName });
  }
  const df = new Map();
  for (const d of doelen) {
    d.woorden = [...new Set(woorden(d.naam, patronen))];
    for (const w of d.woorden) df.set(w, (df.get(w) || 0) + 1);
  }
  const sterkeTokens = sterk.map((t) => tokens(t, patronen));
  // Ook aan elkaar geschreven varianten: "Plus Pack" in de mail = "Pluspack" in de teamnaam
  const aaneen = sterkeTokens.flatMap((tt) => tt.slice(1).map((w, i) => tt[i] + w)).filter((w) => w.length >= 6);
  const sterkeWoorden = new Set([...woorden(sterk.join(" "), patronen), ...aaneen]);
  const zwakkeWoorden = new Set(woorden(zwak.join(" "), patronen));
  const scores = [];
  for (const d of doelen) {
    let score = 0;
    const raak = [];
    for (const w of d.woorden) {
      const zeldzaam = (df.get(w) || 0) <= 2;
      if (sterkeWoorden.has(w)) { score += zeldzaam && w.length >= 5 ? 6 : 2; raak.push(w); }
      else if (zwakkeWoorden.has(w)) { score += zeldzaam && w.length >= 6 ? 3 : 1; raak.push(w); }
    }
    // De naam (of een stuk van minstens 2 woorden) staat als geheel in het onderwerp/de bestandsnaam
    const naamTokens = tokens(d.naam, patronen);
    let reeks = [];
    for (const tt of sterkeTokens) { const r = langsteReeks(naamTokens, tt); if (r.length > reeks.length) reeks = r; }
    if (reeks.length >= 2 && reeks.join(" ").length >= 7 && reeks.some((w) => w.length >= 4 && !STOP.has(w))) {
      score += 4 + 2 * reeks.length;
      raak.push('"' + reeks.join(" ") + '"');
    }
    if (score >= 6 || (score >= 3 && raak.length >= 2)) scores.push({ ...d, score, raak });
  }
  for (const sc of scores) sc.jaar = projectJaar(sc.naam);
  scores.sort((a, b) => b.score - a.score || b.jaar - a.jaar || (a.kanaalId ? 1 : -1));
  const [beste, tweede] = scores;
  if (!beste) return null;
  // Even sterk: een projectteam (uitvoering) gaat voor op een kanaal in het aanbestedingsteam van hetzelfde project.
  // Twee verschillende projectteams even sterk: twijfel, niets voorstellen.
  if (tweede && tweede.score === beste.score && tweede.teamId !== beste.teamId && tweede.jaar === beste.jaar &&
    !(beste.kanaalId === null && tweede.kanaalId)) return null;
  return { teamId: beste.teamId, kanaalId: beste.kanaalId, reden: "projectnaam/plaats herkend (" + beste.raak.join(", ") + ")" };
}

// ---------- Geheugen: waar werden mails van hetzelfde gesprek opgeslagen? ----------

const SLEUTEL = "teamsArchief.gesprekken";

export function leesGesprek(conversationId) {
  if (!conversationId) return null;
  try { return JSON.parse(localStorage.getItem(SLEUTEL) || "{}")[conversationId] || null; } catch { return null; }
}

export function bewaarGesprek(conversationId, bestemming) {
  if (!conversationId) return;
  try {
    const alles = JSON.parse(localStorage.getItem(SLEUTEL) || "{}");
    alles[conversationId] = { ...bestemming, tijd: Date.now() };
    // Enkel de 500 recentste gesprekken bijhouden
    const sleutels = Object.keys(alles).sort((a, b) => (alles[b].tijd || 0) - (alles[a].tijd || 0));
    for (const k of sleutels.slice(500)) delete alles[k];
    localStorage.setItem(SLEUTEL, JSON.stringify(alles));
  } catch {}
}
