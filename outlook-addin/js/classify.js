// Herkenning van metadata in mails en bestanden.
// Pure functies zonder afhankelijkheden: ook bruikbaar in het latere sleepvenster.

export function normaliseer(tekst) {
  return (tekst || "")
    .toString()
    .normalize("NFD")
    .replace(/[̀-ͯ]/g, "") // accenten weg
    .toLowerCase()
    .replace(/[_\-.]+/g, " ")         // bestandsnamen: underscores en streepjes als spaties
    .replace(/\s+/g, " ");
}

function escapeRegex(s) {
  return s.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}

// "offerte*" = woord dat begint met offerte (offertes, offertevraag ...)
// "plan"     = exact het woord plan (dus niet "planning")
function trefwoordRegex(trefwoord) {
  const open = trefwoord.endsWith("*");
  const kern = normaliseer(open ? trefwoord.slice(0, -1) : trefwoord).trim();
  const eind = open ? "" : "(?![a-z0-9])";
  return new RegExp("(?<![a-z0-9])" + escapeRegex(kern).replace(/ /g, "\\s+") + eind, "g");
}

const cache = new WeakMap();
function matchers(config) {
  if (cache.has(config)) return cache.get(config);
  const m = Object.entries(config.categorieen || {}).map(([categorie, woorden]) => ({
    categorie,
    regexen: woorden.map(trefwoordRegex),
  }));
  cache.set(config, m);
  return m;
}

function telTreffers(regexen, tekst) {
  let n = 0;
  for (const r of regexen) {
    r.lastIndex = 0;
    const gevonden = tekst.match(r);
    if (gevonden) n += gevonden.length;
  }
  return n;
}

// ---------- Projectnummer ----------

export function zoekProjectnummers(tekst, config) {
  const r = new RegExp("(?<![A-Za-z0-9])" + config.projectnummerPatroon + "(?![0-9])", "gi");
  const telling = new Map();
  for (const m of (tekst || "").matchAll(r)) {
    const code = m[0].toUpperCase();
    telling.set(code, (telling.get(code) || 0) + 1);
  }
  return [...telling.entries()].sort((a, b) => b[1] - a[1]).map(([code]) => code);
}

// Kiest het beste projectnummer: bestandsnaam/onderwerp gaan voor op de inhoud.
export function besteProjectnummer(bronnen, config) {
  for (const bron of bronnen) {
    const codes = zoekProjectnummers(bron, config);
    if (codes.length) return codes[0];
  }
  return "";
}

// ---------- Onderaannemer ----------

export function zoekOnderaannemer({ afzenderEmail, teksten }, config) {
  const lijst = config.onderaannemers || [];
  const domein = (afzenderEmail || "").split("@")[1]?.toLowerCase() || "";
  if (domein) {
    for (const oa of lijst) {
      if ((oa.domeinen || []).some((d) => domein === d.toLowerCase() || domein.endsWith("." + d.toLowerCase()))) {
        return { naam: oa.naam, reden: "afzender " + domein };
      }
    }
  }
  const tekst = normaliseer((teksten || []).join(" \n "));
  for (const oa of lijst) {
    for (const alias of [oa.naam, ...(oa.aliassen || [])]) {
      if (!alias) continue;
      const r = trefwoordRegex(alias);
      if (r.test(tekst)) return { naam: oa.naam, reden: "naam in tekst" };
    }
  }
  return null;
}

// ---------- Documenttype ----------

/**
 * @param {object} item
 *   naam         bestandsnaam (of leeg)
 *   onderwerp    onderwerp van de mail (alleen voor de mail zelf)
 *   inhoud       geëxtraheerde tekst
 *   extensie     zonder punt
 *   grootFormaat true als PDF-pagina groter dan A3 (typisch plan)
 * @returns [{naam, score, redenen[]}] gesorteerd, enkel boven de drempel
 */
export function herkenCategorieen(item, config) {
  const naam = normaliseer(item.naam);
  const onderwerp = normaliseer(item.onderwerp);
  const inhoud = normaliseer(item.inhoud);
  const hoofding = inhoud.slice(0, 400);
  const resultaat = [];

  for (const { categorie, regexen } of matchers(config)) {
    let score = 0;
    const redenen = [];
    if (telTreffers(regexen, naam)) { score += 3; redenen.push("bestandsnaam"); }
    if (telTreffers(regexen, onderwerp)) { score += 3; redenen.push("onderwerp"); }
    // hoofding telt enkel bij documenten; in een korte mailtekst zou alles "hoofding" zijn
    if (!item.isMail && telTreffers(regexen, hoofding)) { score += 2; redenen.push("hoofding"); }
    const inInhoud = Math.min(telTreffers(regexen, inhoud), 3);
    if (inInhoud) { score += inInhoud; redenen.push(inInhoud + "x in inhoud"); }
    if (score) resultaat.push({ naam: categorie, score, redenen });
  }

  const ext = (item.extensie || "").toLowerCase();
  if ((config.planExtensies || []).includes(ext)) voegToe(resultaat, "plan", 5, "." + ext + "-bestand");
  if (item.grootFormaat) voegToe(resultaat, "plan", 3, "groot paginaformaat");

  // "vorderingsstaat OA" verdringt "vorderingsstaat" als beide gevonden zijn
  for (const [basis, variant] of Object.entries(config.onderaannemerVariant || {})) {
    const v = resultaat.find((r) => r.naam === variant);
    if (v && v.score >= config.drempel) {
      const i = resultaat.findIndex((r) => r.naam === basis);
      if (i >= 0) resultaat.splice(i, 1);
    }
  }

  return resultaat
    .filter((r) => r.score >= config.drempel)
    .sort((a, b) => b.score - a.score);
}

function voegToe(lijst, naam, score, reden) {
  const r = lijst.find((x) => x.naam === naam);
  if (r) { r.score += score; r.redenen.push(reden); }
  else lijst.push({ naam, score, redenen: [reden] });
}

// Vervang basistype door OA-variant als er een onderaannemer gekend is.
function pasOnderaannemerToe(categorieen, onderaannemer, config) {
  if (!onderaannemer) return categorieen;
  return categorieen.map((c) => {
    const variant = (config.onderaannemerVariant || {})[c.naam];
    return variant ? { ...c, naam: variant, redenen: [...c.redenen, "onderaannemer"] } : c;
  }).filter((c, i, arr) => arr.findIndex((x) => x.naam === c.naam) === i);
}

// ---------- Mail + bijlagen samen ----------

/**
 * mail: {onderwerp, inhoud, afzenderEmail, afzenderNaam, ontvangen}
 * bijlagen: [{naam, extensie, inhoud, grootFormaat}]
 * Geeft per element een voorstel terug.
 */
export function stelMetadataVoor(mail, bijlagen, config) {
  const alleTeksten = [mail.onderwerp, mail.inhoud, ...bijlagen.map((b) => b.naam + " " + (b.inhoud || ""))];

  const projectnummer = besteProjectnummer(
    [mail.onderwerp, ...bijlagen.map((b) => b.naam), mail.inhoud, ...bijlagen.map((b) => b.inhoud)],
    config
  );
  const oa = zoekOnderaannemer({ afzenderEmail: mail.afzenderEmail, teksten: alleTeksten }, config);
  const onderaannemer = oa?.naam || "";

  // Mail: altijd de mailcategorie + wat in onderwerp/tekst staat
  let mailCats = pasOnderaannemerToe(herkenCategorieen({ onderwerp: mail.onderwerp, inhoud: mail.inhoud, isMail: true }, config), onderaannemer, config);
  const mailTypes = uniek([config.mailCategorie, ...mailCats.map((c) => c.naam)]);

  const bijlageVoorstellen = bijlagen.map((b) => {
    let cats = pasOnderaannemerToe(herkenCategorieen(b, config), onderaannemer, config);
    let types = cats.map((c) => c.naam).filter((n) => n !== config.mailCategorie);
    let bron = "eigen inhoud";
    if (!types.length) {
      // niets herkend in de bijlage zelf: neem over wat in de mail herkend werd (zonder 'briefwisseling')
      types = mailTypes.filter((t) => t !== config.mailCategorie);
      bron = types.length ? "overgenomen van mail" : "niets herkend";
    }
    return {
      documenttype: types,
      redenen: cats.map((c) => c.naam + ": " + c.redenen.join(", ")),
      bron,
      projectnummer: besteProjectnummer([b.naam, b.inhoud], config) || projectnummer,
      onderaannemer,
    };
  });

  return {
    mail: {
      documenttype: mailTypes,
      redenen: mailCats.map((c) => c.naam + ": " + c.redenen.join(", ")),
      projectnummer,
      onderaannemer,
      onderaannemerReden: oa?.reden || "",
    },
    bijlagen: bijlageVoorstellen,
  };
}

function uniek(a) {
  return [...new Set(a.filter(Boolean))];
}

// ---------- Team/kanaal voorstellen ----------

/**
 * teams: [{id, displayName, kanalen?: [{id, displayName}]}]
 * Geeft {teamId, kanaalId|null, reden} of null.
 */
export function stelBestemmingVoor(projectnummer, teams) {
  if (!projectnummer) return null;
  const code = projectnummer.toUpperCase();
  const team = teams.find((t) => (t.displayName || "").toUpperCase().includes(code));
  if (team) return { teamId: team.id, kanaalId: null, reden: "teamnaam bevat " + code };
  for (const t of teams) {
    const k = (t.kanalen || []).find((k) => (k.displayName || "").toUpperCase().includes(code));
    if (k) return { teamId: t.id, kanaalId: k.id, reden: "kanaal bevat " + code };
  }
  return null;
}

export function veiligeBestandsnaam(naam) {
  return (naam || "zonder naam")
    .replace(/[\\/:*?"<>|#%~&{}]/g, "_")
    .replace(/\s+/g, " ")
    .replace(/^[\s.]+|[\s.]+$/g, "")
    .slice(0, 180) || "zonder naam";
}
