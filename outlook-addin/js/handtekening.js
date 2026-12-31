// Handtekening onder een mail herkennen: de tekst (voor het voorstel van team/kanaal) en de beelden (niet als bijlage).
// Pure functies.

const GROET = "(?:met\\s+(?:de\\s+)?(?:\\p{L}+\\s+(?:en\\s+)?){0,3}(?:groet(?:en|jes)?|hoogachting)|(?:vriendelijke|hartelijke|beste|warme|sportieve|collegiale)\\s+groet(?:en|jes)?" +
  "|groet(?:en|jes)|groet|m\\.?\\s?v\\.?\\s?g\\.?|hoogachtend|(?:bien\\s+)?cordialement|bien\\s+à\\s+vous|(?:meilleures|sincères)\\s+salutations|salutations" +
  "|(?:with\\s+)?(?:kind|best|warm|kindest)\\s+regards|regards|yours\\s+(?:sincerely|faithfully)|sincerely|mit\\s+freundlichen\\s+grüßen|freundliche\\s+grüße)";
// Een groet telt enkel als hij alleen op zijn regel staat (eventueel gevolgd door een naam van enkele woorden)
const GROETREGEL = new RegExp(`^[\\s>\\u00a0]*(?:(?:(?:alvast\\s+)?(?:bedankt|dank(?:\\s?u|\\s?je)?|thanks|merci)(?:\\s+(?:en|and|et))?[\\s,.!]*)?${GROET}(?:\\s*[/|,-]\\s*${GROET})*(?:[\\s\\u00a0]*[,.!-]*[\\s\\u00a0]*(?:\\p{L}[\\p{L}'.-]*[\\s\\u00a0]*){0,4})?|--\\s?)$`, "iu");
const AANHEF = /^[\s\u00a0]*(?:geachte|beste|dag|hallo|hey|hoi|hi|dear|bonjour|cher|chère|goede\s?(?:morgen|middag|namiddag|avond)|goeie\s?(?:morgen|middag|avond))(?=[\s,])[^,\n]{0,60}(?:,|$)/imu;

/** Mailtekst zonder aanhef en zonder alles vanaf de groet (naam, adres, bedrijf van de afzender). */
export function zonderHandtekening(tekst) {
  const regels = (tekst || "").split(/\r?\n/);
  const n = regels.findIndex((r) => GROETREGEL.test(r));
  return (n < 0 ? regels : regels.slice(0, n)).join("\n").replace(AANHEF, "");
}

// Programma's die handtekeningen toevoegen noemen een beeld "naam_<guid>.png" (bv. kerstverlof2026_9d7fd136-….png)
const GUID_NAAM = /._[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}\.(png|jpe?g|gif|bmp)$/i;
export const isBeeld = (b) => /^image\//i.test(b.contentType || "") || /\.(png|jpe?g|gif|bmp)$/i.test(b.naam || "");
export const heeftHandtekeningNaam = (naam) => GUID_NAAM.test(naam || "");

/**
 * Welke beelden staan in de mail onder de groet, dus in de handtekening?
 * @param {string} html       mailtekst met opmaak
 * @param {string[]} cids     contentId per beeld
 * @param {(html: string) => Document} ontleed
 * @returns {Set<string>} de contentId's die enkel in een handtekening voorkomen
 */
export function beeldenInHandtekening(html, cids, ontleed = (h) => new DOMParser().parseFromString(h, "text/html")) {
  const gezocht = new Set(cids.filter(Boolean).map((c) => c.toLowerCase()));
  const plaats = new Map(); // cid -> true zolang elke vermelding in een handtekening staat
  let inHandtekening = false;
  let regel = "";
  const eindeRegel = () => {
    const r = regel.replace(/\s+/g, " ").trim();
    regel = "";
    if (!r) return;
    if (GROETREGEL.test(r)) inHandtekening = true;
    // Een geciteerde vorige mail begint opnieuw: daar kan wel een echte foto in staan
    else if (/^(van|from|de|von)\s*:/i.test(r) || /^op .{5,120} schreef .*:$/i.test(r)) inHandtekening = false;
  };
  const BLOK = /^(P|DIV|TR|TD|TABLE|LI|UL|OL|H[1-6]|BLOCKQUOTE|HR|BODY)$/;
  const loop = (k) => {
    if (k.nodeType === 3) { regel += k.nodeValue.replace(/\s+/g, " "); return; }
    if (k.nodeType !== 1 || /^(STYLE|SCRIPT|HEAD|TITLE)$/.test(k.tagName)) return;
    const blok = BLOK.test(k.tagName) || k.tagName === "BR";
    if (blok) eindeRegel();
    if (k.tagName === "IMG") {
      eindeRegel();
      const cid = /^cid:(.+)$/i.exec(k.getAttribute("src") || "")?.[1].toLowerCase();
      if (cid && gezocht.has(cid)) plaats.set(cid, (plaats.get(cid) ?? true) && inHandtekening);
    }
    for (const kind of k.childNodes) loop(kind);
    if (blok) eindeRegel();
  };
  const doc = ontleed(html || "");
  if (doc.body) loop(doc.body);
  return new Set([...plaats].filter(([, h]) => h).map(([c]) => c));
}
