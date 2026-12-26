// Uitklapbare mappenboom: laadt de submappen pas als je een map openklapt.
//
// Een knoop: { label, sub?, kiesbaar?, waarde?, kinderen?: async () => [knopen] }
// maakBoom(houder, { wortels, opKies, filter, pad }) tekent de boom in "houder".
//   opKies(knoop, padLabels)  wordt opgeroepen als je op een kiesbare map klikt
//   filter: true              toont een zoekveld dat de getoonde mappen filtert
//   pad: ["Teams", "JU26-30…"] klapt de boom open tot op die map (op naam)
//   Muis even op een map houden klapt ze één niveau open; klikken op de naam kiest de map.
//   nieuweMap(knoop, naam)     als opgegeven: elke map krijgt een "+"-knop om er een nieuwe submap in te maken

export function maakBoom(houder, { wortels, opKies, filter = false, pad = [], gekozen = null, nieuweMap = null }) {
  extra = { nieuweMap };
  houder.innerHTML = "";
  houder.classList.add("boom");
  let zoekveld = null;
  if (filter) {
    zoekveld = document.createElement("input");
    zoekveld.type = "search";
    zoekveld.className = "boomZoek";
    zoekveld.placeholder = "Zoek een team of map…";
    zoekveld.addEventListener("input", () => filtreer(lijst, zoekveld.value));
    houder.appendChild(zoekveld);
  }
  const lijst = document.createElement("ul");
  houder.appendChild(lijst);
  const knopen = wortels.map((k) => tekenKnoop(k, [], lijst, opKies, gekozen));
  if (pad.length) openPad(knopen, pad).catch(() => {});
  return { zoekveld };
}

let extra = {};

function tekenKnoop(knoop, ouderPad, ul, opKies, gekozen) {
  const li = document.createElement("li");
  const rij = document.createElement("div");
  rij.className = "boomRij";
  const pijl = document.createElement("button");
  pijl.type = "button";
  pijl.className = "boomPijl";
  const kanOpen = !!knoop.kinderen;
  pijl.textContent = kanOpen ? "▸" : "";
  pijl.disabled = !kanOpen;
  const naam = document.createElement("button");
  naam.type = "button";
  naam.className = "boomNaam" + (knoop.kiesbaar ? " kiesbaar" : "");
  naam.textContent = (knoop.icoon || "📁") + " " + knoop.label;
  if (knoop.sub) {
    const sub = document.createElement("span");
    sub.className = "boomSub";
    sub.textContent = " " + knoop.sub;
    naam.appendChild(sub);
  }
  naam.title = [...ouderPad, knoop.label].join(" › ");
  rij.append(pijl, naam);
  // "+": nieuwe submap in deze map (enkel bij kiesbare mappen)
  if (extra.nieuweMap && knoop.kiesbaar) {
    const nieuw = document.createElement("button");
    nieuw.type = "button";
    nieuw.className = "boomNieuw";
    nieuw.textContent = "+";
    nieuw.title = "Nieuwe submap maken in " + knoop.label;
    const maakFn = extra.nieuweMap;
    nieuw.addEventListener("click", (e) => {
      e.stopPropagation();
      if (li.querySelector(":scope > .boomNieuwRij")) return;
      const vak = document.createElement("div");
      vak.className = "boomNieuwRij";
      vak.innerHTML = `<input type="text" placeholder="Naam nieuwe submap" /><button type="button">Maak</button><button type="button" class="annuleer">✕</button>`;
      rij.after(vak);
      const invoer = vak.querySelector("input");
      const bevestig = () => { const n = invoer.value.trim().replace(/[\\/:*?"<>|]+/g, "-"); if (n) maakFn(knoop, n); };
      vak.querySelector("button").addEventListener("click", bevestig);
      vak.querySelector(".annuleer").addEventListener("click", () => vak.remove());
      invoer.addEventListener("keydown", (ev) => {
        if (ev.key === "Enter") { ev.preventDefault(); bevestig(); }
        if (ev.key === "Escape") vak.remove();
      });
      invoer.focus();
    });
    rij.append(nieuw);
  }
  li.appendChild(rij);
  ul.appendChild(li);
  const padHier = [...ouderPad, knoop.label];
  if (gekozen && gekozen(knoop)) rij.classList.add("gekozen");

  let kinderenUl = null;
  let geladen = null;
  const item = { knoop, li, open: async () => {}, kinderen: [] };

  const laad = () => {
    geladen ??= (async () => {
      kinderenUl = document.createElement("ul");
      kinderenUl.innerHTML = `<li class="boomLaden">laden…</li>`;
      li.appendChild(kinderenUl);
      try {
        const lijst = await knoop.kinderen();
        kinderenUl.innerHTML = "";
        if (!lijst.length) kinderenUl.innerHTML = `<li class="boomLeeg">(geen submappen)</li>`;
        item.kinderen = lijst.map((k) => tekenKnoop(k, padHier, kinderenUl, opKies, gekozen));
      } catch (e) {
        kinderenUl.innerHTML = `<li class="boomLeeg">Kon niet laden: ${String(e.message || e).replace(/</g, "&lt;")}</li>`;
        geladen = null;
      }
    })();
    return geladen;
  };
  item.open = async () => {
    if (!kanOpen) return;
    li.classList.add("open");
    pijl.textContent = "▾";
    if (kinderenUl) kinderenUl.hidden = false;
    await laad();
  };
  const dicht = () => {
    li.classList.remove("open");
    pijl.textContent = "▸";
    if (kinderenUl) kinderenUl.hidden = true;
  };
  pijl.title = "Openklappen";
  pijl.addEventListener("click", (e) => { e.stopPropagation(); li.classList.contains("open") ? dicht() : item.open(); });
  naam.addEventListener("click", () => {
    if (knoop.kiesbaar) opKies(knoop, padHier);
    else if (kanOpen) (li.classList.contains("open") ? dicht() : item.open());
  });
  // Muis even op de map houden: één niveau openklappen (zonder te kiezen)
  if (kanOpen) {
    let wacht = null;
    rij.addEventListener("mouseenter", () => { wacht = setTimeout(() => item.open(), 350); });
    rij.addEventListener("mouseleave", () => clearTimeout(wacht));
  }
  if (knoop.open) item.open();
  return item;
}

// Klapt de boom open langs een pad van namen (hoofdletters maken niet uit)
async function openPad(items, pad) {
  let lijst = items;
  for (const naam of pad) {
    const gevonden = lijst.find((i) => i.knoop.label.toLowerCase() === String(naam).toLowerCase());
    if (!gevonden) return;
    await gevonden.open();
    gevonden.li.scrollIntoView?.({ block: "nearest" });
    lijst = gevonden.kinderen;
  }
}

// Zoekfilter: toont mappen waarvan de naam (of een opengeklapte onderliggende map) de zoektekst bevat
function filtreer(ul, tekst) {
  const t = tekst.trim().toLowerCase();
  const bekijk = (li, voorouderPast) => {
    const naam = li.querySelector(":scope > .boomRij .boomNaam")?.textContent.toLowerCase() || "";
    const zelf = !t || naam.includes(t);
    let kindPast = false;
    for (const k of li.querySelectorAll(":scope > ul > li")) if (bekijk(k, voorouderPast || zelf)) kindPast = true;
    const tonen = !t || zelf || kindPast || voorouderPast;
    li.hidden = !tonen;
    return zelf || kindPast;
  };
  for (const li of ul.querySelectorAll(":scope > li")) {
    // De wortels (Teams, OneDrive) blijven altijd zichtbaar
    for (const k of li.querySelectorAll(":scope > ul > li")) bekijk(k, false);
  }
}
