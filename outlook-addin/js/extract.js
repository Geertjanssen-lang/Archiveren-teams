// Tekst halen uit bijlagen (in de browser). Bibliotheken worden pas geladen als ze nodig zijn.

const PDFJS = "https://cdn.jsdelivr.net/npm/pdfjs-dist@4.10.38/build/pdf.min.mjs";
const PDFJS_WORKER = "https://cdn.jsdelivr.net/npm/pdfjs-dist@4.10.38/build/pdf.worker.min.mjs";
const JSZIP = "https://cdn.jsdelivr.net/npm/jszip@3.10.1/+esm";

const MAX_TEKST = 10000;   // genoeg om te herkennen, niet het hele document (sneller)
const MAX_PDF_PAGINAS = 2; // de eerste pagina's volstaan voor de herkenning
const A3_LANGE_ZIJDE = 1250; // punten; A3 = 1191 pt

let pdfjsPromise, jszipPromise;

export function extensieVan(naam) {
  const m = /\.([a-z0-9]{1,6})$/i.exec(naam || "");
  return m ? m[1].toLowerCase() : "";
}

/** @returns {Promise<{inhoud: string, grootFormaat: boolean}>} */
export async function haalTekst(naam, buffer) {
  const ext = extensieVan(naam);
  try {
    if (ext === "pdf") return await pdfTekst(buffer);
    if (["docx", "docm", "dotx"].includes(ext)) return { inhoud: await zipXmlTekst(buffer, /^word\/(document|header\d*)\.xml$/), grootFormaat: false };
    if (["xlsx", "xlsm"].includes(ext)) return { inhoud: await zipXmlTekst(buffer, /^xl\/(sharedStrings|worksheets\/sheet1)\.xml$/), grootFormaat: false };
    if (ext === "pptx") return { inhoud: await zipXmlTekst(buffer, /^ppt\/slides\/slide\d+\.xml$/), grootFormaat: false };
    if (["txt", "csv", "eml", "htm", "html", "xml"].includes(ext)) {
      const t = new TextDecoder("utf-8", { fatal: false }).decode(buffer.slice(0, 200000));
      return { inhoud: t.replace(/<[^>]+>/g, " ").slice(0, MAX_TEKST), grootFormaat: false };
    }
  } catch (e) {
    console.warn("Tekst lezen mislukt voor", naam, e);
  }
  return { inhoud: "", grootFormaat: false }; // afbeeldingen, dwg, gescande pdf's: enkel bestandsnaam telt
}

async function pdfTekst(buffer) {
  pdfjsPromise ??= import(PDFJS).then((m) => {
    m.GlobalWorkerOptions.workerSrc = PDFJS_WORKER;
    return m;
  });
  const pdfjs = await pdfjsPromise;
  const doc = await pdfjs.getDocument({ data: new Uint8Array(buffer.slice(0)) }).promise;
  let tekst = "";
  let grootFormaat = false;
  const n = Math.min(doc.numPages, MAX_PDF_PAGINAS);
  for (let i = 1; i <= n; i++) {
    const pagina = await doc.getPage(i);
    const vp = pagina.getViewport({ scale: 1 });
    if (Math.max(vp.width, vp.height) > A3_LANGE_ZIJDE) grootFormaat = true;
    const inhoud = await pagina.getTextContent();
    tekst += inhoud.items.map((it) => it.str).join(" ") + "\n";
    if (tekst.length > MAX_TEKST) break;
  }
  await doc.destroy();
  return { inhoud: tekst.slice(0, MAX_TEKST), grootFormaat };
}

async function zipXmlTekst(buffer, patroon) {
  jszipPromise ??= import(JSZIP).then((m) => m.default || m);
  const JSZip = await jszipPromise;
  const zip = await JSZip.loadAsync(buffer);
  const namen = Object.keys(zip.files).filter((n) => patroon.test(n)).sort();
  let tekst = "";
  for (const n of namen) {
    const xml = await zip.file(n).async("string");
    tekst += xml
      .replace(/<\/w:p>|<\/a:p>|<\/si>|<\/row>/g, "\n")
      .replace(/<[^>]+>/g, " ")
      .replace(/&amp;/g, "&").replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/&apos;/g, "'")
      .replace(/[ \t]+/g, " ") + "\n";
    if (tekst.length > MAX_TEKST) break;
  }
  return tekst.slice(0, MAX_TEKST);
}
