// Delo s PDF: preverjanje, branje besedila, združevanje, izvoz dokumenta
import fs from "node:fs";
import path from "node:path";
import { PDFArray, PDFDocument, PDFName, PDFRef, rgb, type PDFFont, type PDFPage } from "pdf-lib";
import fontkit from "@pdf-lib/fontkit";
import { extractText, getDocumentProxy } from "unpdf";
import { ROOT, config } from "./config.ts";

export class UserError extends Error {
  status: number;
  constructor(message: string, status = 400) { super(message); this.status = status; }
}

/** Preveri končnico, velikost in »magic bytes« %PDF- */
export function validatePdf(name: string, buf: Buffer): void {
  if (!/\.pdf$/i.test(name)) throw new UserError("Dovoljene so samo datoteke .pdf.");
  if (buf.length === 0) throw new UserError("Datoteka je prazna.");
  if (buf.length > config.maxUploadBytes) throw new UserError("Datoteka je večja od 15 MB.", 413);
  if (buf.subarray(0, 5).toString("latin1") !== "%PDF-") throw new UserError("Datoteka ni veljaven PDF.");
}

export async function pageCount(buf: Buffer): Promise<number> {
  try {
    const doc = await PDFDocument.load(buf, { ignoreEncryption: true, updateMetadata: false });
    return doc.getPageCount();
  } catch {
    return 0;
  }
}

export async function pdfText(buf: Buffer): Promise<string> {
  try {
    const pdf = await getDocumentProxy(new Uint8Array(buf));
    const { text } = await extractText(pdf, { mergePages: true });
    return String(text).replace(/\s+\n/g, "\n").trim();
  } catch {
    return "";
  }
}

// ---------- Pisava s šumniki ----------
const fontDir = path.join(ROOT, "node_modules", "dejavu-fonts-ttf", "ttf");
let fontCache: { regular: Uint8Array; bold: Uint8Array } | null = null;
function fonts() {
  fontCache ??= {
    regular: fs.readFileSync(path.join(fontDir, "DejaVuSans.ttf")),
    bold: fs.readFileSync(path.join(fontDir, "DejaVuSans-Bold.ttf")),
  };
  return fontCache;
}
async function withFonts(doc: PDFDocument) {
  doc.registerFontkit(fontkit);
  const f = fonts();
  return { regular: await doc.embedFont(f.regular, { subset: true }), bold: await doc.embedFont(f.bold, { subset: true }) };
}

const TEAL = rgb(0.059, 0.463, 0.431);
const INK = rgb(0.059, 0.09, 0.165);
const MUTED = rgb(0.392, 0.455, 0.545);
const A4: [number, number] = [595.28, 841.89];

function wrap(text: string, font: PDFFont, size: number, width: number): string[] {
  const out: string[] = [];
  for (const para of text.split("\n")) {
    let line = "";
    for (const word of para.split(/\s+/)) {
      const test = line ? line + " " + word : word;
      if (font.widthOfTextAtSize(test, size) > width && line) { out.push(line); line = word; } else line = test;
    }
    out.push(line);
  }
  return out;
}

// ---------- Združevanje ----------
export class ProtectedPdfError extends Error {}
export class UnreadablePdfError extends Error {}

/**
 * Naloži PDF za kopiranje strani. pdf-lib vsebine ne zna dešifrirati: z ignoreEncryption bi iz zaščitenega PDF
 * (tudi takega, ki se odpre brez gesla, a ima omejeno urejanje) nastale prazne strani. Zato ga zavrnemo.
 */
export async function loadPdfForMerge(buf: Uint8Array): Promise<PDFDocument> {
  let doc: PDFDocument;
  try { doc = await PDFDocument.load(buf); }
  catch {
    const encrypted = /\/Encrypt\s*(?:\d+\s+\d+\s+R|<<)/.test(Buffer.from(buf).toString("latin1"));
    throw encrypted ? new ProtectedPdfError() : new UnreadablePdfError();
  }
  if (doc.isEncrypted) throw new ProtectedPdfError();
  try {
    const pages = doc.getPages();
    if (!pages.length) throw new UnreadablePdfError();
    // poškodovan PDF: stran se sklicuje na vsebino, ki je v datoteki ni → nastala bi prazna stran
    for (const page of pages) {
      const raw = page.node.get(PDFName.of("Contents"));
      if (raw === undefined) continue; // namerno prazna stran izvirnika
      const value = raw instanceof PDFRef ? doc.context.lookup(raw) : raw;
      const missing = value === undefined ||
        (value instanceof PDFArray && value.asArray().some((x) => x instanceof PDFRef && doc.context.lookup(x) === undefined));
      if (missing) throw new UnreadablePdfError();
    }
  } catch { throw new UnreadablePdfError(); }
  return doc;
}

export type MergeItem = { fileId?: string; name: string; kind?: string; pages?: number; project?: string };

/** Nadomestna stran za demo dokumente brez prave datoteke */
async function placeholder(target: PDFDocument, item: MergeItem, f: { regular: PDFFont; bold: PDFFont }) {
  const page = target.addPage(A4);
  page.drawRectangle({ x: 56, y: 780, width: 483, height: 2, color: TEAL });
  page.drawText("INPRO GROUP d.o.o.", { x: 56, y: 795, size: 10, font: f.bold, color: TEAL });
  page.drawText(item.kind || "Dokument", { x: 56, y: 730, size: 20, font: f.bold, color: INK });
  page.drawText(item.name, { x: 56, y: 704, size: 11, font: f.regular, color: MUTED });
  if (item.project) page.drawText("Projekt: " + item.project, { x: 56, y: 680, size: 11, font: f.regular, color: INK });
  page.drawText("Demo dokument – izvirna datoteka v demo podatkih ne obstaja.", { x: 56, y: 640, size: 10, font: f.regular, color: MUTED });
}

export async function mergePdfs(items: MergeItem[], readFile: (id: string) => Buffer | null): Promise<Uint8Array> {
  if (!items.length) throw new UserError("Ni izbranih datotek.");
  const out = await PDFDocument.create();
  let f: { regular: PDFFont; bold: PDFFont } | null = null;
  for (const item of items) {
    const buf = item.fileId ? readFile(item.fileId) : null;
    if (buf) {
      let src: PDFDocument;
      try {
        src = await loadPdfForMerge(buf);
        const pages = await out.copyPages(src, src.getPageIndices());
        pages.forEach((p) => out.addPage(p));
      } catch (e) {
        throw new UserError(e instanceof ProtectedPdfError
          ? `Datoteka »${item.name}« je zaščitena (šifrirana ali omejena za urejanje), zato je ni mogoče združiti brez izgube vsebine. Najprej jo odklenite ali natisnite v nov PDF.`
          : `Datoteke »${item.name}« ni mogoče združiti, ker ni veljaven PDF ali je poškodovana.`, 422);
      }
    } else {
      f ??= await withFonts(out);
      await placeholder(out, item, f);
    }
  }
  out.setTitle("Združen dokument – INPRO GROUP d.o.o.");
  out.setProducer("INPRO GROUP – Projektna dokumentacija");
  return out.save();
}

// ---------- Izvoz ponudbe / dokumentacije ----------
export type ExportDoc = {
  title: string;
  number: string;
  date: string;
  company: { name: string; address: string };
  projectId: string;
  rows: [string, string][];
  text: string;
  items?: { text: string; price: number | null }[];
  totals?: { net: number; vat: number; gross: number };
  author: string;
};

/** Slovenski narekovaji: »…« namesto >> … << (v vseh besedilih dokumenta) */
const quotes = (s: string): string => s.replace(/>>/g, "»").replace(/<</g, "«");
export function tidyDoc<T>(v: T): T {
  if (typeof v === "string") return quotes(v) as T;
  if (Array.isArray(v)) return v.map(tidyDoc) as T;
  if (v && typeof v === "object") {
    return Object.fromEntries(Object.entries(v as Record<string, unknown>).map(([k, x]) => [k, tidyDoc(x)])) as T;
  }
  return v;
}

/** Besedilo namesto seštevka, ko vse postavke še nimajo cene. */
export const MISSING_TOTALS = "Seštevek bo izpisan, ko bodo vpisane cene vseh postavk.";

export const eur = (n: number | null | undefined): string =>
  n == null ? "—" : new Intl.NumberFormat("sl-SI", { style: "currency", currency: "EUR", useGrouping: "always" } as Intl.NumberFormatOptions).format(n);

export async function exportPdf(d: ExportDoc): Promise<Uint8Array> {
  const doc = await PDFDocument.create();
  const f = await withFonts(doc);
  doc.setTitle(d.title); doc.setAuthor(d.company.name); doc.setProducer("INPRO GROUP – Projektna dokumentacija");
  const L = 56, R = A4[0] - 56, W = R - L;
  let page: PDFPage = doc.addPage(A4);
  let y = 0;

  const header = () => {
    page.drawText(d.company.name, { x: L, y: 790, size: 12, font: f.bold, color: TEAL });
    page.drawText(d.company.address, { x: L, y: 775, size: 9, font: f.regular, color: MUTED });
    const right = (t: string, yy: number) => page.drawText(t, { x: R - f.regular.widthOfTextAtSize(t, 9), y: yy, size: 9, font: f.regular, color: MUTED });
    right(d.number, 790); right(d.date, 775);
    page.drawRectangle({ x: L, y: 762, width: W, height: 1.5, color: TEAL });
    y = 735;
  };
  const ensure = (h: number) => { if (y - h < 60) { page = doc.addPage(A4); header(); } };
  const line = (yy: number) => page.drawLine({ start: { x: L, y: yy }, end: { x: R, y: yy }, thickness: 0.5, color: rgb(0.886, 0.91, 0.941) });
  header();

  for (const l of wrap(d.title, f.bold, 16, W)) { page.drawText(l, { x: L, y, size: 16, font: f.bold, color: INK }); y -= 22; }
  page.drawText("Projekt " + d.projectId, { x: L, y, size: 10, font: f.regular, color: MUTED }); y -= 26;

  for (const [label, value] of d.rows) {
    const vl = wrap(value || "manjka", f.regular, 10, W * 0.58);
    ensure(16 * vl.length + 6);
    page.drawText(label, { x: L, y, size: 10, font: f.regular, color: MUTED });
    vl.forEach((t, i) => page.drawText(t, { x: L + W * 0.4, y: y - i * 14, size: 10, font: f.regular, color: value ? INK : rgb(0.71, 0.33, 0.04) }));
    y -= 14 * vl.length + 4; line(y + 8); y -= 6;
  }
  y -= 10;
  for (const l of wrap(d.text, f.regular, 10.5, W)) { ensure(16); page.drawText(l, { x: L, y, size: 10.5, font: f.regular, color: INK }); y -= 15; }

  if (d.items?.length) {
    // seštevek samo, ko imajo vse postavke ceno (delni znesek ni končna cena)
    const totals = d.totals && d.items.every((i) => i.price != null) ? d.totals : null;
    y -= 14; ensure(40);
    page.drawText("Postavka", { x: L, y, size: 10, font: f.bold, color: INK });
    page.drawText("Cena", { x: R - f.bold.widthOfTextAtSize("Cena", 10), y, size: 10, font: f.bold, color: INK });
    y -= 6; line(y); y -= 16;
    const money = (t: string, bold = false) => { const font = bold ? f.bold : f.regular; page.drawText(t, { x: R - font.widthOfTextAtSize(t, 10), y, size: 10, font, color: INK }); };
    for (const it of d.items) {
      const tl = wrap(it.text || "—", f.regular, 10, W * 0.7);
      ensure(14 * tl.length + 8);
      tl.forEach((t, i) => page.drawText(t, { x: L, y: y - i * 14, size: 10, font: f.regular, color: INK }));
      money(eur(it.price)); y -= 14 * tl.length + 2; line(y + 8); y -= 6;
    }
    ensure(60);
    if (totals) {
      for (const [label, val, bold] of [["Skupaj brez DDV", totals.net, false], ["DDV 22 %", totals.vat, false], ["Skupaj z DDV", totals.gross, true]] as const) {
        page.drawText(label, { x: L, y, size: 10, font: bold ? f.bold : f.regular, color: INK }); money(eur(val), bold); y -= 16;
      }
    } else {
      page.drawText(MISSING_TOTALS, { x: L, y, size: 9.5, font: f.regular, color: MUTED }); y -= 16;
    }
  }
  y -= 20; ensure(20);
  page.drawText("Pripravil(a): " + d.author + ", " + d.company.name, { x: L, y, size: 9, font: f.regular, color: MUTED });
  return doc.save();
}
