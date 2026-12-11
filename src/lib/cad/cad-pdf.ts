// Izvoz preglednega PDF povzetka CAD popisa del po poglavjih s šumniki (DejaVuSans)
import fs from "node:fs";
import path from "node:path";
import { PDFDocument, rgb, type PDFFont, type PDFPage } from "pdf-lib";
import fontkit from "@pdf-lib/fontkit";
import { ROOT } from "../../../server/config.ts";
import {
  findMatchingChapter,
  type CadBoqItem,
  type CadUnmatchedItem,
  type ExcelChapterInfo,
} from "./excel-template.ts";

const fontDir = path.join(ROOT, "node_modules", "dejavu-fonts-ttf", "ttf");
let fontCache: { regular: Uint8Array; bold: Uint8Array } | null = null;
function loadFonts() {
  fontCache ??= {
    regular: fs.readFileSync(path.join(fontDir, "DejaVuSans.ttf")),
    bold: fs.readFileSync(path.join(fontDir, "DejaVuSans-Bold.ttf")),
  };
  return fontCache;
}

const TEAL = rgb(0.059, 0.463, 0.431);
const TEAL_BG = rgb(0.941, 0.992, 0.980);
const INK = rgb(0.059, 0.09, 0.165);
const MUTED = rgb(0.392, 0.455, 0.545);
const LINE = rgb(0.886, 0.91, 0.941);
const AMBER = rgb(0.706, 0.325, 0.035);
const AMBER_BG = rgb(1.0, 0.984, 0.922);
const A4: [number, number] = [595.28, 841.89];

const safePdfStr = (s: string): string =>
  String(s ?? "")
    .replace(/[\u0000-\u0008\u000b-\u001f\u007f]/g, " ")
    .replace(/[\u{10000}-\u{10FFFF}]/gu, " ");

function wrapText(text: string, font: PDFFont, size: number, maxWidth: number): string[] {
  const clean = safePdfStr(text).trim();
  if (!clean) return [""];
  const out: string[] = [];
  for (const para of clean.split(/\r?\n/)) {
    let line = "";
    for (const word of para.split(/\s+/)) {
      if (!word) continue;
      const test = line ? `${line} ${word}` : word;
      if (font.widthOfTextAtSize(test, size) <= maxWidth) {
        line = test;
      } else if (line) {
        out.push(line);
        line = word;
      } else {
        // Zelo dolga beseda brez presledkov
        let part = "";
        for (const ch of word) {
          if (font.widthOfTextAtSize(part + ch, size) > maxWidth && part) {
            out.push(part);
            part = ch;
          } else part += ch;
        }
        line = part;
      }
    }
    out.push(line);
  }
  return out.length ? out : [""];
}

const fmtQty = (n: number | null): string =>
  n == null ? "Manjka" : new Intl.NumberFormat("sl-SI", { maximumFractionDigits: 2 }).format(n);

export type ExportCadPdfOptions = {
  title?: string;
  cadFileName: string;
  excelFileName: string;
  sheetName: string;
  chapters: ExcelChapterInfo[];
  items: CadBoqItem[];
  unmatched: CadUnmatchedItem[];
  warnings: string[];
  mode: "gemini" | "demo";
  povzetek?: string;
};

/** Ustvari pregleden A4 PDF izpis razvrščenih popisnih postavk po poglavjih s šumniki č, š, ž. */
export async function exportCadBoqPdf(opts: ExportCadPdfOptions): Promise<Uint8Array> {
  const doc = await PDFDocument.create();
  doc.registerFontkit(fontkit);
  const fBytes = loadFonts();
  const f = {
    regular: await doc.embedFont(fBytes.regular, { subset: true }),
    bold: await doc.embedFont(fBytes.bold, { subset: true }),
  };

  const title = safePdfStr(opts.title || "Popis del iz CAD načrta");
  doc.setTitle(title);
  doc.setAuthor("INPRO GROUP d.o.o.");
  doc.setProducer("INPRO GROUP – CAD Popis del");

  const L = 42;
  const R = A4[0] - 42;
  const W = R - L;
  const todayStr = new Date().toLocaleDateString("sl-SI");

  const pages: PDFPage[] = [];
  let page!: PDFPage;
  let y = 0;

  const drawHeader = () => {
    page.drawText("INPRO GROUP d.o.o.", { x: L, y: 804, size: 11, font: f.bold, color: TEAL });
    page.drawText("CAD Popis del · Povzetek po poglavjih", { x: L, y: 790, size: 8.5, font: f.regular, color: MUTED });
    const rightInfo = `${todayStr} · ${opts.mode === "gemini" ? "Gemini AI" : "Demo način"}`;
    page.drawText(rightInfo, { x: R - f.regular.widthOfTextAtSize(rightInfo, 8.5), y: 804, size: 8.5, font: f.regular, color: MUTED });
    page.drawRectangle({ x: L, y: 780, width: W, height: 1.5, color: TEAL });
    y = 760;
  };

  const newPage = () => {
    page = doc.addPage(A4);
    pages.push(page);
    drawHeader();
  };

  const ensure = (neededH: number) => {
    if (y - neededH < 56) newPage();
  };

  newPage();

  // Naslov in metapodatki
  for (const l of wrapText(title, f.bold, 15, W)) {
    page.drawText(l, { x: L, y, size: 15, font: f.bold, color: INK });
    y -= 20;
  }
  y -= 2;

  const metaLines = [
    `CAD načrt: ${safePdfStr(opts.cadFileName)}`,
    `Excel predloga: ${safePdfStr(opts.excelFileName)} (list: ${safePdfStr(opts.sheetName)})`,
    `Razvrščene postavke: ${opts.items.length} · Manjkajoče količine: ${opts.items.filter((i) => i.kolicina == null).length} · Nerazvrščeno: ${opts.unmatched.length}`,
  ];
  for (const ml of metaLines) {
    for (const l of wrapText(ml, f.regular, 9, W)) {
      ensure(14);
      page.drawText(l, { x: L, y, size: 9, font: f.regular, color: MUTED });
      y -= 13;
    }
  }

  if (opts.povzetek) {
    y -= 4;
    for (const l of wrapText(opts.povzetek, f.regular, 9.5, W)) {
      ensure(14);
      page.drawText(l, { x: L, y, size: 9.5, font: f.regular, color: INK });
      y -= 13;
    }
  }

  // Opozorila
  if (opts.warnings.length) {
    y -= 6;
    const warnLines: string[] = [];
    for (const w of opts.warnings.slice(0, 12)) {
      warnLines.push(...wrapText("• " + w, f.regular, 8.5, W - 20));
    }
    const boxH = 22 + warnLines.length * 11.5 + 8;
    ensure(Math.min(boxH, 160));
    const drawH = Math.min(boxH, y - 60);
    page.drawRectangle({ x: L, y: y - drawH + 10, width: W, height: drawH, color: AMBER_BG, borderColor: AMBER, borderWidth: 0.6 });
    page.drawText("Opozorila in opombe", { x: L + 10, y: y - 4, size: 9, font: f.bold, color: AMBER });
    y -= 18;
    for (const wl of warnLines) {
      if (y < 68) { newPage(); }
      page.drawText(wl, { x: L + 10, y, size: 8.5, font: f.regular, color: INK });
      y -= 11.5;
    }
    y -= 10;
  }

  // Stolpci tabele
  const C_SEQ = L;
  const W_SEQ = 34;
  const C_DESC = C_SEQ + W_SEQ + 4;
  const W_DESC = 232;
  const C_UNIT = C_DESC + W_DESC + 6;
  const W_UNIT = 34;
  const C_QTY = C_UNIT + W_UNIT + 6;
  const W_QTY = 56;
  const C_NOTE = C_QTY + W_QTY + 8;
  const W_NOTE = R - C_NOTE;

  const drawTableHead = () => {
    ensure(22);
    page.drawText("Št.", { x: C_SEQ, y, size: 8.5, font: f.bold, color: MUTED });
    page.drawText("Opis postavke", { x: C_DESC, y, size: 8.5, font: f.bold, color: MUTED });
    page.drawText("EM", { x: C_UNIT, y, size: 8.5, font: f.bold, color: MUTED });
    page.drawText("Količina", { x: C_QTY + W_QTY - f.bold.widthOfTextAtSize("Količina", 8.5), y, size: 8.5, font: f.bold, color: MUTED });
    page.drawText("Opomba / Vir", { x: C_NOTE, y, size: 8.5, font: f.bold, color: MUTED });
    y -= 5;
    page.drawLine({ start: { x: L, y }, end: { x: R, y }, thickness: 0.7, color: LINE });
    y -= 12;
  };

  const drawRow = (seq: string, opis: string, enota: string, kolicina: number | null, note: string) => {
    const descLines = wrapText(opis, f.regular, 9, W_DESC);
    const noteLines = wrapText(note || "—", f.regular, 8, W_NOTE);
    const linesCount = Math.max(descLines.length, noteLines.length, 1);
    const rowH = linesCount * 11.5 + 7;
    if (y - rowH < 58) {
      newPage();
      drawTableHead();
    }
    page.drawText(safePdfStr(seq), { x: C_SEQ, y, size: 8.5, font: f.regular, color: MUTED });
    descLines.forEach((l, idx) => {
      page.drawText(l, { x: C_DESC, y: y - idx * 11.5, size: 9, font: f.regular, color: INK });
    });
    page.drawText(safePdfStr(enota || "kos"), { x: C_UNIT, y, size: 8.5, font: f.regular, color: INK });
    const qtyText = fmtQty(kolicina);
    const qtyFont = kolicina == null ? f.bold : f.regular;
    const qtyColor = kolicina == null ? AMBER : INK;
    page.drawText(qtyText, { x: C_QTY + W_QTY - qtyFont.widthOfTextAtSize(qtyText, 8.5), y, size: 8.5, font: qtyFont, color: qtyColor });
    noteLines.forEach((l, idx) => {
      page.drawText(l, { x: C_NOTE, y: y - idx * 10.5, size: 8, font: f.regular, color: MUTED });
    });
    y -= rowH;
    page.drawLine({ start: { x: L, y: y + 4 }, end: { x: R, y: y + 4 }, thickness: 0.4, color: LINE });
  };

  // Združi postavke po poglavjih
  const grouped = new Map<number, CadBoqItem[]>();
  for (const ch of opts.chapters) grouped.set(ch.index, []);
  const fallbackUnmatched: CadUnmatchedItem[] = [...opts.unmatched];
  for (const it of opts.items) {
    const ch = findMatchingChapter(opts.chapters, it.poglavje);
    if (ch) grouped.get(ch.index)!.push(it);
    else fallbackUnmatched.push({ opis: it.opis, enota: it.enota, kolicina: it.kolicina, vir: it.vir, opomba: it.opomba });
  }

  for (const ch of opts.chapters) {
    const list = grouped.get(ch.index) ?? [];
    if (!list.length) continue;

    y -= 6;
    ensure(46);
    page.drawRectangle({ x: L, y: y - 14, width: W, height: 19, color: TEAL_BG });
    page.drawRectangle({ x: L, y: y - 14, width: 3, height: 19, color: TEAL });
    const chHeading = safePdfStr(`${ch.code ? ch.code + " · " : ""}${ch.title} (${list.length})`);
    page.drawText(chHeading, { x: L + 8, y: y - 8, size: 9.5, font: f.bold, color: TEAL });
    y -= 26;

    drawTableHead();
    list.forEach((it, idx) => {
      const seq = ch.code ? `${ch.code}.${ch.existingItemCount + idx + 1}` : String(idx + 1);
      const note = [it.opomba, it.vir].filter(Boolean).join(" · ");
      drawRow(seq, it.opis, it.enota, it.kolicina, note);
    });
  }

  // Nerazvrščeni elementi
  if (fallbackUnmatched.length) {
    y -= 10;
    ensure(46);
    page.drawRectangle({ x: L, y: y - 14, width: W, height: 19, color: AMBER_BG });
    page.drawRectangle({ x: L, y: y - 14, width: 3, height: 19, color: AMBER });
    page.drawText(`Nerazvrščeni elementi (za ročni pregled) (${fallbackUnmatched.length})`, {
      x: L + 8, y: y - 8, size: 9.5, font: f.bold, color: AMBER,
    });
    y -= 26;
    drawTableHead();
    fallbackUnmatched.forEach((u, idx) => {
      const note = [u.opomba, u.vir].filter(Boolean).join(" · ");
      drawRow(`N.${idx + 1}`, u.opis, u.enota, u.kolicina, note);
    });
  }

  // Zaključna opomba in številčenje strani
  y -= 12;
  ensure(28);
  const footNote = "Cene niso predizpolnjene (cenovno varovalo). Za vnos cen in kalkulacijo uporabite izvoženo Excel (.xlsx) datoteko z ohranjenimi formulami.";
  for (const l of wrapText(footNote, f.regular, 8.5, W)) {
    ensure(14);
    page.drawText(l, { x: L, y, size: 8.5, font: f.regular, color: MUTED });
    y -= 12;
  }

  pages.forEach((p, idx) => {
    const label = `Stran ${idx + 1} / ${pages.length}`;
    p.drawText(label, { x: R - f.regular.widthOfTextAtSize(label, 8), y: 24, size: 8, font: f.regular, color: MUTED });
    p.drawText("INPRO GROUP d.o.o. · Projektna dokumentacija", { x: L, y: 24, size: 8, font: f.regular, color: MUTED });
  });

  return doc.save();
}
