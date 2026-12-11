// Faza B (izvedba): deterministična orodja. Izvirniki se nikoli ne spreminjajo – vsako dejanje vrne novo datoteko.
import JSZip from "jszip";
import ExcelJS from "exceljs";
import { PDFDocument } from "pdf-lib";
import { ProtectedPdfError, exportPdf, loadPdfForMerge, tidyDoc, type ExportDoc } from "../../../server/pdf.ts";
import { exportDocx } from "../../../server/docx.ts";
import { extOf, kindOf, safeRelPath, xmlDecode } from "./file-parser.ts";

const COMPANY = { name: "INPRO GROUP d.o.o.", address: "" };
const A4: [number, number] = [595.28, 841.89];

// ---------- Imena datotek ----------
const RESERVED = /^(con|prn|aux|nul|com\d|lpt\d)$/i;

/** Odstrani znake < > : " / \ | ? * in kontrolne znake; šumniki ostanejo. */
export function sanitizeFilename(name: string): string {
  let s = String(name).normalize("NFC").replace(/[<>:"/\\|?*\u0000-\u001f]/g, "_").replace(/\s+/g, " ").trim();
  s = s.replace(/^[.\s]+|[.\s]+$/g, "").slice(0, 150).trim();
  if (!s || RESERVED.test(s.replace(/\.[^.]*$/, ""))) s = "_" + s;
  return s || "datoteka";
}

/** Nova ime z ohranjeno izvirno končnico (končnica, ki jo predlaga AI, se zamenja z izvirno). */
export function withOriginalExtension(newName: string, originalName: string): string {
  const ext = extOf(originalName);
  let base = sanitizeFilename(newName);
  base = base.replace(/\.[a-z][a-z0-9]{0,4}$/i, "").trim() || "datoteka";
  return ext ? `${base}.${ext}` : base;
}

export function sanitizeFolder(folder: string | undefined | null): string {
  if (!folder) return "";
  const parts = String(folder).replace(/\\/g, "/").split("/").map((p) => p.trim()).filter((p) => p && p !== "." && p !== "..");
  return parts.map(sanitizeFilename).join("/");
}

export function uniquePath(path: string, taken: Set<string>): string {
  let candidate = path, n = 2;
  const m = /^(.*?)(\.[^./]+)?$/.exec(path)!;
  while (taken.has(candidate.toLowerCase())) candidate = `${m[1]} (${n++})${m[2] ?? ""}`;
  taken.add(candidate.toLowerCase());
  return candidate;
}

export type RenameInput = { sourceFileId?: string; sourceName: string; buf: Buffer; newFilename: string; targetFolder?: string | null };
export type RenameEntry = { sourceFileId?: string; from: string; to: string; size: number };

export async function renameAndOrganize(items: RenameInput[]): Promise<{ entries: RenameEntry[]; files: { path: string; buf: Buffer }[]; zip: Buffer }> {
  const taken = new Set<string>();
  const entries: RenameEntry[] = [], files: { path: string; buf: Buffer }[] = [];
  for (const it of items) {
    const name = withOriginalExtension(it.newFilename || it.sourceName, it.sourceName);
    const folder = sanitizeFolder(it.targetFolder);
    const to = uniquePath(folder ? `${folder}/${name}` : name, taken);
    entries.push({ sourceFileId: it.sourceFileId, from: it.sourceName, to, size: it.buf.length });
    files.push({ path: to, buf: it.buf });
  }
  return { entries, files, zip: await buildZip(files) };
}

export async function buildZip(files: { path: string; buf: Uint8Array }[]): Promise<Buffer> {
  const zip = new JSZip();
  const taken = new Set<string>();
  for (const f of files) {
    const p = safeRelPath(f.path) ?? sanitizeFilename(f.path);
    zip.file(uniquePath(p, taken), f.buf, { createFolders: false });
  }
  return zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE", compressionOptions: { level: 6 }, platform: "DOS" });
}

// ---------- PDF: združevanje / izbor strani ----------
export type MergePart = { name: string; buf: Buffer; pages?: number[] | null };

export async function mergeParts(parts: MergePart[]): Promise<{ pdf: Uint8Array; pageCount: number; warnings: string[] }> {
  const out = await PDFDocument.create();
  const warnings: string[] = [];
  for (const p of parts) {
    const kind = kindOf(p.name), ext = extOf(p.name);
    if (kind === "pdf") {
      let src: PDFDocument;
      try { src = await loadPdfForMerge(p.buf); }
      catch (e) {
        warnings.push(e instanceof ProtectedPdfError
          ? `Datoteka »${p.name}« je bila izločena, ker je zaščitena (šifrirana ali omejena za urejanje) in bi v združenem PDF nastale prazne strani. Najprej jo odklenite ali natisnite v nov PDF.`
          : `Datoteka »${p.name}« je bila izločena, ker je ni mogoče prebrati (ni veljaven PDF ali je poškodovana).`);
        continue;
      }
      const total = src.getPageCount();
      let idx = src.getPageIndices();
      if (p.pages?.length) {
        const bad = p.pages.filter((n) => !Number.isInteger(n) || n < 1 || n > total);
        if (bad.length) warnings.push(`»${p.name}« ima ${total} strani – strani ${bad.join(", ")} ne obstajajo.`);
        idx = p.pages.filter((n) => Number.isInteger(n) && n >= 1 && n <= total).map((n) => n - 1);
      }
      for (const page of await out.copyPages(src, idx)) out.addPage(page);
    } else if (ext === "jpg" || ext === "jpeg" || ext === "png") {
      try {
        const img = ext === "png" ? await out.embedPng(p.buf) : await out.embedJpg(p.buf);
        const page = out.addPage(A4);
        const m = 28, scale = Math.min((A4[0] - 2 * m) / img.width, (A4[1] - 2 * m) / img.height, 1);
        const w = img.width * scale, h = img.height * scale;
        page.drawImage(img, { x: (A4[0] - w) / 2, y: (A4[1] - h) / 2, width: w, height: h });
      } catch { warnings.push(`Slike »${p.name}« ni mogoče vstaviti – izpuščeno.`); }
    } else if (ext === "webp") {
      warnings.push(`»${p.name}«: format WEBP ni podprt za vstavljanje v PDF (shranite kot JPG ali PNG).`);
    } else {
      warnings.push(`»${p.name}« ni PDF ali slika – izpuščeno iz združenega PDF.`);
    }
  }
  if (!out.getPageCount()) throw new Error(["Nobene strani ni bilo mogoče združiti.", ...warnings].join(" "));
  out.setTitle("Združen dokument – INPRO GROUP d.o.o.");
  out.setProducer("INPRO GROUP – AI Asistent");
  return { pdf: await out.save(), pageCount: out.getPageCount(), warnings };
}

// ---------- Posodobitev obstoječega .docx ----------
export type Replacement = { find: string; replace: string };
export type DocxInsert = { afterText?: string | null; paragraphs?: string[] | null; table?: string[][] | null };

const xmlEscape = (s: string): string => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
const T_RE = /(<w:t(?:\s[^>]*[^/])?>)([\s\S]*?)(<\/w:t>)/g;
const P_RE = /<w:p\b[^>]*?(?<!\/)>[\s\S]*?<\/w:p>/g;

/** Zamenja besedilo v odstavku, tudi ko je razdeljeno čez več <w:r>/<w:t> (Word pogosto razbije besedilo). */
export function replaceInParagraph(pXml: string, find: string, replace: string): { xml: string; count: number } {
  if (!find) return { xml: pXml, count: 0 };
  const nodes: { open: string; text: string }[] = [];
  const pieces: (string | number)[] = [];
  let last = 0, m: RegExpExecArray | null;
  T_RE.lastIndex = 0;
  while ((m = T_RE.exec(pXml))) {
    pieces.push(pXml.slice(last, m.index), nodes.length);
    nodes.push({ open: m[1], text: xmlDecode(m[2]) });
    last = m.index + m[0].length;
  }
  pieces.push(pXml.slice(last));
  const full = nodes.map((n) => n.text).join("");
  const starts: number[] = [];
  for (let i = full.indexOf(find); i >= 0; i = full.indexOf(find, i + find.length)) starts.push(i);
  if (!starts.length) return { xml: pXml, count: 0 };

  for (const s of starts.reverse()) {
    const e = s + find.length;
    let cum = 0, first = -1, lastN = -1, a = 0, b = 0;
    for (let k = 0; k < nodes.length; k++) {
      const len = nodes[k].text.length;
      if (first < 0 && s < cum + len) { first = k; a = s - cum; }
      if (first >= 0 && e <= cum + len) { lastN = k; b = e - cum; break; }
      cum += len;
    }
    if (first < 0 || lastN < 0) continue;
    if (first === lastN) {
      const t = nodes[first].text;
      nodes[first].text = t.slice(0, a) + replace + t.slice(b);
    } else {
      nodes[first].text = nodes[first].text.slice(0, a) + replace;
      for (let k = first + 1; k < lastN; k++) nodes[k].text = "";
      nodes[lastN].text = nodes[lastN].text.slice(b);
    }
  }
  const xml = pieces.map((p) => {
    if (typeof p === "string") return p;
    const n = nodes[p];
    const open = /xml:space=/.test(n.open) ? n.open : n.open.replace(/^<w:t/, '<w:t xml:space="preserve"');
    return `${open}${xmlEscape(n.text)}</w:t>`;
  }).join("");
  return { xml, count: starts.length };
}

const paraXml = (text: string, bold = false): string =>
  `<w:p><w:r>${bold ? "<w:rPr><w:b/></w:rPr>" : ""}<w:t xml:space="preserve">${xmlEscape(text)}</w:t></w:r></w:p>`;
function tableXml(rows: string[][]): string {
  const cols = Math.max(1, ...rows.map((r) => r.length));
  const border = ["top", "left", "bottom", "right", "insideH", "insideV"].map((s) => `<w:${s} w:val="single" w:sz="4" w:space="0" w:color="94A3B8"/>`).join("");
  const grid = `<w:tblGrid>${'<w:gridCol w:w="2000"/>'.repeat(cols)}</w:tblGrid>`;
  const body = rows.map((r, i) => `<w:tr>${Array.from({ length: cols }, (_, c) =>
    `<w:tc><w:tcPr><w:tcW w:w="0" w:type="auto"/></w:tcPr>${paraXml(r[c] ?? "", i === 0)}</w:tc>`).join("")}</w:tr>`).join("");
  return `<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="pct"/><w:tblBorders>${border}</w:tblBorders></w:tblPr>${grid}${body}</w:tbl><w:p/>`;
}

export async function updateExistingDocx(buf: Buffer, replacements: Replacement[], inserts: DocxInsert[] = []):
  Promise<{ buf: Buffer; applied: { find: string; replace: string; count: number }[]; warnings: string[] }> {
  const zip = await JSZip.loadAsync(buf);
  if (!zip.file("word/document.xml")) throw new Error("Predloga ni veljaven Word (.docx) dokument.");
  const targets = Object.keys(zip.files).filter((n) => /^word\/(document|header\d*|footer\d*|footnotes|endnotes)\.xml$/.test(n));
  const applied = replacements.filter((r) => r.find).map((r) => ({ find: r.find, replace: r.replace ?? "", count: 0 }));
  const warnings: string[] = [];
  const changed = new Map<string, string>();

  for (const name of targets) {
    const orig = await zip.file(name)!.async("string");
    let xml = orig;
    for (const r of applied) {
      xml = xml.replace(P_RE, (p) => { const res = replaceInParagraph(p, r.find, r.replace); r.count += res.count; return res.xml; });
    }
    if (xml !== orig) changed.set(name, xml);
  }

  if (inserts.length) {
    let xml = changed.get("word/document.xml") ?? (await zip.file("word/document.xml")!.async("string"));
    for (const ins of inserts) {
      const block = (ins.paragraphs ?? []).map((t) => paraXml(t)).join("") + (ins.table?.length ? tableXml(ins.table) : "");
      if (!block) continue;
      let at = -1;
      if (ins.afterText) {
        P_RE.lastIndex = 0;
        let m: RegExpExecArray | null;
        while ((m = P_RE.exec(xml))) {
          const text = [...m[0].matchAll(T_RE)].map((t) => xmlDecode(t[2])).join("");
          if (text.includes(ins.afterText)) { at = m.index + m[0].length; break; }
        }
        if (at < 0) warnings.push(`Besedila »${ins.afterText}« v predlogi ni – vsebina je dodana na konec dokumenta.`);
      }
      if (at < 0) {
        const sect = xml.lastIndexOf("<w:sectPr"), lastP = xml.lastIndexOf("</w:p>");
        at = sect > lastP ? sect : xml.lastIndexOf("</w:body>");
      }
      xml = xml.slice(0, at) + block + xml.slice(at);
    }
    changed.set("word/document.xml", xml);
  }

  for (const r of applied) if (!r.count) warnings.push(`Besedila »${r.find}« v predlogi ni bilo mogoče najti.`);
  for (const [name, xml] of changed) zip.file(name, xml);
  const out = await zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE", mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" });
  return { buf: out, applied, warnings };
}

// ---------- Nov Word / PDF dokument ----------
export type DocModel = {
  title: string;
  number?: string | null;
  date?: string | null;
  projectId?: string | null;
  rows: { label: string; value: string }[];
  paragraphs: string[];
  items?: { text: string; price: number | null }[] | null;
  author?: string | null;
};

export const totalsOf = (items: { price: number | null }[]) => {
  const net = items.reduce((s, it) => s + (it.price != null && Number.isFinite(it.price) ? Math.round(it.price * 100) : 0), 0);
  const vat = Math.round(net * 0.22);
  return { net: net / 100, vat: vat / 100, gross: (net + vat) / 100 };
};

const sl = (d: Date) => `${d.getDate()}. ${d.getMonth() + 1}. ${d.getFullYear()}`;
export function toExportDoc(m: DocModel): ExportDoc {
  const items = m.items?.length ? m.items.map((i) => ({ text: i.text || "", price: i.price ?? null })) : undefined;
  return tidyDoc({
    title: m.title || "Dokument",
    number: m.number || "",
    date: m.date || sl(new Date()),
    company: COMPANY,
    projectId: m.projectId || "—",
    rows: m.rows.map((r) => [r.label, r.value] as [string, string]),
    text: m.paragraphs.join("\n\n"),
    items,
    // seštevek samo, ko imajo vse postavke ceno (delni znesek ni končna cena ponudbe)
    totals: items && items.every((i) => i.price != null) ? totalsOf(items) : undefined,
    author: m.author || "INPRO GROUP – AI Asistent",
  });
}
export const createDocx = (m: DocModel): Promise<Buffer> => exportDocx(toExportDoc(m));
export const createPdf = (m: DocModel): Promise<Uint8Array> => exportPdf(toExportDoc(m));

// ---------- Excel ----------
export type ColType = "text" | "number" | "eur" | "date";
export type SheetModel = { name: string; columns: { header: string; type?: ColType | null }[]; rows: (string | number | null)[][] };

export function parseNumber(v: unknown): number | null {
  if (typeof v === "number") return Number.isFinite(v) ? v : null;
  let s = String(v ?? "").replace(/[€\s ]|EUR/gi, "");
  if (!s) return null;
  if (/^-?\d{1,3}(\.\d{3})+$/.test(s)) s = s.replace(/\./g, ""); // 2.400 = dva tisoč štiristo (slovenski zapis)
  else if (/^-?\d{1,3}(,\d{3})+$/.test(s)) s = s.replace(/,/g, ""); // 2,400 (angleški zapis)
  else if (/,\d{1,2}$/.test(s) || (s.includes(",") && s.includes(".") && s.lastIndexOf(",") > s.lastIndexOf("."))) s = s.replace(/\./g, "").replace(",", ".");
  else s = s.replace(/,/g, "");
  const n = Number(s);
  return Number.isFinite(n) ? n : null;
}
export function parseDate(v: unknown): Date | null {
  const s = String(v ?? "").trim();
  let m = /^(\d{1,2})\.\s?(\d{1,2})\.\s?(\d{4})$/.exec(s);
  if (m) return new Date(Date.UTC(+m[3], +m[2] - 1, +m[1]));
  m = /^(\d{4})-(\d{2})-(\d{2})/.exec(s);
  if (m) return new Date(Date.UTC(+m[1], +m[2] - 1, +m[3]));
  return null;
}

/** Zaščita pred Excel formula injection (=, +, -, @, tab, CR na začetku besedila). */
export function sanitizeExcelFormula(value: string): string {
  return /^[\t\r]*[=+\-@]/.test(value) ? "'" + value : value;
}

export async function createXlsx(model: SheetModel): Promise<Buffer> {
  const wb = new ExcelJS.Workbook();
  wb.creator = "INPRO GROUP – AI Asistent";
  wb.created = new Date();
  const name = sanitizeFilename(model.name || "Povzetek").replace(/[[\]]/g, "").slice(0, 31) || "Povzetek";
  const ws = wb.addWorksheet(name, { views: [{ state: "frozen", ySplit: 1 }] });
  const cols = model.columns.length ? model.columns : [{ header: "Podatek" }];
  ws.addRow(cols.map((c) => sanitizeExcelFormula(c.header)));
  for (const r of model.rows) {
    ws.addRow(cols.map((c, i) => {
      const v = r[i];
      if (v == null || v === "") return null;
      if (c.type === "number" || c.type === "eur") {
        const num = parseNumber(v);
        return num != null ? num : sanitizeExcelFormula(String(v));
      }
      if (c.type === "date") {
        const dt = parseDate(v);
        return dt != null ? dt : sanitizeExcelFormula(String(v));
      }
      return sanitizeExcelFormula(String(v));
    }));
  }
  const header = ws.getRow(1);
  header.font = { bold: true, color: { argb: "FFFFFFFF" } };
  header.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF0F766E" } };
  header.alignment = { vertical: "middle" };
  cols.forEach((c, i) => {
    const col = ws.getColumn(i + 1);
    if (c.type === "number") col.numFmt = "#,##0.##";
    if (c.type === "eur") col.numFmt = '#,##0.00 "€"';
    if (c.type === "date") col.numFmt = "dd.mm.yyyy";
    let w = c.header.length;
    for (const r of model.rows) w = Math.max(w, String(r[i] ?? "").length);
    col.width = Math.min(60, Math.max(10, w + 2));
  });
  ws.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: cols.length } };
  return Buffer.from(await wb.xlsx.writeBuffer());
}
