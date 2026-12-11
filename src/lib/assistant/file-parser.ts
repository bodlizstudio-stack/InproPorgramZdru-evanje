// Faza A: lokalno branje datotek (brez AI klica) + varno razpakiranje ZIP
import JSZip from "jszip";
import ExcelJS from "exceljs";
import { extractText, getDocumentProxy } from "unpdf";

export type Kind = "pdf" | "docx" | "doc" | "xlsx" | "csv" | "txt" | "eml" | "image" | "zip" | "dxf" | "binary";
export type ReadStatus = "Prebrano" | "Sken / OCR" | "Binarna";

export const MAX_FILE_BYTES = 25 * 1024 * 1024;
export const ZIP_LIMITS = { maxEntries: 1000, maxTotalBytes: 300 * 1024 * 1024, maxDepth: 3 };
export const DWG_UNSUPPORTED_MESSAGE =
  "Format .dwg ni podprt. Načrt v CAD programu shranite kot .dxf ali izvozite v .pdf in ga naložite znova.";

export class ParseError extends Error {
  status: number;
  constructor(message: string, status = 400) { super(message); this.status = status; }
}

const EXT_KIND: Record<string, Kind> = {
  pdf: "pdf", docx: "docx", doc: "doc", xlsx: "xlsx", csv: "csv", txt: "txt", eml: "eml",
  jpg: "image", jpeg: "image", png: "image", webp: "image", zip: "zip",
  dxf: "dxf",
};
export const extOf = (name: string): string => (/\.([a-z0-9]{1,8})$/i.exec(name)?.[1] ?? "").toLowerCase();
export const kindOf = (name: string): Kind => EXT_KIND[extOf(name)] ?? "binary";
export const IMAGE_MIME: Record<string, string> = { jpg: "image/jpeg", jpeg: "image/jpeg", png: "image/png", webp: "image/webp" };

export const MIME: Record<string, string> = {
  pdf: "application/pdf",
  docx: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  doc: "application/msword",
  xlsx: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  csv: "text/csv; charset=utf-8", txt: "text/plain; charset=utf-8", eml: "message/rfc822",
  zip: "application/zip", dxf: "application/dxf", ...IMAGE_MIME,
};

export async function loadOoxmlZip(buf: Buffer, format: "Word" | "Excel"): Promise<JSZip> {
  let zip: JSZip;
  try { zip = await JSZip.loadAsync(buf); }
  catch { throw new ParseError(`Datoteka ni veljaven ${format} dokument.`); }
  const entries = Object.values(zip.files).filter((entry) => !entry.dir);
  if (entries.length > ZIP_LIMITS.maxEntries) {
    throw new ParseError(`${format}: arhiv ima preveč datotek (največ ${ZIP_LIMITS.maxEntries}).`, 413);
  }
  let total = 0;
  for (const entry of entries) {
    const size = (entry as unknown as { _data?: { uncompressedSize?: number } })._data?.uncompressedSize;
    if (typeof size !== "number" || !Number.isSafeInteger(size) || size < 0) throw new ParseError(`Datoteke ${format} ni mogoče varno prebrati.`);
    if (size > MAX_FILE_BYTES) throw new ParseError(`${format}: razpakirana datoteka presega omejitev 25 MB.`, 413);
    total += size;
    if (total > ZIP_LIMITS.maxTotalBytes) throw new ParseError(`${format}: arhiv je po razpakiranju prevelik.`, 413);
  }
  return zip;
}

// ---------- Poti in imena ----------
/** Varna relativna pot (brez .., brez absolutnih poti, brez nedovoljenih znakov). Vrne null, če je pot nevarna. */
export function safeRelPath(p: string): string | null {
  const parts = p.replace(/\\/g, "/").split("/").filter((s) => s !== "" && s !== ".");
  if (!parts.length) return null;
  if (/^[a-z]:$/i.test(parts[0]) || p.startsWith("/") || p.startsWith("\\")) return null;
  if (parts.some((s) => s === ".." || /[\u0000-\u001f]/.test(s))) return null;
  return parts.map((s) => s.replace(/[<>:"|?*]/g, "_").slice(0, 150)).join("/");
}

// ---------- Besedilo ----------
export function decodeText(buf: Buffer): string {
  if (buf[0] === 0xef && buf[1] === 0xbb && buf[2] === 0xbf) buf = buf.subarray(3);
  try { return new TextDecoder("utf-8", { fatal: true }).decode(buf); }
  catch { return new TextDecoder("windows-1250").decode(buf); }
}

const XML_ENT: Record<string, string> = { amp: "&", lt: "<", gt: ">", quot: '"', apos: "'" };
export const xmlDecode = (s: string): string =>
  s.replace(/&(#x[0-9a-f]+|#\d+|amp|lt|gt|quot|apos);/gi, (_, e: string) =>
    e[0] === "#" ? String.fromCodePoint(e[1] === "x" || e[1] === "X" ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10)) : XML_ENT[e.toLowerCase()]);

/** Besedilo iz WordprocessingML (odstavki, tabele kot | stolpci |). */
export function wordXmlToText(xml: string): string {
  let out = "", inT = false;
  const re = /<(\/?)w:(p|tc|tr|t|tab|br|cr)\b[^>]*?(\/?)>|([^<]+)|<[^>]*>/g;
  let m: RegExpExecArray | null;
  while ((m = re.exec(xml))) {
    const [, close, tag, selfClose, text] = m;
    if (text !== undefined) { if (inT) out += xmlDecode(text); continue; }
    if (tag === "t") inT = !close && !selfClose;
    else if (tag === "tab" && !close) out += "\t";
    else if ((tag === "br" || tag === "cr") && !close) out += "\n";
    else if (tag === "p" && close) out += "\n";
    else if (tag === "tc" && close) out = out.replace(/\n$/, "") + " | ";
    else if (tag === "tr" && close) out = out.replace(/ \| $/, "") + "\n";
    else if (tag === "tr" && !close && !selfClose) out += "| ";
  }
  return out.replace(/\n{3,}/g, "\n\n").trim();
}

export async function docxText(buf: Buffer): Promise<string> {
  const zip = await loadOoxmlZip(buf, "Word");
  const doc = zip.file("word/document.xml");
  if (!doc) throw new ParseError("Datoteka ni veljaven Word (.docx) dokument.");
  const parts: string[] = [];
  const hf = Object.keys(zip.files).filter((n) => /^word\/(header|footer)\d*\.xml$/.test(n)).sort();
  for (const n of hf.filter((n) => n.includes("header"))) {
    const t = wordXmlToText(await zip.file(n)!.async("string"));
    if (t) parts.push("[Glava]\n" + t);
  }
  parts.push(wordXmlToText(await doc.async("string")));
  for (const n of hf.filter((n) => n.includes("footer"))) {
    const t = wordXmlToText(await zip.file(n)!.async("string"));
    if (t) parts.push("[Noga]\n" + t);
  }
  return parts.join("\n\n");
}

const mdCell = (v: string): string => v.replace(/\|/g, "\\|").replace(/\r?\n/g, " ").trim();
export function toMarkdownTable(rows: string[][], maxRows = 300): string {
  if (!rows.length) return "(prazna tabela)";
  const width = Math.max(...rows.map((r) => r.length));
  const norm = rows.slice(0, maxRows + 1).map((r) => Array.from({ length: width }, (_, i) => mdCell(r[i] ?? "")));
  const lines = ["| " + norm[0].join(" | ") + " |", "|" + " --- |".repeat(width)];
  for (const r of norm.slice(1)) lines.push("| " + r.join(" | ") + " |");
  if (rows.length > maxRows + 1) lines.push(`(… še ${rows.length - maxRows - 1} vrstic)`);
  return lines.join("\n");
}

function cellText(v: ExcelJS.CellValue): string {
  if (v == null) return "";
  if (v instanceof Date) return v.toISOString().slice(0, 10);
  if (typeof v === "object") {
    const o = v as unknown as Record<string, unknown>;
    if (Array.isArray(o.richText)) return (o.richText as { text: string }[]).map((r) => r.text).join("");
    if ("result" in o) return cellText(o.result as ExcelJS.CellValue);
    if ("text" in o) return String(o.text);
    if ("error" in o) return String(o.error);
    return "";
  }
  return String(v);
}

export async function xlsxText(buf: Buffer): Promise<string> {
  await loadOoxmlZip(buf, "Excel");
  const wb = new ExcelJS.Workbook();
  try { await wb.xlsx.load(buf as unknown as ArrayBuffer); }
  catch { throw new ParseError("Datoteka ni veljaven Excel (.xlsx)."); }
  const out: string[] = [];
  wb.eachSheet((ws) => {
    const rows: string[][] = [];
    ws.eachRow({ includeEmpty: false }, (row) => {
      const vals = (row.values as ExcelJS.CellValue[]).slice(1).map(cellText);
      rows.push(vals);
    });
    out.push(`## List: ${ws.name}\n` + toMarkdownTable(rows));
  });
  return out.join("\n\n");
}

export function parseCsv(text: string): string[][] {
  const first = text.split(/\r?\n/, 1)[0] ?? "";
  const delim = (first.match(/;/g)?.length ?? 0) > (first.match(/,/g)?.length ?? 0) ? ";" : first.includes("\t") && !first.includes(",") ? "\t" : ",";
  const rows: string[][] = [];
  let row: string[] = [], cell = "", q = false;
  for (let i = 0; i < text.length; i++) {
    const c = text[i];
    if (q) {
      if (c === '"' && text[i + 1] === '"') { cell += '"'; i++; }
      else if (c === '"') q = false;
      else cell += c;
    } else if (c === '"') q = true;
    else if (c === delim) { row.push(cell); cell = ""; }
    else if (c === "\n" || c === "\r") {
      if (c === "\r" && text[i + 1] === "\n") i++;
      row.push(cell); cell = "";
      if (row.some((x) => x !== "")) rows.push(row);
      row = [];
    } else cell += c;
  }
  row.push(cell);
  if (row.some((x) => x !== "")) rows.push(row);
  return rows;
}

// ---------- E-pošta (.eml) ----------
function decodeCharset(bytes: Buffer, charset: string): string {
  try { return new TextDecoder(charset.toLowerCase().replace(/^cp-?/, "windows-")).decode(bytes); }
  catch { return decodeText(bytes); }
}
function qpDecode(s: string): Buffer {
  const bytes: number[] = [];
  const src = s.replace(/=\r?\n/g, "");
  for (let i = 0; i < src.length; i++) {
    if (src[i] === "=" && /^[0-9A-F]{2}$/i.test(src.slice(i + 1, i + 3))) { bytes.push(parseInt(src.slice(i + 1, i + 3), 16)); i += 2; }
    else bytes.push(...Buffer.from(src[i], "utf8"));
  }
  return Buffer.from(bytes);
}
/** RFC 2047: =?utf-8?B?...?= / =?iso-8859-2?Q?...?= */
export function decodeMimeWords(s: string): string {
  return s.replace(/=\?([^?]+)\?([BbQq])\?([^?]*)\?=(\s+(?==\?))?/g, (_, cs: string, enc: string, data: string) => {
    const bytes = enc.toUpperCase() === "B" ? Buffer.from(data, "base64") : qpDecode(data.replace(/_/g, " "));
    return decodeCharset(bytes, cs);
  });
}
type MimePart = { headers: Record<string, string>; body: string };
function splitHeaders(raw: string): MimePart {
  const idx = raw.search(/\r?\n\r?\n/);
  const head = idx < 0 ? raw : raw.slice(0, idx);
  const body = idx < 0 ? "" : raw.slice(idx).replace(/^\r?\n\r?\n/, "");
  const headers: Record<string, string> = {};
  for (const line of head.replace(/\r?\n[ \t]+/g, " ").split(/\r?\n/)) {
    const m = /^([\w-]+):\s*(.*)$/.exec(line);
    if (m) headers[m[1].toLowerCase()] ??= m[2];
  }
  return { headers, body };
}
const param = (h: string, key: string): string =>
  decodeMimeWords(new RegExp(`${key}\\*?=\\s*"?([^";]+)"?`, "i").exec(h)?.[1] ?? "").replace(/^utf-8''/i, "");
function decodeBody(p: MimePart): string {
  const enc = (p.headers["content-transfer-encoding"] || "").toLowerCase();
  const cs = param(p.headers["content-type"] || "", "charset") || "utf-8";
  const bytes = enc === "base64" ? Buffer.from(p.body.replace(/\s+/g, ""), "base64") : enc === "quoted-printable" ? qpDecode(p.body) : Buffer.from(p.body, "latin1");
  return decodeCharset(bytes, cs);
}
const stripHtml = (h: string): string =>
  xmlDecode(h.replace(/<(script|style)[\s\S]*?<\/\1>/gi, "").replace(/<br\s*\/?>|<\/p>|<\/div>|<\/tr>/gi, "\n").replace(/<[^>]+>/g, "").replace(/&nbsp;/g, " ")).replace(/\n{3,}/g, "\n\n").trim();

export type EmlAttachment = { name: string; size: number; type: string };
export type ParsedEml = {
  from: string; fromName: string; fromAddress: string; to: string; cc: string; subject: string;
  date: string; dateIso: string | null; body: string; attachments: EmlAttachment[];
};
/** "Ime Priimek <ime@domena.si>" → ime in naslov */
function splitAddress(s: string): { name: string; address: string } {
  const m = /^\s*"?([^"<]*?)"?\s*<([^>]+)>/.exec(s);
  if (m) return { name: m[1].trim() || m[2].trim(), address: m[2].trim() };
  const a = s.trim();
  return { name: a, address: /@/.test(a) ? a : "" };
}
/** Strukturirano branje .eml (glava, besedilo, priloge) – za zavihek E-pošta. */
export function parseEml(buf: Buffer): ParsedEml {
  const raw = buf.toString("latin1");
  const top = splitHeaders(raw);
  const h = (k: string) => decodeMimeWords(decodeCharset(Buffer.from(top.headers[k] || "", "latin1"), "utf-8")).trim();
  let plain = "", html = "";
  const attachments: EmlAttachment[] = [];
  const walk = (p: MimePart, depth: number) => {
    const ct = (p.headers["content-type"] || "text/plain").toLowerCase();
    const disp = p.headers["content-disposition"] || "";
    if (ct.startsWith("multipart/") && depth < 5) {
      const b = param(p.headers["content-type"], "boundary");
      if (!b) return;
      for (const chunk of p.body.split("--" + b).slice(1)) {
        if (chunk.startsWith("--")) break;
        walk(splitHeaders(chunk.replace(/^\r?\n/, "")), depth + 1);
      }
      return;
    }
    const fname = param(disp, "filename") || param(p.headers["content-type"] || "", "name");
    if (/attachment/i.test(disp) || (fname && !ct.startsWith("text/"))) {
      const enc = (p.headers["content-transfer-encoding"] || "").toLowerCase();
      const size = enc === "base64" ? Buffer.from(p.body.replace(/\s+/g, ""), "base64").length : enc === "quoted-printable" ? qpDecode(p.body).length : Buffer.byteLength(p.body, "latin1");
      attachments.push({ name: ((fname || "priloga").split(/[\\/]/).pop() || "").slice(0, 180) || "priloga", size, type: ct.split(";")[0].trim() });
      return;
    }
    if (ct.startsWith("text/plain") && !plain) plain = decodeBody(p);
    else if (ct.startsWith("text/html") && !html) html = stripHtml(decodeBody(p));
  };
  walk(top, 0);
  const from = h("from"), date = h("date"), d = date ? new Date(date) : null;
  const fa = splitAddress(from);
  return { from, fromName: fa.name, fromAddress: fa.address, to: h("to"), cc: h("cc"), subject: h("subject"), date,
    dateIso: d && !isNaN(d.getTime()) ? d.toISOString() : null, body: (plain || html).replace(/\r\n/g, "\n").trim(), attachments };
}

/** Uvoz .eml v zavihek E-pošta: končnica .eml, ni prazno, največ 25 MB, mora imeti vsaj glavo sporočila. */
export function readEmailImport(name: string, buf: Buffer): ParsedEml {
  if (extOf(name) !== "eml") throw new ParseError(`»${name}« ni e-poštno sporočilo – dovoljene so samo datoteke .eml.`, 415);
  if (!buf.length) throw new ParseError(`Datoteka »${name}« je prazna.`, 400);
  if (buf.length > MAX_FILE_BYTES) throw new ParseError(`Datoteka »${name}« je večja od 25 MB.`, 413);
  const e = parseEml(buf);
  if (!e.from && !e.subject && !e.date) throw new ParseError(`»${name}« ni veljavno e-poštno sporočilo (manjka glava Od/Zadeva/Datum).`, 415);
  return e;
}

export function emlText(buf: Buffer): string {
  const e = parseEml(buf);
  const lines = [`Od: ${e.from}`, `Za: ${e.to}`];
  if (e.cc) lines.push(`Kp: ${e.cc}`);
  lines.push(`Zadeva: ${e.subject}`, `Datum: ${e.date}`);
  if (e.attachments.length) lines.push(`Priloge: ${e.attachments.map((a) => a.name).join(", ")}`);
  return lines.join("\n") + "\n\n" + e.body;
}

// ---------- PDF ----------
export async function pdfPages(buf: Buffer): Promise<string[]> {
  const pdf = await getDocumentProxy(new Uint8Array(buf));
  const { text } = await extractText(pdf, { mergePages: false });
  return (text as string[]).map((t) => String(t).replace(/[ \t]+\n/g, "\n").trim());
}

// ---------- Glavni vstop ----------
export type Parsed = { kind: Kind; status: ReadStatus; text: string; pages?: number; note?: string };

/** Prebere datoteko lokalno. Skenirani PDF-ji in slike dobijo status »Sken / OCR« (prebere jih AI). */
export async function parseFile(name: string, buf: Buffer): Promise<Parsed> {
  if (extOf(name) === "dwg") {
    throw new ParseError(DWG_UNSUPPORTED_MESSAGE, 415);
  }
  const kind = kindOf(name);
  switch (kind) {
    case "pdf": {
      if (buf.subarray(0, 5).toString("latin1") !== "%PDF-") return { kind: "binary", status: "Binarna", text: "", note: "Datoteka ni veljaven PDF dokument. Preverite, ali ni poškodovana, in jo poskusite znova shraniti kot PDF." };
      let pages: string[] = [];
      try { pages = await pdfPages(buf); } catch { return { kind, status: "Sken / OCR", text: "", note: "Besedila iz tega PDF-ja ni mogoče prebrati neposredno (datoteka je morda zaščitena ali skenirana). Asistent jo bo poskusil prebrati kot sliko." }; }
      const text = pages.map((t, i) => `[stran ${i + 1}]\n${t}`).join("\n\n");
      const scanned = pages.join("").replace(/\s/g, "").length < 50;
      return { kind, status: scanned ? "Sken / OCR" : "Prebrano", text: scanned ? "" : text, pages: pages.length };
    }
    case "docx": return { kind, status: "Prebrano", text: await docxText(buf) };
    case "doc": {
      const { docText } = await import("./doc-parser.ts");
      return { kind, status: "Prebrano", text: await docText(buf) };
    }
    case "xlsx": return { kind, status: "Prebrano", text: await xlsxText(buf) };
    case "csv": return { kind, status: "Prebrano", text: toMarkdownTable(parseCsv(decodeText(buf))) };
    case "txt": return { kind, status: "Prebrano", text: decodeText(buf) };
    case "eml": return { kind, status: "Prebrano", text: emlText(buf) };
    case "image": return { kind, status: "Sken / OCR", text: "" };
    case "dxf": {
      const { parseDxf } = await import("../cad/dxf-parser.ts");
      const parsed = parseDxf(name, buf);
      return { kind, status: "Prebrano", text: parsed.summaryText };
    }
    default: return { kind: "binary", status: "Binarna", text: "", note: "Vsebine te vrste datoteke ni mogoče prebrati – za pregled vsebine jo shranite kot PDF, Word, Excel ali sliko." };
  }
}

// ---------- ZIP ----------
export type ZipEntry = { path: string; buf: Buffer };

/**
 * Rekurzivno razpakira ZIP. Zavrne nevarne poti (../, absolutne), omeji število datotek,
 * skupno velikost (zaščita pred »zip bombo«) in globino gnezdenja.
 */
export async function extractZip(buf: Buffer, prefix = "", depth = 0, budget = { entries: 0, bytes: 0 }): Promise<{ files: ZipEntry[]; warnings: string[] }> {
  const files: ZipEntry[] = [], warnings: string[] = [];
  let zip: JSZip;
  try { zip = await JSZip.loadAsync(buf); } catch { throw new ParseError(`Arhiva »${prefix || "ZIP"}« ni mogoče odpreti.`); }
  for (const entry of Object.values(zip.files)) {
    if (entry.dir) continue;
    const original = (entry as unknown as { unsafeOriginalName?: string }).unsafeOriginalName ?? entry.name;
    const rel = safeRelPath(original);
    if (!rel || original !== entry.name) { warnings.push(`Zavrnjena nevarna pot v arhivu: ${original}`); continue; }
    if (/(^|\/)(__MACOSX|\.DS_Store|Thumbs\.db)(\/|$)/i.test(rel)) continue;
    if (++budget.entries > ZIP_LIMITS.maxEntries) throw new ParseError(`Arhiv ima preveč datotek (največ ${ZIP_LIMITS.maxEntries}).`, 413);
    const declared = (entry as unknown as { _data?: { uncompressedSize?: number } })._data?.uncompressedSize ?? 0;
    if (declared > MAX_FILE_BYTES) { warnings.push(`Preskočeno (večje od 25 MB): ${rel}`); continue; }
    if (budget.bytes + declared > ZIP_LIMITS.maxTotalBytes) throw new ParseError("Arhiv je po razpakiranju prevelik.", 413);
    const data = Buffer.from(await entry.async("uint8array"));
    budget.bytes += data.length;
    if (data.length > MAX_FILE_BYTES) { warnings.push(`Preskočeno (večje od 25 MB): ${rel}`); continue; }
    if (budget.bytes > ZIP_LIMITS.maxTotalBytes) throw new ParseError("Arhiv je po razpakiranju prevelik.", 413);
    const full = prefix ? prefix + "/" + rel : rel;
    if (kindOf(rel) === "zip") {
      if (depth + 1 >= ZIP_LIMITS.maxDepth) { warnings.push(`Pregloboko gnezden arhiv: ${full}`); continue; }
      const inner = await extractZip(data, full.replace(/\.zip$/i, ""), depth + 1, budget);
      files.push(...inner.files); warnings.push(...inner.warnings);
    } else files.push({ path: full, buf: data });
  }
  return { files, warnings };
}
