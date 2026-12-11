// Knjižnica predlog (»Muštri«): data/templates/<id>.docx + data/templates/index.json (brez zunanje baze).
// Izvirne predloge so samo za branje – AI Asistent vedno dela na kopiji v začasni seji.
import fs from "node:fs";
import path from "node:path";
import { randomUUID } from "node:crypto";
import { DATA_DIR } from "../../../server/config.ts";
import { MAX_FILE_BYTES, ParseError, docxText } from "./file-parser.ts";
import { ID_RE, newFileMeta, updateSession, writeInput, type SFile } from "./store.ts";

export const TEMPLATES_DIR = path.join(DATA_DIR, "templates");
export const CATEGORIES = ["Ponudba", "DGD", "PZI", "PID", "Dopis", "Drugo"] as const;
export type Category = (typeof CATEGORIES)[number];

export type Template = {
  id: string; name: string; category: Category; filename: string; size: number; createdAt: string;
  placeholders: string[]; extractedPreview: string;
};

const indexPath = () => path.join(TEMPLATES_DIR, "index.json");
const filePath = (id: string) => path.join(TEMPLATES_DIR, id + ".docx");

export function listTemplates(): Template[] {
  try {
    const list = JSON.parse(fs.readFileSync(indexPath(), "utf8")) as Template[];
    return Array.isArray(list) ? list : [];
  } catch { return []; }
}
function saveIndex(list: Template[]): void {
  fs.mkdirSync(TEMPLATES_DIR, { recursive: true });
  const tmp = indexPath() + ".tmp";
  fs.writeFileSync(tmp, JSON.stringify(list, null, 1));
  fs.renameSync(tmp, indexPath());
}
export const getTemplate = (id: string): Template | null => (ID_RE.test(id) ? listTemplates().find((t) => t.id === id) ?? null : null);
export function readTemplate(id: string): Buffer | null {
  if (!getTemplate(id)) return null;
  try { return fs.readFileSync(filePath(id)); } catch { return null; }
}

/** Zazna polja za izpolnjevanje: [NAROČNIK], {{lokacija}}, <<datum>>, «parcela», ______ */
export function detectPlaceholders(text: string): string[] {
  const out: string[] = [];
  const add = (s: string) => { const t = s.trim(); if (t && !out.includes(t)) out.push(t); };
  for (const m of text.matchAll(/\{\{\s*[^{}\n]{1,40}?\s*\}\}|\[[^[\]\n]{2,40}\]|<<[^<>\n]{1,40}>>|«[^«»\n]{1,40}»/g)) {
    if (/^\[(Glava|Noga)\]$/.test(m[0])) continue; // oznake iz docxText
    add(m[0]);
  }
  if (/_{4,}/.test(text)) add("____");
  if (/\.{6,}/.test(text)) add("......");
  return out.slice(0, 60);
}

const cleanName = (s: string) => String(s || "").replace(/[\u0000-\u001f<>:"/\\|?*]+/g, " ").replace(/\s{2,}/g, " ").trim().slice(0, 120);

/** Shrani novo Word predlogo (preveri končnico, PK podpis, velikost, berljivost). */
export async function addTemplate(input: { filename: string; name?: string; category?: string; buf: Buffer }): Promise<Template> {
  const filename = cleanName(path.basename(String(input.filename || "").replace(/\\/g, "/"))) || "predloga.docx";
  if (!/\.docx$/i.test(filename)) throw new ParseError("Predloga mora biti Word dokument (.docx).", 415);
  if (!input.buf.length) throw new ParseError("Datoteka je prazna.", 400);
  if (input.buf.length > MAX_FILE_BYTES) throw new ParseError("Predloga je večja od 25 MB.", 413);
  if (input.buf[0] !== 0x50 || input.buf[1] !== 0x4b) throw new ParseError("Datoteka ni veljaven Word (.docx) dokument.", 415);
  const text = await docxText(input.buf); // vrže ParseError, če ni word/document.xml
  const category = (CATEGORIES as readonly string[]).includes(String(input.category)) ? (input.category as Category) : "Drugo";
  const t: Template = {
    id: randomUUID(), name: cleanName(input.name || "") || filename.replace(/\.docx$/i, ""), category, filename,
    size: input.buf.length, createdAt: new Date().toISOString(),
    placeholders: detectPlaceholders(text),
    extractedPreview: text.replace(/\s+/g, " ").trim().slice(0, 400),
  };
  fs.mkdirSync(TEMPLATES_DIR, { recursive: true });
  fs.writeFileSync(filePath(t.id), input.buf);
  saveIndex([...listTemplates(), t]);
  return t;
}

export function deleteTemplate(id: string): boolean {
  if (!getTemplate(id)) return false;
  fs.rmSync(filePath(id), { force: true });
  saveIndex(listTemplates().filter((t) => t.id !== id));
  return true;
}

/** Lahek seznam za Gemini (malo žetonov). */
export const templateCatalog = (): string =>
  listTemplates().map((t) => `- templateId: ${t.id} | ${t.name} | ${t.category} | polja: ${t.placeholders.length ? t.placeholders.join(", ") : "(brez oznak)"}`).join("\n");

/** Kopira predlogo iz knjižnice v začasno sejo (izvirnik ostane nedotaknjen). */
export async function importTemplate(sid: string, id: string): Promise<SFile | null> {
  const t = getTemplate(id), buf = t && readTemplate(id);
  if (!t || !buf) return null;
  const text = await docxText(buf).catch(() => "");
  const fid = writeInput(sid, buf, text);
  const name = /\.docx$/i.test(t.name) ? t.name : t.name + ".docx";
  const meta = newFileMeta({ name, path: "Predloge/" + name, size: buf.length, kind: "docx", status: "Prebrano", readVia: "local", origin: "predloga" }, fid);
  updateSession(sid, (s) => { s.files.push(meta); });
  return meta;
}
