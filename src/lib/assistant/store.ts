// Začasna seja AI asistenta: data/assistant-tmp/<seja>/ (samodejno počiščeno po 24 h, brez zunanje baze)
import fs from "node:fs";
import path from "node:path";
import { createHash, randomUUID } from "node:crypto";
import { DATA_DIR } from "../../../server/config.ts";
import { extOf, type Kind, type ReadStatus } from "./file-parser.ts";

export const TMP_DIR = path.join(DATA_DIR, "assistant-tmp");
export const OCR_CACHE_DIR = path.join(DATA_DIR, "ocr-cache");
export const SESSION_TTL_MS = 24 * 60 * 60 * 1000;
export const ID_RE = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/;
const HASH_RE = /^[0-9a-f]{64}$/;

export type SFile = {
  id: string; name: string; path: string; size: number; ext: string; kind: Kind;
  status: ReadStatus; readVia: "local" | "ocr" | null; pages?: number; note?: string;
  origin: "upload" | "zip" | "output" | "dokumenti" | "predloga"; added: string;
};
export type OutKind = "pdf" | "docx" | "xlsx" | "zip";
export type SOutput = {
  id: string; group: string; version: number; name: string; kind: OutKind; action: string;
  created: string; size: number; pages?: number; model: unknown; parts?: { path: string; size: number }[];
};
export type Session = { id: string; created: string; updated: string; files: SFile[]; outputs: SOutput[] };

const dirOf = (sid: string) => path.join(TMP_DIR, sid);
const metaPath = (sid: string) => path.join(dirOf(sid), "session.json");

export function loadSession(sid: string, create = true): Session | null {
  if (!ID_RE.test(sid)) return null;
  try { return JSON.parse(fs.readFileSync(metaPath(sid), "utf8")) as Session; }
  catch {
    if (!create) return null;
    const now = new Date().toISOString();
    const s: Session = { id: sid, created: now, updated: now, files: [], outputs: [] };
    fs.mkdirSync(path.join(dirOf(sid), "in"), { recursive: true });
    fs.mkdirSync(path.join(dirOf(sid), "out"), { recursive: true });
    saveSession(s);
    return s;
  }
}
export function saveSession(s: Session): void {
  s.updated = new Date().toISOString();
  fs.mkdirSync(dirOf(s.id), { recursive: true });
  const tmp = metaPath(s.id) + ".tmp";
  fs.writeFileSync(tmp, JSON.stringify(s, null, 1));
  fs.renameSync(tmp, metaPath(s.id));
}
/** Spremeni sejo pod »zaklepom« (sinhrono branje-sprememba-zapis). */
export function updateSession(sid: string, fn: (s: Session) => void): Session {
  const s = loadSession(sid)!;
  fn(s);
  saveSession(s);
  return s;
}
export function deleteSession(sid: string): void {
  if (ID_RE.test(sid)) fs.rmSync(dirOf(sid), { recursive: true, force: true });
}

// ---------- Vhodne datoteke ----------
const inPath = (sid: string, fid: string) => path.join(dirOf(sid), "in", fid);
export function writeInput(sid: string, buf: Buffer, text: string): string {
  const id = randomUUID();
  fs.mkdirSync(path.join(dirOf(sid), "in"), { recursive: true });
  fs.writeFileSync(inPath(sid, id), buf);
  fs.writeFileSync(inPath(sid, id) + ".txt", text);
  return id;
}
export const readInput = (sid: string, fid: string): Buffer | null => {
  if (!ID_RE.test(fid)) return null;
  try { return fs.readFileSync(inPath(sid, fid)); } catch { return null; }
};
export const readInputText = (sid: string, fid: string): string => {
  try { return fs.readFileSync(inPath(sid, fid) + ".txt", "utf8"); } catch { return ""; }
};
export const writeInputText = (sid: string, fid: string, text: string): void => fs.writeFileSync(inPath(sid, fid) + ".txt", text);
export function removeInput(sid: string, fid: string): void {
  if (!ID_RE.test(fid)) return;
  fs.rmSync(inPath(sid, fid), { force: true });
  fs.rmSync(inPath(sid, fid) + ".txt", { force: true });
}

export function newFileMeta(p: Omit<SFile, "id" | "ext" | "added">, id: string): SFile {
  return { id, ext: extOf(p.name), added: new Date().toISOString(), ...p };
}

// ---------- Izhodne datoteke ----------
const outPath = (sid: string, oid: string, part?: number) => path.join(dirOf(sid), "out", part == null ? oid : `${oid}-${part}`);
export function writeOutput(sid: string, o: Omit<SOutput, "id" | "created" | "size" | "version" | "group"> & { group?: string },
  data: Uint8Array, parts?: { path: string; buf: Uint8Array }[]): SOutput {
  const id = randomUUID();
  fs.mkdirSync(path.join(dirOf(sid), "out"), { recursive: true });
  fs.writeFileSync(outPath(sid, id), data);
  parts?.forEach((p, i) => fs.writeFileSync(outPath(sid, id, i), p.buf));
  let out!: SOutput;
  updateSession(sid, (s) => {
    const group = o.group ?? id;
    const version = s.outputs.filter((x) => x.group === group).reduce((m, x) => Math.max(m, x.version), 0) + 1;
    out = { ...o, id, group, version, created: new Date().toISOString(), size: data.byteLength,
      parts: parts?.map((p) => ({ path: p.path, size: p.buf.byteLength })) };
    s.outputs.push(out);
  });
  return out;
}
export const readOutput = (sid: string, oid: string, part?: number): Buffer | null => {
  if (!ID_RE.test(oid)) return null;
  try { return fs.readFileSync(outPath(sid, oid, part)); } catch { return null; }
};

/** Odstrani rezultat (in njegove dele) iz seje. Briše samo v data/assistant-tmp/<seja>/out. */
export function removeOutput(sid: string, oid: string): boolean {
  if (!ID_RE.test(sid) || !ID_RE.test(oid)) return false;
  let found = false;
  updateSession(sid, (s) => {
    const o = s.outputs.find((x) => x.id === oid);
    if (!o) return;
    found = true;
    fs.rmSync(outPath(sid, oid), { force: true });
    (o.parts ?? []).forEach((_, i) => fs.rmSync(outPath(sid, oid, i), { force: true }));
    s.outputs = s.outputs.filter((x) => x.id !== oid);
  });
  return found;
}
/** Odstrani več vhodnih datotek iz seje (izvirniki v data/uploads/ ostanejo nedotaknjeni). */
export function removeInputs(sid: string, ids: string[]): number {
  const set = new Set(ids.filter((id) => ID_RE.test(id)));
  let n = 0;
  updateSession(sid, (s) => {
    for (const f of s.files) if (set.has(f.id)) { removeInput(sid, f.id); n++; }
    s.files = s.files.filter((f) => !set.has(f.id));
  });
  return n;
}

// ---------- Predpomnilnik OCR po vsebini (SHA-256) ----------
export const contentHash = (buf: Buffer | Uint8Array): string => createHash("sha256").update(buf).digest("hex");

export function readOcrCache(hash: string, maxAgeMs = SESSION_TTL_MS): string | null {
  if (!HASH_RE.test(hash)) return null;
  const p = path.join(OCR_CACHE_DIR, `${hash}.txt`);
  try {
    const st = fs.statSync(p);
    if (Date.now() - st.mtimeMs > maxAgeMs) { fs.rmSync(p, { force: true }); return null; }
    return fs.readFileSync(p, "utf8");
  } catch { return null; }
}

export function writeOcrCache(hash: string, text: string): void {
  if (!HASH_RE.test(hash)) return;
  fs.mkdirSync(OCR_CACHE_DIR, { recursive: true });
  const p = path.join(OCR_CACHE_DIR, `${hash}.txt`);
  const tmp = `${p}.${randomUUID()}.tmp`;
  fs.writeFileSync(tmp, text, "utf8");
  fs.renameSync(tmp, p);
}

export function cleanupOcrCache(now = Date.now()): number {
  let removed = 0;
  let files: string[] = [];
  try { files = fs.readdirSync(OCR_CACHE_DIR); } catch { return 0; }
  for (const name of files) {
    const full = path.join(OCR_CACHE_DIR, name);
    try {
      const st = fs.statSync(full);
      if (now - st.mtimeMs > SESSION_TTL_MS || !/^[0-9a-f]{64}\.txt$/.test(name)) {
        fs.rmSync(full, { force: true });
        removed++;
      }
    } catch { /* preskoči */ }
  }
  return removed;
}

// ---------- Čiščenje ----------
export function cleanupSessions(now = Date.now()): number {
  let removed = 0;
  cleanupOcrCache(now);
  let dirs: string[] = [];
  try { dirs = fs.readdirSync(TMP_DIR); } catch { return 0; }
  for (const d of dirs) {
    const full = path.join(TMP_DIR, d);
    let ts = 0;
    try { ts = fs.statSync(path.join(full, "session.json")).mtimeMs; } catch { try { ts = fs.statSync(full).mtimeMs; } catch { continue; } }
    if (now - ts > SESSION_TTL_MS || !ID_RE.test(d)) { fs.rmSync(full, { recursive: true, force: true }); removed++; }
  }
  return removed;
}

/** Takoj pobriše vse začasne mape sej AI Asistenta (data/assistant-tmp/) in predpomnilnik OCR (data/ocr-cache/). */
export function purgeAllSessionsAndCache(): { sessions: number; ocrFiles: number } {
  let sessions = 0, ocrFiles = 0;
  try {
    for (const d of fs.readdirSync(TMP_DIR)) {
      fs.rmSync(path.join(TMP_DIR, d), { recursive: true, force: true });
      sessions++;
    }
  } catch { /* */ }
  try {
    for (const f of fs.readdirSync(OCR_CACHE_DIR)) {
      fs.rmSync(path.join(OCR_CACHE_DIR, f), { recursive: true, force: true });
      ocrFiles++;
    }
  } catch { /* */ }
  return { sessions, ocrFiles };
}
