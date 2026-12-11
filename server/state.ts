// Strežniška shramba stanja aplikacije (projekti, dokumenti, e-pošta, ponudbe) v data/projects.json
// in varno brisanje naloženih datotek iz data/uploads/. Brez zunanje baze: ena JSON datoteka, atomaren zapis.
import { randomUUID } from "node:crypto";
import fs from "node:fs";
import path from "node:path";
import type http from "node:http";

/** Ključi, ki se hranijo na strežniku (podatki podjetja ostanejo v data.js). */
export const LIST_KEYS = ["projects", "documents", "emails", "offers"] as const;
export const MAP_KEYS = ["fields", "checklist", "linked"] as const;
export const MAX_STATE_BYTES = 10 * 1024 * 1024;
const MAX_ITEMS = 5000;
/** Ročno urejena besedila (ponudba, DGD, PZI, PID): ključ "<projekt>|<vrsta>" → besedilo. */
const MAX_TEXT_CHARS = 100_000, MAX_TEXTS_CHARS = 5_000_000;
/** Ime naložene datoteke: <uuid> ali <uuid>.<končnica> – nič drugega (brez poti, brez ..). */
export const UPLOAD_NAME_RE = /^([0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12})(?:\.([a-z0-9]{1,8}))?$/;
const UUID_RE = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
export const PROJECT_ID_RE = /^[A-Za-z0-9_-]{1,64}$/;
export const PROJECTS_DIR_NAME = "projekti";

const BASE64_KEYS = new Set(["base64", "contentBase64", "fileData", "dataUrl", "rawBytes"]);
const CACHE_TEXT_KEYS = new Set(["extractedText", "ocrText", "ocrCache", "rawText", "htmlBody", "cachedText", "cache"]);
const DATA_URI_RE = /^data:([^;]+);base64,([A-Za-z0-9+/=\s]+)$/;
const MIME_EXT: Record<string, string> = {
  "application/pdf": "pdf",
  "application/vnd.openxmlformats-officedocument.wordprocessingml.document": "docx",
  "application/msword": "doc",
  "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet": "xlsx",
  "text/csv": "csv",
  "text/plain": "txt",
  "message/rfc822": "eml",
  "application/zip": "zip",
  "image/png": "png",
  "image/jpeg": "jpg",
  "image/webp": "webp",
};

type Item = Record<string, unknown> & { id: string };
export type AppState = {
  version: 1; rev: number; updatedAt: string | null;
  projects: Item[]; documents: Item[]; emails: Item[]; offers: Item[];
  fields: Record<string, unknown>; checklist: Record<string, unknown>; linked: Record<string, unknown>; merge: string[];
  texts: Record<string, string>;
};

export class StateError extends Error {
  status: number;
  extra: Record<string, unknown>;
  constructor(message: string, status = 400, extra: Record<string, unknown> = {}) { super(message); this.status = status; this.extra = extra; }
}

export const emptyState = (): AppState => ({
  version: 1, rev: 0, updatedAt: null, projects: [], documents: [], emails: [], offers: [], fields: {}, checklist: {}, linked: {}, merge: [], texts: {},
});
const isObj = (v: unknown): v is Record<string, unknown> => !!v && typeof v === "object" && !Array.isArray(v);

/** Preveri strukturo stanja iz brskalnika in vrne očiščeno kopijo (neznani ključi se zavržejo). */
export function validateState(body: unknown): Omit<AppState, "version" | "rev" | "updatedAt"> {
  if (!isObj(body)) throw new StateError("Stanje mora biti objekt JSON.");
  const out = emptyState();
  const cloudEnabled = (process.env.CLOUD_STORAGE_ENABLED ?? "").trim().toLowerCase() === "true";
  for (const k of LIST_KEYS) {
    const v = body[k];
    if (!Array.isArray(v)) throw new StateError(`Manjka seznam »${k}«.`);
    if (v.length > MAX_ITEMS) throw new StateError(`Seznam »${k}« ima preveč zapisov (največ ${MAX_ITEMS}).`, 413);
    for (const it of v) {
      if (!isObj(it) || typeof it.id !== "string" || !it.id) throw new StateError(`Zapis v »${k}« nima veljavnega ID.`);
      if (!cloudEnabled) {
        for (const [fk, fv] of Object.entries(it)) {
          if ((fk === "filePath" || fk.endsWith("Path")) && typeof fv === "string" && /^(?:https?|s3|gs|ftp|azure|blob):\/\//i.test(fv.trim())) {
            throw new StateError("Shranjevanje datotek v zunanje ali oblačne shrambe je izklopljeno.", 400);
          }
        }
      }
    }
    out[k] = v as Item[];
  }
  for (const k of MAP_KEYS) {
    if (body[k] == null) continue;
    if (!isObj(body[k])) throw new StateError(`»${k}« mora biti objekt.`);
    out[k] = body[k] as Record<string, unknown>;
  }
  if (body.merge != null) {
    if (!Array.isArray(body.merge) || body.merge.some((x) => typeof x !== "string")) throw new StateError("»merge« mora biti seznam ID-jev.");
    out.merge = body.merge as string[];
  }
  if (body.texts != null) {
    if (!isObj(body.texts)) throw new StateError("»texts« mora biti objekt besedil.");
    const entries = Object.entries(body.texts);
    if (entries.length > MAX_ITEMS) throw new StateError(`Preveč urejenih besedil (največ ${MAX_ITEMS}).`, 413);
    let total = 0;
    for (const [k, v] of entries) {
      if (!k || k.length > 200 || typeof v !== "string") throw new StateError("»texts« sme vsebovati samo besedila.");
      total += v.length;
      if (v.length > MAX_TEXT_CHARS) throw new StateError(`Besedilo dokumenta je predolgo (največ ${MAX_TEXT_CHARS} znakov).`, 413);
    }
    if (total > MAX_TEXTS_CHARS) throw new StateError("Urejena besedila so skupaj prevelika.", 413);
    out.texts = body.texts as Record<string, string>;
  }
  const { version: _v, rev: _r, updatedAt: _u, ...data } = out;
  return data;
}

export function createStore(dataDir: string) {
  const stateFile = path.join(dataDir, "projects.json");
  const uploadDir = path.join(dataDir, "uploads");
  const projectsDir = path.join(dataDir, PROJECTS_DIR_NAME);

  function projectDir(projectId: string): string {
    if (!PROJECT_ID_RE.test(projectId)) throw new StateError("Neveljaven ID projekta.", 400);
    const root = path.resolve(projectsDir);
    const resolved = path.resolve(root, projectId);
    if (!resolved.startsWith(root + path.sep)) throw new StateError("Neveljavna pot projekta.", 400);
    return resolved;
  }

  function safeSubPath(relPath: string): string | null {
    const clean = relPath.replace(/\\/g, "/").replace(/^\/+/, "");
    if (!clean || clean.includes("..") || /[\u0000-\u001f]/.test(clean)) return null;
    const root = path.resolve(dataDir);
    const target = path.resolve(root, clean);
    return target.startsWith(root + path.sep) ? target : null;
  }

  function safeToken(raw: string, fallback = "zapis"): string {
    return String(raw || "").replace(/[^A-Za-z0-9._-]+/g, "_").replace(/^_+|_+$/g, "").slice(0, 64) || fallback;
  }

  function inferExt(mime: string | undefined, item: Record<string, unknown>): string {
    if (mime && MIME_EXT[mime.toLowerCase()]) return MIME_EXT[mime.toLowerCase()];
    if (typeof item.ext === "string" && /^[a-z0-9]{1,8}$/i.test(item.ext)) return item.ext.toLowerCase();
    if (typeof item.name === "string") {
      const m = /\.([a-z0-9]{1,8})$/i.exec(item.name);
      if (m) return m[1].toLowerCase();
    }
    return "bin";
  }

  /**
   * Vse velike vdelane vsebine (Base64 datoteke ali dolge predpomnilnike besedil)
   * prestavi iz JSON metapodatkov v ločeno podmapo projekta na disku (data/projekti/<projectId>/).
   */
  function offloadLargePayloads<T extends Pick<AppState, "projects" | "documents" | "emails" | "offers">>(data: T): boolean {
    let changed = false;
    const groups: [keyof Pick<AppState, "projects" | "documents" | "emails" | "offers">, number][] = [
      ["projects", 32_768],
      ["documents", 32_768],
      ["offers", 32_768],
      ["emails", 65_536],
    ];
    for (const [listKey, textLimit] of groups) {
      const items = data[listKey];
      if (!Array.isArray(items)) continue;
      for (const item of items) {
        const folderId = listKey === "projects"
          ? (typeof item.id === "string" && PROJECT_ID_RE.test(item.id) ? item.id : "_splosno")
          : (typeof item.project === "string" && PROJECT_ID_RE.test(item.project) ? item.project : "_splosno");

        for (const key of Object.keys(item)) {
          const val = item[key];
          if (typeof val !== "string" || !val) continue;
          const uriMatch = DATA_URI_RE.exec(val);
          if (uriMatch || BASE64_KEYS.has(key)) {
            const b64 = (uriMatch ? uriMatch[2] : val).replace(/\s+/g, "");
            if (!b64) continue;
            const buf = Buffer.from(b64, "base64");
            const ext = inferExt(uriMatch?.[1], item);
            const fid = typeof item.fileId === "string" && UUID_RE.test(item.fileId) ? item.fileId : randomUUID();
            const dir = projectDir(folderId);
            fs.mkdirSync(dir, { recursive: true });
            const fileName = `${fid}.${ext}`;
            fs.writeFileSync(path.join(dir, fileName), buf);
            const meta = {
              id: fid,
              name: typeof item.name === "string" ? item.name : fileName,
              size: buf.length,
              pages: typeof item.pages === "number" ? item.pages : 0,
              ext,
              projectId: folderId,
              uploaded: new Date().toISOString(),
            };
            fs.writeFileSync(path.join(dir, `${fid}.json`), JSON.stringify(meta, null, 2));
            delete item[key];
            if (!item.fileId) item.fileId = fid;
            item.filePath = `${PROJECTS_DIR_NAME}/${folderId}/${fileName}`;
            changed = true;
            continue;
          }
          if (key.endsWith("Path") || key === "id" || key === "name" || key === "filePath") continue;
          if (CACHE_TEXT_KEYS.has(key) || val.length > textLimit) {
            const cacheDir = path.join(projectDir(folderId), "predpomnilnik");
            fs.mkdirSync(cacheDir, { recursive: true });
            const cacheName = `${safeToken(String(item.id || randomUUID()))}-${safeToken(key, "besedilo")}.txt`;
            fs.writeFileSync(path.join(cacheDir, cacheName), val, "utf8");
            delete item[key];
            item[key + "Path"] = `${PROJECTS_DIR_NAME}/${folderId}/predpomnilnik/${cacheName}`;
            changed = true;
          }
        }
      }
    }
    return changed;
  }

  function read(): AppState {
    let raw: string;
    try { raw = fs.readFileSync(stateFile, "utf8"); } catch { return emptyState(); }
    try {
      const s = JSON.parse(raw);
      return { ...emptyState(), ...validateState(s), rev: Number(s.rev) || 0, updatedAt: s.updatedAt ?? null };
    } catch {
      // poškodovana datoteka: shrani kopijo (nikoli je ne prepišemo brez sledu) in začni s praznim stanjem
      try { fs.renameSync(stateFile, `${stateFile}.poskodovano-${Date.now()}`); } catch { /* */ }
      return emptyState();
    }
  }

  function removeProjectDir(projectId: string): boolean {
    if (!PROJECT_ID_RE.test(projectId)) return false;
    const dir = projectDir(projectId);
    if (!fs.existsSync(dir)) return false;
    fs.rmSync(dir, { recursive: true, force: true });
    return true;
  }

  /** Atomaren zapis (začasna datoteka + preimenovanje). baseRev ≠ trenutna različica → 409 (sprememba v drugem oknu). */
  function write(body: unknown, baseRev?: unknown): AppState {
    const data = validateState(body);
    const cur = read();
    if (typeof baseRev === "number" && baseRev !== cur.rev) {
      throw new StateError("Podatki so bili medtem spremenjeni v drugem oknu ali brskalniku.", 409, { rev: cur.rev });
    }
    // stran, odprta pred posodobitvijo aplikacije, besedil še ne pošilja – že shranjenih ne sme izbrisati
    if (isObj(body) && body.texts == null) data.texts = cur.texts;
    offloadLargePayloads(data);
    const next: AppState = { version: 1, rev: cur.rev + 1, updatedAt: new Date().toISOString(), ...data };
    save(next);
    const nextIds = new Set(next.projects.map((p) => p.id));
    for (const p of cur.projects) {
      if (!nextIds.has(p.id)) removeProjectDir(p.id);
    }
    return next;
  }
  function save(next: AppState): void {
    fs.mkdirSync(dataDir, { recursive: true });
    const tmp = `${stateFile}.${process.pid}.${Date.now()}.tmp`;
    try {
      fs.writeFileSync(tmp, JSON.stringify(next, null, 1));
      fs.renameSync(tmp, stateFile);
    } catch (e) { fs.rmSync(tmp, { force: true }); throw e; }
  }

  function saveProjectFile(
    name: string,
    buf: Buffer,
    projectId?: string | null,
    metaExtra: Record<string, unknown> = {},
  ): { id: string; name: string; size: number; pages: number; ext: string; uploaded: string; projectId?: string; filePath: string } {
    const id = randomUUID();
    const ext = (/\.([a-z0-9]{1,8})$/i.exec(name)?.[1] ?? "bin").toLowerCase();
    const validPid = typeof projectId === "string" && PROJECT_ID_RE.test(projectId.trim()) ? projectId.trim() : null;
    const dir = validPid ? projectDir(validPid) : uploadDir;
    fs.mkdirSync(dir, { recursive: true });
    const fileName = `${id}.${ext}`;
    fs.writeFileSync(path.join(dir, fileName), buf);
    const pages = typeof metaExtra.pages === "number" ? metaExtra.pages : 0;
    const relPath = validPid ? `${PROJECTS_DIR_NAME}/${validPid}/${fileName}` : `uploads/${fileName}`;
    const meta = {
      id,
      name,
      size: buf.length,
      pages,
      ext,
      ...(validPid ? { projectId: validPid } : {}),
      filePath: relPath,
      uploaded: new Date().toISOString(),
    };
    fs.writeFileSync(path.join(dir, `${id}.json`), JSON.stringify(meta, null, 2));
    return meta;
  }

  function saveProjectExport(projectId: string, fileName: string, buf: Buffer): string {
    const dir = path.join(projectDir(projectId), "izvozi");
    fs.mkdirSync(dir, { recursive: true });
    const safeName = path.basename(fileName).replace(/[\\/:*?"<>|\u0000-\u001f]/g, "_").slice(0, 180) || "izvoz.bin";
    const target = path.resolve(dir, safeName);
    if (!target.startsWith(path.resolve(dir) + path.sep)) throw new StateError("Neveljavno ime izvoza.", 400);
    fs.writeFileSync(target, buf);
    return `${PROJECTS_DIR_NAME}/${projectId}/izvozi/${safeName}`;
  }

  type UploadRecord = {
    meta: { id: string; name: string; size: number; pages: number; ext?: string; uploaded: string; projectId?: string; filePath?: string };
    filePath: string;
    metaPath: string;
  };

  function readMetaAt(metaPath: string, fallbackDir: string, id: string): UploadRecord | null {
    if (!fs.existsSync(metaPath)) return null;
    try {
      const meta = JSON.parse(fs.readFileSync(metaPath, "utf8")) as UploadRecord["meta"];
      const ext = meta.ext && /^[a-z0-9]{1,8}$/i.test(meta.ext) ? meta.ext : "pdf";
      const filePath = path.join(fallbackDir, `${id}.${ext}`);
      if (!fs.existsSync(filePath)) return null;
      return { meta, filePath, metaPath };
    } catch { return null; }
  }

  function findUpload(id: string): UploadRecord | null {
    if (!UUID_RE.test(id)) return null;
    const legacy = readMetaAt(path.join(uploadDir, `${id}.json`), uploadDir, id);
    if (legacy) return legacy;

    const cur = read();
    for (const item of [...cur.documents, ...cur.emails]) {
      if (item.fileId !== id) continue;
      if (typeof item.filePath === "string") {
        const resolved = safeSubPath(item.filePath);
        if (resolved && fs.existsSync(resolved)) {
          const dir = path.dirname(resolved);
          const rec = readMetaAt(path.join(dir, `${id}.json`), dir, id);
          if (rec) return rec;
        }
      }
      if (typeof item.project === "string" && PROJECT_ID_RE.test(item.project)) {
        const pDir = projectDir(item.project);
        const rec = readMetaAt(path.join(pDir, `${id}.json`), pDir, id);
        if (rec) return rec;
      }
    }

    if (fs.existsSync(projectsDir)) {
      for (const ent of fs.readdirSync(projectsDir, { withFileTypes: true })) {
        if (!ent.isDirectory()) continue;
        const pDir = path.join(projectsDir, ent.name);
        const rec = readMetaAt(path.join(pDir, `${id}.json`), pDir, id);
        if (rec) return rec;
      }
    }
    return null;
  }

  /**
   * Izbriše vse podatke. Najprej kopira projects.json, data/uploads/ in data/projekti/ v data/backups/backup-<čas>/
   * ter preveri kopije; če varnostna kopija ne uspe, se ne izbriše nič.
   */
  function reset(now = new Date()): { backup: string; files: number; rev: number; notDeleted: number } {
    const p2 = (n: number) => String(n).padStart(2, "0");
    const stamp = `backup-${now.getFullYear()}-${p2(now.getMonth() + 1)}-${p2(now.getDate())}_${p2(now.getHours())}-${p2(now.getMinutes())}-${p2(now.getSeconds())}`;
    const root = path.join(dataDir, "backups");
    let name = stamp;
    for (let n = 2; fs.existsSync(path.join(root, name)); n++) name = `${stamp}-${n}`;
    const dir = path.join(root, name);
    let files: string[] = [];
    const copyTree = (srcRoot: string, dstRoot: string): number => {
      if (!fs.existsSync(srcRoot)) return 0;
      fs.mkdirSync(dstRoot, { recursive: true });
      let count = 0;
      for (const ent of fs.readdirSync(srcRoot, { withFileTypes: true })) {
        const from = path.join(srcRoot, ent.name), to = path.join(dstRoot, ent.name);
        if (ent.isDirectory()) { count += copyTree(from, to); continue; }
        if (!ent.isFile()) continue;
        fs.copyFileSync(from, to, fs.constants.COPYFILE_EXCL);
        if (fs.statSync(from).size !== fs.statSync(to).size) throw new Error("Kopija ni popolna: " + to);
        count++;
      }
      return count;
    };
    let copiedProjectFiles = 0;
    try {
      fs.mkdirSync(path.join(dir, "uploads"), { recursive: true });
      if (fs.existsSync(uploadDir)) files = fs.readdirSync(uploadDir, { withFileTypes: true }).filter((f) => f.isFile()).map((f) => f.name);
      const copies = files.map((f) => [path.join(uploadDir, f), path.join(dir, "uploads", f)]);
      if (fs.existsSync(stateFile)) copies.push([stateFile, path.join(dir, "projects.json")]);
      for (const [from, to] of copies) {
        fs.copyFileSync(from, to, fs.constants.COPYFILE_EXCL);
        if (fs.statSync(from).size !== fs.statSync(to).size) throw new Error("Kopija ni popolna: " + to);
      }
      copiedProjectFiles = copyTree(projectsDir, path.join(dir, PROJECTS_DIR_NAME));
    } catch (e) {
      console.error("Napaka pri ustvarjanju varnostne kopije:", e instanceof Error ? e.name : "neznana napaka");
      try { fs.rmSync(dir, { recursive: true, force: true }); } catch { /* */ }
      throw new StateError("Varnostne kopije ni bilo mogoče ustvariti, zato ni bilo izbrisano nič.", 500);
    }
    // najprej prazno stanje, šele nato datoteke (ob napaki ostanejo odvečne datoteke, ne pa zapisi brez datotek)
    const next: AppState = { ...emptyState(), rev: read().rev + 1, updatedAt: now.toISOString() };
    save(next);
    let notDeleted = 0;
    for (const f of files) { try { fs.rmSync(path.join(uploadDir, f), { force: true }); } catch { notDeleted++; } }
    if (fs.existsSync(projectsDir)) {
      try { fs.rmSync(projectsDir, { recursive: true, force: true }); } catch { notDeleted++; }
    }
    return { backup: `data/backups/${name}`, files: files.length + copiedProjectFiles, rev: next.rev, notDeleted };
  }

  /** ID-ji datotek, ki jih uporablja kakšen aktiven zapis (dokument ali e-pošta). */
  const usedUploads = (s = read()): Set<string> =>
    new Set([...s.documents, ...s.emails].map((x) => x.fileId).filter((x): x is string => typeof x === "string"));

  /** Izbriše naloženo datoteko (in njen .json opis) – iz data/uploads/ ali data/projekti/<projectId>/. */
  function deleteUpload(name: string): { removed: string[] } {
    const m = UPLOAD_NAME_RE.exec(String(name));
    if (!m) throw new StateError("Neveljavno ime datoteke.", 400);
    const id = m[1];
    if (usedUploads().has(id)) throw new StateError("Datoteko še uporablja dokument ali e-poštno sporočilo – najprej odstranite zapis.", 409);
    const found = findUpload(id);
    const baseDir = found ? path.dirname(found.metaPath) : uploadDir;
    let ext = m[2];
    if (found?.meta.ext) ext = found.meta.ext;
    else {
      try { ext = JSON.parse(fs.readFileSync(path.join(baseDir, id + ".json"), "utf8")).ext || ext; } catch { /* brez opisa */ }
    }
    const allowedRoots = [path.resolve(uploadDir), path.resolve(projectsDir)];
    const targets = [id + ".json", ...(ext && /^[a-z0-9]{1,8}$/.test(ext) ? [id + "." + ext] : [])]
      .map((f) => path.resolve(baseDir, f))
      .filter((p) => allowedRoots.some((root) => p.startsWith(root + path.sep)) && fs.existsSync(p));
    if (!targets.length) throw new StateError("Datoteka ne obstaja.", 404);
    for (const p of targets) fs.rmSync(p, { force: true });
    return { removed: targets.map((p) => path.basename(p)) };
  }

  /** Trajno izbriše projekt iz projects.json in celotno mapo data/projekti/<projectId>/ na disku. */
  function deleteProject(projectId: string): { ok: true; rev: number; updatedAt: string | null; removedFolder: boolean; removedDocs: number } {
    if (!PROJECT_ID_RE.test(projectId)) throw new StateError("Neveljaven ID projekta.", 400);
    const cur = read();
    const removedDocs = cur.documents.filter((d) => d.project === projectId);
    const docIds = new Set(removedDocs.map((d) => d.id));
    const fileIds = removedDocs.map((d) => d.fileId).filter((x): x is string => typeof x === "string");
    const nextEmails = cur.emails.map((m) => (m.project === projectId ? { ...m, project: null } : m));
    const nextLinked = { ...cur.linked };
    for (const [mid, pid] of Object.entries(nextLinked)) {
      if (pid === projectId) delete nextLinked[mid];
    }
    const nextFields = { ...cur.fields };
    delete nextFields[projectId];
    const nextChecklist = { ...cur.checklist };
    delete nextChecklist[projectId];
    const nextTexts = { ...cur.texts };
    for (const k of Object.keys(nextTexts)) {
      if (k.startsWith(projectId + "|")) delete nextTexts[k];
    }
    const next: AppState = {
      version: 1,
      rev: cur.rev + 1,
      updatedAt: new Date().toISOString(),
      projects: cur.projects.filter((p) => p.id !== projectId),
      documents: cur.documents.filter((d) => d.project !== projectId),
      emails: nextEmails,
      offers: cur.offers.filter((o) => o.project !== projectId),
      fields: nextFields,
      checklist: nextChecklist,
      linked: nextLinked,
      merge: cur.merge.filter((id) => !docIds.has(id)),
      texts: nextTexts,
    };
    save(next);
    const removedFolder = removeProjectDir(projectId);
    const stillUsed = usedUploads(next);
    for (const fid of new Set(fileIds)) {
      if (stillUsed.has(fid)) continue;
      try { deleteUpload(fid); } catch { /* že odstranjeno ali v mapi projekta */ }
    }
    return { ok: true, rev: next.rev, updatedAt: next.updatedAt, removedFolder, removedDocs: removedDocs.length };
  }

  // Samodejna migracija velikih vdelanih vsebin ob zagonu
  if (fs.existsSync(stateFile)) {
    const initial = read();
    if (offloadLargePayloads(initial)) {
      try { save(initial); } catch { /* ne prekinemo zagona */ }
    }
  }

  return {
    stateFile, uploadDir, projectsDir, read, write, reset,
    deleteUpload, usedUploads, saveProjectFile, saveProjectExport, findUpload, deleteProject, removeProjectDir,
  };
}
export type Store = ReturnType<typeof createStore>;

// ---------- HTTP: GET/PUT /api/state, POST /api/state/reset, DELETE /api/uploads/<ime> ----------
const send = (res: http.ServerResponse, status: number, body: unknown) => {
  res.writeHead(status, { "Content-Type": "application/json; charset=utf-8", "Cache-Control": "no-store" });
  res.end(JSON.stringify(body));
};
function readBody(req: http.IncomingMessage, limit: number): Promise<Buffer | null> {
  return new Promise((resolve, reject) => {
    const chunks: Buffer[] = []; let size = 0, over = Number(req.headers["content-length"] || 0) > limit;
    req.on("data", (c: Buffer) => { if (over) return; size += c.length; if (size > limit) { over = true; chunks.length = 0; } else chunks.push(c); });
    req.on("end", () => resolve(over ? null : Buffer.concat(chunks)));
    req.on("error", reject);
  });
}

export async function stateApi(req: http.IncomingMessage, res: http.ServerResponse, pathname: string, store: Store): Promise<boolean> {
  const method = req.method || "GET";
  try {
    if (pathname === "/api/state") {
      if (method === "GET") { send(res, 200, store.read()); return true; }
      if (method === "PUT") {
        const buf = await readBody(req, MAX_STATE_BYTES);
        if (!buf) { send(res, 413, { error: `Stanje je večje od ${MAX_STATE_BYTES / 1048576} MB.` }); return true; }
        let body: unknown;
        try { body = JSON.parse(buf.toString("utf8")); } catch { send(res, 400, { error: "Neveljaven JSON." }); return true; }
        const s = store.write(body, isObj(body) ? body.rev : undefined);
        send(res, 200, { ok: true, rev: s.rev, updatedAt: s.updatedAt });
        return true;
      }
      send(res, 405, { error: "Metoda ni dovoljena." });
      return true;
    }
    if (pathname === "/api/state/reset") {
      if (method !== "POST") { send(res, 405, { error: "Metoda ni dovoljena." }); return true; }
      // JSON + potrditev: tuja spletna stran takega zahtevka brez dovoljenja brskalnika (CORS) ne more poslati
      const buf = await readBody(req, 1024);
      let body: unknown = null;
      try { body = buf && JSON.parse(buf.toString("utf8")); } catch { /* neveljaven JSON */ }
      const isJson = /^application\/json\b/i.test(String(req.headers["content-type"] || ""));
      if (!isJson || !isObj(body) || body.confirm !== true) { send(res, 400, { error: "Brisanje ni potrjeno." }); return true; }
      send(res, 200, { ok: true, ...store.reset() });
      return true;
    }
    if (pathname.startsWith("/api/uploads/")) {
      if (method !== "DELETE") { send(res, 405, { error: "Metoda ni dovoljena." }); return true; }
      send(res, 200, { ok: true, ...store.deleteUpload(pathname.slice("/api/uploads/".length)) });
      return true;
    }
    const delPrj = /^\/api\/projects\/([^/]+)$/.exec(pathname);
    if (delPrj) {
      if (method !== "DELETE") { send(res, 405, { error: "Metoda ni dovoljena." }); return true; }
      let projectId = delPrj[1];
      try { projectId = decodeURIComponent(projectId); } catch { send(res, 400, { error: "Neveljaven ID projekta." }); return true; }
      send(res, 200, store.deleteProject(projectId));
      return true;
    }
  } catch (e) {
    if (e instanceof StateError) { send(res, e.status, { error: e.message, ...e.extra }); return true; }
    throw e;
  }
  return false;
}
