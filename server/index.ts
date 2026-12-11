// INPRO GROUP – Projektna dokumentacija: strežnik (statične strani + API)
import fs from "node:fs";
import http from "node:http";
import path from "node:path";
import { randomBytes, randomUUID } from "node:crypto";
import { ROOT, UPLOAD_DIR, config } from "./config.ts";
import { UserError, validatePdf, pageCount, pdfText, mergePdfs, exportPdf, tidyDoc, type MergeItem, type ExportDoc } from "./pdf.ts";
import { exportDocx } from "./docx.ts";
import { analyse, aiStatus } from "./ai.ts";
import { assistantApi } from "./assistant-api.ts";
import { cadApi, cleanupCadJobs, purgeAllCadJobs } from "./cad-api.ts";
import { createStore, emptyState, PROJECT_ID_RE, stateApi, validateState } from "./state.ts";
import { AccessAuth } from "./auth.ts";
import { DWG_UNSUPPORTED_MESSAGE, MAX_FILE_BYTES, MIME, ParseError, extOf, parseFile, readEmailImport } from "../src/lib/assistant/file-parser.ts";
import { cleanupSessions, purgeAllSessionsAndCache } from "../src/lib/assistant/store.ts";

function purgeTempFolders(): { sessions: number; ocrFiles: number; cadJobs: number } {
  const { sessions, ocrFiles } = purgeAllSessionsAndCache();
  const cadJobs = purgeAllCadJobs();
  return { sessions, ocrFiles, cadJobs };
}

const TYPES: Record<string, string> = {
  ".html": "text/html; charset=utf-8", ".css": "text/css; charset=utf-8", ".js": "text/javascript; charset=utf-8",
  ".json": "application/json; charset=utf-8", ".svg": "image/svg+xml", ".png": "image/png", ".ico": "image/x-icon", ".pdf": "application/pdf",
};
// Javno dostopne so samo te mape in datoteke (nikoli .env.local, data/, server/ …)
const PUBLIC_DIRS = ["stitch_projektai_workspace_design", "dokumenti", "e-posta", "podrobnosti-projekta", "pregled-dela",
  "projektna-dokumentacija", "zdruzevanje-dokumentov"];
const PUBLIC_FILES = ["index.html", "favicon.svg", "favicon.png", "favicon.ico"];

type Res = http.ServerResponse;
const json = (res: Res, status: number, body: unknown) => {
  res.writeHead(status, { "Content-Type": "application/json; charset=utf-8", "Cache-Control": "no-store" });
  res.end(JSON.stringify(body));
};
const sendFile = (res: Res, data: Uint8Array, type: string, name: string, inline = false) => {
  const ascii = name.normalize("NFD").replace(/[̀-ͯ]/g, "").replace(/[^\w.\-]+/g, "_");
  res.writeHead(200, {
    "Content-Type": type, "Content-Length": data.byteLength, "Cache-Control": "no-store",
    "Content-Disposition": `${inline ? "inline" : "attachment"}; filename="${ascii}"; filename*=UTF-8''${encodeURIComponent(name)}`,
  });
  res.end(data);
};

function readBody(req: http.IncomingMessage, limit: number): Promise<Buffer> {
  return new Promise((resolve, reject) => {
    const chunks: Buffer[] = []; let size = 0, over = false;
    const tooBig = () => { over = true; chunks.length = 0; reject(new UserError(`Datoteka je večja od ${Math.round(limit / 1048576)} MB.`, 413)); };
    // Preveliko telo: takoj odgovorimo 413, preostanek pa samo preberemo in zavržemo (brez prekinitve povezave)
    if (Number(req.headers["content-length"] || 0) > limit) tooBig();
    req.on("data", (c: Buffer) => {
      if (over) return;
      size += c.length;
      if (size > limit) { tooBig(); return; }
      chunks.push(c);
    });
    req.on("end", () => resolve(Buffer.concat(chunks)));
    req.on("error", reject);
  });
}
const readJson = async <T>(req: http.IncomingMessage): Promise<T> => {
  try { return JSON.parse((await readBody(req, 2 * 1024 * 1024)).toString("utf8")) as T; }
  catch (e) { if (e instanceof UserError) throw e; throw new UserError("Neveljavna zahteva."); }
};

// Stanje aplikacije (data/projects.json v lokalnem načinu; brskalnik ob STORAGE_MODE=browser / VERCEL=1)
const store = createStore(path.dirname(UPLOAD_DIR));
const statelessSessions = config.isVercel || config.storageMode === "browser";
const minimumAccessCodeLength = config.nodeEnv === "production" ? 16 : 7;
const auth = new AccessAuth(config.accessCode, config.sessionSecret, minimumAccessCodeLength, statelessSessions);
const secureCookie = config.nodeEnv === "production" || config.isVercel;
const LOCAL_HOST = /^(?:localhost|127\.0\.0\.1|\[::1\])(?::\d{1,5})?$/i;
const VERCEL_HOST = /^(?:[a-z0-9-]+\.)*vercel\.app(?::\d{1,5})?$/i;
const allowedOriginSet = new Set(config.allowedOrigins);

const isRequestHttps = (req: http.IncomingMessage): boolean => {
  const xfProto = String(req.headers["x-forwarded-proto"] || "").split(",")[0].trim().toLowerCase();
  return secureCookie || xfProto === "https" || !!(req.socket as typeof req.socket & { encrypted?: boolean }).encrypted;
};

const isAllowedHost = (rawHost: string | undefined): boolean => {
  const host = String(rawHost || "").trim().toLowerCase();
  if (!host) return false;
  if (LOCAL_HOST.test(host)) return true;
  if (allowedOriginSet.has(host)) return true;
  if (config.isVercel && VERCEL_HOST.test(host)) return true;
  return false;
};

const isSameOrigin = (req: http.IncomingMessage): boolean => {
  const site = String(req.headers["sec-fetch-site"] || "").toLowerCase();
  if (site && site !== "same-origin") return false;
  const origin = String(req.headers.origin || "");
  if (!origin || origin === "null") return site === "same-origin";
  try {
    const parsed = new URL(origin);
    const protocol = isRequestHttps(req) ? "https:" : "http:";
    const host = String(req.headers.host || "").split(",")[0].trim().toLowerCase();
    if (parsed.origin.toLowerCase() === `${protocol}//${host}`) return true;
    return allowedOriginSet.has(parsed.origin.toLowerCase()) && isAllowedHost(host);
  } catch { return false; }
};

const escapeHtml = (value: string): string => value.replace(/[&<>"']/g, (c) =>
  ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]!));
const safeReturnTo = (value: string): string => {
  if (!value.startsWith("/") || value.startsWith("//") || /[\\\u0000-\u001f]/.test(value)) return "/";
  try {
    const parsed = new URL(value, "http://localhost");
    return parsed.origin === "http://localhost" ? parsed.pathname + parsed.search + parsed.hash : "/";
  } catch { return "/"; }
};

function loginPage(next: string, error = ""): Buffer {
  return Buffer.from(`<!doctype html><html lang="sl"><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<link rel="icon" href="/favicon.png" type="image/png"><link rel="shortcut icon" href="/favicon.ico"><link rel="apple-touch-icon" href="/favicon.png">
<title>Prijava · INPRO GROUP</title><style>
*{box-sizing:border-box}body{margin:0;min-height:100vh;display:grid;place-items:center;background:#f8fafc;color:#0f172a;font:16px/1.5 system-ui,sans-serif}
main{width:min(420px,calc(100% - 32px));padding:32px;background:#fff;border:1px solid #e2e8f0;border-radius:16px;box-shadow:0 12px 36px #0f172a12}
h1{font-size:22px;margin:0 0 6px}p{color:#64748b;margin:0 0 20px}.error{color:#b91c1c;margin:0 0 12px}
label{display:block;font-size:14px;font-weight:600;margin-bottom:6px}input{width:100%;height:44px;padding:0 12px;border:1px solid #cbd5e1;border-radius:8px;font:inherit}
button{width:100%;height:44px;margin-top:14px;border:0;border-radius:8px;background:#0f766e;color:#fff;font:600 15px system-ui,sans-serif;cursor:pointer}
button:hover{background:#115e59} :focus-visible{outline:3px solid #14b8a6;outline-offset:2px}
</style><main><img src="/favicon.png" alt="INPRO 22" style="width:96px;height:96px;object-fit:contain;display:block;margin:0 auto 12px"><h1>INPRO GROUP</h1><p>Za nadaljevanje vnesite dostopno kodo.</p>${error ? `<p class="error" role="alert">${escapeHtml(error)}</p>` : ""}
<form method="post" action="/api/auth/login"><input type="hidden" name="next" value="${escapeHtml(next)}">
<label for="code">Dostopna koda</label><input id="code" name="code" type="password" autocomplete="current-password" required minlength="${minimumAccessCodeLength}" maxlength="256" autofocus>
<button type="submit">Prijava</button></form></main></html>`, "utf8");
}

function sendLoginPage(res: Res, next: string, status = 200, error = "", head = false): void {
  const body = loginPage(next, error);
  res.writeHead(status, {
    "Content-Type": "text/html; charset=utf-8", "Cache-Control": "no-store",
    "Content-Security-Policy": "default-src 'none'; img-src 'self'; style-src 'unsafe-inline'; form-action 'self'; base-uri 'none'; frame-ancestors 'none'",
    "Content-Length": body.byteLength,
  });
  res.end(head ? undefined : body);
}

async function authApi(req: http.IncomingMessage, res: Res, pathname: string): Promise<boolean> {
  if (pathname === "/api/auth/mode") {
    if (req.method !== "GET") return json(res, 405, { error: "Metoda ni dovoljena." }), true;
    json(res, 200, { enabled: true });
    return true;
  }
  if (pathname === "/api/auth/login") {
    if (req.method === "GET") {
      res.writeHead(303, { Location: "/", "Cache-Control": "no-store" });
      res.end();
      return true;
    }
    if (req.method !== "POST") { json(res, 405, { error: "Metoda ni dovoljena." }); return true; }
    if (!isSameOrigin(req)) { json(res, 403, { error: "Zahteva ni dovoljena." }); return true; }
    if (!/^application\/x-www-form-urlencoded\b/i.test(String(req.headers["content-type"] || ""))) {
      json(res, 415, { error: "Neveljavna prijavna zahteva." }); return true;
    }
    const form = new URLSearchParams((await readBody(req, 4096)).toString("utf8"));
    const next = safeReturnTo(form.get("next") || "/");
    const ip = auth.clientIpFor(req);
    const blocked = auth.blockedFor(ip);
    if (blocked) {
      res.setHeader("Retry-After", String(blocked));
      sendLoginPage(res, next, 429, "Preveč neuspešnih poskusov. Poskusite pozneje.");
      return true;
    }
    const code = form.get("code") || "";
    if (!auth.verifyCode(code)) {
      const retryAfter = auth.failedLogin(ip);
      if (retryAfter) res.setHeader("Retry-After", String(retryAfter));
      sendLoginPage(res, next, retryAfter ? 429 : 401, retryAfter
        ? "Preveč neuspešnih poskusov. Poskusite pozneje."
        : "Dostopna koda ni pravilna.");
      return true;
    }
    auth.clearFailures(ip);
    const token = auth.createSession();
    res.writeHead(303, { Location: next, "Set-Cookie": auth.cookie(token, isRequestHttps(req)), "Cache-Control": "no-store" });
    res.end();
    return true;
  }
  if (pathname === "/api/auth/logout") {
    if (req.method !== "POST") { json(res, 405, { error: "Metoda ni dovoljena." }); return true; }
    if (!auth.hasSession(req)) { json(res, 401, { error: "Prijava je potekla." }); return true; }
    if (!isSameOrigin(req)) { json(res, 403, { error: "Zahteva ni dovoljena." }); return true; }
    auth.revokeSession(req);
    purgeTempFolders();
    res.setHeader("Set-Cookie", auth.cookie(null, isRequestHttps(req)));
    json(res, 200, { ok: true });
    return true;
  }
  return false;
}

// ---------- Naložene datoteke ----------
const ID_RE = /^[0-9a-f-]{36}$/;
type UploadMeta = { id: string; name: string; size: number; pages: number; ext?: string; uploaded: string; projectId?: string; filePath?: string };
function metaOf(id: string): UploadMeta | null {
  if (!ID_RE.test(id)) return null;
  return store.findUpload(id)?.meta ?? null;
}
function readUpload(id: string): Buffer | null {
  if (!ID_RE.test(id)) return null;
  const found = store.findUpload(id);
  if (!found) return null;
  try { return fs.readFileSync(found.filePath); } catch { return null; }
}
/** Shrani datoteko med dokumente projekta (data/projekti/<projectId>/ ali data/uploads/). */
async function saveUpload(name: string, buf: Buffer, projectId?: string | null): Promise<UploadMeta> {
  const ext = extOf(name) || "bin";
  const pages = ext === "pdf" ? await pageCount(buf) : 0;
  return store.saveProjectFile(name, buf, projectId, { pages });
}
const fileName = (req: http.IncomingMessage): string => {
  const raw = String(req.headers["x-file-name"] || "");
  let name = "";
  try { name = decodeURIComponent(raw); } catch { name = raw; }
  return path.basename(name).slice(0, 180) || "dokument.pdf";
};

// ---------- API ----------
async function browserStateApi(req: http.IncomingMessage, res: Res, pathname: string): Promise<boolean> {
  if (pathname === "/api/state") {
    if (req.method === "GET") {
      json(res, 200, { ...emptyState(), storageMode: "browser" });
      return true;
    }
    if (req.method === "PUT") {
      const body = await readJson<Record<string, unknown>>(req);
      validateState(body);
      const rev = typeof body.rev === "number" ? body.rev + 1 : 1;
      json(res, 200, { ok: true, rev, updatedAt: new Date().toISOString(), storageMode: "browser" });
      return true;
    }
    json(res, 405, { error: "Metoda ni dovoljena." });
    return true;
  }
  if (pathname === "/api/state/reset" && req.method === "POST") {
    purgeTempFolders();
    json(res, 200, { ok: true, backup: "brskalnik", files: 0, rev: 1, notDeleted: 0, storageMode: "browser" });
    return true;
  }
  if (pathname.startsWith("/api/uploads/") && req.method === "DELETE") {
    try { store.deleteUpload(pathname.slice("/api/uploads/".length)); } catch { /* na gostovanju brez trajnega diska je izbris v brskalniku zadosten */ }
    json(res, 200, { ok: true, removed: [] });
    return true;
  }
  if (/^\/api\/projects\/[^/]+$/.test(pathname) && req.method === "DELETE") {
    json(res, 200, { ok: true, rev: 1, updatedAt: new Date().toISOString(), removedFolder: false, removedDocs: 0, storageMode: "browser" });
    return true;
  }
  return false;
}

async function api(req: http.IncomingMessage, res: Res, pathname: string): Promise<void> {
  if (config.storageMode === "browser" && await browserStateApi(req, res, pathname)) return;
  if (await stateApi(req, res, pathname, store)) {
    if (pathname === "/api/state/reset" && res.statusCode === 200) purgeTempFolders();
    else if (req.method === "DELETE" && pathname.startsWith("/api/projects/") && res.statusCode === 200) {
      cleanupSessions();
      cleanupCadJobs();
    }
    return;
  }
  if (await assistantApi(req, res, pathname, {
    json, sendFile, readBody, readJson, saveUpload,
    readUpload: (id) => { const buf = readUpload(id); return buf ? { buf, name: metaOf(id)?.name || "dokument.pdf" } : null; },
  })) return;
  if (await cadApi(req, res, pathname, {
    json, sendFile, readBody, readJson, saveUpload,
    readUpload: (id) => { const buf = readUpload(id); return buf ? { buf, name: metaOf(id)?.name || "dokument.pdf" } : null; },
  })) return;
  const route = `${req.method} ${pathname.replace(/\/[0-9a-f-]{36}$/, "/:id")}`;

  switch (route) {
    case "GET /api/status":
      return json(res, 200, aiStatus());

    case "POST /api/cleanup/temp":
      return json(res, 200, { ok: true, ...purgeTempFolders() });

    case "POST /api/upload": {
      const name = fileName(req);
      const ext = extOf(name);
      if (ext === "dwg") throw new UserError(DWG_UNSUPPORTED_MESSAGE, 415);
      const buf = await readBody(req, config.maxUploadBytes);
      if (ext === "pdf") {
        validatePdf(name, buf);
      } else if (ext === "docx" || ext === "doc") {
        if (!buf.length) throw new UserError("Datoteka je prazna.");
        try { await parseFile(name, buf); }
        catch (e) { if (e instanceof ParseError) throw new UserError(e.message, e.status); throw e; }
      } else {
        throw new UserError("Dovoljene so datoteke PDF (.pdf) in Word (.docx, .doc).", 415);
      }
      const rawPid = String(req.headers["x-project-id"] || "").trim();
      const projectId = PROJECT_ID_RE.test(rawPid) ? rawPid : undefined;
      return json(res, 201, await saveUpload(name, buf, projectId));
    }

    // Zavihek E-pošta: uvoz shranjenega sporočila (.eml) – prebere ga strežniški bralnik in ga shrani,
    // da ga je mogoče poslati v AI Asistenta (POST /api/assistant/s/<seja>/import s fileId)
    case "POST /api/emails/import": {
      const name = fileName(req);
      const buf = await readBody(req, MAX_FILE_BYTES);
      let email;
      try { email = readEmailImport(name, buf); }
      catch (e) { if (e instanceof ParseError) throw new UserError(e.message, e.status); throw e; }
      const meta = await saveUpload(name, buf);
      return json(res, 201, { fileId: meta.id, name: meta.name, size: meta.size, ...email });
    }

    case "GET /api/files/:id": {
      const id = pathname.split("/").pop() as string;
      const buf = readUpload(id);
      if (!buf) return json(res, 404, { error: "Datoteka ne obstaja." });
      const meta = metaOf(id), ext = meta?.ext || "pdf";
      return sendFile(res, buf, MIME[ext] || "application/octet-stream", meta?.name || "dokument." + ext, ext === "pdf");
    }

    case "POST /api/extract": {
      // Sprejme bodisi {fileId} bodisi PDF/Word neposredno v telesu zahteve
      let buf: Buffer | null, name: string, tier = config.geminiTier;
      if (String(req.headers["content-type"] || "").includes("application/json")) {
        const { fileId, tier: chosen } = await readJson<{ fileId?: string; tier?: string }>(req);
        if (chosen === "paid" || chosen === "free") tier = chosen; // način, ki ga je uporabnik izbral v brskalniku
        buf = fileId ? readUpload(fileId) : null;
        name = (fileId && metaOf(fileId)?.name) || "dokument.pdf";
        if (!buf) return json(res, 404, { error: "Datoteka ne obstaja." });
      } else {
        name = fileName(req);
        buf = await readBody(req, config.maxUploadBytes);
      }
      const ext = extOf(name);
      if (ext === "docx" || ext === "doc") {
        if (!buf.length) throw new UserError("Datoteka je prazna.");
        let parsed;
        try { parsed = await parseFile(name, buf); }
        catch (e) { if (e instanceof ParseError) throw new UserError(e.message, e.status); throw e; }
        try {
          return json(res, 200, { name, ...(await analyse(buf, parsed.text, tier, { allowPdfInline: false })) });
        } catch (e) {
          return json(res, 502, { error: "Analiza ni uspela. Poskusite znova ali preverite nastavitve AI." });
        }
      }
      validatePdf(name, buf);
      const text = await pdfText(buf);
      try {
        return json(res, 200, { name, ...(await analyse(buf, text, tier)) });
      } catch (e) {
        return json(res, 502, { error: "Analiza ni uspela. Poskusite znova ali preverite nastavitve AI." });
      }
    }

    case "POST /api/merge": {
      const { name, items } = await readJson<{ name?: string; items?: MergeItem[] }>(req);
      if (!Array.isArray(items)) throw new UserError("Ni izbranih datotek.");
      let out = String(name || "zdruzeno.pdf").replace(/[\\/:*?"<>|]/g, "_").trim() || "zdruzeno.pdf";
      if (!/\.pdf$/i.test(out)) out += ".pdf";
      const pdf = await mergePdfs(items.slice(0, 200), readUpload);
      return sendFile(res, pdf, "application/pdf", out);
    }

    case "POST /api/export/pdf":
    case "POST /api/export/docx": {
      const d = tidyDoc(await readJson<ExportDoc & { fileName?: string; projectId?: string }>(req));
      if (!d || !d.title || !Array.isArray(d.rows)) throw new UserError("Manjkajo podatki dokumenta.");
      const base = String(d.fileName || d.number || "dokument").replace(/[\\/:*?"<>|]/g, "_");
      const isPdf = route.endsWith("pdf");
      const outBuf = isPdf ? await exportPdf(d) : await exportDocx(d);
      if (config.storageMode !== "browser" && typeof d.projectId === "string" && PROJECT_ID_RE.test(d.projectId)) {
        try { store.saveProjectExport(d.projectId, base + (isPdf ? ".pdf" : ".docx"), Buffer.from(outBuf)); } catch { /* neobvezno shranjevanje */ }
      }
      if (isPdf) return sendFile(res, outBuf, "application/pdf", base + ".pdf");
      return sendFile(res, outBuf, "application/vnd.openxmlformats-officedocument.wordprocessingml.document", base + ".docx");
    }
  }
  json(res, 404, { error: "Neznana pot." });
}

// ---------- Statične strani ----------
// Segmenti poti, ki se nikoli ne strežejo (tudi če bi bili pomotoma v javni mapi)
const PRIVATE_SEGMENTS = new Set(["server", "src", "data", "node_modules", "test", "dist"]);

/** Dekodira pot, dokler se spreminja (ujame dvojno kodiranje, npr. %255c). Vrne null, če je pot nevarna. */
function safePathname(rawUrl: string): string | null {
  let p = rawUrl.split(/[?#]/, 1)[0];
  for (let i = 0; ; i++) {
    let next: string;
    try { next = decodeURIComponent(p); } catch { return null; }
    if (next === p) break;
    if (i >= 4) return null; // večkratno kodiranje ni običajna zahteva
    p = next;
  }
  // na Windows je \ ločilo map, : pa označuje pogon ali skriti tok (datoteka::$DATA)
  if (!p.startsWith("/") || /[\\:\u0000-\u001f]/.test(p) || p.includes("..")) return null;
  if (p.split("/").some((s) => s.startsWith(".") || PRIVATE_SEGMENTS.has(s.toLowerCase()))) return null;
  return p;
}
/** Ali je target strogo znotraj mape base? */
function isInside(base: string, target: string): boolean {
  const rel = path.relative(base, target);
  return rel !== "" && rel !== ".." && !rel.startsWith(".." + path.sep) && !path.isAbsolute(rel);
}

async function serveStatic(res: Res, pathname: string, head: boolean): Promise<void> {
  const rel = pathname === "/" ? "index.html"
    : pathname === "/favicon.ico" ? "favicon.ico"
    : pathname === "/apple-touch-icon.png" ? "favicon.png"
    : pathname.replace(/^\/+/, "");
  const parts = rel.split("/");
  const allowed = parts.every((s) => s && !s.startsWith(".")) &&
    (PUBLIC_FILES.includes(rel) || (parts.length > 1 && PUBLIC_DIRS.includes(parts[0])));
  let target = path.resolve(ROOT, rel);
  // datoteka mora ležati v svoji javni mapi (izjema sta index.html in favicon.svg v korenu)
  const base = parts.length > 1 ? path.join(ROOT, parts[0]) : ROOT;
  if (!allowed || !isInside(base, target)) return notFound(res);
  try {
    const st = await fs.promises.stat(target);
    if (st.isDirectory()) target = path.join(target, "index.html");
    // tudi simbolična povezava ne sme kazati iz javne mape
    if (!isInside(fs.realpathSync(base), fs.realpathSync(target))) return notFound(res);
    const data = await fs.promises.readFile(target);
    const isHtml = path.extname(target).toLowerCase() === ".html";
    const nonce = isHtml ? randomBytes(18).toString("base64") : "";
    const body = isHtml ? Buffer.from(data.toString("utf8").replace(/<script(?![^>]*\bsrc\s*=)([^>]*)>/gi, `<script nonce="${nonce}"$1>`)) : data;
    const headers: http.OutgoingHttpHeaders = {
      "Content-Type": TYPES[path.extname(target).toLowerCase()] || "application/octet-stream",
      "Content-Length": body.length, "Cache-Control": "no-cache",
    };
    if (isHtml) headers["Content-Security-Policy"] =
      `default-src 'self'; script-src 'self' 'nonce-${nonce}'; style-src 'self' 'unsafe-inline' https://fonts.googleapis.com; font-src 'self' https://fonts.gstatic.com data:; img-src 'self' data: blob:; connect-src 'self'; frame-src 'self' blob:; worker-src 'self' blob:; object-src 'none'; base-uri 'self'; form-action 'self'; frame-ancestors 'self'`;
    res.writeHead(200, headers);
    res.end(head ? undefined : body);
  } catch {
    notFound(res);
  }
}
function notFound(res: Res) {
  res.writeHead(404, { "Content-Type": "text/html; charset=utf-8" });
  res.end('<!doctype html><meta charset="utf-8"><title>404 — INPRO GROUP</title><body style="font-family:system-ui,sans-serif;display:grid;place-items:center;height:100vh;margin:0;background:#F8FAFC;color:#0F172A"><div style="text-align:center"><h1 style="font-size:48px;margin:0">404</h1><p>Stran ne obstaja.</p><a href="/" style="color:#0F766E">Nazaj na pregled</a></div></body>');
}

export async function handleRequest(req: http.IncomingMessage, res: Res): Promise<void> {
  res.setHeader("X-Content-Type-Options", "nosniff");
  res.setHeader("X-Frame-Options", "SAMEORIGIN"); // predogled PDF v <iframe> iste aplikacije še deluje
  res.setHeader("Referrer-Policy", "no-referrer");
  res.setHeader("Permissions-Policy", "camera=(), microphone=(), geolocation=()");
  if (isRequestHttps(req)) res.setHeader("Strict-Transport-Security", "max-age=31536000; includeSubDomains");
  if (!isAllowedHost(req.headers.host)) return json(res, 403, { error: "Dostop na tem naslovu ni dovoljen." });
  let pathname: string;
  try { pathname = decodeURIComponent(new URL(req.url || "/", "http://localhost").pathname); }
  catch { res.writeHead(400); res.end("Bad request"); return; }
  try {
    if (pathname.startsWith("/api/")) {
      if (await authApi(req, res, pathname)) return;
      if (req.method === "GET" && pathname === "/api/status") return await api(req, res, pathname);
      if (!auth.hasSession(req)) return json(res, 401, { error: "Za nadaljevanje se prijavite." });
      if (["POST", "PUT", "PATCH", "DELETE"].includes(req.method || "") && !isSameOrigin(req)) {
        return json(res, 403, { error: "Zahteva ni dovoljena." });
      }
      return await api(req, res, pathname);
    }
    if (req.method !== "GET" && req.method !== "HEAD") { res.writeHead(405, { Allow: "GET, HEAD" }); res.end(); return; }
    // preverimo surovi naslov, ker new URL() poti z .. in \ že sam preoblikuje
    const safe = safePathname(req.url || "/");
    if (safe == null) return notFound(res);
    if (safe !== "/favicon.ico" && safe !== "/favicon.png" && safe !== "/favicon.svg" && safe !== "/apple-touch-icon.png" && !auth.hasSession(req)) {
      const url = new URL(req.url || "/", "http://localhost");
      return sendLoginPage(res, safeReturnTo(safe + url.search), 200, "", req.method === "HEAD");
    }
    await serveStatic(res, safe, req.method === "HEAD");
  } catch (e) {
    if (res.headersSent) { res.destroy(); return; }
    if (e instanceof UserError) return json(res, e.status, { error: e.message });
    console.error("Napaka na strežniku:", e instanceof Error ? e.name : "neznana napaka");
    json(res, 500, { error: "Napaka na strežniku." });
  }
}

const isMain = !config.isVercel && /[/\\](?:server[/\\]index\.(?:ts|js)|server\.js)$/i.test(process.argv[1] || "");
if (isMain) {
  const server = http.createServer((req, res) => { void handleRequest(req, res); });
  server.on("error", (error: NodeJS.ErrnoException) => {
    console.error(error.code === "EADDRINUSE" ? `Vrata ${config.port} so že zasedena. Ustavite drug strežnik ali nastavite PORT.` : "Napaka pri zagonu strežnika:", error.code || "neznana napaka");
    process.exit(1);
  });
  server.listen(config.port, "127.0.0.1", () => {
    const s = aiStatus();
    console.log(`INPRO GROUP | Projektna dokumentacija – http://localhost:${config.port}`);
    console.log(s.mode === "gemini" ? `AI: Gemini (${s.model}), ${s.tier === "paid" ? "hitri plačljivi način" : "varčni brezplačni način"}` : "AI: demo način (GEMINI_API_KEY v .env.local ni vpisan)");
  });
  const shutdown = () => {
    try { purgeTempFolders(); } catch { /* */ }
    server.close(() => process.exit(0));
  };
  process.once("SIGINT", shutdown);
  process.once("SIGTERM", shutdown);
}
