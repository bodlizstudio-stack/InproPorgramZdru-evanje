// API za AI Asistenta: /api/assistant/s/<seja>/...
import type http from "node:http";
import { config } from "./config.ts";
import { UserError } from "./pdf.ts";
import { DWG_UNSUPPORTED_MESSAGE, MAX_FILE_BYTES, MIME, ParseError, extOf, extractZip, kindOf, parseFile, safeRelPath } from "../src/lib/assistant/file-parser.ts";
import {
  ID_RE, cleanupSessions, deleteSession, loadSession, newFileMeta, readInput, readInputText, readOutput, removeInput, removeInputs, removeOutput,
  updateSession, writeInput, type SFile, type SOutput,
} from "../src/lib/assistant/store.ts";
import { executeModel, runAssistant, type AnalysisDepth, type OutputModel, type RunEvent } from "../src/lib/assistant/orchestrator.ts";
import { buildZip } from "../src/lib/assistant/tools.ts";
import { aiStatus } from "./ai.ts";
import { addTemplate, deleteTemplate, getTemplate, importTemplate, listTemplates, readTemplate } from "../src/lib/assistant/templates.ts";
import { GeminiError, type Tier } from "./gemini.ts";

export type Helpers = {
  json: (res: http.ServerResponse, status: number, body: unknown) => void;
  sendFile: (res: http.ServerResponse, data: Uint8Array, type: string, name: string, inline?: boolean) => void;
  readBody: (req: http.IncomingMessage, limit: number) => Promise<Buffer>;
  readJson: <T>(req: http.IncomingMessage) => Promise<T>;
  /** Dokumenti projekta (data/projekti/<projectId>/ ali data/uploads/) */
  readUpload: (id: string) => { buf: Buffer; name: string } | null;
  saveUpload: (name: string, buf: Buffer, projectId?: string | null) => Promise<unknown>;
};

// Počisti seje, starejše od 24 h: ob zagonu in vsako uro
cleanupSessions();
setInterval(() => cleanupSessions(), 60 * 60 * 1000).unref();

const running = new Set<string>();
const header = (req: http.IncomingMessage, k: string): string => {
  const raw = String(req.headers[k] || "");
  try { return decodeURIComponent(raw); } catch { return raw; }
};
const mimeOf = (name: string): string => MIME[name.split(".").pop()!.toLowerCase()] || "application/octet-stream";
const PREVIEW_INLINE = new Set(["pdf", "image", "txt", "csv"]);

/** Prebere in shrani eno datoteko v sejo (z lokalnim branjem besedila). */
async function addFile(sid: string, name: string, relPath: string, buf: Buffer, origin: SFile["origin"]): Promise<SFile> {
  let parsed;
  try { parsed = await parseFile(name, buf); }
  catch (e) {
    if (e instanceof ParseError && (e.status === 413 || e.status === 415)) throw new UserError(e.message, e.status);
    parsed = { kind: kindOf(name), status: "Binarna" as const, text: "", note: e instanceof ParseError ? e.message : "Datoteke ni bilo mogoče prebrati. Preverite, ali ni poškodovana ali zaščitena z geslom." };
  }
  const id = writeInput(sid, buf, parsed.text);
  const meta = newFileMeta({ name, path: relPath, size: buf.length, kind: parsed.kind, status: parsed.status,
    readVia: parsed.status === "Prebrano" ? "local" : null, pages: parsed.pages, note: parsed.note, origin }, id);
  updateSession(sid, (s) => { s.files.push(meta); });
  return meta;
}

async function addUpload(sid: string, name: string, relPath: string, buf: Buffer, origin: SFile["origin"]): Promise<{ files: SFile[]; warnings: string[] }> {
  if (kindOf(name) === "zip") {
    // Če ima arhiv eno samo korensko mapo, ime arhiva ne doda še ene ravni map
    const { files: raw, warnings } = await extractZip(buf, "");
    const tops = new Set(raw.map((f) => (f.path.includes("/") ? f.path.split("/")[0] : "")));
    const parent = relPath.includes("/") ? relPath.slice(0, relPath.lastIndexOf("/")) : "";
    const base = tops.size === 1 && !tops.has("") ? parent : relPath.replace(/\.zip$/i, "");
    const files = raw.map((f) => ({ ...f, path: base ? base + "/" + f.path : f.path }));
    const out: SFile[] = [];
    for (const f of files) {
      if (extOf(f.path) === "dwg") {
        warnings.push(`${f.path}: ${DWG_UNSUPPORTED_MESSAGE}`);
        continue;
      }
      out.push(await addFile(sid, f.path.split("/").pop()!, f.path, f.buf, "zip"));
    }
    if (!files.length) warnings.push(`Arhiv »${name}« je prazen.`);
    return { files: out, warnings };
  }
  return { files: [await addFile(sid, name, relPath, buf, origin)], warnings: [] };
}

const view = (sid: string) => {
  const s = loadSession(sid)!;
  return { id: s.id, files: s.files, outputs: s.outputs, ai: aiStatus() };
};

/** Knjižnica predlog (»Muštri«): /api/templates … */
async function templatesApi(req: http.IncomingMessage, res: http.ServerResponse, pathname: string, h: Helpers): Promise<boolean> {
  const t = /^\/api\/templates(?:\/([^/]+))?(\/download)?\/?$/.exec(pathname);
  if (!t) return false;
  const method = req.method || "GET", id = t[1], dl = !!t[2];
  if (!id && method === "GET") { h.json(res, 200, { templates: listTemplates() }); return true; }
  if (!id && method === "POST") {
    const buf = await h.readBody(req, MAX_FILE_BYTES);
    try {
      const tpl = await addTemplate({ filename: header(req, "x-file-name"), name: header(req, "x-template-name"), category: header(req, "x-template-category"), buf });
      h.json(res, 201, { template: tpl });
    } catch (e) {
      if (e instanceof ParseError) throw new UserError(e.message, e.status);
      throw e;
    }
    return true;
  }
  if (id && !ID_RE.test(id)) { h.json(res, 400, { error: "Neveljaven ID predloge." }); return true; }
  if (id && dl && method === "GET") {
    const tpl = getTemplate(id), buf = readTemplate(id);
    if (!tpl || !buf) { h.json(res, 404, { error: "Predloga ne obstaja." }); return true; }
    h.sendFile(res, buf, MIME.docx || "application/octet-stream", tpl.filename, false);
    return true;
  }
  if (id && !dl && method === "DELETE") {
    if (!deleteTemplate(id)) { h.json(res, 404, { error: "Predloga ne obstaja." }); return true; }
    h.json(res, 200, { ok: true });
    return true;
  }
  h.json(res, 405, { error: "Metoda ni dovoljena." });
  return true;
}

export async function assistantApi(req: http.IncomingMessage, res: http.ServerResponse, pathname: string, h: Helpers): Promise<boolean> {
  if (await templatesApi(req, res, pathname, h)) return true;
  const m = /^\/api\/assistant\/s\/([0-9a-f-]{36})(?:\/(.*))?$/.exec(pathname);
  if (!m) return false;
  const sid = m[1], rest = m[2] ?? "";
  if (!ID_RE.test(sid)) { h.json(res, 400, { error: "Neveljavna seja." }); return true; }
  const method = req.method || "GET";
  const seg = rest.split("/");

  // Seja
  if (rest === "" && method === "GET") { h.json(res, 200, view(sid)); return true; }
  if (rest === "" && method === "DELETE") { deleteSession(sid); h.json(res, 200, { ok: true }); return true; }

  // Nalaganje (posamezna datoteka ali ZIP)
  if (rest === "upload" && method === "POST") {
    loadSession(sid);
    const name = (header(req, "x-file-name").split(/[\\/]/).pop() || "datoteka").slice(0, 180);
    const relPath = safeRelPath(header(req, "x-file-path") || name) ?? name;
    const buf = await h.readBody(req, MAX_FILE_BYTES);
    if (!buf.length) throw new UserError(`Datoteka »${name}« je prazna.`);
    try {
      const r = await addUpload(sid, name, relPath, buf, "upload");
      h.json(res, 201, r);
    } catch (e) {
      if (e instanceof ParseError) throw new UserError(e.message, e.status);
      throw e;
    }
    return true;
  }

  // Shranjena predloga iz knjižnice → kopija v sejo (izvirnik ostane nedotaknjen)
  if (seg[0] === "templates" && seg.length === 2 && method === "POST") {
    loadSession(sid);
    const f = ID_RE.test(seg[1]) ? await importTemplate(sid, seg[1]) : null;
    if (!f) { h.json(res, 404, { error: "Predloga ne obstaja." }); return true; }
    h.json(res, 201, { files: [f] });
    return true;
  }

  // Uvoz iz Dokumentov projekta (»Pošlji v AI Asistenta«)
  if (rest === "import" && method === "POST") {
    const { fileIds } = await h.readJson<{ fileIds?: string[] }>(req);
    loadSession(sid);
    const files: SFile[] = [];
    for (const id of (fileIds ?? []).slice(0, 100)) {
      const up = h.readUpload(id);
      if (up) files.push(await addFile(sid, up.name, up.name, up.buf, "dokumenti"));
    }
    h.json(res, 201, { files, warnings: files.length ? [] : ["Datotek ni bilo mogoče najti."] });
    return true;
  }

  // Odstrani več datotek naenkrat (mapa, »Počisti vse«) – samo iz seje asistenta
  if (rest === "files/remove" && method === "POST") {
    const { ids } = await h.readJson<{ ids?: string[] }>(req);
    if (!loadSession(sid, false)) { h.json(res, 200, { removed: 0 }); return true; }
    h.json(res, 200, { removed: removeInputs(sid, Array.isArray(ids) ? ids.slice(0, 5000) : []) });
    return true;
  }
  // Počisti vse rezultate seje
  if (rest === "outputs" && method === "DELETE") {
    const s = loadSession(sid, false);
    for (const o of s?.outputs ?? []) removeOutput(sid, o.id);
    h.json(res, 200, { removed: s?.outputs.length ?? 0 });
    return true;
  }
  // Vhodne datoteke
  if (seg[0] === "files" && seg[1] && ID_RE.test(seg[1])) {
    const s = loadSession(sid, false);
    const f = s?.files.find((x) => x.id === seg[1]);
    if (!f) { h.json(res, 404, { error: "Datoteka ne obstaja." }); return true; }
    if (method === "DELETE" && seg.length === 2) {
      removeInput(sid, f.id);
      updateSession(sid, (x) => { x.files = x.files.filter((y) => y.id !== f.id); });
      h.json(res, 200, { ok: true });
      return true;
    }
    if (method === "GET" && seg[2] === "text") { h.json(res, 200, { text: readInputText(sid, f.id), status: f.status, note: f.note }); return true; }
    if (method === "GET" && seg.length === 2) {
      const buf = readInput(sid, f.id);
      if (!buf) { h.json(res, 404, { error: "Datoteka ne obstaja." }); return true; }
      h.sendFile(res, buf, mimeOf(f.name), f.name, PREVIEW_INLINE.has(f.kind));
      return true;
    }
  }

  // Zagon ukaza – odgovor je NDJSON tok dogodkov (vrstica stanja v živo)
  if (rest === "run" && method === "POST") {
    const body = await h.readJson<{ prompt?: string; selected?: string[]; templates?: string[]; history?: { role: string; text: string }[]; tier?: Tier; depth?: AnalysisDepth }>(req);
    const prompt = String(body.prompt || "").trim().slice(0, 4000);
    if (!prompt) throw new UserError("Napišite ukaz.");
    const s = loadSession(sid)!;
    const selected = (body.selected ?? []).filter((id) => s.files.some((f) => f.id === id));
    if (running.has(sid)) throw new UserError("Prejšnji ukaz se še izvaja. Počakajte, da se konča.", 409);
    running.add(sid);
    res.writeHead(200, { "Content-Type": "application/x-ndjson; charset=utf-8", "Cache-Control": "no-store", "X-Accel-Buffering": "no" });
    const emit = (e: RunEvent) => { if (!res.writableEnded) res.write(JSON.stringify(e) + "\n"); };
    const ping = setInterval(() => emit({ t: "phase", text: "" }), 15_000);
    try {
      const message = await runAssistant({
        sid, prompt, selected, templates: body.templates ?? [], history: (body.history ?? []).slice(-6),
        tier: body.tier === "paid" || body.tier === "free" ? body.tier : config.geminiTier,
        depth: body.depth === "fast" ? "fast" : "thorough",
        emit,
      });
      emit({ t: "done", message });
    } catch (e) {
      console.error("Napaka AI asistenta:", e instanceof Error ? e.name : "neznana napaka");
      const message = e instanceof UserError || e instanceof GeminiError
        ? e.message : "Obdelave ni bilo mogoče dokončati. Poskusite znova.";
      emit({ t: "error", error: message });
    } finally {
      clearInterval(ping); running.delete(sid); res.end();
    }
    return true;
  }

  // Vse izhodne datoteke (ali izbrane) v enem ZIP
  if (rest === "zip" && method === "GET") {
    const s = loadSession(sid, false);
    const ids = new URL(req.url || "", "http://x").searchParams.get("ids")?.split(",") ?? [];
    const outs = (s?.outputs ?? []).filter((o) => !ids.length || ids.includes(o.id));
    const files: { path: string; buf: Uint8Array }[] = [];
    for (const o of outs) {
      if (o.kind === "zip" && o.parts?.length) o.parts.forEach((p, i) => { const b = readOutput(sid, o.id, i); if (b) files.push({ path: p.path, buf: b }); });
      else { const b = readOutput(sid, o.id); if (b) files.push({ path: o.name, buf: b }); }
    }
    if (!files.length) { h.json(res, 404, { error: "Ni rezultatov za prenos." }); return true; }
    h.sendFile(res, await buildZip(files), "application/zip", "INPRO_rezultati.zip");
    return true;
  }

  // Izhodne datoteke
  if (seg[0] === "outputs" && seg[1] && ID_RE.test(seg[1])) {
    const s = loadSession(sid, false);
    const o = s?.outputs.find((x) => x.id === seg[1]);
    if (!o) { h.json(res, 404, { error: "Rezultat ne obstaja." }); return true; }
    const action = seg[2] ?? "";
    if (method === "DELETE" && action === "") { removeOutput(sid, o.id); h.json(res, 200, { ok: true }); return true; }
    if (method === "GET" && action === "") {
      const buf = readOutput(sid, o.id);
      if (!buf) { h.json(res, 404, { error: "Rezultat ne obstaja." }); return true; }
      const dl = new URL(req.url || "", "http://x").searchParams.has("dl");
      h.sendFile(res, buf, mimeOf(o.name), o.name, !dl && o.kind === "pdf");
      return true;
    }
    if (method === "GET" && action === "part" && /^\d+$/.test(seg[3] ?? "")) {
      const i = Number(seg[3]), p = o.parts?.[i], buf = p && readOutput(sid, o.id, i);
      if (!p || !buf) { h.json(res, 404, { error: "Datoteka ne obstaja." }); return true; }
      h.sendFile(res, buf, mimeOf(p.path), p.path.split("/").pop()!);
      return true;
    }
    if (method === "GET" && action === "text") {
      const buf = readOutput(sid, o.id);
      const text = buf && o.kind !== "zip" ? (await parseFile(o.name, buf).catch(() => ({ text: "" }))).text : "";
      h.json(res, 200, { text });
      return true;
    }
    if (method === "POST" && action === "rebuild") {
      const { model, name } = await h.readJson<{ model?: OutputModel; name?: string }>(req);
      if (!model || typeof model !== "object" || !("type" in model)) throw new UserError("Podatki za posodobitev dokumenta manjkajo. Osvežite predogled in poskusite znova.");
      const sameKind = model.type !== "doc" || model.format === o.kind;
      try {
        const r = await executeModel(sid, model, String(name || o.name), o.action, sameKind ? o.group : undefined);
        h.json(res, 201, r);
      } catch (e) { throw new UserError((e as Error).message); }
      return true;
    }
    if (method === "POST" && action === "to-context") {
      const added: SFile[] = [];
      if (o.kind === "zip" && o.parts?.length) {
        for (const [i, p] of o.parts.entries()) { const b = readOutput(sid, o.id, i); if (b) added.push(await addFile(sid, p.path.split("/").pop()!, "Rezultati/" + p.path, b, "output")); }
      } else {
        const b = readOutput(sid, o.id);
        if (b) added.push(await addFile(sid, o.name, "Rezultati/" + o.name, b, "output"));
      }
      h.json(res, 201, { files: added });
      return true;
    }
    if (method === "POST" && action === "save") {
      let projectId: string | undefined;
      const hdrPid = String(req.headers["x-project-id"] || "").trim();
      if (hdrPid) projectId = hdrPid;
      else if (String(req.headers["content-type"] || "").includes("application/json")) {
        const body = await h.readJson<{ projectId?: string }>(req).catch(() => ({} as { projectId?: string }));
        if (typeof body.projectId === "string" && body.projectId.trim()) projectId = body.projectId.trim();
      }
      const items: { name: string; buf: Buffer }[] = [];
      if (o.kind === "zip" && o.parts?.length) o.parts.forEach((p, i) => { const b = readOutput(sid, o.id, i); if (b) items.push({ name: p.path.split("/").pop()!, buf: b }); });
      else { const b = readOutput(sid, o.id); if (b) items.push({ name: o.name, buf: b }); }
      const saved = [];
      for (const it of items) saved.push(await h.saveUpload(it.name, it.buf, projectId));
      h.json(res, 201, { files: saved });
      return true;
    }
  }
  h.json(res, 404, { error: "Zahtevana funkcija ni na voljo." });
  return true;
}

export type { SOutput };
