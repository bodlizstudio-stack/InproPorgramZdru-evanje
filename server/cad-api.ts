// Strežniški API za CAD → Excel popis del: /api/cad/j/<jobId>/...
import fs from "node:fs";
import path from "node:path";
import type http from "node:http";
import { createHash, randomUUID } from "node:crypto";
import { DATA_DIR, config } from "./config.ts";
import { aiActive } from "./config.ts";
import { aiStatus } from "./ai.ts";
import { GeminiError, type Tier } from "./gemini.ts";
import { UserError, pdfText } from "./pdf.ts";
import type { Helpers } from "./assistant-api.ts";
import { IMAGE_MIME, MAX_FILE_BYTES, MIME, ParseError, extOf, kindOf, parseFile } from "../src/lib/assistant/file-parser.ts";
import { ID_RE, SESSION_TTL_MS } from "../src/lib/assistant/store.ts";
import { sanitizeFilename, buildZip } from "../src/lib/assistant/tools.ts";
import { DWG_UNSUPPORTED_MESSAGE, parseCadFile, type CadParseResult } from "../src/lib/cad/dxf-parser.ts";
import {
  buildDefaultFreshStructure,
  createFreshExcelWorkbook,
  inspectExcelTemplate,
  populateExcelTemplate,
  type CadBoqItem,
  type CadUnmatchedItem,
  type ExcelChapterInfo,
  type ExcelTemplateStructure,
  type FreshExcelKind,
} from "../src/lib/cad/excel-template.ts";
import {
  CadBoqResponseZ,
  analyzeCadToBoq,
  guardCadResult,
  type CadAnalysisResult,
  type UniversalSourceInput,
} from "../src/lib/cad/cad-ai.ts";
import { exportCadBoqPdf } from "../src/lib/cad/cad-pdf.ts";

export const CAD_TMP_DIR = path.join(DATA_DIR, "cad-tmp");

type CadJobFile = {
  name: string;
  size: number;
  ext: string;
  uploaded: string;
  parsed: CadParseResult;
};

type ExcelJobFile = {
  name: string;
  size: number;
  uploaded: string;
  structure: ExcelTemplateStructure;
};

type SupplementJobFile = {
  name: string;
  size: number;
  ext: string;
  mime: string;
  uploaded: string;
  text: string;
};

type SourceJobFile = {
  id: string;
  name: string;
  size: number;
  ext: string;
  category: "cad" | "document" | "image";
  status: "Prebrano" | "Sken / OCR" | "Binarna";
  mime: string;
  uploaded: string;
  cad?: CadParseResult;
  text?: string;
  warning?: string | null;
};

type CadJob = {
  id: string;
  created: string;
  updated: string;
  cad: CadJobFile | null;
  excel: ExcelJobFile | null;
  excelMode?: "template" | "new";
  newExcelKind?: FreshExcelKind;
  outputFileName?: string | null;
  supplement: SupplementJobFile | null;
  sources: SourceJobFile[];
  analysis: CadAnalysisResult | null;
  analysisKey?: string | null;
};

const jobDir = (id: string) => path.join(CAD_TMP_DIR, id);
const jobMetaPath = (id: string) => path.join(jobDir(id), "job.json");

function loadJob(id: string, create = true): CadJob | null {
  if (!ID_RE.test(id)) return null;
  try {
    const job = JSON.parse(fs.readFileSync(jobMetaPath(id), "utf8")) as CadJob;
    if (!Array.isArray(job.sources)) job.sources = [];
    if (job.analysisKey === undefined) job.analysisKey = null;
    if (job.excelMode !== "new") job.excelMode = "template";
    if (job.newExcelKind !== "general") job.newExcelKind = "boq";
    if (job.outputFileName === undefined) job.outputFileName = null;
    return job;
  } catch {
    if (!create) return null;
    const now = new Date().toISOString();
    const job: CadJob = {
      id, created: now, updated: now, cad: null, excel: null,
      excelMode: "template", newExcelKind: "boq", outputFileName: null,
      supplement: null, sources: [], analysis: null, analysisKey: null,
    };
    saveJob(job);
    return job;
  }
}

function computeJobAnalysisKey(job: CadJob, notes: string, mode: "template" | "new", kind: FreshExcelKind): string {
  const payload = {
    mode: aiActive() ? "gemini" : "demo",
    excelMode: mode,
    newExcelKind: mode === "new" ? kind : null,
    excel: mode === "template" && job.excel ? `${job.excel.name}:${job.excel.size}:${job.excel.uploaded}` : null,
    cad: job.cad ? `${job.cad.name}:${job.cad.size}:${job.cad.uploaded}` : null,
    supplement: job.supplement ? `${job.supplement.name}:${job.supplement.size}:${job.supplement.uploaded}` : null,
    sources: [...job.sources]
      .sort((a, b) => a.id.localeCompare(b.id))
      .map((s) => `${s.id}:${s.name}:${s.size}:${s.uploaded}`),
    notes: String(notes || "").trim(),
  };
  return createHash("sha256").update(JSON.stringify(payload)).digest("hex");
}

function saveJob(job: CadJob): void {
  job.updated = new Date().toISOString();
  fs.mkdirSync(jobDir(job.id), { recursive: true });
  const tmp = jobMetaPath(job.id) + ".tmp";
  fs.writeFileSync(tmp, JSON.stringify(job, null, 1));
  fs.renameSync(tmp, jobMetaPath(job.id));
}

function deleteJob(id: string): void {
  if (ID_RE.test(id)) fs.rmSync(jobDir(id), { recursive: true, force: true });
}

export function cleanupCadJobs(now = Date.now()): number {
  let removed = 0;
  let entries: string[] = [];
  try { entries = fs.readdirSync(CAD_TMP_DIR); } catch { return 0; }
  for (const name of entries) {
    const full = path.join(CAD_TMP_DIR, name);
    let ts = 0;
    try { ts = fs.statSync(path.join(full, "job.json")).mtimeMs; }
    catch { try { ts = fs.statSync(full).mtimeMs; } catch { continue; } }
    if (now - ts > SESSION_TTL_MS || !ID_RE.test(name)) {
      fs.rmSync(full, { recursive: true, force: true });
      removed++;
    }
  }
  return removed;
}

/** Takoj pobriše vse začasne CAD mape (data/cad-tmp/). */
export function purgeAllCadJobs(): number {
  let removed = 0;
  try {
    for (const name of fs.readdirSync(CAD_TMP_DIR)) {
      fs.rmSync(path.join(CAD_TMP_DIR, name), { recursive: true, force: true });
      removed++;
    }
  } catch { /* */ }
  return removed;
}

cleanupCadJobs();
setInterval(() => cleanupCadJobs(), 60 * 60 * 1000).unref();

const header = (req: http.IncomingMessage, k: string): string => {
  const raw = String(req.headers[k] || "");
  try { return decodeURIComponent(raw); } catch { return raw; }
};

function validateSupplement(name: string, buf: Buffer): { ext: string; mime: string } {
  const ext = extOf(name);
  if (ext === "pdf") {
    if (buf.subarray(0, 5).toString("latin1") !== "%PDF-") {
      throw new UserError(`Datoteka »${name}« ni veljaven PDF dokument.`, 400);
    }
    return { ext, mime: "application/pdf" };
  }
  const mime = IMAGE_MIME[ext];
  if (!mime) {
    throw new UserError(`Dopolnilo »${name}« mora biti .pdf ali slika (.png, .jpg, .webp).`, 415);
  }
  const isPng = ext === "png" && buf.subarray(0, 4).equals(Buffer.from([0x89, 0x50, 0x4e, 0x47]));
  const isJpg = (ext === "jpg" || ext === "jpeg") && buf[0] === 0xff && buf[1] === 0xd8 && buf[2] === 0xff;
  const isWebp = ext === "webp" && buf.subarray(0, 4).toString("latin1") === "RIFF" && buf.subarray(8, 12).toString("latin1") === "WEBP";
  if (!isPng && !isJpg && !isWebp) {
    throw new UserError(`Slika »${name}« ima neveljavno vsebino.`, 400);
  }
  return { ext, mime };
}

function effectiveChaptersOf(job: CadJob, mode: "template" | "new" = job.excelMode ?? "template", kind: FreshExcelKind = job.newExcelKind ?? "boq"): ExcelChapterInfo[] {
  if (mode === "template") return job.excel?.structure.chapters ?? [];
  const dynamic = (job.analysis?.postavke ?? []).map((p) => p.poglavje);
  return buildDefaultFreshStructure(kind, dynamic).chapters;
}

function jobView(job: CadJob) {
  const excelMode = job.excelMode === "new" ? "new" : "template";
  const newExcelKind: FreshExcelKind = job.newExcelKind === "general" ? "general" : "boq";
  return {
    id: job.id,
    excelMode,
    newExcelKind,
    outputFileName: job.outputFileName ?? null,
    effectiveChapters: effectiveChaptersOf(job, excelMode, newExcelKind),
    cad: job.cad ? {
      name: job.cad.name,
      size: job.cad.size,
      ext: job.cad.ext,
      uploaded: job.cad.uploaded,
      format: job.cad.parsed.format,
      warning: job.cad.parsed.warning || null,
      units: job.cad.parsed.units,
      totalEntities: job.cad.parsed.totalEntities,
      layerCount: job.cad.parsed.layers.length,
      blockCount: job.cad.parsed.blocks.length,
      textCount: job.cad.parsed.texts.length,
      dimensionCount: job.cad.parsed.dimensions.reduce((s, d) => s + d.count, 0),
      layers: job.cad.parsed.layers.slice(0, 40),
      blocks: job.cad.parsed.blocks.slice(0, 40),
    } : null,
    excel: job.excel ? {
      name: job.excel.name,
      size: job.excel.size,
      uploaded: job.excel.uploaded,
      structure: job.excel.structure,
    } : null,
    supplement: job.supplement ? {
      name: job.supplement.name,
      size: job.supplement.size,
      ext: job.supplement.ext,
      uploaded: job.supplement.uploaded,
      textLength: job.supplement.text.length,
    } : null,
    sources: (job.sources ?? []).map((s) => ({
      id: s.id,
      name: s.name,
      size: s.size,
      ext: s.ext,
      category: s.category,
      status: s.status,
      uploaded: s.uploaded,
      warning: s.warning ?? null,
      textLength: s.text?.length ?? 0,
      ...(s.cad ? {
        format: s.cad.format,
        units: s.cad.units,
        layerCount: s.cad.layers.length,
        blockCount: s.cad.blocks.length,
        textCount: s.cad.texts.length,
        dimensionCount: s.cad.dimensions.reduce((sum, d) => sum + d.count, 0),
      } : {}),
    })),
    analysis: job.analysis,
    ai: aiStatus(),
  };
}

function defaultExcelBaseName(job: CadJob, mode: "template" | "new", kind: FreshExcelKind): string {
  if (mode === "template" && job.excel) {
    return job.excel.name.replace(/\.xlsx$/i, "") + "_izpolnjeno";
  }
  const dateStr = new Date().toISOString().slice(0, 10);
  return `${kind === "boq" ? "Popis_del" : "Pregled_dokumentov"}_${dateStr}`;
}

function outFileName(rawName: string | null | undefined, fallbackBase: string, ext: "xlsx" | "pdf" | "zip"): string {
  const clean = sanitizeFilename(String(rawName || fallbackBase)).replace(/\.[a-z0-9]{1,5}$/i, "").trim() || fallbackBase;
  return `${clean}.${ext}`;
}

function guardPostedItems(
  job: CadJob,
  body: { items?: unknown; unmatched?: unknown; warnings?: unknown },
  mode: "template" | "new",
  kind: FreshExcelKind,
): { items: CadBoqItem[]; unmatched: CadUnmatchedItem[]; warnings: string[]; povzetek: string; structure: ExcelTemplateStructure } {
  const rawItems = Array.isArray(body.items) ? body.items : (job.analysis?.postavke ?? []);
  const dynamicChapters = rawItems
    .map((x) => (x && typeof x === "object" && "poglavje" in x ? String((x as { poglavje?: unknown }).poglavje ?? "") : ""))
    .filter(Boolean);
  const structure = mode === "template" && job.excel
    ? job.excel.structure
    : buildDefaultFreshStructure(kind, dynamicChapters);
  const parsed = CadBoqResponseZ.safeParse({
    povzetek: job.analysis?.povzetek ?? "",
    opozorila: Array.isArray(body.warnings) ? body.warnings.filter((x): x is string => typeof x === "string") : (job.analysis?.opozorila ?? []),
    postavke: rawItems,
    nerazvrsceno: Array.isArray(body.unmatched) ? body.unmatched : (job.analysis?.nerazvrsceno ?? []),
  });
  if (!parsed.success) throw new UserError("Neveljavna oblika seznama postavk za izvoz.", 400);
  const primaryCad = job.cad?.parsed ?? job.sources.find((s) => s.cad)?.cad ?? null;
  const guarded = guardCadResult(parsed.data, structure, primaryCad, [], { allowDynamicChapters: mode === "new" });
  return {
    items: guarded.postavke,
    unmatched: guarded.nerazvrsceno,
    warnings: guarded.opozorila,
    povzetek: guarded.povzetek,
    structure,
  };
}

export async function cadApi(req: http.IncomingMessage, res: http.ServerResponse, pathname: string, h: Helpers): Promise<boolean> {
  const m = /^\/api\/cad\/j\/([^/]+)(?:\/(.*))?$/.exec(pathname);
  if (!m) return false;
  const jobId = m[1];
  const rest = m[2] ?? "";
  if (!ID_RE.test(jobId)) {
    h.json(res, 400, { error: "Neveljaven ID opravila." });
    return true;
  }
  const method = req.method || "GET";

  if (rest === "" && method === "GET") {
    const job = loadJob(jobId)!;
    h.json(res, 200, jobView(job));
    return true;
  }

  if (rest === "" && method === "DELETE") {
    deleteJob(jobId);
    h.json(res, 200, { ok: true });
    return true;
  }

  if (rest === "upload" && method === "POST") {
    const role = header(req, "x-file-role").toLowerCase();
    if (role !== "cad" && role !== "excel" && role !== "supplement" && role !== "source") {
      throw new UserError("Manjka veljavna vloga datoteke (source, cad, excel ali supplement).");
    }
    const name = path.basename(header(req, "x-file-name") || "datoteka").slice(0, 180) || "datoteka";
    const buf = await h.readBody(req, MAX_FILE_BYTES);
    if (!buf.length) throw new UserError(`Datoteka »${name}« je prazna.`);

    const job = loadJob(jobId)!;
    const now = new Date().toISOString();

    try {
      if (role === "excel") {
        if (extOf(name) !== "xlsx") throw new UserError("Excel predloga mora imeti končnico .xlsx.", 415);
        const structure = await inspectExcelTemplate(buf);
        fs.mkdirSync(jobDir(jobId), { recursive: true });
        fs.writeFileSync(path.join(jobDir(jobId), "excel.xlsx"), buf);
        job.excel = { name, size: buf.length, uploaded: now, structure };
      } else if (role === "cad") {
        const parsed = await parseCadFile(name, buf);
        const ext = extOf(name);
        fs.mkdirSync(jobDir(jobId), { recursive: true });
        fs.writeFileSync(path.join(jobDir(jobId), `cad.${ext}`), buf);
        job.cad = { name, size: buf.length, ext, uploaded: now, parsed };
      } else if (role === "supplement") {
        const { ext, mime } = validateSupplement(name, buf);
        const text = ext === "pdf" ? await pdfText(buf) : "";
        fs.mkdirSync(jobDir(jobId), { recursive: true });
        fs.writeFileSync(path.join(jobDir(jobId), `supplement.${ext}`), buf);
        job.supplement = { name, size: buf.length, ext, mime, uploaded: now, text };
      } else {
        if (job.sources.length >= 30) throw new UserError("Največ 30 vhodnih datotek na eno opravilo.", 400);
        const ext = extOf(name);
        const id = randomUUID();
        if (ext === "dwg") {
          throw new UserError(DWG_UNSUPPORTED_MESSAGE, 415);
        }
        fs.mkdirSync(jobDir(jobId), { recursive: true });
        if (ext === "dxf") {
          const parsed = await parseCadFile(name, buf);
          fs.writeFileSync(path.join(jobDir(jobId), `src-${id}.${ext}`), buf);
          job.sources.push({
            id,
            name,
            size: buf.length,
            ext,
            category: "cad",
            status: "Prebrano",
            mime: MIME[ext] || "application/octet-stream",
            uploaded: now,
            cad: parsed,
            warning: parsed.warning ?? null,
          });
        } else {
          const kind = kindOf(name);
          if (!["pdf", "image", "docx", "doc", "xlsx", "eml", "csv", "txt"].includes(kind)) {
            throw new UserError(
              `Datoteka »${name}« ni podprt vhodni format. Podprti so: .dxf, .pdf, slike (.png, .jpg, .webp), .docx, .doc, .xlsx, .eml, .csv in .txt.`,
              415,
            );
          }
          if (kind === "pdf" || kind === "image") validateSupplement(name, buf);
          const parsed = await parseFile(name, buf);
          fs.writeFileSync(path.join(jobDir(jobId), `src-${id}.${ext || "bin"}`), buf);
          job.sources.push({
            id,
            name,
            size: buf.length,
            ext,
            category: kind === "image" ? "image" : "document",
            status: parsed.status,
            mime: MIME[ext] || "application/octet-stream",
            uploaded: now,
            text: parsed.text,
            warning: parsed.note ?? null,
          });
        }
      }
      job.analysis = null;
      job.analysisKey = null;
      saveJob(job);
      h.json(res, 201, jobView(job));
      return true;
    } catch (e) {
      if (e instanceof ParseError) throw new UserError(e.message, e.status);
      throw e;
    }
  }

  const getSourceTextMatch = /^source\/([0-9a-f-]{36})\/text$/.exec(rest);
  if (getSourceTextMatch && method === "GET") {
    const job = loadJob(jobId, false);
    if (!job) { h.json(res, 404, { error: "Seja CAD opravila ne obstaja." }); return true; }
    const fid = getSourceTextMatch[1];
    const hit = job.sources.find((s) => s.id === fid);
    if (!hit) { h.json(res, 404, { error: "Vhodna datoteka ne obstaja." }); return true; }
    h.json(res, 200, {
      name: hit.name,
      status: hit.status,
      text: hit.cad ? hit.cad.summaryText : (hit.text ?? ""),
      warning: hit.warning ?? null,
    });
    return true;
  }

  const delSourceMatch = /^source\/([0-9a-f-]{36})$/.exec(rest);
  if (delSourceMatch && method === "DELETE") {
    const job = loadJob(jobId, false);
    if (!job) { h.json(res, 404, { error: "Seja CAD opravila ne obstaja." }); return true; }
    const fid = delSourceMatch[1];
    const hit = job.sources.find((s) => s.id === fid);
    if (!hit) { h.json(res, 404, { error: "Vhodna datoteka ne obstaja." }); return true; }
    fs.rmSync(path.join(jobDir(jobId), `src-${hit.id}.${hit.ext || "bin"}`), { force: true });
    job.sources = job.sources.filter((s) => s.id !== fid);
    job.analysis = null;
    job.analysisKey = null;
    saveJob(job);
    h.json(res, 200, jobView(job));
    return true;
  }

  const delMatch = /^file\/(cad|excel|supplement)$/.exec(rest);
  if (delMatch && method === "DELETE") {
    const job = loadJob(jobId, false);
    if (!job) { h.json(res, 404, { error: "Seja CAD opravila ne obstaja." }); return true; }
    const role = delMatch[1] as "cad" | "excel" | "supplement";
    if (role === "excel") {
      fs.rmSync(path.join(jobDir(jobId), "excel.xlsx"), { force: true });
      job.excel = null;
    } else if (role === "cad") {
      if (job.cad) fs.rmSync(path.join(jobDir(jobId), `cad.${job.cad.ext}`), { force: true });
      job.cad = null;
    } else {
      if (job.supplement) fs.rmSync(path.join(jobDir(jobId), `supplement.${job.supplement.ext}`), { force: true });
      job.supplement = null;
    }
    job.analysis = null;
    job.analysisKey = null;
    saveJob(job);
    h.json(res, 200, jobView(job));
    return true;
  }

  if (rest === "config" && method === "PUT") {
    const job = loadJob(jobId)!;
    const body = await h.readJson<{ excelMode?: string; newExcelKind?: string; outputFileName?: string | null }>(req)
      .catch(() => ({} as { excelMode?: string; newExcelKind?: string; outputFileName?: string | null }));
    let invalidates = false;
    if (body.excelMode === "template" || body.excelMode === "new") {
      if (job.excelMode !== body.excelMode) invalidates = true;
      job.excelMode = body.excelMode;
    }
    if (body.newExcelKind === "general" || body.newExcelKind === "boq") {
      if (job.newExcelKind !== body.newExcelKind) invalidates = true;
      job.newExcelKind = body.newExcelKind;
    }
    if ("outputFileName" in body) {
      const raw = typeof body.outputFileName === "string" ? body.outputFileName.trim() : "";
      job.outputFileName = raw ? outFileName(raw, defaultExcelBaseName(job, job.excelMode ?? "template", job.newExcelKind ?? "boq"), "xlsx") : null;
    }
    if (invalidates) job.analysisKey = null;
    saveJob(job);
    h.json(res, 200, jobView(job));
    return true;
  }

  if (rest === "draft" && method === "PUT") {
    const job = loadJob(jobId, false);
    if (!job) { h.json(res, 404, { error: "Seja opravila ne obstaja." }); return true; }
    const body = await h.readJson<{
      items?: unknown; unmatched?: unknown; warnings?: unknown;
      excelMode?: "template" | "new"; newExcelKind?: FreshExcelKind; fileName?: string | null; outputFileName?: string | null;
    }>(req).catch(() => ({} as {
      items?: unknown; unmatched?: unknown; warnings?: unknown;
      excelMode?: "template" | "new"; newExcelKind?: FreshExcelKind; fileName?: string | null; outputFileName?: string | null;
    }));
    const mode: "template" | "new" = body.excelMode === "new" ? "new" : body.excelMode === "template" ? "template" : (job.excelMode ?? "template");
    const kind: FreshExcelKind = body.newExcelKind === "general" ? "general" : body.newExcelKind === "boq" ? "boq" : (job.newExcelKind ?? "boq");
    if (mode === "template" && !job.excel) throw new UserError("Najprej naložite Excel predlogo (.xlsx) ali izberite ustvarjanje nove Excel datoteke.");
    const guarded = guardPostedItems(job, body, mode, kind);
    job.excelMode = mode;
    job.newExcelKind = kind;
    const rawOut = "fileName" in body ? body.fileName : body.outputFileName;
    if (rawOut !== undefined) {
      const trimmed = typeof rawOut === "string" ? rawOut.trim() : "";
      job.outputFileName = trimmed ? outFileName(trimmed, defaultExcelBaseName(job, mode, kind), "xlsx") : null;
    }
    job.analysis = {
      mode: job.analysis?.mode ?? (aiActive() ? "gemini" : "demo"),
      model: job.analysis?.model ?? null,
      povzetek: job.analysis?.povzetek || guarded.povzetek,
      opozorila: guarded.warnings,
      postavke: guarded.items,
      nerazvrsceno: guarded.unmatched,
    };
    saveJob(job);
    h.json(res, 200, { job: jobView(job), analysis: job.analysis });
    return true;
  }

  async function executeJobAnalysis(
    job: CadJob,
    body: { tier?: Tier; notes?: string; force?: boolean; excelMode?: "template" | "new"; newExcelKind?: FreshExcelKind },
  ): Promise<{ analysis: CadAnalysisResult; cached: boolean; mode: "template" | "new"; kind: FreshExcelKind; structure: ExcelTemplateStructure }> {
    const mode: "template" | "new" = body.excelMode === "new" ? "new" : body.excelMode === "template" ? "template" : (job.excelMode ?? "template");
    const kind: FreshExcelKind = body.newExcelKind === "general" ? "general" : body.newExcelKind === "boq" ? "boq" : (job.newExcelKind ?? "boq");
    if (mode === "template" && !job.excel) {
      throw new UserError("Najprej naložite Excel predlogo (.xlsx) ali izberite ustvarjanje nove Excel datoteke.");
    }
    job.excelMode = mode;
    job.newExcelKind = kind;

    const structure = mode === "template" ? job.excel!.structure : buildDefaultFreshStructure(kind);
    const key = computeJobAnalysisKey(job, body.notes ?? "", mode, kind);
    if (!body.force && job.analysis && job.analysisKey === key) {
      return { analysis: job.analysis, cached: true, mode, kind, structure };
    }

    const sources: UniversalSourceInput[] = [];
    if (job.cad) sources.push({ name: job.cad.name, kind: "cad", cad: job.cad.parsed });
    if (job.supplement) {
      sources.push({
        name: job.supplement.name,
        kind: "document",
        fileKind: job.supplement.ext === "pdf" ? "pdf" : "image",
        text: job.supplement.text,
        inlineBuf: fs.readFileSync(path.join(jobDir(jobId), `supplement.${job.supplement.ext}`)),
        inlineMime: job.supplement.mime,
      });
    }
    for (const s of job.sources) {
      if (s.cad) {
        sources.push({ id: s.id, name: s.name, kind: "cad", cad: s.cad });
      } else {
        const p = path.join(jobDir(jobId), `src-${s.id}.${s.ext || "bin"}`);
        const isVisual = s.status === "Sken / OCR" && (s.ext === "pdf" || s.category === "image") && fs.existsSync(p);
        sources.push({
          id: s.id,
          name: s.name,
          kind: "document",
          fileKind: s.ext || s.category,
          text: s.text ?? "",
          ...(isVisual ? { inlineBuf: fs.readFileSync(p), inlineMime: s.mime } : {}),
        });
      }
    }

    if (!sources.length) {
      throw new UserError("Najprej naložite vsaj eno vhodno datoteko (.dxf, .pdf, sliko, .docx, .doc, .xlsx, .txt ali .eml).");
    }

    const tier: Tier = body.tier === "paid" || body.tier === "free" ? body.tier : config.geminiTier;
    const sup = job.supplement
      ? {
          name: job.supplement.name,
          buf: fs.readFileSync(path.join(jobDir(jobId), `supplement.${job.supplement.ext}`)),
          mime: job.supplement.mime,
          text: job.supplement.text,
        }
      : null;

    try {
      const analysis = await analyzeCadToBoq({
        cad: job.cad?.parsed ?? job.sources.find((s) => s.cad)?.cad ?? null,
        excel: structure,
        supplement: sup,
        sources,
        userNotes: body.notes,
        tier,
        allowDynamicChapters: mode === "new",
        freshKind: kind,
      });
      job.analysis = analysis;
      job.analysisKey = key;
      saveJob(job);
      return { analysis, cached: false, mode, kind, structure };
    } catch (e) {
      if (e instanceof UserError) throw e;
      if (e instanceof GeminiError) throw new UserError(e.message, 502);
      throw new UserError("Analiza vhodnih datotek ni uspela. Poskusite znova.", 502);
    }
  }

  if (rest === "analyze" && method === "POST") {
    const job = loadJob(jobId, false);
    if (!job) { h.json(res, 404, { error: "Seja CAD opravila ne obstaja." }); return true; }
    const body = await h.readJson<{ tier?: Tier; notes?: string; force?: boolean; excelMode?: "template" | "new"; newExcelKind?: FreshExcelKind }>(req)
      .catch(() => ({} as { tier?: Tier; notes?: string; force?: boolean; excelMode?: "template" | "new"; newExcelKind?: FreshExcelKind }));
    const { analysis, cached } = await executeJobAnalysis(job, body);
    h.json(res, 200, { job: jobView(job), analysis, cached });
    return true;
  }

  async function buildJobXlsxBuffer(
    job: CadJob,
    mode: "template" | "new",
    kind: FreshExcelKind,
    items: CadBoqItem[],
    unmatched: CadUnmatchedItem[],
  ): Promise<Buffer> {
    if (mode === "new") {
      return createFreshExcelWorkbook({ kind, items, unmatched });
    }
    if (!job.excel) throw new UserError("Najprej naložite Excel predlogo (.xlsx) za popis del.");
    const excelPath = path.join(jobDir(jobId), "excel.xlsx");
    if (!fs.existsSync(excelPath)) throw new UserError("Excel predloga ni več na voljo.", 404);
    return populateExcelTemplate(fs.readFileSync(excelPath), job.excel.structure, items, unmatched);
  }

  async function buildJobPdfBuffer(
    job: CadJob,
    mode: "template" | "new",
    kind: FreshExcelKind,
    items: CadBoqItem[],
    unmatched: CadUnmatchedItem[],
    warnings: string[],
    excelDisplayName: string,
  ): Promise<Uint8Array> {
    const sourceNames = [job.cad?.name, job.supplement?.name, ...job.sources.map((s) => s.name)].filter(Boolean) as string[];
    const chapters = effectiveChaptersOf(job, mode, kind);
    const sheetName = mode === "template" && job.excel ? job.excel.structure.sheetName : (kind === "general" ? "Pregled" : "Popis del");
    return exportCadBoqPdf({
      title: `${kind === "general" && mode === "new" ? "Pregled dokumentov" : "Popis del"} – ${sourceNames[0] || "Dokumenti in načrti"}`,
      cadFileName: sourceNames.join(" + ") || "—",
      excelFileName: excelDisplayName,
      sheetName,
      chapters,
      items,
      unmatched,
      warnings,
      mode: job.analysis?.mode ?? "demo",
      povzetek: job.analysis?.povzetek,
    });
  }

  if (rest === "run-xlsx" && method === "POST") {
    const job = loadJob(jobId, false);
    if (!job) { h.json(res, 404, { error: "Seja CAD opravila ne obstaja." }); return true; }
    const body = await h.readJson<{ tier?: Tier; notes?: string; fileName?: string; force?: boolean; excelMode?: "template" | "new"; newExcelKind?: FreshExcelKind }>(req)
      .catch(() => ({} as { tier?: Tier; notes?: string; fileName?: string; force?: boolean; excelMode?: "template" | "new"; newExcelKind?: FreshExcelKind }));
    const { analysis, mode, kind } = await executeJobAnalysis(job, body);
    const outBuf = await buildJobXlsxBuffer(job, mode, kind, analysis.postavke, analysis.nerazvrsceno);
    const base = defaultExcelBaseName(job, mode, kind);
    const fname = outFileName(body.fileName || job.outputFileName, base, "xlsx");
    if (body.fileName?.trim()) { job.outputFileName = fname; saveJob(job); }
    h.sendFile(res, outBuf, MIME.xlsx, fname, false);
    return true;
  }

  if (rest === "export/xlsx" && method === "POST") {
    const job = loadJob(jobId, false);
    if (!job) { h.json(res, 404, { error: "Seja CAD opravila ne obstaja." }); return true; }
    const body = await h.readJson<{ items?: unknown; unmatched?: unknown; warnings?: unknown; fileName?: string; excelMode?: "template" | "new"; newExcelKind?: FreshExcelKind }>(req)
      .catch(() => ({} as { items?: unknown; unmatched?: unknown; warnings?: unknown; fileName?: string; excelMode?: "template" | "new"; newExcelKind?: FreshExcelKind }));
    const mode: "template" | "new" = body.excelMode === "new" ? "new" : body.excelMode === "template" ? "template" : (job.excelMode ?? "template");
    const kind: FreshExcelKind = body.newExcelKind === "general" ? "general" : body.newExcelKind === "boq" ? "boq" : (job.newExcelKind ?? "boq");
    if (mode === "template" && !job.excel) { h.json(res, 404, { error: "Excel predloga ni naložena." }); return true; }

    const { items, unmatched, warnings, povzetek } = guardPostedItems(job, body, mode, kind);
    const base = defaultExcelBaseName(job, mode, kind);
    const fname = outFileName(body.fileName || job.outputFileName, base, "xlsx");
    job.excelMode = mode;
    job.newExcelKind = kind;
    if (body.fileName?.trim()) job.outputFileName = fname;
    job.analysis = {
      mode: job.analysis?.mode ?? (aiActive() ? "gemini" : "demo"),
      model: job.analysis?.model ?? null,
      povzetek: job.analysis?.povzetek || povzetek,
      opozorila: warnings,
      postavke: items,
      nerazvrsceno: unmatched,
    };
    saveJob(job);

    const outBuf = await buildJobXlsxBuffer(job, mode, kind, items, unmatched);
    h.sendFile(res, outBuf, MIME.xlsx, fname, false);
    return true;
  }

  if (rest === "export/pdf" && method === "POST") {
    const job = loadJob(jobId, false);
    if (!job) { h.json(res, 404, { error: "Seja CAD opravila ne obstaja." }); return true; }
    const body = await h.readJson<{ items?: unknown; unmatched?: unknown; warnings?: unknown; fileName?: string; excelMode?: "template" | "new"; newExcelKind?: FreshExcelKind }>(req)
      .catch(() => ({} as { items?: unknown; unmatched?: unknown; warnings?: unknown; fileName?: string; excelMode?: "template" | "new"; newExcelKind?: FreshExcelKind }));
    const mode: "template" | "new" = body.excelMode === "new" ? "new" : body.excelMode === "template" ? "template" : (job.excelMode ?? "template");
    const kind: FreshExcelKind = body.newExcelKind === "general" ? "general" : body.newExcelKind === "boq" ? "boq" : (job.newExcelKind ?? "boq");
    if (mode === "template" && !job.excel) { h.json(res, 404, { error: "Excel predloga ni naložena." }); return true; }

    const { items, unmatched, warnings } = guardPostedItems(job, body, mode, kind);
    const sourceNames = [job.cad?.name, job.supplement?.name, ...job.sources.map((s) => s.name)].filter(Boolean) as string[];
    const base = defaultExcelBaseName(job, mode, kind);
    const excelDisplayName = mode === "template" && job.excel ? job.excel.name : outFileName(body.fileName || job.outputFileName, base, "xlsx");
    const pdfBuf = await buildJobPdfBuffer(job, mode, kind, items, unmatched, warnings, excelDisplayName);
    const pdfBase = body.fileName?.trim()
      ? body.fileName.trim()
      : (sourceNames[0] || (job.excel?.name ?? base)).replace(/\.[a-z0-9]{1,5}$/i, "") + "_popis";
    h.sendFile(res, pdfBuf, "application/pdf", outFileName(pdfBase, pdfBase, "pdf"), false);
    return true;
  }

  if (rest === "export/zip" && method === "POST") {
    const job = loadJob(jobId, false);
    if (!job) { h.json(res, 404, { error: "Seja CAD opravila ne obstaja." }); return true; }
    const body = await h.readJson<{ items?: unknown; unmatched?: unknown; warnings?: unknown; fileName?: string; excelMode?: "template" | "new"; newExcelKind?: FreshExcelKind }>(req)
      .catch(() => ({} as { items?: unknown; unmatched?: unknown; warnings?: unknown; fileName?: string; excelMode?: "template" | "new"; newExcelKind?: FreshExcelKind }));
    const mode: "template" | "new" = body.excelMode === "new" ? "new" : body.excelMode === "template" ? "template" : (job.excelMode ?? "template");
    const kind: FreshExcelKind = body.newExcelKind === "general" ? "general" : body.newExcelKind === "boq" ? "boq" : (job.newExcelKind ?? "boq");
    if (mode === "template" && !job.excel) { h.json(res, 404, { error: "Excel predloga ni naložena." }); return true; }

    const { items, unmatched, warnings, povzetek } = guardPostedItems(job, body, mode, kind);
    const base = defaultExcelBaseName(job, mode, kind);
    const rawName = body.fileName || job.outputFileName;
    const xlsxName = outFileName(rawName, base, "xlsx");
    const pdfName = outFileName(rawName, base, "pdf");
    const zipName = outFileName(rawName, base, "zip");

    job.excelMode = mode;
    job.newExcelKind = kind;
    if (body.fileName?.trim()) job.outputFileName = xlsxName;
    job.analysis = {
      mode: job.analysis?.mode ?? (aiActive() ? "gemini" : "demo"),
      model: job.analysis?.model ?? null,
      povzetek: job.analysis?.povzetek || povzetek,
      opozorila: warnings,
      postavke: items,
      nerazvrsceno: unmatched,
    };
    saveJob(job);

    const xlsxBuf = await buildJobXlsxBuffer(job, mode, kind, items, unmatched);
    const pdfBuf = await buildJobPdfBuffer(job, mode, kind, items, unmatched, warnings, xlsxName);
    const zipBuf = await buildZip([
      { path: xlsxName, buf: xlsxBuf },
      { path: pdfName, buf: pdfBuf },
    ]);
    h.sendFile(res, zipBuf, "application/zip", zipName, false);
    return true;
  }

  h.json(res, 404, { error: "Neznana CAD pot." });
  return true;
}
