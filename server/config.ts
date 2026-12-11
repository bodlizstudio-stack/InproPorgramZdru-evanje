// Nastavitve: koren projekta in spremenljivke iz .env.local
import fs from "node:fs";
import os from "node:os";
import path from "node:path";

function findRoot(start: string): string {
  let dir = start;
  while (!fs.existsSync(path.join(dir, "package.json"))) {
    const up = path.dirname(dir);
    if (up === dir) return start;
    dir = up;
  }
  return dir;
}

export const ROOT = findRoot(import.meta.dirname);

for (const file of [".env.local", ".env"]) {
  const p = path.join(ROOT, file);
  if (fs.existsSync(p)) {
    try { process.loadEnvFile(p); } catch { console.warn(`Ne morem prebrati konfiguracijske datoteke ${file}.`); }
  }
}

const env = (k: string, d = ""): string => (process.env[k] ?? d).trim();

const isVercel = env("VERCEL") === "1" || env("VERCEL").toLowerCase() === "true";
const rawStorage = env("STORAGE_MODE").toLowerCase();
const storageMode: "local" | "browser" = rawStorage === "browser" || (!rawStorage && isVercel) ? "browser" : "local";

function parseAllowedOrigins(): string[] {
  const raw = [
    env("ALLOWED_ORIGIN"),
    isVercel ? env("VERCEL_URL") : "",
    isVercel ? env("VERCEL_PROJECT_PRODUCTION_URL") : "",
    isVercel ? env("VERCEL_BRANCH_URL") : "",
  ]
    .filter(Boolean)
    .join(",");
  const out = new Set<string>();
  for (const part of raw.split(",").map((s) => s.trim()).filter(Boolean)) {
    if (/^https?:\/\//i.test(part)) {
      try {
        const u = new URL(part);
        out.add(u.origin.toLowerCase());
        out.add(u.host.toLowerCase());
      } catch { /* prezri neveljavno vrednost */ }
    } else {
      const host = part.replace(/\/.*$/, "").toLowerCase();
      if (host) {
        out.add(host);
        out.add(`https://${host}`);
      }
    }
  }
  return [...out];
}

/** Mapa s podatki. Na Vercelu ali ob STORAGE_MODE=browser uporabi le začasno mapo brez pisanja v repozitorij. */
export const DATA_DIR = process.env.INPRO_DATA_DIR
  ? path.resolve(process.env.INPRO_DATA_DIR)
  : (isVercel || storageMode === "browser")
    ? path.join(os.tmpdir(), "inpro-group-data")
    : path.join(ROOT, "data");
export const UPLOAD_DIR = path.join(DATA_DIR, "uploads");
try { fs.mkdirSync(UPLOAD_DIR, { recursive: true }); } catch { /* datotečni sistem je lahko samo za branje */ }

export const config = {
  port: Number(env("PORT", "5000")) || 5000,
  nodeEnv: env("NODE_ENV", "development"),
  isVercel,
  storageMode,
  cloudStorageEnabled: env("CLOUD_STORAGE_ENABLED").toLowerCase() === "true",
  allowedOrigins: parseAllowedOrigins(),
  accessCode: env("ACCESS_CODE"),
  sessionSecret: env("SESSION_SECRET"),
  provider: env("AI_PROVIDER", "gemini").toLowerCase(),
  geminiKey: env("GEMINI_API_KEY"),
  geminiModel: env("GEMINI_MODEL", "gemini-2.5-flash"),
  geminiFallback: env("GEMINI_FALLBACK_MODEL", "gemini-2.5-flash-lite"),
  /** paid = plačljivi API (privzeto, hitro), free = brezplačni API (varčni način, 12 s premora med klici) */
  geminiTier: (env("GEMINI_TIER", "paid").toLowerCase() === "free" ? "free" : "paid") as "free" | "paid",
  maxUploadBytes: 15 * 1024 * 1024,
  assistantMaxBytes: 25 * 1024 * 1024,
};

/** Gemini je dejaven samo, ko je izbran in je ključ vpisan. */
export const aiActive = (): boolean => config.provider === "gemini" && config.geminiKey.length > 0;
