// Skupni odjemalec za Gemini (ključ ostane samo na strežniku)
// - zaporedna vrsta: največ 1 klic naenkrat + premor med klici (plačljivi 0,4 s, brezplačni 12 s)
// - ponovni poskusi ob 429/503: plačljivi 1 s, 3 s; brezplačni 3 s, 6 s, 12 s
// - ob 404 (model ne obstaja) preklop na rezervni model
import { config } from "./config.ts";

export type Tier = "free" | "paid";
export type GeminiOpts = {
  schema?: unknown;
  temperature?: number;
  timeoutMs?: number;
  thinkingBudget?: number;
  tier?: Tier;
  /** Pokliče se, preden vrsta čaka (sekunde do naslednjega klica). */
  onWait?: (seconds: number) => void;
  /** Pokliče se tik pred dejanskim klicem. */
  onStart?: () => void;
};

export const BACKOFF_MS: Record<Tier, number[]> = { free: [3000, 6000, 12000], paid: [1000, 3000] };
/** Premor med klici: brezplačni API ~5 zahtev/min, plačljivi skoraj brez premora. */
export const GAP_MS: Record<Tier, number> = { free: 12_000, paid: 400 };

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms));

let queue: Promise<unknown> = Promise.resolve();
let lastCall = 0;
let calls = 0;

/** Kdaj je naslednji klic dovoljen brez čakanja (ms epoch). */
export const nextFreeSlot = (tier: Tier): number => (lastCall ? lastCall + GAP_MS[tier] : 0);
export const totalCalls = (): number => calls;

function enqueue<T>(tier: Tier, onWait: ((s: number) => void) | undefined, onStart: (() => void) | undefined, job: () => Promise<T>): Promise<T> {
  const run = queue.then(async () => {
    const wait = lastCall + GAP_MS[tier] - Date.now();
    if (wait > 0) { if (wait >= 1000) onWait?.(Math.ceil(wait / 1000)); await sleep(wait); } // pri prvem klicu (lastCall = 0) ni čakanja
    onStart?.();
    try { return await job(); } finally { lastCall = Date.now(); }
  });
  queue = run.catch(() => undefined);
  return run;
}

export class GeminiError extends Error {}

/** Razumljivo slovensko sporočilo, ko klic tudi po ponovnih poskusih ne uspe. */
function failure(status: number | "timeout" | "network"): GeminiError {
  if (status === "timeout") return new GeminiError("AI asistent ni odgovoril pravočasno. Poskusite znova ali priložite manj datotek naenkrat.");
  if (status === "network") return new GeminiError("Povezava z AI storitvijo trenutno ni mogoča. Preverite internetno povezavo in poskusite znova.");
  if (status === 429) return new GeminiError("AI storitev trenutno ne sprejema novih zahtev, ker je začasno dosežena omejitev (kvota). Počakajte minuto in poskusite znova.");
  if (status === 500 || status === 503) return new GeminiError("AI storitev je trenutno začasno preobremenjena. Počakajte trenutek in poskusite znova.");
  if (status === 404) return new GeminiError("AI storitev ni pravilno nastavljena (izbrani model ni na voljo). Obrnite se na skrbnika aplikacije.");
  return new GeminiError("AI storitev trenutno ni dosegljiva. Poskusite znova čez nekaj trenutkov.");
}

/** Pošlje dele (besedilo / inlineData) in vrne razčlenjen JSON odgovor. */
export function geminiJson(parts: unknown[], opts: GeminiOpts = {}): Promise<{ data: unknown; model: string }> {
  const tier = opts.tier ?? config.geminiTier;
  const backoff = BACKOFF_MS[tier];
  return enqueue(tier, opts.onWait, opts.onStart, async () => {
    const models = [...new Set([config.geminiModel, config.geminiFallback].filter(Boolean))];
    let last = failure("network");
    let tries = 0; // plačljivi način: poskusi se štejejo skupaj za oba modela (največ 3)
    for (const model of models) {
      if (tier === "free") tries = 0;
      const retry = async (): Promise<boolean> => {
        if (tries >= backoff.length) return false;
        await sleep(backoff[tries++]);
        return true;
      };
      for (;;) {
        calls++;
        let res: Response, raw: string;
        try {
          res = await fetch(`https://generativelanguage.googleapis.com/v1beta/models/${encodeURIComponent(model)}:generateContent`, {
            method: "POST",
            headers: { "Content-Type": "application/json", "x-goog-api-key": config.geminiKey },
            body: JSON.stringify({
              contents: [{ role: "user", parts }],
              generationConfig: {
                temperature: opts.temperature ?? 0,
                responseMimeType: "application/json",
                ...(opts.schema ? { responseSchema: opts.schema } : {}),
                ...(typeof opts.thinkingBudget === "number" && /gemini-2\.5/i.test(model)
                  ? { thinkingConfig: { thinkingBudget: Math.max(0, Math.round(opts.thinkingBudget)) } }
                  : {}),
              },
            }),
            signal: AbortSignal.timeout(opts.timeoutMs ?? 120_000),
          });
          raw = await res.text();
        } catch (e) {
          const timeout = (e as Error).name === "TimeoutError";
          last = failure(timeout ? "timeout" : "network");
          // po poteku časa v plačljivem načinu ne poskušamo znova (sicer bi uporabnik čakal več minut)
          if (timeout && tier === "paid") throw last;
          if (await retry()) continue;
          break;
        }
        if (res.ok) {
          try {
            const body = JSON.parse(raw) as { candidates?: { content?: { parts?: { text?: string; thought?: boolean }[] } }[] };
            const text = (body.candidates?.[0]?.content?.parts ?? [])
              .filter((p) => !p.thought)
              .map((p) => p.text ?? "")
              .join("");
            return { data: JSON.parse(text), model };
          } catch { throw new GeminiError("AI asistent je vrnil nepopoln odgovor. Poskusite ukaz poslati še enkrat."); }
        }
        if (res.status === 400 || res.status === 401 || res.status === 403) {
          throw new GeminiError("AI storitev je zavrnila zahtevo. Preverite nastavitve povezave ali se obrnite na skrbnika.");
        }
        last = failure(res.status);
        if ((res.status === 429 || res.status === 503 || res.status === 500) && await retry()) {
          // zadnji poskus v plačljivem načinu gre na rezervni model (ta ima svojo kvoto)
          if (tier === "paid" && tries === backoff.length && model !== models.at(-1)) break;
          continue;
        }
        if (res.status === 404 && model !== models.at(-1)) break; // → rezervni model
        if (tier === "paid") throw last;
        break;
      }
    }
    throw last;
  });
}
