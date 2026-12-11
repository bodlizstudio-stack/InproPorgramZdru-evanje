// Cenovno varovalo: AI nikoli ne sme vpisati cene, ki je uporabnik ni podal v ukazu ali priloženem ceniku.
// Vse je deterministično (brez AI) in velja za Word predloge, nove dokumente (Word/PDF) in Excel tabele.
import { normalizeParcel } from "../../../server/ai.ts";
import { parseNumber, type DocModel, type DocxInsert, type Replacement, type SheetModel } from "./tools.ts";

export const OWN = /\binpro\s*(group|22)\b/i;

// ---------- Prepoznavanje cenovnih polj ----------
/** Male črke brez šumnikov; »_« in »-« sta ločili besed ([DGD_CENA] → "[dgd cena]"). Dolžina besedila se ohrani. */
const norm = (s: string): string =>
  s.normalize("NFC").toLowerCase().replace(/[čć]/g, "c").replace(/š/g, "s").replace(/ž/g, "z").replace(/đ/g, "d").replace(/[_\-–]/g, " ");

const STRONG = /(?<![a-z])(?:cen(?!t|z)[a-z]*|price[a-z]*|znes[a-z]*|honorar[a-z]*|stros[a-z]*|stane(?:jo)?(?![a-z])|placil[a-z]*|ddv(?![a-z])|eur(?:o|os|ov)?(?![a-z])|evr(?:o|a|e|i|ov|ih|om)?(?![a-z])|predracun[a-z]*|tarif[a-z]*)|€/;
const WEAK = /(?<![a-z])(?:skupaj|vrednost[a-z]*|vsot[a-z]*|total|sestev[a-z]*)/;
const QUANTITY = /(?<![a-z])(?:kolicin[a-z]*|povrsin[a-z]*|prostornin[a-z]*|volum[a-z]*|kom|kg|kos[a-z]*|ton[a-z]*|dni|ur)(?![a-z])|m[23²³]/;
/** Polja, ki omenjajo DDV ali plačilo, a niso zneski (ID za DDV, rok plačila, stopnja DDV …). */
const NOT_PRICE = /davcn|(?<![a-z])(?:id|st\.?|stevilka)\s*(?:za\s+)?ddv|(?:rok|nacin|pogoji|datum)\s+(?:za\s+)?placil|stopnja|ddv\s*\(?\s*%|%\s*ddv/;
const HARD = /(?<![a-z])(?:cen(?!t|z)|znes|honorar)|€/;

/** Ali se oznaka (polje predloge, glava stolpca, oznaka vrstice) nanaša na ceno, znesek ali seštevek? */
export function isPriceField(label: string): boolean {
  const s = norm(label);
  if (NOT_PRICE.test(s) && !HARD.test(s)) return false;
  return STRONG.test(s) || (WEAK.test(s) && !QUANTITY.test(s));
}
/** Seštevek ali DDV. »Cena brez DDV« je cena postavke, »[BREZ_DDV]« pa seštevek. */
function isTotalField(label: string): boolean {
  const s = norm(label);
  return /skupaj|vsot|(?<![a-z])total|sestev/.test(s) || (/(?<![a-z])ddv/.test(s) && !/(?:cen|znes|honorar|vrednost|price).*brez ddv/.test(s));
}
/** Glava stolpca s ceno. V tabeli »Podatek | Vrednost« je »Vrednost« splošen stolpec, ne cena. */
function isPriceHeader(headers: string[], c: number): boolean {
  const h = String(headers[c] ?? "");
  if (/^\s*vrednosti?\s*$/.test(norm(h)) && /podat|polje|lastnost|parameter|naziv|oznaka/.test(norm(String(headers[0] ?? "")))) return false;
  return isPriceField(h);
}
const SERVICE = "(?:dgd|pzi|pid|idz|idp|pgd|dpp|nadzor[a-z]*|elaborat[a-z]*)";
const SERVICE_LABEL = new RegExp(`^\\s*(?:izdelava\\s+)?${SERVICE}(?![a-z])`);

// ---------- Števila v besedilu ----------
type Num = { raw: string; start: number; end: number; n: number; currency: boolean; excluded: boolean };
const UNIT = /^\s*-?\s*(?:%|odst|(?:m[23²³]?|cm|mm|km|ha|kg|t|l|kom|kw|kwh|db|dba|dni|dan|dnev[a-z]*|dneh|delovni[a-z]*|mesec[a-z]*|teden|tedn[a-z]*|ur|ura|ure|uri|let|leta|leto|minut[a-z]*|kos[a-z]*|etaz[a-z]*|strani|izvod[a-z]*)(?![a-z\d²³]))/;
const MONTHS = "januar|februar|marec|marca|april|maj|junij|julij|avgust|september|septembr|oktober|oktobr|november|novembr|december|decembr";
const DATE = new RegExp(`(?<![\\d.,])(?:(?:0?[1-9]|[12]\\d|3[01])\\.\\s?(?:0?[1-9]|1[0-2])\\.(?:\\s?(?:19|20)\\d{2}(?!\\d|\\s*(?:€|eur|evr)))?|(?:19|20)\\d{2}[-/]\\d{2}[-/]\\d{2}(?!\\d)|\\d{1,2}\\.\\s*(?:${MONTHS})[a-z]*(?:\\s+(?:19|20)\\d{2})?)`, "g");

/** Vsa števila: ali stojijo ob €/EUR/evrih in ali so datum, parcela, površina, odstotek, trajanje … */
function scan(text: string): Num[] {
  const src = text.normalize("NFC"), t = norm(src);
  const dates = [...src.toLowerCase().matchAll(DATE)].map((m) => [m.index, m.index + m[0].length]);
  const out: Num[] = [];
  for (const m of t.matchAll(/(?<![\d.,])\d{1,3}(?:[   ]\d{3})+(?:,\d{1,2})?(?![\d.,]*\d)|\d+(?:[.,]\d+)*/g)) {
    const start = m.index, end = start + m[0].length;
    const before = t.slice(Math.max(0, start - 60), start), after = t.slice(end, end + 40);
    const mult = /^\s*(?:tisoc|tis\.?(?![a-z])|k(?![a-z]))/.test(after) ? 1000 : /^\s*mi(?:o|lijon[a-z]*)(?![a-z])/.test(after) ? 1e6 : 1;
    const currency = /^(?:,[ –-]*)?\s*(?:tisoc|tis\.?|k|mio|milijon[a-z]*)?\s*(?:€|(?:eur|evr)(?:o[vms]?|a|e|i|ih)?(?![a-z]))/.test(after)
      || (/(?:€|(?<![a-z])eur[ao]?)\s*:?\s*$/.test(before) && !/\d[.,\s]*(?:€|eur[ao]?)\s*$/.test(before));
    const excluded = dates.some(([a, b]) => start >= a && end <= b)
      || /^\s?\/\s?\d/.test(after) || /\d\s?\/\s?$/.test(before)
      || /[a-z]$/.test(before)
      || UNIT.test(after) || /^\s*(?:[–x×-]|do)\s*\d/.test(after) && UNIT.test(after.replace(/^\s*(?:[–x×-]|do)\s*\d[\d.,]*/, ""))
      || /(?<![a-z])parc[a-z]*\.?\s*(?:st\.?|stevilk[a-z]*)?\s*:?\s*(?:[\d/]+\s*(?:,|in|ter)\s*)*$/.test(before)
      || /(?<![a-z])(?:leta|leto|letu)\s+$/.test(before)
      || (/^\d{1,2}$/.test(m[0]) && /^\.\s+[a-z]/.test(after));
    const n = parseNumber(m[0].replace(/\s/g, ""));
    out.push({ raw: src.slice(start, end), start, end, n: n == null ? NaN : n * mult, currency, excluded });
  }
  return out;
}

const cents = (n: number) => Math.round(n * 100);
/** Dovoljeno odstopanje pri preverjanju 22 % DDV (zaokroževanje): ±0,02 €. */
const VAT_TOLERANCE = 2;
/** Ali je znesek enak osnovi, DDV (22 %) ali znesku z DDV za to osnovo (v centih)? */
const fromBase = (c: number, base: number): boolean => base > 0 &&
  (c === base || Math.abs(c - base * 0.22) <= VAT_TOLERANCE + 1e-6 || Math.abs(c - base * 1.22) <= VAT_TOLERANCE + 1e-6);

const SL_EUR = new Intl.NumberFormat("sl-SI", { minimumFractionDigits: 2, maximumFractionDigits: 2, useGrouping: "always" });
/** Slovenski zapis zneska: 2.400,00 */
export const formatEurSl = (n: number): string => SL_EUR.format(n).replace(/ /g, " ");

// ---------- Cenovni stavki ----------
/** Besede, ki v prostem besedilu pomenijo ceno (»Cena za DGD je 2400«). */
const PROSE = /(?<![a-z])(?:cen(?!t|z)[a-z]*|znes[a-z]*|honorar[a-z]*|vrednost[a-z]*|stane(?:jo)?(?![a-z])|stros[a-z]*|evr(?:o|a|e|i|ov|ih)?(?![a-z])|(?:skupaj|placilo)\s*(?:znasa|je|:|=))/;
const FOLLOWS = new RegExp(`^\\s*(?:in|ter|pa)?\\s*(?:za\\s+)?${SERVICE}(?![a-z])`);
const SERVICE_PRICE = new RegExp(`(?:(?<![a-z])za\\s+${SERVICE}\\s*(?:pa|je|znasa|:|=)*|(?<![a-z])${SERVICE}\\s*(?:je|znasa|:|=))\\s*\\d`);
type Clause = { start: number; end: number; price: boolean };
/** Deli stavkov (ločeni z vejico, podpičjem, piko, novo vrstico) z oznako, ali govorijo o ceni. */
function clauses(text: string): Clause[] {
  const t = norm(text), out: Clause[] = [];
  const add = (start: number, end: number) => {
    const part = t.slice(start, end), prev = out[out.length - 1];
    // »Cena za DGD je 2.400, za PZI pa 3.100« → drugi del nadaljuje cenovni stavek; »za DGD je 2400« je cena sam po sebi
    out.push({ start, end, price: PROSE.test(part) || SERVICE_PRICE.test(part) || (!!prev?.price && FOLLOWS.test(part)) });
  };
  let from = 0;
  for (const m of t.matchAll(/\n|;|[!?](?=\s|$)|,(?=\s|$)|(?<!\d)\.(?=\s|$)|(?<=\d{3}|,\d\d)\.(?=\s|$)/g)) { add(from, m.index); from = m.index + m[0].length; }
  add(from, t.length);
  return out;
}

/** Zneski v besedilu. all: polje je cenovno (vsako število); sicer samo števila ob €/EUR ali v cenovnem stavku. */
function amounts(text: string, all: boolean): Num[] {
  const nums = scan(text);
  if (!nums.length) return [];
  const cl = all ? [] : clauses(text);
  return nums.filter((x) => x.currency || (!x.excluded && (all || cl.some((c) => c.price && x.start >= c.start && x.end <= c.end))));
}
/** Samo znesek, brez drugega besedila (npr. "2.400 EUR"). */
const CLEAN = /^\s*(?:€|EUR)?\s*\d[\d.,\s ]*(?:,-+)?\s*(?:€|EUR|evrov)?\s*$/i;
/** Neveljavne zneske v besedilu zamenja z oznako za ročni vnos. */
function blankOut(text: string, bad: Num[]): string {
  let t = text.normalize("NFC");
  for (const x of [...bad].sort((a, b) => b.start - a.start)) t = t.slice(0, x.start) + "____" + t.slice(x.end);
  return t;
}

// ---------- Dovoljene cene ----------
/** Vsa števila iz cenikov (brez datumov, parcel, površin, odstotkov in trajanj). */
export function knownNumbers(texts: string[]): Set<number> {
  const set = new Set<number>();
  for (const t of texts) for (const x of scan(t)) {
    if (x.excluded && !x.currency) continue;
    if (Number.isFinite(x.n)) set.add(cents(x.n));
    // »1 500« je v ceniku lahko 1500 ali količina 1 in cena 500
    if (/\s/.test(x.raw)) for (const p of x.raw.split(/\s/)) { const n = parseNumber(p); if (n != null) set.add(cents(n)); }
  }
  return set;
}
/** Cene, ki jih je uporabnik podal v ukazu: samo števila ob €/EUR/evrih ali v stavku o ceni. */
export function promptPrices(prompt: string): Set<number> {
  return new Set(amounts(prompt, false).map((x) => x.n).filter(Number.isFinite).map(cents));
}

const PRICE_TOKENS = new Set(["cenik", "cenika", "ceniki", "cena", "cene", "ponudba", "ponudbe", "price", "prices", "pricelist"]);
/**
 * Ali je datoteka vir dovoljenih cen (cenik)? Da, če ima v imenu celo besedo cenik/cena/ponudba/price (»ocena_stanja« ni),
 * ali če ima tabela (Excel/CSV) stolpec s ceno oz. zneske z €/EUR. Navaden popis količin (npr. 320 m³) ni cenik.
 */
export function isPriceSource(f: { name: string; kind: string }, text: string): boolean {
  const base = f.name.split(/[\\/]/).pop()!.replace(/(\p{Ll})(\p{Lu})/gu, "$1 $2");
  if (norm(base).split(/[^a-z]+/).some((w) => PRICE_TOKENS.has(w))) return true;
  if (f.kind !== "xlsx" && f.kind !== "csv") return false;
  if (/€|\bEUR\b/i.test(text)) return true;
  // glave tabel = vrstice tik pred ločilom "| --- |"
  const lines = text.split("\n");
  return lines.some((l, i) => /^\|(\s*---\s*\|)+\s*$/.test(lines[i + 1] ?? "") && /(?<![a-z])cen(?!t|z)|price|znes|vrednost|(?<![a-z])eur(?![a-z])|€/.test(norm(l)));
}

// ---------- Nov Word / PDF dokument ----------
export function guardDocument(doc: DocModel, allowed: Set<number>, warnings: string[]): DocModel {
  const items = doc.items?.map((it) => {
    const price = it.price == null ? null : parseNumber(it.price);
    if (price != null && !allowed.has(cents(price))) {
      warnings.push(`Cena za »${it.text}« ni bila podana v ukazu ali ceniku – pustil sem jo prazno. Vpišite jo ročno.`);
      return { text: it.text, price: null };
    }
    return { text: it.text, price };
  });
  const isPriceRow = (label: string) => isPriceField(label) || SERVICE_LABEL.test(norm(label));

  // osnove za seštevke in DDV: samo že dovoljene cene v tem dokumentu (in samo, če imajo vse postavke ceno)
  const bases: number[] = [];
  if (!items?.some((i) => i.price == null)) {
    const own = new Set<number>();
    for (const r of doc.rows) for (const x of amounts(r.value, isPriceRow(r.label))) if (allowed.has(cents(x.n)) && !isTotalField(r.label)) own.add(cents(x.n));
    for (const p of doc.paragraphs) for (const x of amounts(p, false)) if (allowed.has(cents(x.n))) own.add(cents(x.n));
    const itemCents = (items ?? []).map((i) => cents(i.price!));
    const sum = (a: number[]) => a.reduce((x, y) => x + y, 0);
    bases.push(...itemCents, ...own, sum(itemCents), sum([...own]));
  }
  const ok = (n: number) => allowed.has(cents(n)) || bases.some((b) => fromBase(cents(n), b));

  const blocked = new Set<string>();
  const scrub = (text: string, where: string, all = false): string => {
    const bad = amounts(text, all).filter((x) => !ok(x.n));
    if (!bad.length) return text;
    blocked.add(where);
    return all && CLEAN.test(text) ? "" : blankOut(text, bad);
  };
  const rows = doc.rows.map((r) => {
    let value = r.value;
    if (/naročnik|narocnik|investitor|vlagatelj|lastnik/i.test(r.label) && OWN.test(value)) {
      warnings.push(`»${value}« je projektant in ne more biti ${r.label.toLowerCase()} – polje je prazno, vpišite pravega naročnika.`);
      value = "";
    }
    if (/parcel/i.test(r.label) && value) {
      const p = normalizeParcel(value);
      if (p !== value) warnings.push(p ? `Parcelna številka popravljena v številčni zapis: ${p}.` : `»${value}« ni parcelna številka – polje je prazno.`);
      value = p ?? "";
    }
    return { ...r, label: scrub(r.label, "oznaka vrstice"), value: scrub(value, `»${r.label}«`, isPriceRow(r.label)) };
  });
  const out: DocModel = {
    ...doc, rows,
    title: scrub(doc.title, "naslov"),
    number: doc.number ? scrub(doc.number, "številka dokumenta") : doc.number,
    paragraphs: doc.paragraphs.map((p) => scrub(p, "besedilo")),
    items: items?.map((i) => ({ ...i, text: scrub(i.text, "opis postavke") })),
  };
  if (items?.some((i) => i.price == null) && !warnings.some((w) => w.includes("Cena")))
    warnings.push("Nekatere postavke nimajo cene – AI cen ne ugiba. Vpišite jih v urejevalniku desno.");
  if (items?.some((i) => i.price == null))
    warnings.push("Seštevek (skupaj brez DDV, DDV, skupaj z DDV) ni izpisan, dokler nimajo vse postavke cene.");
  if (blocked.size) warnings.push(`Cene niso bile podane v ukazu ali priloženem ceniku, zato sem jih odstranil (${[...blocked].join(", ")}). Cene vpišite ročno.`);
  return out;
}

// ---------- Nova Excel tabela ----------
/** Celice v cenovnih stolpcih in celice z €/EUR: nedovoljen znesek se izprazni. Količine v drugih stolpcih ostanejo. */
export function guardSheet(sheet: SheetModel, allowed: Set<number>, warnings: string[]): SheetModel {
  type Row = SheetModel["rows"][number];
  const headers = sheet.columns.map((c) => c.header);
  const width = Math.max(0, headers.length, ...sheet.rows.map((r) => r.length));
  const priceCols = new Set<number>();
  for (let c = 0; c < width; c++) if (sheet.columns[c]?.type === "eur" || isPriceHeader(headers, c)) priceCols.add(c);
  const isQuantityCol = (c: number) => QUANTITY.test(norm(headers[c] ?? ""));
  const isTotalRow = (row: Row) => row.some((v) => typeof v === "string" && v.length < 60 && isTotalField(v));
  // brez cenovnih stolpcev: vrstica z oznako »Cena DGD«, »Honorar« …
  const isPriceRow = (row: Row) => !priceCols.size && row.some((v) => typeof v === "string" && v.length < 60 && isPriceField(v));
  const cell = (v: string | number, all: boolean): Num[] =>
    typeof v === "number" ? (all ? [{ raw: String(v), start: 0, end: 0, n: v, currency: false, excluded: false }] : [])
      : amounts(v, all || /€|(?<![a-z])eur(?![a-z])/.test(norm(v)));
  const blank = (v: unknown) => v == null || v === "";

  const blocked = new Set<string>();
  const accepted = new Map<number, number>(); // stolpec → vsota dovoljenih cen (v centih)
  const incomplete = new Set<number>();
  const rows = sheet.rows.map((r) => [...r]);
  for (const totals of [false, true]) for (const row of rows) {
    if (isTotalRow(row) !== totals) continue;
    const priceRow = isPriceRow(row);
    // znesek = dovoljena cena × količina iz iste vrstice
    const unit: number[] = [], qty: number[] = [];
    row.forEach((v, c) => {
      if (v == null || v === "") return;
      if (priceCols.has(c)) unit.push(...cell(v, true).map((x) => x.n).filter((n) => allowed.has(cents(n))));
      else if (isQuantityCol(c)) { const n = parseNumber(v); if (n != null) qty.push(n); }
    });
    const bases = unit.flatMap((u) => [cents(u), ...qty.map((q) => cents(u * q))]);
    if (totals) for (const [c, s] of accepted) if (!incomplete.has(c)) bases.push(s);
    row.forEach((v, c) => {
      const price = priceCols.has(c);
      if (v == null || v === "") { if (price && !totals && row.some((x) => !blank(x))) incomplete.add(c); return; }
      const nums = cell(v, price || (priceRow && !isQuantityCol(c)));
      const bad = nums.filter((x) => !allowed.has(cents(x.n)) && !bases.some((b) => fromBase(cents(x.n), b)));
      if (bad.length) {
        row[c] = typeof v === "string" && !price && !CLEAN.test(v) ? blankOut(v, bad) : null;
        blocked.add(`»${headers[c] || "stolpec " + (c + 1)}«`);
        if (!totals) incomplete.add(c);
      } else if (price && !totals) accepted.set(c, (accepted.get(c) ?? 0) + nums.reduce((s, x) => s + cents(x.n), 0));
    });
  }
  const clean = (text: string): string => {
    const bad = amounts(text, false).filter((x) => x.currency && !allowed.has(cents(x.n)));
    if (bad.length) blocked.add("glava tabele");
    return bad.length ? blankOut(text, bad) : text;
  };
  const out = { ...sheet, name: clean(sheet.name), columns: sheet.columns.map((c) => ({ ...c, header: clean(c.header) })), rows };
  if (blocked.size) warnings.push(`Cene v tabeli niso bile podane v ukazu ali priloženem ceniku, zato so celice prazne (${[...blocked].join(", ")}). Cene vpišite ročno.`);
  return out;
}

// ---------- Dopolnjevanje obstoječih Word predlog (update_existing_docx) ----------
/** Ali polje predloge stoji na mestu cene? Upošteva ime polja in okolico vseh pojavitev v predlogi. */
function templateField(find: string, templateText: string): { price: boolean; total: boolean } {
  let price = isPriceField(find), total = isTotalField(find);
  if (price) return { price, total };
  // splošna praznina (____, ....., [   ], XXX) nima imena, zato odloča cela vrstica; pri imenovanih poljih samo neposredna okolica
  const generic = !/[\p{L}\p{N}]/u.test(find.replace(/x{2,}/gi, "").replace(/^\W*0+(?:[.,]0+)?\W*$/, ""));
  const lines = templateText.split("\n");
  for (let i = 0; find && i < lines.length; i++) {
    const line = lines[i];
    for (let at = line.indexOf(find); at >= 0; at = line.indexOf(find, at + find.length)) {
      const before = norm(line.slice(0, at)), after = norm(line.slice(at + find.length));
      let hit = /^\s*\|?\s*(?:€|eur(?![a-z])|evr)/.test(after) || /(?:€|(?<![a-z])eur)\s*\|?\s*$/.test(before);
      let label = line;
      if (!hit && generic) hit = isPriceField(line);
      if (!hit) { const l = /([^|.:=]*)[:=|]\s*$/.exec(line.slice(0, at)); if (l && isPriceField(l[1])) { hit = true; label = l[1]; } }
      if (!hit && line.includes("|")) {
        let top = i;
        while (top > 0 && lines[top - 1].includes("|")) top--;
        // prva vrstica je glava samo, če v njej ni polj za vnos
        if (top < i && !/[[{<«\d]|__/.test(lines[top])) {
          const head = lines[top].split("|"), lead = head[0].trim() ? 0 : 1;
          hit = isPriceHeader(head.slice(lead), line.slice(0, at).split("|").length - 1 - lead);
        }
      }
      if (hit) { price = true; if (isTotalField(label)) total = true; }
    }
  }
  return { price, total };
}

/**
 * Deterministično varovalo (ne glede na AI): v Word predlogo se zapiše samo cena, ki jo je uporabnik podal
 * v ukazu ali priloženem ceniku (allowed). Seštevki/DDV so dovoljeni, če izhajajo iz že dovoljenih cen.
 * Neveljavna cena → polje ostane prazno + opozorilo. Dovoljen čist znesek se zapiše v slovenski obliki (2.400,00 €).
 */
export function guardDocxPrices(reps: Replacement[], inserts: DocxInsert[], allowed: Set<number>, warnings: string[], templateText = ""):
  { replacements: Replacement[]; inserts: DocxInsert[] } {
  const accepted: number[] = [];
  const bases = new Set<number>(); // neposredno podani seštevki (npr. SKUPAJ brez DDV) – iz njih sme slediti DDV
  const derived = (c: number) => fromBase(c, accepted.reduce((a, b) => a + cents(b), 0)) || [...bases].some((b) => fromBase(c, b));
  const ok = (n: number, total: boolean) => allowed.has(cents(n)) || (total && derived(cents(n)));
  const blocked = new Set<string>();

  const info = reps.map((r) => templateField(r.find, templateText));
  // število, ki je že v predlogi na istem mestu, ni novo
  const newAmounts = (r: Replacement, price: boolean): Num[] => {
    const old = new Set(scan(r.find).map((x) => x.raw));
    return amounts(String(r.replace ?? ""), price).filter((x) => !old.has(x.raw));
  };
  // najprej posamezne cene, nato seštevki brez DDV, nazadnje DDV in skupaj z DDV
  const rank = (i: number) => { if (!info[i].total) return 0; const s = norm(reps[i].find); return /brez ddv/.test(s) || !/ddv/.test(s) ? 1 : 2; };
  const order = reps.map((_, i) => i).sort((a, b) => rank(a) - rank(b));
  const replacements = [...reps];
  for (const i of order) {
    const r = reps[i], { price, total } = info[i];
    const nums = newAmounts(r, price);
    if (!nums.length) continue;
    const bad = nums.filter((x) => !ok(x.n, total));
    if (bad.length) {
      const wholeField = price && !/\s\S+\s/.test(r.find.trim());
      replacements[i] = { find: r.find, replace: wholeField || CLEAN.test(r.replace) ? "" : blankOut(r.replace, bad) };
      blocked.add(`»${r.find}«`);
      continue;
    }
    if (!total) accepted.push(...nums.map((x) => x.n));
    else for (const x of nums) if (allowed.has(cents(x.n))) bases.add(cents(x.n));
    // čist znesek (npr. "2400" ali "2.400 EUR") → slovenski zapis; € dodamo, če ga predloga ob polju še nima
    if (price && nums.length === 1 && /^\s*(?:€|EUR)?\s*[\d.,]+\s*(?:€|EUR)?\s*$/i.test(r.replace)) {
      const at = templateText.indexOf(r.find);
      const hasSymbol = at >= 0 && (/^\s*(?:€|EUR\b)/i.test(templateText.slice(at + r.find.length, at + r.find.length + 8)) ||
        /(?:€|\bEUR)\s*$/i.test(templateText.slice(Math.max(0, at - 8), at)));
      replacements[i] = { find: r.find, replace: formatEurSl(nums[0].n) + (hasSymbol ? "" : " €") };
    }
  }

  // Seštevek (SKUPAJ/DDV) samo, ko imajo VSE postavke ceno – sicer bi delni znesek izgledal kot končna cena ponudbe.
  // Postavke = cenovna polja predloge (npr. [CENA_DGD], [CENA_PZI]) in cenovne zamenjave, ki niso seštevki.
  const hasAmount = (s: string) => amounts(String(s ?? ""), true).length > 0;
  const placeholders: string[] = templateText.match(/\[[^\]\n]{1,60}\]|\{\{[^}\n]{1,60}\}\}|<<[^>\n]{1,60}>>|«[^»\n]{1,60}»/g) ?? [];
  const key = (f: string) => f.replace(/[[\]{}<>«»\s]/g, "").toLowerCase();
  const items = new Map<string, string>();
  for (const f of placeholders) if (isPriceField(f) && !isTotalField(f) && !items.has(key(f))) items.set(key(f), f);
  reps.forEach((r, i) => { if (info[i].price && !info[i].total && !items.has(key(r.find))) items.set(key(r.find), r.find); });
  const missing = [...items].filter(([k]) => !replacements.some((x) => key(x.find) === k && hasAmount(x.replace))).map(([, f]) => f);
  const totalFields = new Set<string>();
  if (missing.length) {
    reps.forEach((r, i) => {
      if (!info[i].total) return;
      totalFields.add(`»${r.find}«`);
      if (newAmounts(r, info[i].price).length) replacements[i] = { find: r.find, replace: "" };
    });
    for (const p of placeholders) if (isTotalField(p) && isPriceField(p)) totalFields.add(`»${p}«`);
  }
  let partial = missing.length > 0;

  // vstavljeni odstavki in tabele: zneski ob €/EUR, v cenovnih stavkih ter celice v stolpcih s cenami
  const scrub = (text: string, all: boolean, total: boolean, where: string): string => {
    const nums = amounts(text, all);
    const bad = nums.filter((x) => !ok(x.n, total) || (total && partial));
    if (!bad.length) { if (!total) accepted.push(...nums.map((x) => x.n)); return text; }
    (total && partial ? totalFields : blocked).add(where);
    return all ? "" : blankOut(text, bad);
  };
  const outInserts = inserts.map((ins) => {
    let table = ins.table;
    if (table?.length) {
      const head = table[0];
      const hasHead = !head.some((h) => /^\s*[\d€]/.test(h));
      const priceCols = new Set(hasHead ? head.map((_, c) => (isPriceHeader(head, c) ? c : -1)).filter((c) => c >= 0) : []);
      const rows = table.map((row) => [...row]);
      const isTotalRow = (row: string[]) => isTotalField(row.join(" "));
      // tabela brez cenovne glave: vrstica »Cena | 5000« ali »DGD | 5000«
      const isPriceRow = (row: string[]) => !priceCols.size && (isPriceField(row[0] ?? "") || (row.length === 2 && SERVICE_LABEL.test(norm(row[0] ?? ""))));
      for (const pass of [false, true]) {
        // po postavkah: ali ima vsaka postavka ceno? (če ne, seštevne vrstice ostanejo prazne)
        if (pass && rows.slice(1).some((row) => !isTotalRow(row) && [...priceCols].some((c) => !hasAmount(row[c])))) partial = true;
        rows.forEach((row, ri) => {
          if (isTotalRow(row) !== pass) return;
          const header = ri === 0 && hasHead, priceRow = isPriceRow(row);
          row.forEach((cell, c) => {
            row[c] = scrub(String(cell ?? ""), !header && (priceCols.has(c) || (c > 0 && priceRow)), pass, `tabela (${(hasHead && head[c]) || "stolpec " + (c + 1)})`);
          });
        });
      }
      table = rows;
    }
    const paragraphs = ins.paragraphs?.map((p) => scrub(p, false, isTotalField(p), isTotalField(p) ? "seštevek v besedilu" : "vstavljeno besedilo")) ?? ins.paragraphs;
    return { ...ins, paragraphs, table };
  });

  if (blocked.size) warnings.push(`Cene niso bile podane v ukazu ali priloženem ceniku, zato jih nisem vpisal (${[...blocked].join(", ")}) – polja so prazna. Cene vpišite ročno.`);
  if (partial && totalFields.size) warnings.push(`Seštevek (${[...totalFields].join(", ")}) je prazen, ker nimajo vse postavke cene${missing.length ? ` (manjka: ${missing.map((f) => `»${f}«`).join(", ")})` : ""}. Ko vpišete vse cene, dopolnite še seštevek.`);
  return { replacements, inserts: outInserts };
}
