// Dinamično branje strukture Excel predloge (popis del in kalkulacija) in vpis postavk ob 100 % ohranitvi formul in oblikovanja
import ExcelJS from "exceljs";
import { ParseError, loadOoxmlZip } from "../assistant/file-parser.ts";
import { isPriceField } from "../assistant/price-guard.ts";

export type ExcelColumnInfo = {
  col: number;
  letter: string;
  header: string;
};

export type ExcelColumnMap = {
  seqCol: number | null;
  descCol: number;
  unitCol: number | null;
  qtyCol: number | null;
  unitPriceCol: number | null;
  unitCostCol: number | null;
  notesCol: number | null;
  formulaCols: ExcelColumnInfo[];
  extraCols: ExcelColumnInfo[];
  headers: ExcelColumnInfo[];
  maxCol: number;
};

export type ExcelChapterInfo = {
  index: number;
  code: string;
  title: string;
  headerRow: number;
  dataStartRow: number;
  dataEndRow: number;
  emptyItemRows: number[];
  subtotalRow: number | null;
  hasHeaderSum: boolean;
  insertAfterRow: number;
  existingItemCount: number;
};

export type ExcelTemplateStructure = {
  sheetName: string;
  headerRow: number;
  dataStartRow: number;
  grandTotalRow: number | null;
  grandTotalLabel: string | null;
  columns: ExcelColumnMap;
  chapters: ExcelChapterInfo[];
  formulaCellCount: number;
  hasPriceGuardColumns: boolean;
  warnings: string[];
};

export type CadBoqItem = {
  zap?: string | null;
  poglavje: string;
  opis: string;
  enota: string;
  kolicina: number | null;
  vir?: string;
  opomba?: string | null;
  polja?: { stolpec: string; vrednost: string }[];
};

export type CadUnmatchedItem = {
  opis: string;
  enota: string;
  kolicina: number | null;
  vir?: string;
  opomba?: string | null;
};

export function colToLetter(col: number): string {
  let n = col;
  let out = "";
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out || "A";
}

export function letterToCol(letters: string): number {
  let col = 0;
  for (const ch of letters.toUpperCase()) {
    col = col * 26 + (ch.charCodeAt(0) - 64);
  }
  return col;
}

const normHeader = (s: string): string =>
  s
    .normalize("NFC")
    .toLowerCase()
    .replace(/[čć]/g, "c")
    .replace(/š/g, "s")
    .replace(/ž/g, "z")
    .replace(/đ/g, "d")
    .replace(/[\r\n\t]+/g, " ")
    .replace(/\s+/g, " ")
    .trim();

/** Zaščita pred Excel formula injection (=, +, -, @, tab, CR na začetku besedila). */
export function sanitizeExcelCellText(value: string): string {
  const cleaned = String(value ?? "").replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, "").trim();
  if (!cleaned) return "";
  if (/^[=+\-@\t\r]/.test(cleaned)) return "'" + cleaned;
  return cleaned;
}

function cellDisplayText(v: ExcelJS.CellValue): string {
  if (v == null) return "";
  if (v instanceof Date) return v.toISOString().slice(0, 10);
  if (typeof v === "object") {
    const o = v as unknown as Record<string, unknown>;
    if (Array.isArray(o.richText)) return (o.richText as { text: string }[]).map((r) => r.text).join("");
    if ("result" in o) return cellDisplayText(o.result as ExcelJS.CellValue);
    if ("text" in o) return String(o.text);
    if ("error" in o) return String(o.error);
    return "";
  }
  return String(v);
}

function cellFormulaOf(cell: ExcelJS.Cell): string | null {
  try {
    const f = cell.formula;
    return typeof f === "string" && f.trim() ? f : null;
  } catch {
    const v = cell.value as unknown as { formula?: string } | null;
    return v && typeof v === "object" && typeof v.formula === "string" && v.formula.trim() ? v.formula : null;
  }
}

function hasNonWhiteFill(cell: ExcelJS.Cell): boolean {
  const fill = cell.fill as ExcelJS.FillPattern | undefined;
  if (!fill || fill.type !== "pattern" || fill.pattern === "none") return false;
  const argb = fill.fgColor?.argb?.toUpperCase();
  if (argb && (argb === "FFFFFFFF" || argb === "00FFFFFF" || argb === "00000000")) return false;
  return Boolean(fill.fgColor?.argb || fill.fgColor?.theme != null);
}

function hasSumFormula(ws: ExcelJS.Worksheet, row: number, cols: number[]): boolean {
  for (const c of cols) {
    const f = cellFormulaOf(ws.getCell(row, c));
    if (f && /\b(SUM|SUBTOTAL|VSOTA)\s*\(/i.test(f)) return true;
  }
  return false;
}

function pickWorksheet(wb: ExcelJS.Workbook): ExcelJS.Worksheet {
  if (!wb.worksheets.length) throw new ParseError("Excel datoteka nima nobenega delovnega lista.", 400);
  let best = wb.worksheets[0];
  let bestScore = -1;
  for (const ws of wb.worksheets) {
    if (/^nerazvr/i.test(normHeader(ws.name))) continue;
    let score = 0;
    const scanRows = Math.min(ws.rowCount || 0, 40);
    for (let r = 1; r <= scanRows; r++) {
      const row = ws.getRow(r);
      row.eachCell({ includeEmpty: false }, (cell) => {
        const t = normHeader(cellDisplayText(cell.value));
        if (/(opis|postavk|naziv|vrsta del)/.test(t)) score += 6;
        if (/^(em|e\.m\.|enota|me)$/.test(t) || /enota mere/.test(t)) score += 5;
        if (/(kolicin|kol\b|qty)/.test(t)) score += 5;
        if (/(cena|strosek|marza|dodatek|dobicek|skupaj)/.test(t)) score += 3;
      });
    }
    const maxCheck = Math.min(ws.rowCount || 0, 200);
    for (let r = 1; r <= maxCheck; r++) {
      ws.getRow(r).eachCell({ includeEmpty: false }, (cell) => {
        if (cellFormulaOf(cell)) score += 1;
      });
    }
    if (/popis|kalkul|predizmer|rekapitul|ponudb/i.test(normHeader(ws.name))) score += 8;
    if (score > bestScore) {
      bestScore = score;
      best = ws;
    }
  }
  return best;
}

function detectHeaderRow(ws: ExcelJS.Worksheet): { headerRow: number; maxCol: number; headers: Map<number, string> } {
  const limit = Math.min(ws.rowCount || 1, 35);
  let bestRow = 1;
  let bestScore = -1;
  let maxCol = Math.max(ws.columnCount || 1, 1);

  for (let r = 1; r <= limit; r++) {
    const row = ws.getRow(r);
    let score = 0;
    let nonEmpty = 0;
    let styledTexts = 0;
    row.eachCell({ includeEmpty: false }, (cell, colNumber) => {
      maxCol = Math.max(maxCol, colNumber);
      const t = normHeader(cellDisplayText(cell.value));
      if (!t || t.length > 60) return;
      nonEmpty++;
      if (/(zap|poz|sifra|r\.?\s?st)/.test(t)) score += 3;
      if (/(opis|postavk|naziv|vrsta del|dela|element|predmet|artikel)/.test(t)) score += 5;
      if (/^(em|e\.m\.|enota|me)$/.test(t) || /enota/.test(t)) score += 5;
      if (/(kolicin|kol\.?$|qty)/.test(t)) score += 5;
      if (/(cena|strosek|marza|dodatek|dobicek|vrednost|skupaj)/.test(t)) score += 4;
      if (cell.font?.bold || hasNonWhiteFill(cell)) {
        score += 1;
        if (!/^\d+(?:[.,]\d+)?$/.test(t)) styledTexts++;
      }
    });
    if (r <= 20 && styledTexts >= 2 && nonEmpty >= 2) score += 2;
    if (nonEmpty >= 2 && score > bestScore) {
      bestScore = score;
      bestRow = r;
    }
  }

  // Združi morebitno podglavo (npr. dvovrstična glava tabele), če vrstica pod glavo vsebuje nadaljevanje oznak
  const headers = new Map<number, string>();
  const row1 = ws.getRow(bestRow);
  const row2 = bestRow + 1 <= (ws.rowCount || 0) ? ws.getRow(bestRow + 1) : null;
  let row2IsSubheader = false;
  if (row2) {
    let textHits = 0;
    let hasUnitsOrQty = false;
    row2.eachCell({ includeEmpty: false }, (cell) => {
      const t = normHeader(cellDisplayText(cell.value));
      if (t) textHits++;
      if (/^(em|eur|%|kos|m2)$/.test(t) || /(skupaj|na enoto|for\.?\s*kol|v %)/.test(t)) hasUnitsOrQty = true;
    });
    const row2HasFormula = Array.from({ length: maxCol }, (_, i) => i + 1).some((c) => !!cellFormulaOf(ws.getCell(bestRow + 1, c)));
    if (hasUnitsOrQty && !row2HasFormula && textHits >= 2) row2IsSubheader = true;
  }

  const effectiveHeaderRow = row2IsSubheader ? bestRow + 1 : bestRow;
  for (let c = 1; c <= maxCol; c++) {
    const h1 = cellDisplayText(row1.getCell(c).value).replace(/\s+/g, " ").trim();
    const h2 = row2IsSubheader && row2 ? cellDisplayText(row2.getCell(c).value).replace(/\s+/g, " ").trim() : "";
    const combined = h1 && h2 && h1 !== h2 ? `${h1} ${h2}` : (h1 || h2);
    if (combined) headers.set(c, combined);
  }
  return { headerRow: effectiveHeaderRow, maxCol, headers };
}

function classifyColumns(ws: ExcelJS.Worksheet, headerRow: number, maxCol: number, headerMap: Map<number, string>): ExcelColumnMap {
  let seqCol: number | null = null;
  let descCol: number | null = null;
  let unitCol: number | null = null;
  let qtyCol: number | null = null;
  let unitPriceCol: number | null = null;
  let unitCostCol: number | null = null;
  let notesCol: number | null = null;

  // Zaznaj stolpce, ki imajo pod glavo formule
  const formulaColSet = new Set<number>();
  let formulaCount = 0;
  const scanTo = Math.min(ws.rowCount || headerRow, 1500);
  for (let r = headerRow + 1; r <= scanTo; r++) {
    for (let c = 1; c <= maxCol; c++) {
      if (cellFormulaOf(ws.getCell(r, c))) {
        formulaColSet.add(c);
        formulaCount++;
      }
    }
  }
  void formulaCount;

  const headers: ExcelColumnInfo[] = [];
  for (let c = 1; c <= maxCol; c++) {
    const raw = headerMap.get(c) ?? "";
    const h = normHeader(raw);
    headers.push({ col: c, letter: colToLetter(c), header: raw || colToLetter(c) });
    if (!h) continue;

    const isFormulaCol = formulaColSet.has(c) || /(skupaj|marz|dodatek|dobicek|vrednost.*%|delez|znesek)/.test(h);

    if (seqCol == null && /^(zap\.?\s*st\.?|r\.?\s*st\.?|st\.?|poz\.?|sifra|zaporedna|#)$/.test(h)) {
      seqCol = c;
    } else if (descCol == null && /(opis|postavk|naziv|vrsta del|predmet|popis del|element|artikel)/.test(h)) {
      descCol = c;
    } else if (unitCol == null && (/^(em|e\.?\s*m\.?|me|enota|mera)$/.test(h) || /enota mere/.test(h))) {
      unitCol = c;
    } else if (qtyCol == null && /(kolicin|kol\.?$|qty|izmer)/.test(h) && !/for\.?\s*kol/.test(h) && !/dodatek/.test(h)) {
      qtyCol = c;
    } else if (unitPriceCol == null && !isFormulaCol && /(cena.*(?:em|enot|kos|m)|enotna cena|prodajna cena|^cena(?:\s*v\s*eur)?$)/.test(h)) {
      unitPriceCol = c;
    } else if (unitCostCol == null && !isFormulaCol && /(strosek.*(?:em|enot)|lastna cena|nabavna cena|^strosek(?:\s*v\s*eur)?$)/.test(h)) {
      unitCostCol = c;
    } else if (notesCol == null && /(opomb|komentar|razlog|vir)/.test(h)) {
      notesCol = c;
    }

    if (/(cena.*skupaj|strosek.*skupaj|marz|dodatek|dobicek|vrednost.*%|delez)/.test(h)) {
      formulaColSet.add(c);
    }
  }

  // Rezervno iskanje stolpca opisa, če glava nima standardnega imena
  if (descCol == null) {
    let bestCol = 1;
    let bestLen = -1;
    for (let c = 1; c <= maxCol; c++) {
      if (c === seqCol || c === unitCol || c === qtyCol || c === unitPriceCol || c === unitCostCol) continue;
      let totalLen = 0;
      for (let r = headerRow + 1; r <= Math.min(ws.rowCount || headerRow, headerRow + 80); r++) {
        const val = ws.getCell(r, c).value;
        if (typeof val === "string") totalLen += val.trim().length;
      }
      if (totalLen > bestLen) {
        bestLen = totalLen;
        bestCol = c;
      }
    }
    descCol = bestCol;
  }

  // Ne dovolimo, da bi formule prepisale opis, EM ali količino
  formulaColSet.delete(descCol);
  if (seqCol != null) formulaColSet.delete(seqCol);
  if (unitCol != null) formulaColSet.delete(unitCol);
  if (qtyCol != null) formulaColSet.delete(qtyCol);

  const formulaCols = [...formulaColSet]
    .sort((a, b) => a - b)
    .map((c) => ({ col: c, letter: colToLetter(c), header: headerMap.get(c) ?? colToLetter(c) }));

  const assignedCols = new Set<number>([
    descCol,
    ...[seqCol, unitCol, qtyCol, unitPriceCol, unitCostCol, notesCol].filter((x): x is number => x != null),
    ...formulaColSet,
  ]);
  const extraCols: ExcelColumnInfo[] = [];
  for (let c = 1; c <= maxCol; c++) {
    if (assignedCols.has(c)) continue;
    const raw = (headerMap.get(c) ?? "").trim();
    if (!raw || isPriceField(raw)) continue;
    extraCols.push({ col: c, letter: colToLetter(c), header: raw });
  }

  return {
    seqCol,
    descCol,
    unitCol,
    qtyCol,
    unitPriceCol,
    unitCostCol,
    notesCol,
    formulaCols,
    extraCols,
    headers,
    maxCol,
  };
}

function isGrandTotalText(text: string): boolean {
  const t = normHeader(text);
  if (!t) return false;
  if (/skupaj\s*(neto|brez\s*ddv|za\s*ponudbo|vse|rekapitulacija)/.test(t)) return true;
  if (/^(skupaj|total)\s*:?\s*$/.test(t)) return true;
  if (/skupaj.*eur/.test(t)) return true;
  return false;
}

function isChapterSubtotalText(text: string): boolean {
  const t = normHeader(text);
  if (!t) return false;
  if (/^(vmesni\s+sestevek|sestevek|skupaj\b)/.test(t) && !isGrandTotalText(text)) return true;
  return false;
}

function extractChapterCodeAndTitle(seqText: string, descText: string, fallbackIndex: number): { code: string; title: string } {
  const cleanDesc = descText.replace(/\s+/g, " ").trim();
  const cleanSeq = seqText.replace(/\s+/g, " ").trim();
  if (cleanSeq) return { code: cleanSeq.replace(/\.$/, ""), title: cleanDesc };
  const m = /^([IVXLCDM]+|\d+|[A-Z])[.)]\s+(.+)$/i.exec(cleanDesc);
  if (m) return { code: m[1], title: cleanDesc };
  return { code: String(fallbackIndex + 1), title: cleanDesc };
}

/** Dinamično prebere strukturo naložene Excel predloge (stolpce, poglavja, formule in skupni seštevek). */
export async function inspectExcelTemplate(buf: Buffer): Promise<ExcelTemplateStructure> {
  if (!buf.length) throw new ParseError("Excel predloga je prazna.", 400);
  await loadOoxmlZip(buf, "Excel");
  const wb = new ExcelJS.Workbook();
  try {
    await wb.xlsx.load(buf as unknown as ArrayBuffer);
  } catch {
    throw new ParseError("Datoteka ni veljavna Excel (.xlsx) predloga.", 400);
  }

  const ws = pickWorksheet(wb);
  const { headerRow, maxCol, headers } = detectHeaderRow(ws);
  const columns = classifyColumns(ws, headerRow, maxCol, headers);
  const rowCount = ws.rowCount || headerRow;
  const warnings: string[] = [];

  let formulaCellCount = 0;
  for (let r = 1; r <= rowCount; r++) {
    for (let c = 1; c <= maxCol; c++) {
      if (cellFormulaOf(ws.getCell(r, c))) formulaCellCount++;
    }
  }

  // Poišči končni seštevek od spodaj navzgor (npr. SKUPAJ NETO BREZ DDV:)
  let grandTotalRow: number | null = null;
  let grandTotalLabel: string | null = null;
  for (let r = rowCount; r > headerRow; r--) {
    const desc = cellDisplayText(ws.getCell(r, columns.descCol).value).trim();
    const firstCol = cellDisplayText(ws.getCell(r, 1).value).trim();
    const label = desc || firstCol;
    if (isGrandTotalText(label)) {
      grandTotalRow = r;
      grandTotalLabel = label;
      break;
    }
  }
  if (grandTotalRow == null) {
    // Rezervno iskanje kakršne koli celice "SKUPAJ" s SUM formulo na dnu
    for (let r = rowCount; r > headerRow; r--) {
      let label = "";
      for (let c = 1; c <= Math.min(maxCol, columns.descCol + 1); c++) {
        const t = cellDisplayText(ws.getCell(r, c).value).trim();
        if (/skupaj|total/i.test(t) && !/z\s*ddv/i.test(normHeader(t))) {
          label = t;
          break;
        }
      }
      if (label && hasSumFormula(ws, r, columns.formulaCols.map((f) => f.col))) {
        grandTotalRow = r;
        grandTotalLabel = label;
        break;
      }
    }
  }

  const scanEnd = grandTotalRow ? grandTotalRow - 1 : rowCount;
  const formulaColNums = columns.formulaCols.map((f) => f.col);
  const rawChapters: { code: string; title: string; headerRow: number; hasHeaderSum: boolean }[] = [];
  const subtotalRows: number[] = [];

  for (let r = headerRow + 1; r <= scanEnd; r++) {
    const descCell = ws.getCell(r, columns.descCol);
    const desc = cellDisplayText(descCell.value).replace(/\s+/g, " ").trim();
    const seq = columns.seqCol ? cellDisplayText(ws.getCell(r, columns.seqCol).value).trim() : "";
    const unit = columns.unitCol ? cellDisplayText(ws.getCell(r, columns.unitCol).value).trim() : "";
    const qty = columns.qtyCol ? cellDisplayText(ws.getCell(r, columns.qtyCol).value).trim() : "";
    const unitPrice = columns.unitPriceCol ? cellDisplayText(ws.getCell(r, columns.unitPriceCol).value).trim() : "";

    if (isChapterSubtotalText(desc)) {
      subtotalRows.push(r);
      continue;
    }
    if (!desc && hasSumFormula(ws, r, formulaColNums)) {
      subtotalRows.push(r);
      continue;
    }

    if (!desc || desc.length < 2 || desc.length > 160) continue;
    if (isGrandTotalText(desc)) continue;
    // Če ima vrstica EM ali količino ali ceno na enoto, je navadna postavka, ne naslov poglavja
    if (unit || qty || unitPrice) continue;

    const letters = desc.replace(/[^A-ZČŠŽa-zčšž]/g, "");
    const isUpper = letters.length >= 4 && desc === desc.toUpperCase();
    const isBold = descCell.font?.bold === true;
    const isFilled = hasNonWhiteFill(descCell);
    const seqLooksLikeChapter = !!seq && /^(?:[IVXLCDM]+|\d+|[A-Z])\.?$/i.test(seq) && !/^\d+\.\d+/.test(seq);
    const rowHasSum = hasSumFormula(ws, r, formulaColNums);

    if (isBold || isFilled || isUpper || seqLooksLikeChapter || rowHasSum) {
      const { code, title } = extractChapterCodeAndTitle(seq, desc, rawChapters.length);
      rawChapters.push({ code, title, headerRow: r, hasHeaderSum: rowHasSum });
    }
  }

  const chapters: ExcelChapterInfo[] = [];
  if (rawChapters.length) {
    for (let idx = 0; idx < rawChapters.length; idx++) {
      const cur = rawChapters[idx];
      const nextHeader = rawChapters[idx + 1]?.headerRow ?? (grandTotalRow ?? rowCount + 1);
      const sub = subtotalRows.find((sr) => sr > cur.headerRow && sr < nextHeader) ?? null;
      const dataStartRow = cur.headerRow + 1;
      const dataEndRow = (sub ?? nextHeader) - 1;
      const emptyItemRows: number[] = [];
      let existingItemCount = 0;

      for (let r = dataStartRow; r <= dataEndRow; r++) {
        const d = cellDisplayText(ws.getCell(r, columns.descCol).value).trim();
        const u = columns.unitCol ? cellDisplayText(ws.getCell(r, columns.unitCol).value).trim() : "";
        const q = columns.qtyCol ? cellDisplayText(ws.getCell(r, columns.qtyCol).value).trim() : "";
        const p = columns.unitPriceCol ? cellDisplayText(ws.getCell(r, columns.unitPriceCol).value).trim() : "";
        if (!d && !u && !q && !p) emptyItemRows.push(r);
        else existingItemCount++;
      }

      chapters.push({
        index: idx,
        code: cur.code,
        title: cur.title,
        headerRow: cur.headerRow,
        dataStartRow,
        dataEndRow,
        emptyItemRows,
        subtotalRow: sub,
        hasHeaderSum: cur.hasHeaderSum,
        insertAfterRow: dataEndRow >= dataStartRow ? dataEndRow : cur.headerRow,
        existingItemCount,
      });
    }
  } else {
    warnings.push("V Excel predlogi ni bilo najdenih izrazitih poglavij – uporabljeno je splošno poglavje.");
    const dataStartRow = headerRow + 1;
    const dataEndRow = Math.max(dataStartRow - 1, (grandTotalRow ?? rowCount + 1) - 1);
    const emptyItemRows: number[] = [];
    let existingItemCount = 0;
    for (let r = dataStartRow; r <= dataEndRow; r++) {
      const d = cellDisplayText(ws.getCell(r, columns.descCol).value).trim();
      if (!d) emptyItemRows.push(r);
      else existingItemCount++;
    }
    chapters.push({
      index: 0,
      code: "1",
      title: "Splošne postavke",
      headerRow,
      dataStartRow,
      dataEndRow,
      emptyItemRows,
      subtotalRow: null,
      hasHeaderSum: false,
      insertAfterRow: dataEndRow >= dataStartRow ? dataEndRow : headerRow,
      existingItemCount,
    });
  }

  if (columns.unitCol == null) warnings.push("Stolpec za enoto mere (EM) ni bil samodejno prepoznan.");
  if (columns.qtyCol == null) warnings.push("Stolpec za količino ni bil samodejno prepoznan.");

  return {
    sheetName: ws.name,
    headerRow,
    dataStartRow: headerRow + 1,
    grandTotalRow,
    grandTotalLabel,
    columns,
    chapters,
    formulaCellCount,
    hasPriceGuardColumns: columns.unitPriceCol != null || columns.unitCostCol != null || columns.formulaCols.length > 0,
    warnings,
  };
}

// ---------- Prepisovanje formul in sklicev ob vstavljanju vrstic ----------
const REF_TOKEN_RE =
  /(?:'([^']+)'!|([A-Za-z0-9_.\u0080-\uFFFF]+)!)?(\$?[A-Z]{1,3})(\$?)(\d+)(?::(\$?[A-Z]{1,3})(\$?)(\d+))?(?![A-Z0-9_(])/g;

export type FormulaShiftOptions = {
  formulaOldRow: number;
  mapRow: (oldRow: number) => number;
  insertedAt: (oldRow: number) => number;
  targetSheetName: string;
  isSameSheet: boolean;
  zeroRowChapterStarts?: Map<number, number>; // oldHeaderRow + 1 → count vstavljenih vrstic, ko ima poglavje 0 vrstic
};

/** Prepiše sklice na vrstice in območja (npr. SUM(F3:F5), $H$42) v Excel formuli ob vstavljanju vrstic, pri tem pa preskoči besedilne nize "...". */
export function rewriteFormulaForRowShifts(formula: string, opts: FormulaShiftOptions): string {
  if (!formula) return formula;
  let out = "";
  let i = 0;

  const transformSegment = (seg: string): string =>
    seg.replace(REF_TOKEN_RE, (full, qSheet: string | undefined, uSheet: string | undefined, c1: string, abs1: string, r1s: string, c2?: string, abs2?: string, r2s?: string) => {
      const refSheet = qSheet ?? uSheet;
      if (refSheet) {
        if (refSheet.toLowerCase() !== opts.targetSheetName.toLowerCase()) return full;
      } else if (!opts.isSameSheet) {
        return full;
      }

      const prefix = qSheet ? `'${qSheet}'!` : uSheet ? `${uSheet}!` : "";
      const r1 = Number(r1s);
      if (!Number.isInteger(r1) || r1 <= 0) return full;

      if (c2 == null || r2s == null) {
        return `${prefix}${c1}${abs1}${opts.mapRow(r1)}`;
      }

      const r2 = Number(r2s);
      if (!Number.isInteger(r2) || r2 <= 0) return full;

      const lo = Math.min(r1, r2);
      const hi = Math.max(r1, r2);
      let newLo = opts.mapRow(lo);
      const expand = !opts.isSameSheet || opts.formulaOldRow <= lo || opts.formulaOldRow > hi ? opts.insertedAt(hi) : 0;
      let newHi = opts.mapRow(hi) + expand;

      // Posebni primer: formula na glavi 0-vrstičnega poglavja kaže na prvo vrstico naslednjega poglavja
      const zeroCount = opts.zeroRowChapterStarts?.get(lo);
      if (zeroCount && opts.isSameSheet && opts.formulaOldRow === lo - 1) {
        newLo = opts.mapRow(opts.formulaOldRow) + 1;
        if (hi === lo) newHi = newLo + zeroCount - 1;
      }

      return r1 <= r2
        ? `${prefix}${c1}${abs1}${newLo}:${c2}${abs2}${newHi}`
        : `${prefix}${c1}${abs1}${newHi}:${c2}${abs2}${newLo}`;
    });

  while (i < formula.length) {
    const q = formula.indexOf('"', i);
    if (q < 0) {
      out += transformSegment(formula.slice(i));
      break;
    }
    if (q > i) out += transformSegment(formula.slice(i, q));
    // Preberi celoten niz "..." z upoštevanjem "" pobega
    let end = q + 1;
    while (end < formula.length) {
      if (formula[end] === '"') {
        if (formula[end + 1] === '"') { end += 2; continue; }
        end++;
        break;
      }
      end++;
    }
    out += formula.slice(q, end);
    i = end;
  }
  return out;
}

/** Premakne samo relativne vrstične sklice v lokalni formuli (absolutni $vrstica in tuji listi ostanejo nedotaknjeni). */
export function translateRowFormula(formula: string, deltaRow: number): string {
  if (!formula || deltaRow === 0) return formula;
  let out = "";
  let i = 0;

  const shiftSeg = (seg: string): string =>
    seg.replace(REF_TOKEN_RE, (full, qSheet: string | undefined, uSheet: string | undefined, c1: string, abs1: string, r1s: string, c2?: string, abs2?: string, r2s?: string) => {
      if (qSheet || uSheet) return full; // sklici na druge liste ostanejo fiksni
      const r1 = Number(r1s);
      const nr1 = abs1 === "$" ? r1 : Math.max(1, r1 + deltaRow);
      if (c2 == null || r2s == null) return `${c1}${abs1}${nr1}`;
      const r2 = Number(r2s);
      const nr2 = abs2 === "$" ? r2 : Math.max(1, r2 + deltaRow);
      return `${c1}${abs1}${nr1}:${c2}${abs2}${nr2}`;
    });

  while (i < formula.length) {
    const q = formula.indexOf('"', i);
    if (q < 0) { out += shiftSeg(formula.slice(i)); break; }
    if (q > i) out += shiftSeg(formula.slice(i, q));
    let end = q + 1;
    while (end < formula.length) {
      if (formula[end] === '"') {
        if (formula[end + 1] === '"') { end += 2; continue; }
        end++;
        break;
      }
      end++;
    }
    out += formula.slice(q, end);
    i = end;
  }
  return out;
}

type MergeRect = { top: number; left: number; bottom: number; right: number };

function parseMergeRef(ref: string): MergeRect | null {
  const m = /^([A-Z]{1,3})(\d+):([A-Z]{1,3})(\d+)$/i.exec(ref.trim());
  if (!m) return null;
  const c1 = letterToCol(m[1]), r1 = Number(m[2]), c2 = letterToCol(m[3]), r2 = Number(m[4]);
  return { top: Math.min(r1, r2), left: Math.min(c1, c2), bottom: Math.max(r1, r2), right: Math.max(c1, c2) };
}

function cloneStyle(style: Partial<ExcelJS.Style> | undefined): Partial<ExcelJS.Style> {
  if (!style) return {};
  try { return structuredClone(style); }
  catch { return JSON.parse(JSON.stringify(style)) as Partial<ExcelJS.Style>; }
}

const normChapterKey = (s: string): string =>
  normHeader(s).replace(/^[ivxlcdm]+\.\s*|^\d+\.\s*|^[a-z]\.\s*/i, "").replace(/[:.\-–]+$/g, "").trim();

export function findMatchingChapter(chapters: ExcelChapterInfo[], poglavje: string): ExcelChapterInfo | null {
  const raw = poglavje.trim();
  if (!raw) return null;
  const exact = chapters.find((c) => c.title === raw);
  if (exact) return exact;
  const low = normHeader(raw);
  const ci = chapters.find((c) => normHeader(c.title) === low);
  if (ci) return ci;
  const stripped = normChapterKey(raw);
  return chapters.find((c) => normChapterKey(c.title) === stripped) ?? null;
}

type RowProto = {
  protoNewRow: number;
  height: number | undefined;
  styles: Map<number, Partial<ExcelJS.Style>>;
  formulas: Map<number, string>;
  hMerges: { left: number; right: number }[];
};

function isRowLevelFormula(f: string): boolean {
  return !/^\s*(?:SUM|SUBTOTAL|VSOTA)\s*\(/i.test(f);
}

/**
 * Izpolni naloženo Excel predlogo z novimi postavkami pod ustreznimi poglavji:
 * ohrani 100 % formul, posodobi sklice v vrstičnih formulah in območjih SUM(...),
 * kopira oblikovanje celic ter doda morebitne nerazvrščene postavke na poseben list.
 */
export async function populateExcelTemplate(
  buf: Buffer,
  structure: ExcelTemplateStructure,
  items: CadBoqItem[],
  unmatched: CadUnmatchedItem[] = [],
): Promise<Buffer> {
  await loadOoxmlZip(buf, "Excel");
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(buf as unknown as ArrayBuffer);
  const ws = wb.getWorksheet(structure.sheetName) ?? wb.worksheets[0];
  if (!ws) throw new ParseError("Delovni list v Excel predlogi ne obstaja.", 400);

  // 1. Razdruži vse deljene formule (sharedFormula → samostojne formule) na vseh listih
  wb.eachSheet((sheet) => {
    const rMax = sheet.rowCount || 0;
    const cMax = sheet.columnCount || 0;
    for (let r = 1; r <= rMax; r++) {
      const row = sheet.getRow(r);
      for (let c = 1; c <= cMax; c++) {
        const cell = row.getCell(c);
        const f = cellFormulaOf(cell);
        if (f) cell.value = { formula: f };
      }
    }
  });

  // 2. Zabeleži in začasno odspoji združene celice na ciljnem listu
  const rawMerges = [...((ws.model as unknown as { merges?: string[] }).merges ?? [])];
  const merges: MergeRect[] = rawMerges.map(parseMergeRef).filter((x): x is MergeRect => x !== null);
  for (const m of merges) {
    try { ws.unMergeCells(m.top, m.left, m.bottom, m.right); } catch { /* že odspojeno */ }
  }

  // 3. Razvrsti postavke po poglavjih
  const grouped = new Map<number, CadBoqItem[]>();
  for (const ch of structure.chapters) grouped.set(ch.index, []);
  const extraUnmatched: CadUnmatchedItem[] = [...unmatched];

  for (const it of items) {
    const ch = findMatchingChapter(structure.chapters, it.poglavje);
    if (ch) grouped.get(ch.index)!.push(it);
    else {
      extraUnmatched.push({
        opis: it.opis,
        enota: it.enota,
        kolicina: it.kolicina,
        vir: it.vir,
        opomba: it.opomba || (it.poglavje ? `Neujemajoče poglavje: ${it.poglavje}` : "Brez ustreznega poglavja"),
      });
    }
  }

  // 4. Načrt vstavljanja vrstic
  type Insertion = { afterOldRow: number; count: number; chapterIndex: number };
  const insertions: Insertion[] = [];
  const zeroRowChapterStarts = new Map<number, number>();
  for (const ch of structure.chapters) {
    const chItems = grouped.get(ch.index) ?? [];
    const needInsert = Math.max(0, chItems.length - ch.emptyItemRows.length);
    if (needInsert > 0) {
      insertions.push({ afterOldRow: ch.insertAfterRow, count: needInsert, chapterIndex: ch.index });
      if (ch.dataEndRow < ch.dataStartRow) {
        zeroRowChapterStarts.set(ch.headerRow + 1, needInsert);
      }
    }
  }

  const mapRow = (oldRow: number): number => {
    let shift = 0;
    for (const ins of insertions) {
      if (oldRow > ins.afterOldRow) shift += ins.count;
    }
    return oldRow + shift;
  };
  const insertedAt = (oldRow: number): number => {
    let total = 0;
    for (const ins of insertions) {
      if (ins.afterOldRow === oldRow) total += ins.count;
    }
    return total;
  };

  // 5. Zajem prototipa vrstice za vsako poglavje PRED premikanjem in prepisom formul
  const maxCol = Math.max(structure.columns.maxCol, ws.columnCount || 1);
  const formulaColNums = structure.columns.formulaCols.map((f) => f.col);
  const findProtoRowForChapter = (ch: ExcelChapterInfo): number => {
    for (let r = ch.dataStartRow; r <= ch.dataEndRow; r++) {
      if (formulaColNums.some((c) => { const f = cellFormulaOf(ws.getCell(r, c)); return !!f && isRowLevelFormula(f); })) return r;
    }
    if (ch.dataEndRow >= ch.dataStartRow) return ch.dataStartRow;
    for (const other of structure.chapters) {
      for (let r = other.dataStartRow; r <= other.dataEndRow; r++) {
        if (formulaColNums.some((c) => { const f = cellFormulaOf(ws.getCell(r, c)); return !!f && isRowLevelFormula(f); })) return r;
      }
    }
    for (let r = structure.headerRow + 1; r <= (structure.grandTotalRow ?? ws.rowCount); r++) {
      if (formulaColNums.some((c) => { const f = cellFormulaOf(ws.getCell(r, c)); return !!f && isRowLevelFormula(f); })) return r;
    }
    return Math.min(structure.headerRow + 1, ws.rowCount || 1);
  };

  const chapterHeaderRows = new Set(structure.chapters.map((c) => c.headerRow));
  const chapterProtos = new Map<number, RowProto>();
  for (const ch of structure.chapters) {
    const pOld = findProtoRowForChapter(ch);
    const isChapterHdr = chapterHeaderRows.has(pOld);
    const row = ws.getRow(pOld);
    const styles = new Map<number, Partial<ExcelJS.Style>>();
    const formulas = new Map<number, string>();
    for (let c = 1; c <= maxCol; c++) {
      const cell = row.getCell(c);
      const st = cloneStyle(cell.style);
      if (isChapterHdr) {
        if (st.font) st.font = { ...st.font, bold: false };
        st.fill = { type: "pattern", pattern: "none" };
      }
      styles.set(c, st);
      const f = cellFormulaOf(cell);
      if (f && isRowLevelFormula(f)) {
        formulas.set(
          c,
          rewriteFormulaForRowShifts(f, {
            formulaOldRow: pOld,
            mapRow,
            insertedAt,
            targetSheetName: ws.name,
            isSameSheet: true,
            zeroRowChapterStarts,
          }),
        );
      }
    }
    const hMerges = merges.filter((m) => m.top === pOld && m.bottom === pOld).map((m) => ({ left: m.left, right: m.right }));
    chapterProtos.set(ch.index, { protoNewRow: mapRow(pOld), height: row.height, styles, formulas, hMerges });
  }

  // 6. Posodobi VSE obstoječe formule na vseh listih glede na premike vrstic
  wb.eachSheet((sheet) => {
    const isSame = sheet.name === ws.name;
    const rMax = sheet.rowCount || 0;
    const cMax = sheet.columnCount || 0;
    for (let r = 1; r <= rMax; r++) {
      for (let c = 1; c <= cMax; c++) {
        const cell = sheet.getCell(r, c);
        const f = cellFormulaOf(cell);
        if (!f) continue;
        cell.value = {
          formula: rewriteFormulaForRowShifts(f, {
            formulaOldRow: r,
            mapRow,
            insertedAt,
            targetSheetName: ws.name,
            isSameSheet: isSame,
            zeroRowChapterStarts,
          }),
        };
      }
    }
  });

  // 7. Vstavi nove vrstice od spodaj navzgor (da zgornji indeksi ostanejo veljavni)
  for (const ins of [...insertions].sort((a, b) => b.afterOldRow - a.afterOldRow)) {
    const blanks = Array.from({ length: ins.count }, () => []);
    ws.spliceRows(ins.afterOldRow + 1, 0, ...blanks);
  }

  // 8. Ponovno uporabi prazne vrstice + zapolni novo vstavljene vrstice s slogi, formulami in podatki
  const cols = structure.columns;
  const createdMerges: MergeRect[] = [];

  for (const ch of structure.chapters) {
    const chItems = grouped.get(ch.index) ?? [];
    if (!chItems.length) continue;

    const proto = chapterProtos.get(ch.index)!;
    const reusedRows = ch.emptyItemRows.slice(0, chItems.length).map((oldR) => mapRow(oldR));
    const newStartRow = mapRow(ch.insertAfterRow) + 1;
    const insertedCount = Math.max(0, chItems.length - reusedRows.length);
    const targetRows: { row: number; isNew: boolean }[] = [
      ...reusedRows.map((r) => ({ row: r, isNew: false })),
      ...Array.from({ length: insertedCount }, (_, k) => ({ row: newStartRow + k, isNew: true })),
    ];

    const startSeq = ch.existingItemCount;
    for (let idx = 0; idx < chItems.length; idx++) {
      const it = chItems[idx];
      const { row: targetRow, isNew } = targetRows[idx];
      const row = ws.getRow(targetRow);

      if (isNew) {
        if (proto.height) row.height = proto.height;
        for (let c = 1; c <= maxCol; c++) {
          const st = proto.styles.get(c);
          if (st) row.getCell(c).style = cloneStyle(st);
        }
        for (const [c, f] of proto.formulas) {
          row.getCell(c).value = { formula: translateRowFormula(f, targetRow - proto.protoNewRow) };
        }
        for (const hm of proto.hMerges) {
          createdMerges.push({ top: targetRow, left: hm.left, bottom: targetRow, right: hm.right });
        }
      } else {
        // Na ponovno uporabljeni prazni vrstici ohranimo njene formule; dodamo le manjkajoče vrstične formule iz prototipa
        for (const [c, f] of proto.formulas) {
          if (!cellFormulaOf(row.getCell(c))) {
            row.getCell(c).value = { formula: translateRowFormula(f, targetRow - proto.protoNewRow) };
          }
        }
      }

      if (cols.seqCol != null) {
        const customZap = typeof it.zap === "string" ? it.zap.trim() : "";
        const seqVal = customZap || (ch.code ? `${ch.code}.${startSeq + idx + 1}` : String(startSeq + idx + 1));
        row.getCell(cols.seqCol).value = sanitizeExcelCellText(seqVal);
      }

      row.getCell(cols.descCol).value = sanitizeExcelCellText(it.opis);

      if (cols.unitCol != null) {
        row.getCell(cols.unitCol).value = sanitizeExcelCellText(it.enota || "kos");
      }

      if (cols.qtyCol != null) {
        const q = it.kolicina != null && Number.isFinite(it.kolicina) && it.kolicina > 0 ? Math.round(it.kolicina * 100) / 100 : null;
        row.getCell(cols.qtyCol).value = q;
      }

      const noteText = [it.opomba, it.vir ? `Vir: ${it.vir}` : ""].filter(Boolean).join(" · ");
      if (noteText) {
        const safeNote = sanitizeExcelCellText(noteText);
        if (cols.notesCol != null) {
          row.getCell(cols.notesCol).value = safeNote;
        } else {
          const noteTarget = cols.qtyCol ?? cols.descCol;
          row.getCell(noteTarget).note = safeNote;
        }
      }

      if (it.polja?.length && cols.extraCols.length) {
        for (const p of it.polja) {
          const val = sanitizeExcelCellText(p.vrednost);
          if (!val) continue;
          const targetKey = normHeader(p.stolpec);
          const col = cols.extraCols.find((ec) => ec.header === p.stolpec || normHeader(ec.header) === targetKey);
          if (col) row.getCell(col.col).value = val;
        }
      }
    }
  }

  // 9. Ponovno združi prestavljene originalne združitve in združitve novih vrstic
  for (const m of merges) {
    const top = mapRow(m.top);
    const bottom = mapRow(m.bottom);
    try { ws.mergeCells(top, m.left, bottom, m.right); } catch { /* prezri prekrivanje */ }
  }
  for (const m of createdMerges) {
    try { ws.mergeCells(m.top, m.left, m.bottom, m.right); } catch { /* prezri prekrivanje */ }
  }

  // Posodobi autoFilter, če obstaja
  if (ws.autoFilter && typeof ws.autoFilter === "object" && "from" in ws.autoFilter && "to" in ws.autoFilter) {
    const af = ws.autoFilter as { from: { row: number; column: number } | string; to: { row: number; column: number } | string };
    if (typeof af.from === "object" && typeof af.to === "object") {
      ws.autoFilter = {
        from: { row: mapRow(af.from.row), column: af.from.column },
        to: { row: mapRow(af.to.row) + insertedAt(af.to.row), column: af.to.column },
      };
    }
  }

  // Excel ob odprtju ponovno izračuna vse formule
  wb.calcProperties.fullCalcOnLoad = true;

  // 10. Poseben list »Nerazvrščeno«, če obstajajo elementi za ročni pregled
  if (extraUnmatched.length > 0) {
    const existingExtra = wb.getWorksheet("Nerazvrščeno");
    if (existingExtra) wb.removeWorksheet(existingExtra.id);
    const uws = wb.addWorksheet("Nerazvrščeno", { views: [{ state: "frozen", ySplit: 1 }] });
    uws.addRow(["Zap. št.", "Opis elementa", "EM", "Količina", "Vir / Sloj", "Opomba"]);
    const header = uws.getRow(1);
    header.font = { bold: true, color: { argb: "FFFFFFFF" } };
    header.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF0F766E" } };
    header.alignment = { vertical: "middle" };

    extraUnmatched.forEach((u, idx) => {
      const q = u.kolicina != null && Number.isFinite(u.kolicina) && u.kolicina > 0 ? Math.round(u.kolicina * 100) / 100 : null;
      uws.addRow([
        idx + 1,
        sanitizeExcelCellText(u.opis),
        sanitizeExcelCellText(u.enota || "kos"),
        q,
        sanitizeExcelCellText(u.vir || ""),
        sanitizeExcelCellText(u.opomba || "Ni ustreznega poglavja v predlogi – potreben ročni pregled."),
      ]);
    });
    uws.getColumn(1).width = 10;
    uws.getColumn(2).width = 52;
    uws.getColumn(3).width = 10;
    uws.getColumn(4).width = 14;
    uws.getColumn(4).numFmt = "#,##0.##";
    uws.getColumn(5).width = 24;
    uws.getColumn(6).width = 44;
  }

  return Buffer.from(await wb.xlsx.writeBuffer());
}

// ---------- Ustvarjanje popolnoma nove Excel datoteke (brez obstoječe predloge) ----------
export type FreshExcelKind = "general" | "boq";

const FRESH_GENERAL_CATEGORIES: { code: string; title: string }[] = [
  { code: "1", title: "Splošni podatki" },
  { code: "2", title: "Dokumenti in dopisi" },
  { code: "3", title: "Tehnični podatki in mere" },
  { code: "4", title: "Postavke in količine" },
  { code: "5", title: "Roki in obveznosti" },
  { code: "6", title: "Ostalo" },
];

const FRESH_BOQ_CHAPTERS: { code: string; title: string }[] = [
  { code: "1", title: "Pripravljalna dela" },
  { code: "2", title: "Zemeljska dela in izkopi" },
  { code: "3", title: "Betonska in armiranobetonska dela" },
  { code: "4", title: "Zidarska dela" },
  { code: "5", title: "Tesarska, krovska in kleparska dela" },
  { code: "6", title: "Fasadna in izolacijska dela" },
  { code: "7", title: "Stavbno pohištvo" },
  { code: "8", title: "Tlaki, estrihi in obloge" },
  { code: "9", title: "Suhomontažna in slikopleskarska dela" },
  { code: "10", title: "Strojne inštalacije" },
  { code: "11", title: "Elektro inštalacije" },
  { code: "12", title: "Ostalo" },
];

export function buildDefaultFreshStructure(kind: FreshExcelKind, dynamicChapters: string[] = []): ExcelTemplateStructure {
  const baseList = kind === "general" ? FRESH_GENERAL_CATEGORIES : FRESH_BOQ_CHAPTERS;
  const seen = new Set(baseList.map((c) => normHeader(c.title)));
  const combined = [...baseList];
  for (const extra of dynamicChapters) {
    const clean = String(extra || "").replace(/\s+/g, " ").trim();
    if (!clean) continue;
    const key = normHeader(clean);
    if (seen.has(key)) continue;
    seen.add(key);
    combined.push({ code: String(combined.length + 1), title: clean });
  }

  const chapters: ExcelChapterInfo[] = combined.map((c, index) => ({
    index,
    code: c.code,
    title: c.title,
    headerRow: index + 2,
    dataStartRow: index + 3,
    dataEndRow: index + 2,
    emptyItemRows: [],
    subtotalRow: null,
    hasHeaderSum: false,
    insertAfterRow: index + 2,
    existingItemCount: 0,
  }));

  if (kind === "general") {
    return {
      sheetName: "Pregled",
      headerRow: 1,
      dataStartRow: 2,
      grandTotalRow: null,
      grandTotalLabel: "SKUPAJ:",
      columns: {
        seqCol: 1,
        descCol: 3,
        unitCol: 4,
        qtyCol: 5,
        unitPriceCol: 6,
        unitCostCol: null,
        notesCol: 9,
        formulaCols: [{ col: 7, letter: "G", header: "Skupaj (€)" }],
        extraCols: [{ col: 8, letter: "H", header: "Vir" }],
        headers: [
          { col: 1, letter: "A", header: "Zap. št." },
          { col: 2, letter: "B", header: "Kategorija / Poglavje" },
          { col: 3, letter: "C", header: "Opis postavke / dokumenta" },
          { col: 4, letter: "D", header: "EM" },
          { col: 5, letter: "E", header: "Količina" },
          { col: 6, letter: "F", header: "Cena brez DDV (€)" },
          { col: 7, letter: "G", header: "Skupaj (€)" },
          { col: 8, letter: "H", header: "Vir" },
          { col: 9, letter: "I", header: "Opomba" },
        ],
        maxCol: 9,
      },
      chapters,
      formulaCellCount: 0,
      hasPriceGuardColumns: true,
      warnings: [],
    };
  }

  return {
    sheetName: "Popis del",
    headerRow: 1,
    dataStartRow: 2,
    grandTotalRow: null,
    grandTotalLabel: "SKUPAJ NETO BREZ DDV:",
    columns: {
      seqCol: 1,
      descCol: 2,
      unitCol: 3,
      qtyCol: 4,
      unitPriceCol: 5,
      unitCostCol: null,
      notesCol: 7,
      formulaCols: [{ col: 6, letter: "F", header: "Skupaj (€)" }],
      extraCols: [],
      headers: [
        { col: 1, letter: "A", header: "Zap. št." },
        { col: 2, letter: "B", header: "Opis postavke" },
        { col: 3, letter: "C", header: "EM" },
        { col: 4, letter: "D", header: "Količina" },
        { col: 5, letter: "E", header: "Cena brez DDV (€)" },
        { col: 6, letter: "F", header: "Skupaj (€)" },
        { col: 7, letter: "G", header: "Vir / Opomba" },
      ],
      maxCol: 7,
    },
    chapters,
    formulaCellCount: 0,
    hasPriceGuardColumns: true,
    warnings: [],
  };
}

/** Ustvari popolnoma novo, oblikovano Excel datoteko (.xlsx) z zamrznjeno glavo, samodejnim filtrom in formulami SUM. */
export async function createFreshExcelWorkbook(opts: {
  kind: FreshExcelKind;
  title?: string;
  items: CadBoqItem[];
  unmatched?: CadUnmatchedItem[];
}): Promise<Buffer> {
  const wb = new ExcelJS.Workbook();
  wb.creator = "INPRO GROUP d.o.o.";
  wb.created = new Date();
  wb.calcProperties.fullCalcOnLoad = true;

  const sheetName = opts.kind === "general" ? "Pregled" : "Popis del";
  const ws = wb.addWorksheet(sheetName, { views: [{ state: "frozen", ySplit: 1 }] });
  const headerFill: ExcelJS.Fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF0F766E" } };
  const headerFont: Partial<ExcelJS.Font> = { bold: true, color: { argb: "FFFFFFFF" }, size: 11 };
  const thinBorder: Partial<ExcelJS.Borders> = {
    top: { style: "thin", color: { argb: "FFE2E8F0" } },
    bottom: { style: "thin", color: { argb: "FFE2E8F0" } },
    left: { style: "thin", color: { argb: "FFE2E8F0" } },
    right: { style: "thin", color: { argb: "FFE2E8F0" } },
  };
  const totalFill: ExcelJS.Fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFF1F5F9" } };
  const chapterFill: ExcelJS.Fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFCCFBF1" } };

  const numOrNull = (n: number | null | undefined): number | null =>
    n != null && Number.isFinite(n) && n > 0 ? Math.round(n * 100) / 100 : null;

  if (opts.kind === "general") {
    ws.addRow(["Zap. št.", "Kategorija / Poglavje", "Opis postavke / dokumenta", "EM", "Količina", "Cena brez DDV (€)", "Skupaj (€)", "Vir", "Opomba"]);
    const hdr = ws.getRow(1);
    hdr.height = 26;
    hdr.font = headerFont;
    hdr.fill = headerFill;
    hdr.alignment = { vertical: "middle", wrapText: true };

    ws.getColumn(1).width = 11;
    ws.getColumn(2).width = 26;
    ws.getColumn(3).width = 50;
    ws.getColumn(4).width = 10;
    ws.getColumn(5).width = 14;
    ws.getColumn(5).numFmt = "#,##0.##";
    ws.getColumn(6).width = 18;
    ws.getColumn(6).numFmt = '#,##0.00 "€"';
    ws.getColumn(7).width = 18;
    ws.getColumn(7).numFmt = '#,##0.00 "€"';
    ws.getColumn(8).width = 24;
    ws.getColumn(9).width = 36;

    let hasAnyQty = false;
    opts.items.forEach((it, idx) => {
      const rIdx = idx + 2;
      const q = numOrNull(it.kolicina);
      if (q != null) hasAnyQty = true;
      const zap = typeof it.zap === "string" && it.zap.trim() ? it.zap.trim() : String(idx + 1);
      const row = ws.addRow([
        sanitizeExcelCellText(zap),
        sanitizeExcelCellText(it.poglavje || "Ostalo"),
        sanitizeExcelCellText(it.opis),
        sanitizeExcelCellText(it.enota || "kos"),
        q,
        null,
        { formula: `IF(AND(ISNUMBER(E${rIdx}),ISNUMBER(F${rIdx})),E${rIdx}*F${rIdx},"")` },
        sanitizeExcelCellText(it.vir || ""),
        sanitizeExcelCellText(it.opomba || ""),
      ]);
      row.alignment = { vertical: "top", wrapText: true };
      row.getCell(1).alignment = { vertical: "top", horizontal: "center" };
      row.getCell(4).alignment = { vertical: "top", horizontal: "center" };
      row.getCell(5).alignment = { vertical: "top", horizontal: "right" };
      row.getCell(6).alignment = { vertical: "top", horizontal: "right" };
      row.getCell(7).alignment = { vertical: "top", horizontal: "right" };
      for (let c = 1; c <= 9; c++) row.getCell(c).border = thinBorder;
    });

    const lastDataRow = Math.max(1, ws.rowCount);
    ws.autoFilter = { from: { row: 1, column: 1 }, to: { row: lastDataRow, column: 9 } };

    if (opts.items.length > 0) {
      const sumRow = ws.addRow([
        "",
        "",
        "SKUPAJ:",
        "",
        hasAnyQty ? { formula: `SUM(E2:E${lastDataRow})` } : null,
        null,
        { formula: `SUM(G2:G${lastDataRow})` },
        "",
        "",
      ]);
      sumRow.height = 24;
      for (let c = 1; c <= 9; c++) {
        const cell = sumRow.getCell(c);
        cell.font = { bold: true };
        cell.fill = totalFill;
        cell.border = {
          top: { style: "thin", color: { argb: "FF0F766E" } },
          bottom: { style: "double", color: { argb: "FF0F766E" } },
        };
      }
      sumRow.getCell(5).alignment = { vertical: "middle", horizontal: "right" };
      sumRow.getCell(7).alignment = { vertical: "middle", horizontal: "right" };
    }
  } else {
    ws.addRow(["Zap. št.", "Opis postavke", "EM", "Količina", "Cena brez DDV (€)", "Skupaj (€)", "Vir / Opomba"]);
    const hdr = ws.getRow(1);
    hdr.height = 26;
    hdr.font = headerFont;
    hdr.fill = headerFill;
    hdr.alignment = { vertical: "middle", wrapText: true };

    ws.getColumn(1).width = 11;
    ws.getColumn(2).width = 54;
    ws.getColumn(3).width = 10;
    ws.getColumn(4).width = 14;
    ws.getColumn(4).numFmt = "#,##0.##";
    ws.getColumn(5).width = 18;
    ws.getColumn(5).numFmt = '#,##0.00 "€"';
    ws.getColumn(6).width = 18;
    ws.getColumn(6).numFmt = '#,##0.00 "€"';
    ws.getColumn(7).width = 38;

    const structure = buildDefaultFreshStructure("boq", opts.items.map((i) => i.poglavje));
    const grouped = new Map<string, { code: string; title: string; items: CadBoqItem[] }>();
    for (const ch of structure.chapters) {
      grouped.set(normHeader(ch.title), { code: ch.code, title: ch.title, items: [] });
    }
    for (const it of opts.items) {
      const hit = findMatchingChapter(structure.chapters, it.poglavje);
      const title = hit?.title || it.poglavje?.trim() || "Ostalo";
      const key = normHeader(title);
      if (!grouped.has(key)) grouped.set(key, { code: String(grouped.size + 1), title, items: [] });
      grouped.get(key)!.items.push(it);
    }

    const subtotalRows: number[] = [];
    for (const ch of grouped.values()) {
      if (!ch.items.length) continue;
      const chRow = ws.addRow([sanitizeExcelCellText(ch.code), sanitizeExcelCellText(ch.title), "", "", "", "", ""]);
      chRow.height = 22;
      for (let c = 1; c <= 7; c++) {
        chRow.getCell(c).font = { bold: true, color: { argb: "FF0F172A" } };
        chRow.getCell(c).fill = chapterFill;
        chRow.getCell(c).border = thinBorder;
      }

      const startRow = ws.rowCount + 1;
      let chHasQty = false;
      ch.items.forEach((it, idx) => {
        const rIdx = ws.rowCount + 1;
        const q = numOrNull(it.kolicina);
        if (q != null) chHasQty = true;
        const zap = typeof it.zap === "string" && it.zap.trim() ? it.zap.trim() : `${ch.code}.${idx + 1}`;
        const noteText = [it.opomba, it.vir ? `Vir: ${it.vir}` : ""].filter(Boolean).join(" · ");
        const row = ws.addRow([
          sanitizeExcelCellText(zap),
          sanitizeExcelCellText(it.opis),
          sanitizeExcelCellText(it.enota || "kos"),
          q,
          null,
          { formula: `IF(AND(ISNUMBER(D${rIdx}),ISNUMBER(E${rIdx})),D${rIdx}*E${rIdx},"")` },
          sanitizeExcelCellText(noteText),
        ]);
        row.alignment = { vertical: "top", wrapText: true };
        row.getCell(1).alignment = { vertical: "top", horizontal: "center" };
        row.getCell(3).alignment = { vertical: "top", horizontal: "center" };
        row.getCell(4).alignment = { vertical: "top", horizontal: "right" };
        row.getCell(5).alignment = { vertical: "top", horizontal: "right" };
        row.getCell(6).alignment = { vertical: "top", horizontal: "right" };
        for (let c = 1; c <= 7; c++) row.getCell(c).border = thinBorder;
      });
      const endRow = ws.rowCount;
      const subRow = ws.addRow([
        "",
        sanitizeExcelCellText(`Vmesni seštevek – ${ch.title}`),
        "",
        chHasQty ? { formula: `SUM(D${startRow}:D${endRow})` } : null,
        null,
        { formula: `SUM(F${startRow}:F${endRow})` },
        "",
      ]);
      subRow.height = 22;
      for (let c = 1; c <= 7; c++) {
        subRow.getCell(c).font = { bold: true };
        subRow.getCell(c).fill = totalFill;
        subRow.getCell(c).border = thinBorder;
      }
      subRow.getCell(4).alignment = { vertical: "middle", horizontal: "right" };
      subRow.getCell(6).alignment = { vertical: "middle", horizontal: "right" };
      subtotalRows.push(subRow.number);
    }

    const lastDataRow = Math.max(1, ws.rowCount);
    ws.autoFilter = { from: { row: 1, column: 1 }, to: { row: lastDataRow, column: 7 } };

    if (subtotalRows.length > 0) {
      const grandRow = ws.addRow([
        "",
        "SKUPAJ NETO BREZ DDV:",
        "",
        null,
        null,
        { formula: `SUM(${subtotalRows.map((r) => `F${r}`).join(",")})` },
        "",
      ]);
      grandRow.height = 25;
      for (let c = 1; c <= 7; c++) {
        const cell = grandRow.getCell(c);
        cell.font = { bold: true, size: 11 };
        cell.fill = totalFill;
        cell.border = {
          top: { style: "thin", color: { argb: "FF0F766E" } },
          bottom: { style: "double", color: { argb: "FF0F766E" } },
        };
      }
      grandRow.getCell(6).alignment = { vertical: "middle", horizontal: "right" };
    }
  }

  const unmatched = opts.unmatched ?? [];
  if (unmatched.length > 0) {
    const uws = wb.addWorksheet("Nerazvrščeno", { views: [{ state: "frozen", ySplit: 1 }] });
    uws.addRow(["Zap. št.", "Opis elementa", "EM", "Količina", "Vir / Sloj", "Opomba"]);
    const header = uws.getRow(1);
    header.font = headerFont;
    header.fill = headerFill;
    header.alignment = { vertical: "middle" };
    unmatched.forEach((u, idx) => {
      uws.addRow([
        idx + 1,
        sanitizeExcelCellText(u.opis),
        sanitizeExcelCellText(u.enota || "kos"),
        numOrNull(u.kolicina),
        sanitizeExcelCellText(u.vir || ""),
        sanitizeExcelCellText(u.opomba || "Za ročni pregled."),
      ]);
    });
    uws.getColumn(1).width = 10;
    uws.getColumn(2).width = 52;
    uws.getColumn(3).width = 10;
    uws.getColumn(4).width = 14;
    uws.getColumn(4).numFmt = "#,##0.##";
    uws.getColumn(5).width = 24;
    uws.getColumn(6).width = 44;
  }

  return Buffer.from(await wb.xlsx.writeBuffer());
}
