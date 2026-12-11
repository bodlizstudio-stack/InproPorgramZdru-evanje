// Samodejni testi za CAD → Excel popis del: DXF branje, zavrnitev .dwg, dinamična Excel struktura, ohranitev formul, AI varovala, PDF izvoz in API
import { TEST_DATA_DIR } from "./setup.ts"; // mora biti prvi uvoz
import fs from "node:fs";
import path from "node:path";
import net from "node:net";
import { spawn } from "node:child_process";
import { test } from "node:test";
import assert from "node:assert/strict";
import ExcelJS from "exceljs";
import { extractText, getDocumentProxy } from "unpdf";
import { DWG_UNSUPPORTED_MESSAGE, cleanDxfText, extractDxfText, parseCadFile, parseDxf } from "../src/lib/cad/dxf-parser.ts";
import { ParseError, parseFile } from "../src/lib/assistant/file-parser.ts";
import { renameAndOrganize, withOriginalExtension } from "../src/lib/assistant/tools.ts";
import {
  createFreshExcelWorkbook,
  inspectExcelTemplate,
  populateExcelTemplate,
  rewriteFormulaForRowShifts,
  sanitizeExcelCellText,
  translateRowFormula,
} from "../src/lib/cad/excel-template.ts";
import { analyzeCadToBoq, demoClassifyCad, guardCadResult } from "../src/lib/cad/cad-ai.ts";
import { exportCadBoqPdf } from "../src/lib/cad/cad-pdf.ts";
import { config } from "../server/config.ts";

const nativeFetch = globalThis.fetch.bind(globalThis);

function dxfFromLines(lines: (string | number)[]): string {
  return lines.join("\r\n") + "\r\n";
}

function sampleDxfString(): string {
  return dxfFromLines([
    0, "SECTION", 2, "HEADER",
    9, "$ACADVER", 1, "AC1027",
    9, "$DWGCODEPAGE", 1, "ANSI_1250",
    9, "$INSUNITS", 70, 6, // metri
    0, "ENDSEC",
    0, "SECTION", 2, "TABLES",
    0, "TABLE", 2, "LAYER",
    0, "LAYER", 2, "0",
    0, "LAYER", 2, "TLAKI",
    0, "LAYER", 2, "STAVBNO_POHISTVO",
    0, "LAYER", 2, "MAVCNO_KARTONSKA_DELA",
    0, "ENDTAB",
    0, "ENDSEC",
    0, "SECTION", 2, "BLOCKS",
    0, "BLOCK", 2, "VRATA_NOTRANJA_80",
    0, "ENDBLK",
    0, "ENDSEC",
    0, "SECTION", 2, "ENTITIES",
    // LINE dolžine 10 m na sloju MAVCNO_KARTONSKA_DELA
    0, "LINE", 8, "MAVCNO_KARTONSKA_DELA", 10, 0, 20, 0, 30, 0, 11, 10, 21, 0, 31, 0,
    // Zaprta LWPOLYLINE 5x4 = 20 m² na sloju TLAKI
    0, "LWPOLYLINE", 8, "TLAKI", 90, 4, 70, 1,
    10, 0, 20, 0,
    10, 5, 20, 0,
    10, 5, 20, 4,
    10, 0, 20, 4,
    // HATCH 6x3 = 18 m² na sloju FASADA_TI
    0, "HATCH", 8, "FASADA_TI", 2, "ANSI31", 91, 1, 92, 2, 72, 0, 73, 1, 93, 4,
    10, 0, 20, 0, 10, 6, 20, 0, 10, 6, 20, 3, 10, 0, 20, 3,
    // 2x INSERT bloka z ATTRIB na sloju STAVBNO_POHISTVO
    0, "INSERT", 8, "STAVBNO_POHISTVO", 2, "VRATA_NOTRANJA_80", 66, 1,
    0, "ATTRIB", 8, "STAVBNO_POHISTVO", 1, "Tip V1 - hrast čšž",
    0, "SEQEND",
    0, "INSERT", 8, "STAVBNO_POHISTVO", 2, "VRATA_NOTRANJA_80", 66, 0,
    // TEXT in MTEXT s šumniki in \U+010D ter MTEXT oblikovanjem
    0, "TEXT", 8, "TLAKI", 1, "Keramične ploščice 20 m²",
    0, "MTEXT", 8, "MAVCNO_KARTONSKA_DELA", 3, "{\\fArial|b1;Knauf predelna stena ", 1, "\\U+010D\\U+0161\\U+017E\\Pvi\\U+0161ina 275 cm}",
    // DIMENSION
    0, "DIMENSION", 8, "STAVBNO_POHISTVO", 1, "<> cm", 42, 80,
    0, "ENDSEC",
    0, "EOF",
  ]);
}

// ---------- 1. DXF razčlenjevalnik in zavrnitev .dwg ----------
test("CAD DXF: sloje, bloke, ATTRIB, TEXT/MTEXT s šumniki (UTF-8 in windows-1250), kote, dolžine, površine in šrafure", async () => {
  const utfBuf = Buffer.from(sampleDxfString(), "utf8");
  const r = parseDxf("tloris.dxf", utfBuf);
  assert.equal(r.units.code, 6);
  assert.equal(r.units.lengthToMeters, 1);

  const tlaki = r.layers.find((l) => l.name === "TLAKI");
  assert.ok(tlaki);
  assert.equal(tlaki.closedAreaM2, 20);
  assert.equal(tlaki.lineLengthM, 18);

  const fasada = r.layers.find((l) => l.name === "FASADA_TI");
  assert.ok(fasada);
  assert.equal(fasada.hatchAreaM2, 18);
  assert.deepEqual(fasada.hatchPatterns, ["ANSI31"]);

  const mkd = r.layers.find((l) => l.name === "MAVCNO_KARTONSKA_DELA");
  assert.ok(mkd);
  assert.equal(mkd.lineLengthM, 10);

  const blk = r.blocks.find((b) => b.name === "VRATA_NOTRANJA_80");
  assert.ok(blk);
  assert.equal(blk.count, 2);
  assert.ok(blk.sampleAttributes.some((a) => a.includes("čšž")));

  assert.ok(r.texts.some((t) => t.kind === "MTEXT" && t.text.includes("čšž") && t.text.includes("višina 275 cm")));
  assert.equal(r.dimensions[0]?.values[0], "80 cm");

  // Windows-1250 kodiranje (ročni bajti: č=0xE8, š=0x9A, ž=0x9E, Č=0xC8, Š=0x8A, Ž=0x8E)
  const w1250Head = Buffer.from(dxfFromLines([0, "SECTION", 2, "HEADER", 9, "$INSUNITS", 70, 6, 0, "ENDSEC", 0, "SECTION", 2, "ENTITIES", 0, "TEXT", 8, "ZID", 1]), "ascii");
  const w1250Chars = Buffer.from([0xc8, 0x8a, 0x8e, 0x20, 0xe8, 0x9a, 0x9e]); // ČŠŽ čšž
  const w1250Tail = Buffer.from("\r\n0\r\nENDSEC\r\n0\r\nEOF\r\n", "ascii");
  const r1250 = parseDxf("stari_cad.dxf", Buffer.concat([w1250Head, w1250Chars, w1250Tail]));
  assert.ok(r1250.texts.some((t) => t.text === "ČŠŽ čšž"), `pričakovan windows-1250 zapis, dobil: ${JSON.stringify(r1250.texts)}`);

  assert.equal(cleanDxfText("{\\fCalibri;Prerez %%c 100 \\U+010D\\Pnova vrstica}"), "Prerez Ø 100 č\nnova vrstica");

  // Binarni DXF zavrnjen z jasnim sporočilom
  await assert.rejects(
    () => parseCadFile("bin.dxf", Buffer.from("AutoCAD Binary DXF\r\n\x1a\x00")),
    /binarnem formatu DXF/,
  );

  // Binarni DWG mora biti takoj zavrnjen s statusom 415 in natančnim slovenskim navodilom
  const dwgBuf = Buffer.from("AC1032\x00\x00\x00\x00");
  await assert.rejects(
    () => parseCadFile("nacrt.dwg", dwgBuf),
    (err: unknown) => err instanceof ParseError && err.status === 415 && err.message === DWG_UNSUPPORTED_MESSAGE,
  );
  await assert.rejects(
    () => parseFile("nacrt.dwg", dwgBuf),
    (err: unknown) => err instanceof ParseError && err.status === 415 && err.message === DWG_UNSUPPORTED_MESSAGE,
  );
});

test("CAD DXF: ohranitev izvirne končnice .dxf v ZIP in neposredni extractDxfText", async () => {
  const dxfPayload = sampleDxfString();
  assert.equal(withOriginalExtension("Tloris pritličja.pdf", "risba.DXF"), "Tloris pritličja.dxf");
  const renamed = await renameAndOrganize([
    { sourceName: "risba_A1.dxf", buf: Buffer.from(dxfPayload, "utf8"), newFilename: "2026-12-09 Tloris čšž.pdf", targetFolder: "02 Projektna dokumentacija" },
  ]);
  assert.equal(renamed.entries[0].to, "02 Projektna dokumentacija/2026-12-09 Tloris čšž.dxf");
  const JSZip = (await import("jszip")).default;
  const zip = await JSZip.loadAsync(renamed.zip);
  assert.ok(zip.file("02 Projektna dokumentacija/2026-12-09 Tloris čšž.dxf"));

  const ex = extractDxfText("vzor.dxf", Buffer.from(dxfPayload, "utf8"));
  assert.ok(ex.text.includes("TLAKI"));
});

// ---------- 2 & 3. Dinamična Excel predloga + 100 % ohranitev formul ----------
async function createInproStyleWorkbook(): Promise<Buffer> {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet("Kalkulacija");
  ws.mergeCells("A1:K1");
  ws.getCell("A1").value = "POPIS DEL IN KALKULACIJA – INPRO GROUP";
  ws.getCell("A1").font = { bold: true, size: 14 };

  const headers = [
    "Zap. št.", "Šifra", "Opis postavke", "EM", "Količina",
    "Cena/EM", "CENA V EUR SKUPAJ", "STROŠEK V EUR SKUPAJ",
    "MARŽA V EUR SKUPAJ", "DODATEK V EUR FOR. KOL.", "CELOTNI DOBIČEK V %", "VREDNOST POS. POSTAVKE V %",
  ];
  ws.getRow(3).values = headers;
  ws.getRow(3).font = { bold: true };

  // Poglavje 1: PRIPRAVLJALNA DELA (vrstica 4 glava, vrstica 5 obstoječa postavka, vrstica 6 prazna predloga)
  ws.getCell("A4").value = "1";
  ws.getCell("C4").value = "PRIPRAVLJALNA DELA";
  ws.getCell("C4").font = { bold: true };
  ws.getCell("C4").fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFE2E8F0" } };
  ws.getCell("G4").value = { formula: "SUM(G5:G6)" };
  ws.getCell("H4").value = { formula: "SUM(H5:H6)" };

  // Vrstica 5: obstoječa postavka s formulami in oblikovanjem
  ws.getCell("A5").value = "1.1";
  ws.getCell("C5").value = "Ureditev gradbišča";
  ws.getCell("D5").value = "kpl";
  ws.getCell("E5").value = 1;
  ws.getCell("F5").value = 500;
  ws.getCell("G5").value = { formula: "E5*F5" };
  ws.getCell("H5").value = { formula: "G5*0.8" };
  ws.getCell("I5").value = { formula: "G5-H5" };
  ws.getCell("J5").value = { formula: "I5*0.1" };
  ws.getCell("K5").value = { formula: "IF(G5>0,I5/G5,0)" };
  ws.getCell("L5").value = { formula: "IF($G$11>0,G5/$G$11,0)" };
  ws.getCell("G5").numFmt = "#,##0.00 €";
  ws.getCell("K5").numFmt = "0.00%";
  ws.getCell("L5").numFmt = "0.00%";
  ws.getCell("C5").border = { bottom: { style: "thin" } };

  // Vrstica 6: prazna šablonska vrstica s shared/običajnimi formulami
  ws.getCell("G6").value = { formula: "E6*F6" };
  ws.getCell("H6").value = { formula: "G6*0.8" };
  ws.getCell("I6").value = { formula: "G6-H6" };
  ws.getCell("J6").value = { formula: "I6*0.1" };
  ws.getCell("K6").value = { formula: "IF(G6>0,I6/G6,0)" };
  ws.getCell("L6").value = { formula: "IF($G$11>0,G6/$G$11,0)" };
  ws.getCell("G6").numFmt = "#,##0.00 €";
  ws.getCell("K6").numFmt = "0.00%";
  ws.getCell("L6").numFmt = "0.00%";

  // Poglavje 2: TLAKI (vrstica 7 glava, vrstica 8 obstoječa postavka)
  ws.getCell("A7").value = "2";
  ws.getCell("C7").value = "TLAKI IN KERAMIKA";
  ws.getCell("C7").font = { bold: true };
  ws.getCell("C7").fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFE2E8F0" } };
  ws.getCell("G7").value = { formula: "SUM(G8:G8)" };
  ws.getCell("H7").value = { formula: "SUM(H8:H8)" };

  ws.getCell("A8").value = "2.1";
  ws.getCell("C8").value = "Cementni estrih";
  ws.getCell("D8").value = "m²";
  ws.getCell("E8").value = 10;
  ws.getCell("F8").value = 20;
  ws.getCell("G8").value = { formula: "E8*F8" };
  ws.getCell("H8").value = { formula: "G8*0.8" };
  ws.getCell("I8").value = { formula: "G8-H8" };
  ws.getCell("J8").value = { formula: "I8*0.1" };
  ws.getCell("K8").value = { formula: "IF(G8>0,I8/G8,0)" };
  ws.getCell("L8").value = { formula: "IF($G$11>0,G8/$G$11,0)" };
  ws.getCell("G8").numFmt = "#,##0.00 €";
  ws.getCell("K8").numFmt = "0.00%";
  ws.getCell("L8").numFmt = "0.00%";

  // Poglavje 3: MAVČNO-KARTONSKA DELA (vrstica 9 glava, vrstica 10 postavka)
  ws.getCell("A9").value = "3";
  ws.getCell("C9").value = "MAVČNO-KARTONSKA DELA";
  ws.getCell("C9").font = { bold: true };
  ws.getCell("G9").value = { formula: "SUM(G10:G10)" };

  ws.getCell("A10").value = "3.1";
  ws.getCell("C10").value = "Obstoječa knauf obloga";
  ws.getCell("D10").value = "m²";
  ws.getCell("E10").value = 5;
  ws.getCell("G10").value = { formula: "E10*F10" };
  ws.getCell("L10").value = { formula: "IF($G$11>0,G10/$G$11,0)" };
  ws.getCell("G10").numFmt = "#,##0.00 €";
  ws.getCell("L10").numFmt = "0.00%";

  // Skupni seštevek na vrstici 11
  ws.getCell("C11").value = "SKUPAJ NETO BREZ DDV:";
  ws.getCell("C11").font = { bold: true };
  ws.getCell("G11").value = { formula: "G4+G7+G9" };
  ws.getCell("H11").value = { formula: "SUM(H4:H10)" };

  return Buffer.from(await wb.xlsx.writeBuffer());
}

async function createAlternateLayoutWorkbook(): Promise<Buffer> {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet("Popis");
  ws.getRow(1).values = ["Poz.", "Naziv dela", "Enota", "Količina", "Cena na enoto", "Znesek"];
  ws.getCell("B2").value = "STAVBNO POHIŠTVO";
  ws.getCell("B2").font = { bold: true };
  ws.getCell("A3").value = "1";
  ws.getCell("B3").value = "Vhodna vrata";
  ws.getCell("C3").value = "kos";
  ws.getCell("D3").value = 1;
  ws.getCell("F3").value = { formula: "D3*E3" };
  ws.getCell("B4").value = "SKUPAJ STAVBNO POHIŠTVO";
  ws.getCell("F4").value = { formula: "SUM(F3:F3)" };
  ws.getCell("B5").value = "SKUPAJ BREZ DDV";
  ws.getCell("F5").value = { formula: "SUM(F4:F4)" };
  return Buffer.from(await wb.xlsx.writeBuffer());
}

test("Excel: dinamično prepoznavanje različnih struktur predlog in prepis formul", async () => {
  const bufA = await createInproStyleWorkbook();
  const stA = await inspectExcelTemplate(bufA);
  assert.equal(stA.sheetName, "Kalkulacija");
  assert.equal(stA.columns.descCol, 3);
  assert.equal(stA.columns.unitCol, 4);
  assert.equal(stA.columns.qtyCol, 5);
  assert.equal(stA.columns.unitPriceCol, 6);
  assert.equal(stA.grandTotalRow, 11);
  assert.equal(stA.chapters.length, 3);
  assert.deepEqual(stA.chapters.map((c) => c.title), ["PRIPRAVLJALNA DELA", "TLAKI IN KERAMIKA", "MAVČNO-KARTONSKA DELA"]);
  assert.deepEqual(stA.chapters[0].emptyItemRows, [6]);

  const bufB = await createAlternateLayoutWorkbook();
  const stB = await inspectExcelTemplate(bufB);
  assert.equal(stB.columns.descCol, 2);
  assert.equal(stB.columns.unitCol, 3);
  assert.equal(stB.columns.qtyCol, 4);
  assert.equal(stB.chapters.length, 1);
  assert.equal(stB.chapters[0].subtotalRow, 4);
  assert.equal(stB.grandTotalRow, 5);

  // Test neposrednih pomožnikov za formule in formula injection
  assert.equal(sanitizeExcelCellText("=CMD|'/C calc'!A0"), "'=CMD|'/C calc'!A0");
  assert.equal(sanitizeExcelCellText("+SUM(A1:A2)"), "'+SUM(A1:A2)");
  assert.equal(sanitizeExcelCellText("Predelna stena čšž"), "Predelna stena čšž");
  assert.equal(translateRowFormula('IF($G$11>0,G5/$G$11,0)&"A1"', 2), 'IF($G$11>0,G7/$G$11,0)&"A1"');
  assert.equal(
    rewriteFormulaForRowShifts("SUM(G5:G6)", {
      formulaOldRow: 4,
      mapRow: (r) => (r > 6 ? r + 2 : r),
      insertedAt: (r) => (r === 6 ? 2 : 0),
      targetSheetName: "Kalkulacija",
      isSameSheet: true,
    }),
    "SUM(G5:G8)",
  );
});

test("Excel: vpis postavk pod poglavja ob 100 % ohranitvi formul, območij SUM, oblikovanja in zaščite", async () => {
  const buf = await createInproStyleWorkbook();
  const st = await inspectExcelTemplate(buf);
  const outBuf = await populateExcelTemplate(
    buf,
    st,
    [
      { poglavje: "PRIPRAVLJALNA DELA", opis: "=CMD|'calc'", enota: "kpl", kolicina: 1, vir: "Sloj 0" },
      { poglavje: "PRIPRAVLJALNA DELA", opis: "Zaščita tal pred deli", enota: "m²", kolicina: 45, vir: "Sloj TLAKI" },
      { poglavje: "TLAKI IN KERAMIKA", opis: "Keramične ploščice v hodniku", enota: "m²", kolicina: 20, vir: "Sloj TLAKI" },
      { poglavje: "TLAKI IN KERAMIKA", opis: "Zaključni profili", enota: "m", kolicina: null, opomba: "Dolžina ni podana" },
    ],
    [{ opis: "Neznan blok X", enota: "kos", kolicina: 3, vir: "Blok X", opomba: "Ni poglavja" }],
  );

  const JSZip = (await import("jszip")).default;
  const outZip = await JSZip.loadAsync(outBuf);
  const workbookXml = await outZip.file("xl/workbook.xml")!.async("string");
  assert.match(workbookXml, /fullCalcOnLoad="1"/);

  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(outBuf as unknown as ArrayBuffer);

  const ws = wb.getWorksheet("Kalkulacija")!;
  // V PRIPRAVLJALNA DELA sta dodani 2 postavki: 1 v vrstico 6 (prazna), 1 v novo vrstico 7 → vse pod 6 se zamakne za +1
  assert.equal(ws.getCell("C6").value, "'=CMD|'calc'"); // zaščita pred formula injection
  assert.equal(ws.getCell("E6").value, 1);
  assert.equal(ws.getCell("F6").value, null); // cenovno varovalo: cena je prazna
  assert.equal(ws.getCell("G6").formula, "E6*F6");

  assert.equal(ws.getCell("C7").value, "Zaščita tal pred deli");
  assert.equal(ws.getCell("E7").value, 45);
  assert.equal(ws.getCell("G7").formula, "E7*F7");
  assert.equal(ws.getCell("G7").numFmt, "#,##0.00 €");
  assert.equal(ws.getCell("K7").numFmt, "0.00%");
  // Absolutni sklic na skupni seštevek (prej $G$11, zdaj po 1+2=3 novih vrsticah $G$14!)
  assert.equal(ws.getCell("L7").formula, "IF($G$14>0,G7/$G$14,0)");

  // Glava poglavja 1 (vrstica 4) zdaj sešteva G5:G7
  assert.equal(ws.getCell("G4").formula, "SUM(G5:G7)");

  // Poglavje 2 se je premaknilo iz 7 v 8; obstoječa postavka je v 9; novi sta v 10 in 11
  assert.equal(ws.getCell("C8").value, "TLAKI IN KERAMIKA");
  assert.equal(ws.getCell("G8").formula, "SUM(G9:G11)");
  assert.equal(ws.getCell("C10").value, "Keramične ploščice v hodniku");
  assert.equal(ws.getCell("E10").value, 20);
  assert.equal(ws.getCell("G10").formula, "E10*F10");
  assert.equal(ws.getCell("L10").formula, "IF($G$14>0,G10/$G$14,0)");
  assert.equal(ws.getCell("C11").value, "Zaključni profili");
  assert.equal(ws.getCell("E11").value, null);

  // Poglavje 3 se je premaknilo iz 9 v 12, njegova postavka v 13, skupni seštevek v 14
  assert.equal(ws.getCell("C12").value, "MAVČNO-KARTONSKA DELA");
  assert.equal(ws.getCell("G12").formula, "SUM(G13:G13)");
  assert.equal(ws.getCell("C14").value, "SKUPAJ NETO BREZ DDV:");
  assert.equal(ws.getCell("G14").formula, "G4+G8+G12");
  assert.equal(ws.getCell("H14").formula, "SUM(H4:H13)");

  // Poseben list za nerazvrščene elemente
  const uws = wb.getWorksheet("Nerazvrščeno");
  assert.ok(uws);
  assert.equal(uws.getCell("B2").value, "Neznan blok X");
  assert.equal(uws.getCell("D2").value, 3);
});

test("Excel: kompaktna predloga samo s poglavji (brez vmesnih vrstic) ohrani formule in ne podeduje krepkega ozadja poglavja", async () => {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet("Popis");
  ws.getRow(1).values = ["Zap.", "Opis", "EM", "Kol.", "Cena/EM", "CENA V EUR SKUPAJ", "DELEŽ V %"];
  for (const [r, code, title] of [[2, "1", "PRIPRAVLJALNA DELA"], [3, "2", "TLAKI"]] as const) {
    ws.getCell(r, 1).value = code;
    ws.getCell(r, 2).value = title;
    ws.getCell(r, 2).font = { bold: true };
    ws.getCell(r, 2).fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFE2E8F0" } };
    ws.getCell(r, 6).numFmt = "#,##0.00 €";
    ws.getCell(r, 7).numFmt = "0.00%";
  }
  ws.getCell(4, 2).value = "SKUPAJ NETO BREZ DDV:";
  ws.getCell(4, 2).font = { bold: true };
  ws.getCell(4, 6).value = { formula: "SUM(F2:F3)" };

  const buf = Buffer.from(await wb.xlsx.writeBuffer());
  const st = await inspectExcelTemplate(buf);
  assert.equal(st.chapters.length, 2);
  const outBuf = await populateExcelTemplate(buf, st, [
    { poglavje: "PRIPRAVLJALNA DELA", opis: "Zakoličba objekta", enota: "kpl", kolicina: 1 },
    { poglavje: "TLAKI", opis: "Cementni estrih", enota: "m²", kolicina: 55 },
  ]);

  const outWb = new ExcelJS.Workbook();
  await outWb.xlsx.load(outBuf as unknown as ArrayBuffer);
  const ows = outWb.getWorksheet("Popis")!;
  assert.equal(ows.getCell("B2").value, "PRIPRAVLJALNA DELA");
  assert.equal(ows.getCell("B3").value, "Zakoličba objekta");
  assert.notEqual(ows.getCell("B3").font?.bold, true);
  const b3Fill = ows.getCell("B3").fill as { type?: string; pattern?: string } | undefined;
  assert.ok(!b3Fill || b3Fill.pattern === "none", "vrstica postavke ne sme podedovati obarvanega ozadja poglavja");
  assert.equal(ows.getCell("F3").numFmt, "#,##0.00 €");
  assert.equal(ows.getCell("B4").value, "TLAKI");
  assert.equal(ows.getCell("B5").value, "Cementni estrih");
  assert.equal(ows.getCell("D5").value, 55);
  assert.equal(ows.getCell("B6").value, "SKUPAJ NETO BREZ DDV:");
  assert.equal(ows.getCell("F6").formula, "SUM(F2:F5)");
});

test("Excel: poljubna ne-popisna predloga z dodatnimi stolpci (Material), zaščito cen in formula injection", async () => {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet("Seznam");
  ws.getRow(1).values = ["Šifra", "Element", "Material", "EM", "Količina", "Cena/EM", "Skupaj"];
  ws.getRow(1).font = { bold: true };
  ws.getCell("B2").value = "OPREMA KUHINJE";
  ws.getCell("B2").font = { bold: true };
  ws.getCell("A3").value = "K1";
  ws.getCell("B3").value = "Kuhinjski pult";
  ws.getCell("C3").value = "Kvarc";
  ws.getCell("D3").value = "m";
  ws.getCell("E3").value = 3;
  ws.getCell("G3").value = { formula: "E3*F3" };
  ws.getCell("B4").value = "ZUNANJA UREDITEV";
  ws.getCell("B4").font = { bold: true };
  ws.getCell("B5").value = "SKUPAJ NETO BREZ DDV:";
  ws.getCell("G5").value = { formula: "SUM(G3:G4)" };

  const buf = Buffer.from(await wb.xlsx.writeBuffer());
  const st = await inspectExcelTemplate(buf);
  assert.deepEqual(st.chapters.map((c) => c.title), ["OPREMA KUHINJE", "ZUNANJA UREDITEV"]);
  assert.ok(st.columns.extraCols.some((c) => c.header === "Material"));
  assert.ok(!st.columns.extraCols.some((c) => c.header === "Cena/EM" || c.header === "Skupaj"));

  const guarded = guardCadResult({
    povzetek: "Test",
    opozorila: [],
    postavke: [{
      poglavje: "ZUNANJA UREDITEV",
      opis: "Tlakovanje dvorišča",
      enota: "m2",
      kolicina: 42,
      vir: "dopisa.eml",
      opomba: null,
      polja: [
        { stolpec: "Material", vrednost: "=EVIL_FORMULA()" },
        { stolpec: "Cena/EM", vrednost: "150" }, // mora biti blokirano
      ],
    }],
    nerazvrsceno: [],
  }, st, null);

  assert.equal(guarded.postavke[0].polja?.length, 1);
  assert.equal(guarded.postavke[0].polja?.[0].stolpec, "Material");

  const outBuf = await populateExcelTemplate(buf, st, guarded.postavke);
  const outWb = new ExcelJS.Workbook();
  await outWb.xlsx.load(outBuf as unknown as ArrayBuffer);
  const ows = outWb.getWorksheet("Seznam")!;
  assert.equal(ows.getCell("B5").value, "Tlakovanje dvorišča");
  assert.equal(ows.getCell("C5").value, "'=EVIL_FORMULA()");
  assert.equal(ows.getCell("F5").value, null);
  assert.equal(ows.getCell("G5").formula, "E5*F5");
  assert.equal(ows.getCell("G6").formula, "SUM(G3:G5)");
});

// ---------- 4. AI razvrščanje, responseSchema in varovala ----------
test("AI razvrščanje: pošiljanje responseSchema, zavrnitev izmišljenih cen in neujemajočih poglavij", async () => {
  const dxf = parseDxf("tloris.dxf", Buffer.from(sampleDxfString(), "utf8"));
  const excel = await inspectExcelTemplate(await createInproStyleWorkbook());

  // Demo način brez ključa
  const demoRaw = demoClassifyCad(dxf, excel);
  const demoGuarded = guardCadResult(demoRaw, excel, dxf);
  assert.ok(demoGuarded.postavke.some((p) => p.poglavje === "TLAKI IN KERAMIKA" && p.kolicina === 20));
  assert.ok(demoGuarded.nerazvrsceno.length >= 1);

  // Simulacija Gemini odgovora s responseSchema
  const prevKey = config.geminiKey;
  const prevProvider = config.provider;
  let capturedBody: Record<string, unknown> | null = null;
  globalThis.fetch = (async (_url, init) => {
    capturedBody = JSON.parse(String(init?.body || "{}")) as Record<string, unknown>;
    return new Response(
      JSON.stringify({
        candidates: [{
          content: {
            parts: [{
              text: JSON.stringify({
                povzetek: "Izluščene 3 postavke.",
                opozorila: [],
                postavke: [
                  { poglavje: "TLAKI IN KERAMIKA", opis: "Polaganje keramike (cena 45 EUR/m²)", enota: "m2", kolicina: 20, vir: "Sloj TLAKI", opomba: null },
                  { poglavje: "MAVČNO-KARTONSKA DELA", opis: "Predelna stena Knauf", enota: "m2", kolicina: null, vir: "Sloj MAVCNO_KARTONSKA_DELA", opomba: "Višina v tlorisu ni podana." },
                  { poglavje: "IZMIŠLJENO POGLAVJE", opis: "Fasadni omet", enota: "m²", kolicina: 18, vir: "Sloj FASADA_TI", opomba: null },
                ],
                nerazvrsceno: [],
              }),
            }],
          },
        }],
      }),
      { status: 200, headers: { "Content-Type": "application/json" } },
    );
  }) as typeof fetch;

  config.provider = "gemini";
  config.geminiKey = "test-key-for-mock";
  try {
    const res = await analyzeCadToBoq({ cad: dxf, excel });
    assert.equal(res.mode, "gemini");
    assert.ok(capturedBody);
    const genCfg = (capturedBody as { generationConfig?: { responseSchema?: unknown; responseMimeType?: string } }).generationConfig;
    assert.equal(genCfg?.responseMimeType, "application/json");
    assert.ok(genCfg?.responseSchema, "responseSchema mora biti poslan Gemini API");

    assert.equal(res.postavke.length, 2);
    assert.equal(res.postavke[0].enota, "m²");
    assert.ok(!res.postavke[0].opis.includes("45 EUR"), "cenovno varovalo mora odstraniti ceno");
    assert.equal(res.postavke[1].kolicina, null);
    assert.equal(res.nerazvrsceno.length, 1);
    assert.equal(res.nerazvrsceno[0].opis, "Fasadni omet");
    assert.ok(res.opozorila.some((w) => w.includes("Cenovno varovalo")));
  } finally {
    globalThis.fetch = nativeFetch;
    config.geminiKey = prevKey;
    config.provider = prevProvider;
  }
});

// ---------- 5. PDF izpis s šumniki ----------
test("PDF izpis: pregled po poglavjih s šumniki č, š, ž in oznako manjkajočih količin", async () => {
  const st = await inspectExcelTemplate(await createInproStyleWorkbook());
  const pdf = await exportCadBoqPdf({
    title: "Popis del – Hiša Šoštanj čšžČŠŽ",
    cadFileName: "načrt_čšž.dxf",
    excelFileName: "predloga.xlsx",
    sheetName: st.sheetName,
    chapters: st.chapters,
    items: [
      { poglavje: "TLAKI IN KERAMIKA", opis: "Polaganje keramičnih ploščic Žalec", enota: "m²", kolicina: 20, vir: "Sloj TLAKI" },
      { poglavje: "MAVČNO-KARTONSKA DELA", opis: "Spuščeni strop Šmarje", enota: "m²", kolicina: null, opomba: "Manjka višina" },
    ],
    unmatched: [{ opis: "Zunanja pergola Črnomelj", enota: "kpl", kolicina: null, opomba: "Ni poglavja" }],
    warnings: ["Preverite manjkajoče količine."],
    mode: "demo",
  });
  const doc = await getDocumentProxy(new Uint8Array(pdf));
  const { text } = await extractText(doc, { mergePages: true });
  for (const w of ["Šoštanj", "čšžČŠŽ", "TLAKI IN KERAMIKA", "Žalec", "Šmarje", "Manjka", "Nerazvrščeni", "Črnomelj"]) {
    assert.ok(String(text).includes(w), `V PDF manjka »${w}«`);
  }
});

// ---------- 6. Strežniški API + CSP preverjanje ----------
test("API in CSP: /api/cad/j/:jobId nalaganje, .dwg sporočilo, analiza, izvoz XLSX/PDF in brez inline onclick", async () => {
  const html = fs.readFileSync(
    path.join(import.meta.dirname, "..", "stitch_projektai_workspace_design", "13_cad_popis", "code.html"),
    "utf8",
  );
  assert.doesNotMatch(html, /\bonclick\s*=/i);
  assert.doesNotMatch(html, /\bonchange\s*=/i);
  for (const relHtml of ["13_cad_popis/code.html", "00_ai_asistent/code.html"]) {
    const src = fs.readFileSync(path.join(import.meta.dirname, "..", "stitch_projektai_workspace_design", relHtml), "utf8");
    const scripts = [...src.matchAll(/<script(?![^>]*\bsrc=)[^>]*>([\s\S]*?)<\/script>/gi)];
    assert.ok(scripts.length >= 1, `Manjka inline <script> v ${relHtml}`);
    for (const s of scripts) {
      assert.doesNotThrow(() => new Function(s[1]), `Sintaktična JS napaka v ${relHtml}`);
    }
  }

  const port = await new Promise<number>((resolve) => {
    const s = net.createServer().listen(0, "127.0.0.1", () => {
      const p = (s.address() as { port: number }).port;
      s.close(() => resolve(p));
    });
  });
  const accessCode = "inpro-cad-test-code-2026";
  const child = spawn(process.execPath, [path.join(import.meta.dirname, "..", "server", "index.ts")], {
    env: {
      ...process.env,
      PORT: String(port),
      NODE_ENV: "test",
      ACCESS_CODE: accessCode,
      SESSION_SECRET: "inpro-cad-test-secret-0123456789-abcdef",
      INPRO_DATA_DIR: path.join(TEST_DATA_DIR, "cad_api_test"),
      GEMINI_API_KEY: "",
    },
    stdio: ["ignore", "pipe", "pipe"],
  });

  try {
    await new Promise<void>((resolve, reject) => {
      let log = "";
      const timer = setTimeout(() => reject(new Error("Strežnik se ni zagnal: " + log)), 15_000);
      const onData = (c: Buffer) => {
        log += c;
        if (log.includes("localhost:" + port)) { clearTimeout(timer); resolve(); }
      };
      child.stdout.on("data", onData);
      child.stderr.on("data", onData);
      child.on("exit", () => { clearTimeout(timer); reject(new Error("Strežnik se je ustavil: " + log)); });
    });

    const base = `http://127.0.0.1:${port}`;
    const origin = base;
    const jobId = "11111111-2222-4333-8444-555555555555";

    // Neprijavljen zahtevek vrne 401
    assert.equal((await nativeFetch(`${base}/api/cad/j/${jobId}`)).status, 401);

    const login = await nativeFetch(`${base}/api/auth/login`, {
      method: "POST",
      redirect: "manual",
      headers: { Origin: origin, "Content-Type": "application/x-www-form-urlencoded" },
      body: new URLSearchParams({ code: accessCode }),
    });
    assert.equal(login.status, 303);
    const cookie = (login.headers.get("set-cookie") || "").split(";")[0];
    const authHeaders = { Cookie: cookie, Origin: origin };

    // Neveljaven ID vrne 400
    assert.equal((await nativeFetch(`${base}/api/cad/j/bad-id`, { headers: authHeaders })).status, 400);

    // Naloži Excel
    const xlsxBuf = await createInproStyleWorkbook();
    const upXlsx = await nativeFetch(`${base}/api/cad/j/${jobId}/upload`, {
      method: "POST",
      headers: { ...authHeaders, "X-File-Role": "excel", "X-File-Name": "predloga.xlsx" },
      body: new Uint8Array(xlsxBuf),
    });
    assert.equal(upXlsx.status, 201);

    // Poskus nalaganja .dwg na /api/cad in /api/assistant mora takoj zavrniti s 415 in natančnim sporočilom
    const upDwgCad = await nativeFetch(`${base}/api/cad/j/${jobId}/upload`, {
      method: "POST",
      headers: { ...authHeaders, "X-File-Role": "cad", "X-File-Name": "projekt.dwg" },
      body: new Uint8Array(Buffer.from("AC1032\x00\x00\x00")),
    });
    assert.equal(upDwgCad.status, 415);
    assert.equal(((await upDwgCad.json()) as { error: string }).error, DWG_UNSUPPORTED_MESSAGE);

    const upDwgSrc = await nativeFetch(`${base}/api/cad/j/${jobId}/upload`, {
      method: "POST",
      headers: { ...authHeaders, "X-File-Role": "source", "X-File-Name": "projekt.dwg" },
      body: new Uint8Array(Buffer.from("AC1032\x00\x00\x00")),
    });
    assert.equal(upDwgSrc.status, 415);
    assert.equal(((await upDwgSrc.json()) as { error: string }).error, DWG_UNSUPPORTED_MESSAGE);

    const sid = "33333333-4444-4555-8666-777777777777";
    const upDwgAsst = await nativeFetch(`${base}/api/assistant/s/${sid}/upload`, {
      method: "POST",
      headers: { ...authHeaders, "X-File-Name": "projekt.dwg" },
      body: new Uint8Array(Buffer.from("AC1032\x00\x00\x00")),
    });
    assert.equal(upDwgAsst.status, 415);
    assert.equal(((await upDwgAsst.json()) as { error: string }).error, DWG_UNSUPPORTED_MESSAGE);

    // Naloži DXF -> analiza in izvoz XLSX ter PDF uspeta
    const upDxf = await nativeFetch(`${base}/api/cad/j/${jobId}/upload`, {
      method: "POST",
      headers: { ...authHeaders, "X-File-Role": "cad", "X-File-Name": "tloris.dxf" },
      body: new Uint8Array(Buffer.from(sampleDxfString(), "utf8")),
    });
    assert.equal(upDxf.status, 201);

    const an = await nativeFetch(`${base}/api/cad/j/${jobId}/analyze`, {
      method: "POST",
      headers: { ...authHeaders, "Content-Type": "application/json" },
      body: JSON.stringify({ notes: "Testna analiza" }),
    });
    assert.equal(an.status, 200);
    const anJson = await an.json() as { analysis: { postavke: unknown[] }; cached?: boolean };
    assert.ok(anJson.analysis.postavke.length >= 1);
    assert.equal(anJson.cached, false);

    // Ponovni zahtevek z enakimi vhodnimi podatki in opombo vrne predpomnjen rezultat (cached: true)
    const anCached = await nativeFetch(`${base}/api/cad/j/${jobId}/analyze`, {
      method: "POST",
      headers: { ...authHeaders, "Content-Type": "application/json" },
      body: JSON.stringify({ notes: "Testna analiza" }),
    });
    assert.equal(anCached.status, 200);
    assert.equal(((await anCached.json()) as { cached?: boolean }).cached, true);

    // Z force: true se analiza izvede znova (cached: false)
    const anForced = await nativeFetch(`${base}/api/cad/j/${jobId}/analyze`, {
      method: "POST",
      headers: { ...authHeaders, "Content-Type": "application/json" },
      body: JSON.stringify({ notes: "Testna analiza", force: true }),
    });
    assert.equal(anForced.status, 200);
    assert.equal(((await anForced.json()) as { cached?: boolean }).cached, false);

    const exXlsx = await nativeFetch(`${base}/api/cad/j/${jobId}/export/xlsx`, {
      method: "POST",
      headers: { ...authHeaders, "Content-Type": "application/json" },
      body: "{}",
    });
    assert.equal(exXlsx.status, 200);
    const outXlsxBuf = Buffer.from(await exXlsx.arrayBuffer());
    const outWb = new ExcelJS.Workbook();
    await outWb.xlsx.load(outXlsxBuf as unknown as ArrayBuffer);
    assert.ok(outWb.getWorksheet("Kalkulacija"));

    const exPdf = await nativeFetch(`${base}/api/cad/j/${jobId}/export/pdf`, {
      method: "POST",
      headers: { ...authHeaders, "Content-Type": "application/json" },
      body: "{}",
    });
    assert.equal(exPdf.status, 200);
    const outPdfBuf = Buffer.from(await exPdf.arrayBuffer());
    assert.equal(outPdfBuf.subarray(0, 5).toString("latin1"), "%PDF-");

    // Neposreden 1-klik pretok: POST /run-xlsx takoj vrne izpolnjeno .xlsx in shrani analizo v sejo
    const directRes = await nativeFetch(`${base}/api/cad/j/${jobId}/run-xlsx`, {
      method: "POST",
      headers: { ...authHeaders, "Content-Type": "application/json" },
      body: JSON.stringify({ notes: "Neposreden izvoz" }),
    });
    assert.equal(directRes.status, 200);
    assert.match(directRes.headers.get("content-type") || "", /spreadsheetml\.sheet/);
    const directWb = new ExcelJS.Workbook();
    await directWb.xlsx.load(Buffer.from(await directRes.arrayBuffer()) as unknown as ArrayBuffer);
    const dws = directWb.getWorksheet("Kalkulacija")!;
    assert.ok(dws.getCell("G4").formula.startsWith("SUM("));
    const stateAfter = await (await nativeFetch(`${base}/api/cad/j/${jobId}`, { headers: authHeaders })).json() as { analysis: { postavke: unknown[] } | null };
    assert.ok(stateAfter.analysis && stateAfter.analysis.postavke.length >= 1);

    // Univerzalni večformatni pretok (X-File-Role: source): .dxf + .docx + .eml + .png
    const uniJob = "22222222-3333-4444-8555-666666666666";
    const JSZip = (await import("jszip")).default;
    const docxZip = new JSZip();
    docxZip.file("word/document.xml", `<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>TLAKI IN KERAMIKA: dobava estriha 35 m²</w:t></w:r></w:p></w:body></w:document>`);
    const docxBuf = await docxZip.generateAsync({ type: "nodebuffer" });
    const docBuf = Buffer.from("{\\rtf1\\ansi\\ansicpg1250Priprava in zaklju\\'e8no \\'e8i\\'9a\\'e8enje: 1 kpl.\\par}", "latin1");
    const emlBuf = Buffer.from("From: Stranka <stranka@example.si>\r\nSubject: Popis del\r\nDate: Wed, 9 Dec 2026 10:00:00 +0100\r\n\r\nProsimo za vključitev priprave gradbišča 1 kpl.\r\n", "utf8");
    const pngBuf = Buffer.from("89504e470d0a1a0a0000000d49484452000000010000000108060000001f15c4890000000d4944415478da6364f8ff1f0003030200efa37c9f0000000049454e44ae426082", "hex");

    assert.equal((await nativeFetch(`${base}/api/cad/j/${uniJob}/upload`, {
      method: "POST", headers: { ...authHeaders, "X-File-Role": "excel", "X-File-Name": "predloga.xlsx" }, body: new Uint8Array(xlsxBuf),
    })).status, 201);

    for (const [fname, buf] of [["tloris.dxf", Buffer.from(sampleDxfString(), "utf8")], ["popis.docx", docxBuf], ["stari.doc", docBuf], ["sporocilo.eml", emlBuf], ["skica.png", pngBuf]] as const) {
      const r = await nativeFetch(`${base}/api/cad/j/${uniJob}/upload`, {
        method: "POST", headers: { ...authHeaders, "X-File-Role": "source", "X-File-Name": fname }, body: new Uint8Array(buf),
      });
      assert.equal(r.status, 201, `nalaganje ${fname}`);
    }

    const uniState = await (await nativeFetch(`${base}/api/cad/j/${uniJob}`, { headers: authHeaders })).json() as {
      sources: { id: string; name: string; status: string }[];
    };
    assert.equal(uniState.sources.length, 5);
    assert.equal(uniState.sources.find((s) => s.name === "stari.doc")?.status, "Prebrano");
    const dxfItem = uniState.sources.find((s) => s.name === "tloris.dxf");
    assert.ok(dxfItem);
    const pvRes = await nativeFetch(`${base}/api/cad/j/${uniJob}/source/${dxfItem.id}/text`, { headers: authHeaders });
    assert.equal(pvRes.status, 200);
    const pvJson = await pvRes.json() as { text: string };
    assert.ok(pvJson.text.includes("TLAKI") && pvJson.text.includes("VRATA_NOTRANJA_80"));

    const pngItem = uniState.sources.find((s) => s.name === "skica.png");
    assert.ok(pngItem && pngItem.status === "Sken / OCR");

    // Odstrani eno izvorno datoteko in neposredno prenesi .xlsx
    const delSrc = await nativeFetch(`${base}/api/cad/j/${uniJob}/source/${pngItem.id}`, {
      method: "DELETE", headers: authHeaders,
    });
    assert.equal(delSrc.status, 200);
    assert.equal(((await delSrc.json()) as { sources: unknown[] }).sources.length, 4);

    const uniXlsxRes = await nativeFetch(`${base}/api/cad/j/${uniJob}/run-xlsx`, {
      method: "POST", headers: { ...authHeaders, "Content-Type": "application/json" }, body: "{}",
    });
    assert.equal(uniXlsxRes.status, 200);
    const uniOutWb = new ExcelJS.Workbook();
    await uniOutWb.xlsx.load(Buffer.from(await uniXlsxRes.arrayBuffer()) as unknown as ArrayBuffer);
    assert.ok(uniOutWb.getWorksheet("Kalkulacija")!.getCell("G4").formula.startsWith("SUM("));

    // Nova Excel datoteka iz nule (brez predloge), urejanje vrstic (PUT /draft), preimenovanje in izvoz XLSX/ZIP
    const freshJob = "33333333-4444-4555-8666-777777777777";
    const cfgRes = await nativeFetch(`${base}/api/cad/j/${freshJob}/config`, {
      method: "PUT",
      headers: { ...authHeaders, "Content-Type": "application/json" },
      body: JSON.stringify({ excelMode: "new", newExcelKind: "general", outputFileName: "Moj: Pregled*2026" }),
    });
    assert.equal(cfgRes.status, 200);
    const cfgJson = await cfgRes.json() as { excelMode: string; newExcelKind: string; outputFileName: string };
    assert.equal(cfgJson.excelMode, "new");
    assert.equal(cfgJson.newExcelKind, "general");
    assert.match(cfgJson.outputFileName, /^Moj.*Pregled.*2026\.xlsx$/);

    const txtBuf = Buffer.from("Dobava betona C25/30: 15 m3\nMontaza opreme 2 kos\n", "utf8");
    assert.equal((await nativeFetch(`${base}/api/cad/j/${freshJob}/upload`, {
      method: "POST", headers: { ...authHeaders, "X-File-Role": "source", "X-File-Name": "dopis.txt" }, body: new Uint8Array(txtBuf),
    })).status, 201);

    const freshAnalyze = await nativeFetch(`${base}/api/cad/j/${freshJob}/analyze`, {
      method: "POST",
      headers: { ...authHeaders, "Content-Type": "application/json" },
      body: JSON.stringify({ excelMode: "new", newExcelKind: "general" }),
    });
    assert.equal(freshAnalyze.status, 200);

    const draftRes = await nativeFetch(`${base}/api/cad/j/${freshJob}/draft`, {
      method: "PUT",
      headers: { ...authHeaders, "Content-Type": "application/json" },
      body: JSON.stringify({
        excelMode: "new",
        newExcelKind: "general",
        fileName: "Pregled_koncni",
        items: [
          { zap: "9.A", poglavje: "Posebna kategorija", opis: "Urejena postavka", enota: "m²", kolicina: 42, vir: "Ročni vnos", opomba: "Ročno dodano" },
        ],
        unmatched: [],
        warnings: [],
      }),
    });
    assert.equal(draftRes.status, 200);

    const getPersisted = await (await nativeFetch(`${base}/api/cad/j/${freshJob}`, { headers: authHeaders })).json() as {
      outputFileName: string;
      analysis: { postavke: { zap?: string; poglavje: string; opis: string; kolicina: number | null }[] };
    };
    assert.equal(getPersisted.outputFileName, "Pregled_koncni.xlsx");
    assert.equal(getPersisted.analysis.postavke[0].zap, "9.A");
    assert.equal(getPersisted.analysis.postavke[0].poglavje, "Posebna kategorija");

    const expXlsx = await nativeFetch(`${base}/api/cad/j/${freshJob}/export/xlsx`, {
      method: "POST",
      headers: { ...authHeaders, "Content-Type": "application/json" },
      body: JSON.stringify({
        items: getPersisted.analysis.postavke,
        unmatched: [],
        fileName: "Pregled_koncni.xlsx",
        excelMode: "new",
        newExcelKind: "general",
      }),
    });
    assert.equal(expXlsx.status, 200);
    assert.match(decodeURIComponent(expXlsx.headers.get("content-disposition") || ""), /Pregled_koncni\.xlsx/);
    const genWb = new ExcelJS.Workbook();
    await genWb.xlsx.load(Buffer.from(await expXlsx.arrayBuffer()) as unknown as ArrayBuffer);
    const genWs = genWb.getWorksheet("Pregled")!;
    assert.equal(genWs.getCell("A2").value, "9.A");
    assert.equal(genWs.getCell("B2").value, "Posebna kategorija");
    assert.equal(genWs.getCell("C2").value, "Urejena postavka");
    assert.equal(genWs.getCell("E2").value, 42);
    assert.equal(genWs.getCell("F2").value, null);
    assert.match((genWs.getCell("E3").value as { formula?: string }).formula || "", /^SUM\(/);

    const expZip = await nativeFetch(`${base}/api/cad/j/${freshJob}/export/zip`, {
      method: "POST",
      headers: { ...authHeaders, "Content-Type": "application/json" },
      body: JSON.stringify({ items: getPersisted.analysis.postavke, unmatched: [], fileName: "Pregled_koncni" }),
    });
    assert.equal(expZip.status, 200);
    assert.match(decodeURIComponent(expZip.headers.get("content-disposition") || ""), /Pregled_koncni\.zip/);
    const zipContents = await JSZip.loadAsync(Buffer.from(await expZip.arrayBuffer()));
    assert.ok(zipContents.file("Pregled_koncni.xlsx"));
    assert.ok(zipContents.file("Pregled_koncni.pdf"));

    const runBoqRes = await nativeFetch(`${base}/api/cad/j/${freshJob}/run-xlsx`, {
      method: "POST",
      headers: { ...authHeaders, "Content-Type": "application/json" },
      body: JSON.stringify({ excelMode: "new", newExcelKind: "boq", fileName: "Popis_novi" }),
    });
    assert.equal(runBoqRes.status, 200);
    assert.match(decodeURIComponent(runBoqRes.headers.get("content-disposition") || ""), /Popis_novi\.xlsx/);
    const boqWb = new ExcelJS.Workbook();
    await boqWb.xlsx.load(Buffer.from(await runBoqRes.arrayBuffer()) as unknown as ArrayBuffer);
    assert.ok(boqWb.getWorksheet("Popis del"));
  } finally {
    const done = new Promise((r) => child.once("exit", r));
    if (child.exitCode == null && child.kill()) await done;
  }
});

test("Excel: ustvarjanje nove datoteke iz nule (general in boq), zamrznjena glava, filter, SUM in varnost", async () => {
  const genBuf = await createFreshExcelWorkbook({
    kind: "general",
    items: [
      { zap: "1.A", poglavje: "Splošni podatki", opis: "=HYPERLINK(\"http://evil\")", enota: "kpl", kolicina: 2, vir: "dopis.txt", opomba: null },
      { poglavje: "Postavke in količine", opis: "Estrih 5 cm", enota: "m²", kolicina: 45.5, vir: "nacrt.dxf", opomba: "Pritličje" },
    ],
    unmatched: [{ opis: "Dodatna opomba", enota: "kos", kolicina: null, vir: "slika.png", opomba: "Preveri" }],
  });
  const wb1 = new ExcelJS.Workbook();
  await wb1.xlsx.load(genBuf as unknown as ArrayBuffer);
  const ws1 = wb1.getWorksheet("Pregled")!;
  assert.equal(ws1.views[0]?.state, "frozen");
  assert.ok(ws1.autoFilter);
  assert.equal(ws1.getCell("A2").value, "1.A");
  assert.equal(ws1.getCell("C2").value, "'=HYPERLINK(\"http://evil\")");
  assert.equal(ws1.getCell("F2").value, null);
  assert.match((ws1.getCell("G2").value as { formula?: string }).formula || "", /E2\*F2/);
  assert.match((ws1.getCell("E4").value as { formula?: string }).formula || "", /^SUM\(E2:E3\)/);
  assert.ok(wb1.getWorksheet("Nerazvrščeno"));

  const boqBuf = await createFreshExcelWorkbook({
    kind: "boq",
    items: [
      { poglavje: "Zemeljska dela in izkopi", opis: "Izkop jame", enota: "m³", kolicina: 120, vir: "tloris.dxf", opomba: null },
      { poglavje: "Zemeljska dela in izkopi", opis: "Odvoz zemlje", enota: "m³", kolicina: 80, vir: "tloris.dxf", opomba: null },
    ],
  });
  const wb2 = new ExcelJS.Workbook();
  await wb2.xlsx.load(boqBuf as unknown as ArrayBuffer);
  const ws2 = wb2.getWorksheet("Popis del")!;
  assert.equal(ws2.views[0]?.state, "frozen");
  assert.ok(ws2.autoFilter);
  assert.equal(ws2.getCell("B2").value, "Zemeljska dela in izkopi");
  assert.equal(ws2.getCell("E3").value, null);
  assert.match((ws2.getCell("D5").value as { formula?: string }).formula || "", /^SUM\(D3:D4\)/);
  assert.match((ws2.getCell("F6").value as { formula?: string }).formula || "", /^SUM\(F5\)/);
});
