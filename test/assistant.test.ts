// Samodejni testi AI Asistenta: node --test test/*.test.ts
import { TEST_DATA_DIR } from "./setup.ts"; // mora biti prvi uvoz: podatki testov gredo v začasno mapo
import { test } from "node:test";
import assert from "node:assert/strict";
import JSZip from "jszip";
import ExcelJS from "exceljs";
import { PDFDocument } from "pdf-lib";
import { extractText, getDocumentProxy } from "unpdf";
import { docxText, emlText, extractZip, MAX_FILE_BYTES, parseFile, readEmailImport, safeRelPath, xlsxText } from "../src/lib/assistant/file-parser.ts";
import {
  createDocx, createPdf, createXlsx, mergeParts, renameAndOrganize, replaceInParagraph, sanitizeFilename,
  totalsOf, updateExistingDocx, withOriginalExtension,
} from "../src/lib/assistant/tools.ts";
import { demoPlan, guardDocument } from "../src/lib/assistant/orchestrator.ts";

const nativeFetch = globalThis.fetch.bind(globalThis);

const pdfWith = async (pages: number): Promise<Buffer> => {
  const d = await PDFDocument.create();
  for (let i = 0; i < pages; i++) d.addPage([200, 200]);
  return Buffer.from(await d.save());
};
const pdfTextOf = async (buf: Uint8Array) =>
  String((await extractText(await getDocumentProxy(new Uint8Array(buf)), { mergePages: true })).text);

// Minimalen .docx z glavo, nogo, logotipom in besedilom, razbitim čez več <w:r>
async function sampleDocx(): Promise<Buffer> {
  const z = new JSZip();
  z.file("[Content_Types].xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/><Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/></Types>`);
  z.file("_rels/.rels", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`);
  z.file("word/_rels/document.xml.rels", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId7" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/><Relationship Id="rId8" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/><Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/logo.png"/></Relationships>`);
  z.file("word/media/logo.png", Buffer.from("89504e470d0a1a0a0000000d49484452000000010000000108060000001f15c4890000000d4944415478da6364f8ff1f0003030200efa37c9f0000000049454e44ae426082", "hex"));
  z.file("word/header1.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:r><w:t>INPRO GROUP d.o.o. – Ponudba {{datum}}</w:t></w:r></w:p></w:hdr>`);
  z.file("word/footer1.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:r><w:t>Stran 1</w:t></w:r></w:p></w:ftr>`);
  z.file("word/document.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body>` +
    `<w:p><w:pPr><w:pStyle w:val="Naslov"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri"/></w:rPr><w:t>Ponudba za projekt</w:t></w:r></w:p>` +
    `<w:p><w:r><w:t xml:space="preserve">Naročnik: [NARO</w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>ČNIK]</w:t></w:r><w:r><w:t xml:space="preserve">, parcela [PARCELA]</w:t></w:r></w:p>` +
    `<w:tbl><w:tr><w:tc><w:p><w:r><w:t>Postavka</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>Cena</w:t></w:r></w:p></w:tc></w:tr></w:tbl>` +
    `<w:p><w:r><w:t>Lep pozdrav</w:t></w:r></w:p><w:sectPr><w:headerReference w:type="default" r:id="rId7"/><w:footerReference w:type="default" r:id="rId8"/></w:sectPr></w:body></w:document>`);
  return z.generateAsync({ type: "nodebuffer" });
}

test("ZIP: rekurzivno razpakiranje z ohranjenimi potmi, zavrnjen ../ (path traversal)", async () => {
  const inner = new JSZip();
  inner.file("notranja.txt", "notranje");
  const z = new JSZip();
  z.file("Projekt A/Upravno/lokacijska.txt", "Lokacijska informacija");
  z.file("Projekt A/slike/foto.png", "x");
  z.file("arhiv2.zip", await inner.generateAsync({ type: "nodebuffer" }));
  z.file("../../zlobno.txt", "napad");
  z.file("__MACOSX/._x", "smeti");
  const { files, warnings } = await extractZip(await z.generateAsync({ type: "nodebuffer" }), "paket");
  const paths = files.map((f) => f.path).sort();
  assert.deepEqual(paths, ["paket/Projekt A/Upravno/lokacijska.txt", "paket/Projekt A/slike/foto.png", "paket/arhiv2/notranja.txt"]);
  assert.ok(warnings.some((w) => w.includes("zlobno")), "nevarna pot mora biti zavrnjena z opozorilom");
  assert.equal(safeRelPath("../x.txt"), null);
  assert.equal(safeRelPath("C:/Windows/x"), null);
  assert.equal(safeRelPath("/etc/passwd"), null);
  assert.equal(safeRelPath("mapa\\pod\\a.pdf"), "mapa/pod/a.pdf");
});

test("DOCX/XLSX: prevelik OOXML vnos se zavrne pred razpakiranjem", async () => {
  const zip = new JSZip();
  zip.file("word/document.xml", "x".repeat(MAX_FILE_BYTES + 1));
  const bomb = await zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" });
  await assert.rejects(docxText(bomb), /razpakirana datoteka presega omejitev/);
  await assert.rejects(xlsxText(bomb), /razpakirana datoteka presega omejitev/);
});

test("Preimenovanje: šumniki ostanejo, končnica se ohrani, nedovoljeni znaki odstranjeni, podvojena imena", async () => {
  assert.equal(sanitizeFilename('Lokacijska: "info" <ČŠŽ>?*|'), "Lokacijska_ _info_ _ČŠŽ____");
  assert.equal(withOriginalExtension("Ponudba Žiga Šket.pdf", "staro.docx"), "Ponudba Žiga Šket.docx");
  assert.equal(withOriginalExtension("Soglasje čšž", "x.PDF"), "Soglasje čšž.pdf");
  const r = await renameAndOrganize([
    { sourceName: "scan001.pdf", buf: Buffer.from("a"), newFilename: "Lokacijska informacija – Domžale", targetFolder: "01 Upravni dokumenti" },
    { sourceName: "scan002.pdf", buf: Buffer.from("b"), newFilename: "Lokacijska informacija – Domžale", targetFolder: "01 Upravni dokumenti" },
    { sourceName: "foto.JPG", buf: Buffer.from("c"), newFilename: "Fotografija objekta.png", targetFolder: "../../ven" },
  ]);
  assert.deepEqual(r.entries.map((e) => e.to), [
    "01 Upravni dokumenti/Lokacijska informacija – Domžale.pdf",
    "01 Upravni dokumenti/Lokacijska informacija – Domžale (2).pdf",
    "ven/Fotografija objekta.jpg",
  ]);
  const zip = await JSZip.loadAsync(r.zip);
  assert.ok(zip.file("01 Upravni dokumenti/Lokacijska informacija – Domžale.pdf"));
  assert.equal(await zip.file("ven/Fotografija objekta.jpg")!.async("string"), "c");
});

test("PDF: združevanje z izborom strani (pdf-lib) in opozorilo za neobstoječo stran", async () => {
  const r = await mergeParts([
    { name: "a.pdf", buf: await pdfWith(3), pages: [1, 3, 9] },
    { name: "b.pdf", buf: await pdfWith(2) },
    { name: "slika.webp", buf: Buffer.from("RIFF") },
  ]);
  assert.equal(r.pageCount, 4);
  assert.equal((await PDFDocument.load(r.pdf)).getPageCount(), 4);
  assert.ok(r.warnings.some((w) => w.includes("9")));
  assert.ok(r.warnings.some((w) => w.includes("WEBP")));
});

test("PDF: nov dokument s šumniki čšžČŠŽ (vgrajena pisava, ne WinAnsi)", async () => {
  const pdf = await createPdf({
    title: "Ponudba – Čebelarski dom Šoštanj", rows: [{ label: "Naročnik", value: "Žiga Čuk" }, { label: "Lokacija", value: "Šmarje pri Jelšah" }],
    paragraphs: ["Pošiljamo ponudbo: čšž ČŠŽ đ ć."], items: [{ text: "Projekt DGD", price: 1500 }, { text: "Popis", price: null }],
  });
  const text = await pdfTextOf(pdf);
  for (const w of ["Čebelarski", "Šoštanj", "Žiga Čuk", "čšž ČŠŽ", "Projekt DGD", "Popis"]) assert.ok(text.includes(w), `manjka »${w}«: ${text.slice(0, 300)}`);
  // ena postavka brez cene → seštevka ni (samo opomba)
  assert.ok(!text.includes("Skupaj z DDV") && !text.includes("1.830,00"), "delni seštevek ne sme biti izpisan");
  assert.ok(text.replace(/\s+/g, " ").includes("Seštevek bo izpisan"), "manjka opomba o seštevku");
  const full = await pdfTextOf(await createPdf({ title: "Ponudba", rows: [], paragraphs: [], items: [{ text: "Projekt DGD", price: 1500 }] }));
  for (const w of ["Skupaj brez DDV", "DDV 22 %", "Skupaj z DDV", "1.830,00"]) assert.ok(full.includes(w), `manjka »${w}«`);
});

test("DOCX: posodobitev obstoječe predloge – besedilo čez več <w:r>, ostali deli XML ostanejo nespremenjeni", async () => {
  const orig = await sampleDocx();
  const r = await updateExistingDocx(orig, [
    { find: "[NAROČNIK]", replace: "Peter Kralj" }, { find: "[PARCELA]", replace: "412/3" }, { find: "{{datum}}", replace: "4. 12. 2026" }, { find: "[NI GA]", replace: "x" },
  ], [{ afterText: "Lep pozdrav", paragraphs: ["Dodatni odstavek s šumniki: čšž"], table: [["Postavka", "Cena"], ["DGD", "—"]] }]);
  const before = await JSZip.loadAsync(orig), after = await JSZip.loadAsync(r.buf);
  for (const part of ["word/media/logo.png", "word/footer1.xml", "word/_rels/document.xml.rels", "[Content_Types].xml", "_rels/.rels"]) {
    assert.deepEqual(await after.file(part)!.async("uint8array"), await before.file(part)!.async("uint8array"), `${part} se ne sme spremeniti`);
  }
  const xml = await after.file("word/document.xml")!.async("string");
  assert.ok(xml.includes('<w:pStyle w:val="Naslov"/>') && xml.includes('<w:rFonts w:ascii="Calibri"/>'), "slogi in pisave ohranjeni");
  assert.ok(xml.includes("<w:sectPr><w:headerReference"), "glava/noga ostaneta povezani");
  const text = await docxText(r.buf);
  assert.ok(text.includes("Naročnik: Peter Kralj, parcela 412/3"), text);
  assert.ok(text.includes("4. 12. 2026"), "zamenjava tudi v glavi");
  assert.ok(text.includes("Dodatni odstavek s šumniki: čšž"));
  assert.ok(text.indexOf("Dodatni odstavek") > text.indexOf("Lep pozdrav"));
  assert.ok(r.warnings.some((w) => w.includes("[NI GA]")));
  assert.equal(r.applied.find((a) => a.find === "[NAROČNIK]")!.count, 1);
});

test("DOCX: zamenjava v enem odstavku z več pojavitvami", () => {
  const p = `<w:p><w:r><w:t>AA-</w:t></w:r><w:r><w:t>A</w:t></w:r><w:r><w:t>A &amp; x</w:t></w:r></w:p>`;
  const r = replaceInParagraph(p, "AA", "Ž");
  assert.equal(r.count, 2);
  assert.ok(r.xml.includes(">Ž-</w:t>") && r.xml.includes(">Ž</w:t>") && r.xml.includes("&amp; x"), r.xml);
});

test("DOCX: nov dokument (docx) z glavo INPRO GROUP in seštevki brez ugibanja cen", async () => {
  const buf = await createDocx({ title: "Ponudba Kralj", rows: [{ label: "Naročnik", value: "Peter Kralj" }], paragraphs: ["Uvod."],
    items: [{ text: "DGD", price: 1000 }, { text: "PZI", price: null }] });
  const text = await docxText(buf);
  assert.ok(text.includes("INPRO GROUP d.o.o."));
  assert.ok(text.includes("Peter Kralj") && text.includes("PZI"), "postavke so izpisane");
  assert.ok(!text.includes("Skupaj z DDV") && text.includes("Seštevek bo izpisan, ko bodo vpisane cene vseh postavk."), "PZI brez cene → brez seštevka");
  const full = await docxText(await createDocx({ title: "Ponudba Kralj", rows: [], paragraphs: [], items: [{ text: "DGD", price: 1000 }, { text: "PZI", price: 500 }] }));
  assert.ok(full.includes("Skupaj z DDV") && full.includes("1.830,00"), "vse cene → seštevek z DDV");
  const pdfPartial = await pdfTextOf(await createPdf({ title: "Ponudba", rows: [], paragraphs: [], items: [{ text: "DGD", price: 1000 }, { text: "PZI", price: null }] }));
  assert.ok(!pdfPartial.includes("Skupaj z DDV") && pdfPartial.includes("Seštevek bo izpisan"), "tudi v PDF brez delnega seštevka");
  assert.deepEqual(totalsOf([{ price: 1000 }, { price: null }, { price: 0.1 }, { price: 0.2 }]), { net: 1000.3, vat: 220.07, gross: 1220.37 });
});

test("XLSX: krepka glava, filter, številke in datumi", async () => {
  const buf = await createXlsx({ name: "Povzetek", columns: [{ header: "Datoteka" }, { header: "Znesek", type: "eur" }, { header: "Datum", type: "date" }],
    rows: [["Ponudba Šket.pdf", "1.234,50", "4. 12. 2026"], ["b.pdf", 99, "2026-01-31"]] });
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(buf as unknown as ArrayBuffer);
  const ws = wb.getWorksheet("Povzetek")!;
  assert.equal(ws.getCell("A1").font?.bold, true);
  assert.ok(ws.autoFilter);
  assert.equal(ws.getCell("B2").value, 1234.5);
  assert.equal(ws.getCell("B3").value, 99);
  assert.ok(ws.getCell("C2").value instanceof Date);
  assert.equal(ws.getCell("A2").value, "Ponudba Šket.pdf");
  const parsed = await parseFile("x.xlsx", buf);
  assert.ok(parsed.text.includes("| Datoteka | Znesek | Datum |"));

  // Zaščita pred Excel formula injection v createXlsx
  const injBuf = await createXlsx({
    name: "Varnost",
    columns: [{ header: "=SUM(A1)" }, { header: "Opis" }],
    rows: [["+1+1", "=HYPERLINK(\"http://evil\")"], ["-test", "@cmd"]],
  });
  const injWb = new ExcelJS.Workbook();
  await injWb.xlsx.load(injBuf as unknown as ArrayBuffer);
  const injWs = injWb.getWorksheet("Varnost")!;
  assert.equal(injWs.getCell("A1").value, "'=SUM(A1)");
  assert.equal(injWs.getCell("A2").value, "'+1+1");
  assert.equal(injWs.getCell("B2").value, "'=HYPERLINK(\"http://evil\")");
  assert.equal(injWs.getCell("A3").value, "'-test");
  assert.equal(injWs.getCell("B3").value, "'@cmd");
});

test("Branje: e-pošta (RFC 2047, quoted-printable) in CSV", async () => {
  const eml = Buffer.from([
    "From: =?UTF-8?B?xb1pZ2EgxaBrZXQ=?= <ziga@example.com>", "To: info@example.com", "Subject: =?utf-8?Q?Ponudba_za_hi=C5=A1o?=", "Date: Fri, 4 Dec 2026 10:00:00 +0100",
    "Content-Type: text/plain; charset=utf-8", "Content-Transfer-Encoding: quoted-printable", "", "Parcela 412/3, k.o. Dom=C5=BEale.",
  ].join("\r\n"), "latin1");
  const t = emlText(eml);
  assert.ok(t.includes("Od: Žiga Šket") && t.includes("Zadeva: Ponudba za hišo") && t.includes("k.o. Domžale"), t);
  const csv = await parseFile("a.csv", Buffer.from("Ime;Znesek\nČrt;12,5\n"));
  assert.ok(csv.text.includes("| Črt | 12,5 |"));
});

test("Zaščita: INPRO GROUP ni naročnik, parcela samo številčna, cene samo iz ukaza", () => {
  const w: string[] = [];
  const d = guardDocument({ title: "x", paragraphs: [], rows: [{ label: "Naročnik", value: "INPRO GROUP d.o.o." }, { label: "Parcelna številka", value: "L2, 412/3" }],
    items: [{ text: "DGD", price: 1500 }, { text: "PZI", price: 777 }] }, new Set([150000]), w);
  assert.equal(d.rows[0].value, "");
  assert.equal(d.rows[1].value, "412/3");
  assert.equal(d.items![0].price, 1500);
  assert.equal(d.items![1].price, null);
});

test("Demo načrt: preimenovanje in združevanje po ključnih besedah", () => {
  const files = [
    { id: "1", name: "scan_01.pdf", path: "scan_01.pdf", size: 10, ext: "pdf", kind: "pdf", status: "Prebrano", readVia: "local", origin: "upload", added: "" },
    { id: "2", name: "IMG_2.jpg", path: "IMG_2.jpg", size: 10, ext: "jpg", kind: "image", status: "Sken / OCR", readVia: null, origin: "upload", added: "" },
  ] as const;
  const plan = demoPlan({ files: files as never, texts: new Map([["1", "LOKACIJSKA INFORMACIJA\nDatum: 3. 11. 2026\nInvestitor: Peter Kralj"]]), templates: new Set(), prompt: "Preimenuj in uredi datoteke ter jih združi v en PDF" });
  const ren = plan.actions.filter((a) => a.type === "rename_and_organize");
  assert.equal(ren.length, 2);
  assert.equal(ren[0].newFilename, "2026-11-03 Lokacijska informacija – scan 01");
  assert.equal(ren[0].targetFolder, "01 Upravni dokumenti");
  assert.equal(ren[1].targetFolder, "05 Slike");
  assert.equal(plan.actions.filter((a) => a.type === "merge_or_edit_pdf").length, 1);
});

test("Števila: slovenski in angleški zapis zneskov", async () => {
  const { parseNumber } = await import("../src/lib/assistant/tools.ts");
  assert.equal(parseNumber("2.400"), 2400);
  assert.equal(parseNumber("2.400 EUR"), 2400);
  assert.equal(parseNumber("1.234,50 €"), 1234.5);
  assert.equal(parseNumber("1,234.50"), 1234.5);
  assert.equal(parseNumber("12,5"), 12.5);
  assert.equal(parseNumber("2,400"), 2400);
  assert.equal(parseNumber("99.9"), 99.9);
  const w: string[] = [];
  const d = guardDocument({ title: "x", paragraphs: [], rows: [], items: [{ text: "DGD", price: 2400 }] }, new Set([240000]), w);
  assert.equal(d.items![0].price, 2400);
});

test("odstranjevanje briše samo začasno sejo, nikoli data/uploads", async () => {
  const fs = await import("node:fs");
  const path = await import("node:path");
  const { randomUUID } = await import("node:crypto");
  const { UPLOAD_DIR } = await import("../server/config.ts");
  const st = await import("../src/lib/assistant/store.ts");
  const before = fs.readdirSync(UPLOAD_DIR).sort();
  const sid = randomUUID();
  try {
    st.loadSession(sid);
    const ids = ["a.txt", "b.txt", "c.txt"].map((n) => {
      const id = st.writeInput(sid, Buffer.from(n), n);
      st.updateSession(sid, (s) => { s.files.push(st.newFileMeta({ name: n, path: "Mapa/" + n, size: 5, kind: "txt", status: "Prebrano", readVia: "local", origin: "upload" }, id)); });
      return id;
    });
    // tuj ali neveljaven ID ne sme ničesar izbrisati
    assert.equal(st.removeInputs(sid, ["../../uploads/x", randomUUID()]), 0);
    assert.equal(st.removeInputs(sid, ids.slice(0, 2)), 2);
    const s = st.loadSession(sid, false)!;
    assert.deepEqual(s.files.map((f) => f.id), [ids[2]]);
    assert.equal(fs.existsSync(path.join(st.TMP_DIR, sid, "in", ids[0])), false);
    assert.equal(fs.existsSync(path.join(st.TMP_DIR, sid, "in", ids[2])), true);
    const o1 = st.writeOutput(sid, { name: "r.pdf", kind: "pdf", action: "merge", model: {} }, new Uint8Array([1, 2, 3]));
    const o2 = st.writeOutput(sid, { name: "r.pdf", kind: "pdf", action: "merge", model: {}, group: o1.group }, new Uint8Array([4]));
    assert.equal(o2.version, 2);
    assert.equal(st.removeOutput(sid, o1.id), true);
    assert.equal(st.removeOutput(sid, o1.id), false);
    assert.equal(st.readOutput(sid, o1.id), null);
    assert.deepEqual(st.loadSession(sid, false)!.outputs.map((o) => o.id), [o2.id]);
    assert.deepEqual(fs.readdirSync(UPLOAD_DIR).sort(), before);
  } finally { st.deleteSession(sid); }
});

test("Knjižnica predlog: nalaganje, zaznava polj, uporaba prek templateId (izvirnik ostane), brisanje", async () => {
  const fs = await import("node:fs");
  const path = await import("node:path");
  const { randomUUID } = await import("node:crypto");
  const T = await import("../src/lib/assistant/templates.ts");
  const st = await import("../src/lib/assistant/store.ts");
  const { executeModel, pickLibraryTemplate } = await import("../src/lib/assistant/orchestrator.ts");

  // zavrne napačne datoteke
  await assert.rejects(T.addTemplate({ filename: "ponudba.pdf", buf: Buffer.from("PK..") }), /\.docx/);
  await assert.rejects(T.addTemplate({ filename: "ponudba.docx", buf: Buffer.from("%PDF-1.7 ...") }), /veljaven Word/);
  await assert.rejects(T.addTemplate({ filename: "ponudba.docx", buf: Buffer.alloc(0) }), /prazna/);

  const orig = await sampleDocx();
  const t = await T.addTemplate({ filename: "../../Ponudba_DGD.docx", name: "Ponudba za DGD – standardna", category: "Ponudba", buf: orig });
  const sid = randomUUID();
  try {
    assert.equal(t.filename, "Ponudba_DGD.docx", "brez poti v imenu");
    assert.equal(t.category, "Ponudba");
    for (const p of ["[NAROČNIK]", "[PARCELA]", "{{datum}}"]) assert.ok(t.placeholders.includes(p), `manjka polje ${p}: ${t.placeholders.join(", ")}`);
    assert.ok(!t.placeholders.includes("[Glava]"));
    assert.ok(t.extractedPreview.length > 0 && t.extractedPreview.length <= 400);
    assert.ok(T.listTemplates().some((x) => x.id === t.id));
    assert.ok(T.templateCatalog().includes(t.id) && T.templateCatalog().includes("[NAROČNIK]"));
    const other = await T.addTemplate({ filename: "x.docx", category: "Neznano", buf: orig });
    assert.equal(other.category, "Drugo");
    T.deleteTemplate(other.id);

    // demo izbor po ukazu
    assert.equal(pickLibraryTemplate("Iz teh PDF-jev izpolni našo predlogo za DGD ponudbo", [t])?.id, t.id);
    assert.equal(pickLibraryTemplate("preimenuj datoteke", [t]), null);

    // uporaba prek templateId: kopija v sejo + dopolnitev
    st.loadSession(sid);
    const f = await T.importTemplate(sid, t.id);
    assert.ok(f && f.origin === "predloga" && f.kind === "docx");
    const r = await executeModel(sid, { type: "docx_update", templateFileId: f!.id, templateName: f!.name,
      replacements: [{ find: "[NAROČNIK]", replace: "Kovinarstvo Štajerska d.o.o." }, { find: "[PARCELA]", replace: "412/3" }], inserts: [] }, "Ponudba DGD.docx", "update_existing_docx");
    const out = st.readOutput(sid, r.output.id)!;
    const text = await docxText(out);
    assert.ok(text.includes("Kovinarstvo Štajerska d.o.o.") && text.includes("412/3"), text);
    const zipOut = await JSZip.loadAsync(out), zipOrig = await JSZip.loadAsync(orig);
    assert.deepEqual(await zipOut.file("word/media/logo.png")!.async("uint8array"), await zipOrig.file("word/media/logo.png")!.async("uint8array"), "logotip ohranjen");
    assert.deepEqual(T.readTemplate(t.id), orig, "izvirna predloga v knjižnici se ne spremeni");

    // brisanje
    assert.equal(T.deleteTemplate(t.id), true);
    assert.equal(T.deleteTemplate(t.id), false);
    assert.equal(T.getTemplate(t.id), null);
    assert.equal(fs.existsSync(path.join(T.TEMPLATES_DIR, t.id + ".docx")), false);
    assert.equal(await T.importTemplate(sid, t.id), null);
  } finally { T.deleteTemplate(t.id); st.deleteSession(sid); }
});

test("Parcela v vsebini dokumenta s poševnico, datum v slovenski obliki", async () => {
  const { parcelSlash, todaySl } = await import("../src/lib/assistant/orchestrator.ts");
  assert.equal(parcelSlash("[PARCELA]", "412-3"), "412/3");
  assert.equal(parcelSlash("Parcelna številka", "412-3 in 1203-12"), "412/3 in 1203/12");
  assert.equal(parcelSlash("[NAROČNIK]", "Dom 12-3"), "Dom 12-3", "samo pri parcelah");
  assert.equal(parcelSlash("[PARCELA]", "2026-12-03"), "2026-12-03", "datum ni parcela");
  assert.equal(todaySl(new Date(2026, 11, 4)), "4. 12. 2026");
});

test("update_existing_docx: strežnik blokira izmišljene cene, cena iz ukaza ostane (2.400,00 €)", async () => {
  const { guardDocxPrices, knownNumbers } = await import("../src/lib/assistant/orchestrator.ts");
  // Word mušter s cenovnimi polji (pri PZI je EUR že v predlogi)
  const z = await JSZip.loadAsync(await sampleDocx());
  z.file("word/document.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>` +
    `<w:p><w:r><w:t>Naročnik: [NAROČNIK]</w:t></w:r></w:p>` +
    `<w:tbl><w:tr><w:tc><w:p><w:r><w:t>DGD</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>[CENA_DGD]</w:t></w:r></w:p></w:tc></w:tr>` +
    `<w:tr><w:tc><w:p><w:r><w:t>PZI</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t xml:space="preserve">[CENA_PZI] EUR</w:t></w:r></w:p></w:tc></w:tr>` +
    `<w:tr><w:tc><w:p><w:r><w:t>SKUPAJ</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>[SKUPAJ]</w:t></w:r></w:p></w:tc></w:tr></w:tbl>` +
    `<w:p><w:r><w:t>DDV: [DDV]</w:t></w:r></w:p><w:p><w:r><w:t>Lep pozdrav</w:t></w:r></w:p></w:body></w:document>`);
  const tpl = await z.generateAsync({ type: "nodebuffer" });
  const tplText = await docxText(tpl);
  const fill = async (prompt: string, reps: { find: string; replace: string }[], inserts: { afterText?: string | null; table?: string[][] | null }[] = []) => {
    const warnings: string[] = [];
    const g = guardDocxPrices(reps, inserts, knownNumbers([prompt]), warnings, tplText);
    const out = await updateExistingDocx(tpl, g.replacements, g.inserts);
    return { g, warnings, text: await docxText(out.buf) };
  };

  // 1) AI si izmisli ceno brez cenika/ukaza → blokirano + opozorilo
  const a = await fill("Izpolni ponudbo za DGD za naročnika Lesarstvo Kamnik.", [
    { find: "[NAROČNIK]", replace: "Lesarstvo Kamnik d.o.o." },
    { find: "[CENA_DGD]", replace: "2.850,00 €" },
    { find: "[SKUPAJ]", replace: "2850" },
  ]);
  assert.equal(a.g.replacements.find((r) => r.find === "[CENA_DGD]")!.replace, "");
  assert.equal(a.g.replacements.find((r) => r.find === "[SKUPAJ]")!.replace, "");
  assert.equal(a.g.replacements.find((r) => r.find === "[NAROČNIK]")!.replace, "Lesarstvo Kamnik d.o.o.", "ne-cenovna polja ostanejo");
  assert.ok(a.warnings.some((w) => w.includes("[CENA_DGD]") && /ročno/.test(w)), a.warnings.join(" | "));
  assert.ok(!a.text.includes("2.850") && !a.text.includes("2850"), "izmišljena cena ne sme biti v .docx");
  assert.ok(!a.text.includes("[CENA_DGD]") && a.text.includes("Lesarstvo Kamnik d.o.o."), a.text);

  // 2) Uporabnik poda ceno za DGD, za PZI ne → DGD ostane (slovenski zapis), PZI prazen, seštevek iz dovoljenih cen ostane
  const b = await fill("Izpolni mušter. Cena za DGD je 2.400 EUR.", [
    { find: "[CENA_DGD]", replace: "2400" },
    { find: "[CENA_PZI]", replace: "3.100" },
    { find: "[SKUPAJ]", replace: "2.400,00 €" },
    { find: "[DDV]", replace: "22 %" },
  ], [{ afterText: "Lep pozdrav", table: [["Postavka", "Cena brez DDV"], ["PID", "1.200,00 €"], ["DGD", "2.400,00 €"]] }]);
  const rep = (f: string) => b.g.replacements.find((r) => r.find === f)!.replace;
  assert.equal(rep("[CENA_DGD]"), "2.400,00 €");
  assert.equal(rep("[CENA_PZI]"), "", "PZI cena ni bila podana");
  assert.equal(rep("[SKUPAJ]"), "", "PZI nima cene → SKUPAJ ostane prazen (delni znesek ni končna cena)");
  assert.equal(rep("[DDV]"), "22 %", "odstotek DDV ni cena");
  assert.deepEqual(b.g.inserts[0].table, [["Postavka", "Cena brez DDV"], ["PID", ""], ["DGD", "2.400,00 €"]], "izmišljena cena v vstavljeni tabeli je odstranjena");
  assert.ok(b.warnings.some((w) => w.includes("Cene niso bile podane") && w.includes("[CENA_PZI]") && !w.includes("[CENA_DGD]")), b.warnings.join(" | "));
  assert.ok(b.warnings.some((w) => w.startsWith("Seštevek") && w.includes("[SKUPAJ]") && w.includes("manjka: »[CENA_PZI]«")), b.warnings.join(" | "));
  assert.ok(b.text.includes("2.400,00 €") && !b.text.includes("3.100") && !b.text.includes("1.200"), b.text);
  assert.equal((b.text.match(/2\.400,00 €/g) || []).length, 2, "2.400,00 € samo pri DGD (in v vstavljeni tabeli), ne kot SKUPAJ");

  // 3) AI cene PZI sploh ne vpiše (polje izpusti) → SKUPAJ vseeno prazen
  const c = await fill("Cena za DGD je 2.400 EUR.", [{ find: "[CENA_DGD]", replace: "2400" }, { find: "SKUPAJ", replace: "2.400,00 €" }]);
  assert.equal(c.g.replacements[1].replace, "", "izpuščena postavka [CENA_PZI] iz predloge → brez seštevka");

  // 4) cene za VSE postavke podane → SKUPAJ in DDV se zapišeta
  const d = await fill("Cena za DGD je 2.400 EUR, za PZI pa 3.100 EUR.", [
    { find: "[CENA_DGD]", replace: "2400" }, { find: "[CENA_PZI]", replace: "3.100" },
    { find: "[SKUPAJ]", replace: "5.500,00 €" }, { find: "[DDV]", replace: "1.210,00 €" },
  ], [{ afterText: "Lep pozdrav", table: [["Postavka", "Cena"], ["DGD", "2.400,00 €"], ["PZI", ""], ["Skupaj", "2.400,00 €"]] }]);
  const repD = (f: string) => d.g.replacements.find((r) => r.find === f)!.replace;
  assert.equal(repD("[CENA_DGD]"), "2.400,00 €");
  assert.equal(repD("[CENA_PZI]"), "3.100,00", "€ je že v predlogi za [CENA_PZI]");
  assert.equal(repD("[SKUPAJ]"), "5.500,00 €", "vse postavke imajo ceno → seštevek ostane");
  assert.equal(repD("[DDV]"), "1.210,00 €", "DDV od vsote dovoljenih cen");
  assert.deepEqual(d.g.inserts[0].table![3], ["Skupaj", ""], "v vstavljeni tabeli PZI nima cene → vrstica Skupaj prazna");
  assert.ok(!d.warnings.some((w) => w.includes("[SKUPAJ]")), d.warnings.join(" | "));
});

test("E-pošta: uvoz .eml (POST /api/emails/import) – glava, šumniki, besedilo, priloge, zavrnitve", () => {
  const pdf = Buffer.from("%PDF-1.7 testna priloga");
  const eml = [
    'From: "Janez Kovač" <janez.kovac@lesarstvo-kamnik.si>',
    "To: INPRO GROUP <info@inpro.si>",
    "Cc: Petra Šuštar <petra@lesarstvo-kamnik.si>",
    "Subject: =?UTF-8?B?" + Buffer.from("Povpraševanje – hala Mengeš, parc. 514/2").toString("base64") + "?=",
    "Date: Wed, 03 Dec 2026 09:15:00 +0100",
    "MIME-Version: 1.0",
    'Content-Type: multipart/mixed; boundary="MEJA"',
    "",
    "--MEJA",
    "Content-Type: text/plain; charset=utf-8",
    "Content-Transfer-Encoding: quoted-printable",
    "",
    "Pozdravljeni, prosimo za ponudbo za DGD. Lep pozdrav, Janez Kova=C4=8D",
    "--MEJA",
    'Content-Type: application/pdf; name="Lokacijska_informacija.pdf"',
    'Content-Disposition: attachment; filename="../../Lokacijska_informacija.pdf"',
    "Content-Transfer-Encoding: base64",
    "",
    pdf.toString("base64"),
    "--MEJA--",
    "",
  ].join("\r\n");
  const e = readEmailImport("Povprasevanje.eml", Buffer.from(eml, "utf8"));
  assert.equal(e.fromName, "Janez Kovač");
  assert.equal(e.fromAddress, "janez.kovac@lesarstvo-kamnik.si");
  assert.match(e.to, /info@inpro\.si/);
  assert.match(e.cc, /Petra Šuštar/);
  assert.equal(e.subject, "Povpraševanje – hala Mengeš, parc. 514/2");
  assert.equal(e.dateIso, "2026-12-03T08:15:00.000Z");
  assert.equal(e.body, "Pozdravljeni, prosimo za ponudbo za DGD. Lep pozdrav, Janez Kovač");
  assert.deepEqual(e.attachments, [{ name: "Lokacijska_informacija.pdf", size: pdf.length, type: "application/pdf" }], "ime priloge brez poti");
  // AI Asistent bere isto sporočilo z istim bralnikom
  assert.match(emlText(Buffer.from(eml, "utf8")), /Zadeva: Povpraševanje – hala Mengeš[\s\S]*Priloge: Lokacijska_informacija\.pdf[\s\S]*Janez Kovač$/);

  // zavrnitve: napačna končnica, prazna datoteka, ni e-pošta, prevelika datoteka
  assert.throws(() => readEmailImport("sporocilo.pdf", Buffer.from(eml)), (err: Error & { status?: number }) => err.status === 415 && /\.eml/.test(err.message));
  assert.throws(() => readEmailImport("prazno.eml", Buffer.alloc(0)), (err: Error & { status?: number }) => err.status === 400);
  assert.throws(() => readEmailImport("besedilo.eml", Buffer.from("samo nekaj besedila brez glave")), (err: Error & { status?: number }) => err.status === 415);
  assert.throws(() => readEmailImport("veliko.eml", Buffer.alloc(25 * 1024 * 1024 + 1, 65)), (err: Error & { status?: number }) => err.status === 413);
});

test("Cenovno varovalo: popis količin (320 m³) ni cenik, pravi cenik je", async () => {
  const { guardDocxPrices, knownNumbers, isPriceSource } = await import("../src/lib/assistant/orchestrator.ts");
  const xlsx = async (rows: (string | number)[][]) => {
    const wb = new ExcelJS.Workbook(); const ws = wb.addWorksheet("List1");
    rows.forEach((r) => ws.addRow(r));
    return Buffer.from(await wb.xlsx.writeBuffer());
  };
  const popisName = "05_Popis_kolicin_hala_H1.xlsx";
  const popis = (await parseFile(popisName, await xlsx([["Zap.", "Postavka / Opis del", "Enota", "Količina", "Opomba"],
    [1, "Izkop gradbene jame", "m³", 320, "Po geomehanskem poročilu"], [2, "AB temeljna plošča C30/37", "m³", 118.5, "Debelina 25 cm"]]))).text;
  const cenikXlsx = (await parseFile("Storitve_2026.xlsx", await xlsx([["Storitev", "Cena brez DDV"], ["DGD", 2400], ["PZI", 3100]]))).text;
  const cenikCsv = (await parseFile("tarife.csv", Buffer.from("Storitev;Znesek\nPID;1.200,00 €\n"))).text;

  assert.equal(isPriceSource({ name: popisName, kind: "xlsx" }, popis), false, "popis količin ni vir cen");
  assert.equal(isPriceSource({ name: "Storitve_2026.xlsx", kind: "xlsx" }, cenikXlsx), true, "stolpec »Cena« → cenik");
  assert.equal(isPriceSource({ name: "tarife.csv", kind: "csv" }, cenikCsv), true, "znesek z € → cenik");
  assert.equal(isPriceSource({ name: "Cenik_INPRO.pdf", kind: "pdf" }, ""), true, "ime vsebuje cenik");
  assert.equal(isPriceSource({ name: "Ponudba_2025.docx", kind: "docx" }, ""), true, "ime vsebuje ponudba");
  assert.equal(isPriceSource({ name: "Lokacijska_informacija.pdf", kind: "pdf" }, "Cena: 500 EUR"), false, "navaden PDF ni cenik");

  // 320 iz popisa ne gre skozi kot cena; 2400 iz cenika gre
  const prompt = "Izpolni ponudbo za DGD iz priloženih datotek.";
  const sources = [{ name: popisName, kind: "xlsx", text: popis }, { name: "Storitve_2026.xlsx", kind: "xlsx", text: cenikXlsx }];
  const allowed = knownNumbers([prompt, ...sources.filter((s) => isPriceSource(s, s.text)).map((s) => s.text)]);
  const warnings: string[] = [];
  const g = guardDocxPrices([{ find: "[CENA_PZI]", replace: "320,00 €" }, { find: "[CENA_DGD]", replace: "2400" }, { find: "[KOLIČINA_IZKOPA]", replace: "320 m³" }], [], allowed, warnings);
  assert.equal(g.replacements[0].replace, "", "320 iz popisa količin ni dovoljena cena");
  assert.equal(g.replacements[1].replace, "2.400,00 €", "cena iz cenika je dovoljena");
  assert.equal(g.replacements[2].replace, "320 m³", "količina v ne-cenovnem polju ostane");
  assert.ok(warnings.some((w) => w.includes("[CENA_PZI]")), warnings.join(" | "));
});

test("Stanje na strežniku: GET/PUT /api/state (data/projects.json) in DELETE /api/uploads/<ime> z zaščito pred ../", async () => {
  const fs = await import("node:fs");
  const os = await import("node:os");
  const path = await import("node:path");
  const http = await import("node:http");
  const { randomUUID } = await import("node:crypto");
  const { createStore, stateApi } = await import("../server/state.ts");

  // ločena začasna mapa data/ (pravi podatki ostanejo nedotaknjeni)
  const dataDir = fs.mkdtempSync(path.join(os.tmpdir(), "inpro-state-"));
  const uploads = path.join(dataDir, "uploads");
  fs.mkdirSync(uploads);
  fs.writeFileSync(path.join(dataDir, "skrivnost.txt"), "ne briši");
  const store = createStore(dataDir);
  const server = http.createServer(async (req, res) => {
    const pathname = decodeURIComponent(new URL(req.url || "/", "http://x").pathname); // enako kot server/index.ts
    if (!(await stateApi(req, res, pathname, store))) { res.writeHead(404); res.end(); }
  });
  await new Promise<void>((r) => server.listen(0, "127.0.0.1", r));
  const base = `http://127.0.0.1:${(server.address() as { port: number }).port}`;
  const put = (body: unknown) => fetch(base + "/api/state", { method: "PUT", headers: { "Content-Type": "application/json" }, body: JSON.stringify(body) });
  const del = (name: string) => fetch(base + "/api/uploads/" + name, { method: "DELETE" });
  try {
    // prazno začetno stanje, ko datoteka še ne obstaja
    let s = await (await fetch(base + "/api/state")).json();
    assert.equal(s.rev, 0);
    assert.deepEqual([s.projects, s.documents, s.emails, s.offers], [[], [], [], []]);
    assert.equal(fs.existsSync(store.stateFile), false);

    // zapis in branje
    const fileId = randomUUID();
    fs.writeFileSync(path.join(uploads, fileId + ".pdf"), "%PDF-1.7");
    fs.writeFileSync(path.join(uploads, fileId + ".json"), JSON.stringify({ id: fileId, name: "Lokacijska.pdf", ext: "pdf" }));
    const data = {
      rev: 0,
      projects: [{ id: "PRJ-2026-0001", name: "Hala Mengeš", client: "Lesarstvo Kamnik d.o.o." }],
      documents: [{ id: "f-" + fileId, fileId, name: "Lokacijska.pdf", project: "PRJ-2026-0001" }],
      emails: [{ id: "m-1", subject: "Povpraševanje – Mengeš" }],
      offers: [{ id: "PON-2026-001", items: [{ text: "DGD", price: 2400 }] }],
      fields: { "PRJ-2026-0001": [{ key: "parcela", value: "514/2" }] }, checklist: {}, linked: { "m-1": "PRJ-2026-0001" }, merge: [],
      neznano: "zavrže se",
    };
    let r = await put(data);
    assert.equal(r.status, 200);
    assert.equal((await r.json()).rev, 1);
    s = await (await fetch(base + "/api/state")).json();
    assert.equal(s.rev, 1);
    assert.equal(s.projects[0].name, "Hala Mengeš");
    assert.equal(s.emails[0].subject, "Povpraševanje – Mengeš");
    assert.equal(s.offers[0].items[0].price, 2400);
    assert.equal(s.linked["m-1"], "PRJ-2026-0001");
    assert.equal(s.neznano, undefined, "neznani ključi se ne shranijo");
    assert.equal(JSON.parse(fs.readFileSync(store.stateFile, "utf8")).projects[0].id, "PRJ-2026-0001", "zapisano v projects.json");
    assert.deepEqual(fs.readdirSync(dataDir).filter((f) => f.endsWith(".tmp")), [], "brez osirotelih začasnih datotek");

    // sprememba v drugem oknu (zastarela različica) → 409, napačna struktura → 400, prevelik zahtevek → 413
    r = await put({ ...data, rev: 0 });
    assert.equal(r.status, 409);
    assert.equal((await r.json()).rev, 1);
    assert.equal((await put({ rev: 1, projects: "ni seznam", documents: [], emails: [], offers: [] })).status, 400);
    assert.equal((await put({ rev: 1, projects: [{ name: "brez id" }], documents: [], emails: [], offers: [] })).status, 400);
    assert.equal((await fetch(base + "/api/state", { method: "PUT", body: "{ni json" })).status, 400);
    assert.equal((await fetch(base + "/api/state", { method: "PUT", body: "x".repeat(10 * 1024 * 1024 + 10) })).status, 413);
    assert.equal((await fetch(base + "/api/state")).status, 200);
    assert.equal(JSON.parse(fs.readFileSync(store.stateFile, "utf8")).rev, 1, "neveljavni zahtevki ne spremenijo datoteke");

    // brisanje: zavrnitev ../ in tujih imen; datoteka v uporabi → 409; sicer izbrisana
    for (const bad of ["..%2Fskrivnost.txt", "..%2F..%2Fpackage.json", "%2e%2e%2fskrivnost.txt", "skrivnost.txt", fileId + ".pdf%2F..%2F..%2Fskrivnost.txt", fileId + "..pdf", "..", "%5c..%5cskrivnost.txt"]) {
      const res = await del(bad);
      assert.ok([400, 404].includes(res.status), `${bad} → ${res.status}`);
    }
    assert.throws(() => store.deleteUpload("../skrivnost.txt"), /Neveljavno ime/);
    assert.ok(fs.existsSync(path.join(dataDir, "skrivnost.txt")), "datoteka zunaj data/uploads ostane");
    assert.equal((await del(fileId)).status, 409, "datoteko še uporablja dokument");
    assert.ok(fs.existsSync(path.join(uploads, fileId + ".pdf")));
    r = await put({ ...data, rev: 1, documents: [] });
    assert.equal(r.status, 200);
    r = await del(fileId + ".pdf");
    assert.equal(r.status, 200);
    assert.deepEqual((await r.json()).removed.sort(), [fileId + ".json", fileId + ".pdf"]);
    assert.deepEqual(fs.readdirSync(uploads), [], "datoteka in opis sta izbrisana");
    assert.equal((await del(fileId)).status, 404);
    assert.equal((await fetch(base + "/api/uploads/" + fileId)).status, 405, "samo DELETE");

    // poškodovana datoteka se ne prepiše brez sledu
    fs.writeFileSync(store.stateFile, "{poškodovano");
    s = await (await fetch(base + "/api/state")).json();
    assert.equal(s.rev, 0);
    assert.ok(fs.readdirSync(dataDir).some((f) => f.startsWith("projects.json.poskodovano-")));
  } finally {
    server.close();
    fs.rmSync(dataDir, { recursive: true, force: true });
  }
});

/** Zažene pravi strežnik na prostih vratih z ločeno podatkovno mapo (brez AI ključa). */
async function withServer(fn: (port: number, cookie: string) => Promise<void>, dataName = "streznik", nodeEnv = "test", accessCode = "inpro-test-access-code-2026"): Promise<void> {
  const { spawn } = await import("node:child_process");
  const net = await import("node:net");
  const path = await import("node:path");
  const port = await new Promise<number>((resolve) => { const s = net.createServer().listen(0, "127.0.0.1", () => { const p = (s.address() as { port: number }).port; s.close(() => resolve(p)); }); });
  const child = spawn(process.execPath, [path.join(import.meta.dirname, "..", "server", "index.ts")], {
    env: { ...process.env, PORT: String(port), NODE_ENV: nodeEnv, ACCESS_CODE: accessCode,
      SESSION_SECRET: "inpro-test-session-secret-0123456789-abcdefgh", INPRO_DATA_DIR: path.join(TEST_DATA_DIR, dataName), GEMINI_API_KEY: "" },
    stdio: ["ignore", "pipe", "pipe"] });
  try {
    await new Promise<void>((resolve, reject) => {
      let log = "";
      const timer = setTimeout(() => reject(new Error("Strežnik se ni zagnal: " + log)), 15_000);
      const onData = (c: Buffer) => { log += c; if (log.includes("localhost:" + port)) { clearTimeout(timer); resolve(); } };
      child.stdout.on("data", onData); child.stderr.on("data", onData);
      child.on("exit", () => { clearTimeout(timer); reject(new Error("Strežnik se je ustavil: " + log)); });
    });
    const base = `http://127.0.0.1:${port}`;
    const requestOrigin = `${nodeEnv === "production" ? "https" : "http"}://127.0.0.1:${port}`;
    const login = await nativeFetch(base + "/api/auth/login", {
      method: "POST", redirect: "manual", headers: { Origin: requestOrigin, "Content-Type": "application/x-www-form-urlencoded" },
      body: new URLSearchParams({ code: accessCode }),
    });
    if (login.status !== 303) throw new Error(`Testna prijava ni uspela: ${login.status}`);
    const setCookie = login.headers.get("set-cookie") || "";
    if (nodeEnv === "production") assert.match(setCookie, /; Secure(?:;|$)/);
    const cookie = setCookie.split(";")[0];
    if (!cookie) throw new Error("Strežnik ni izdal sejnika za test.");
    const previousFetch = globalThis.fetch;
    globalThis.fetch = (async (input: RequestInfo | URL, init?: RequestInit): Promise<Response> => {
      const inputUrl = typeof input === "string" ? input : input instanceof URL ? input.href : input.url;
      let url: URL;
      try { url = new URL(inputUrl, base); } catch { return nativeFetch(input, init); }
      if (url.origin !== base) return nativeFetch(input, init);
      const headers = new Headers(input instanceof Request ? input.headers : undefined);
      new Headers(init?.headers).forEach((value, key) => headers.set(key, value));
      headers.set("Cookie", cookie);
      const method = (init?.method || (input instanceof Request ? input.method : "GET")).toUpperCase();
      if (["POST", "PUT", "PATCH", "DELETE"].includes(method)) headers.set("Origin", requestOrigin);
      return nativeFetch(input, { ...init, headers });
    }) as typeof fetch;
    try { await fn(port, cookie); }
    finally { globalThis.fetch = previousFetch; }
  } finally {
    const done = new Promise((r) => child.once("exit", r));
    if (child.exitCode == null && child.kill()) await done;
  }
}

test("P0-1: strežnik ne izda .env.local (%5C, .., dvojno kodiranje), zavrne tuj Host, pošlje varnostne glave", async () => {
  const http = await import("node:http");
  await withServer(async (port, cookie) => {
    // surova zahteva (fetch bi pot z .. sam popravil in ne dovoli glave Host)
    const raw = (p: string, host = "localhost:" + port) => new Promise<{ status: number; body: string; headers: Record<string, unknown> }>((resolve, reject) => {
      http.get({ host: "127.0.0.1", port, path: p, headers: { Host: host, Cookie: cookie } }, (res) => {
        let body = ""; res.on("data", (c) => { body += c; }); res.on("end", () => resolve({ status: res.statusCode!, body, headers: res.headers }));
      }).on("error", reject);
    });
    for (const p of ["/dokumenti/x%5C..%5C..%5C.env.local", "/dokumenti/x%5c..%5c..%5c.env.example", "/dokumenti/..%5C.env.local", "/..%2f.env.local",
      "/dokumenti/x%255C..%255C..%255C.env.example", "/dokumenti/x\\..\\..\\.env.example", "/dokumenti/../.env.example", "/dokumenti/%2e%2e/.env.example",
      "/.env.local", "/.env", "/package.json", "/server/index.ts", "/dokumenti/x%5C..%5C..%5Cserver%5Cconfig.ts", "/dokumenti/x%5C..%5C..%5Cpackage.json",
      "/data/projects.json", "/node_modules/zod/package.json", "/.git/config", "/dokumenti/%00", "/dokumenti/Dokumenti.html::$DATA", "/dokumenti/%zz"]) {
      const r = await raw(p);
      assert.ok([400, 404].includes(r.status), `${p} → ${r.status}`);
      assert.ok(!/GEMINI_|AI_PROVIDER|findRoot|"dependencies"/.test(r.body), `${p} je izdal vsebino`);
    }
    for (const h of ["evil.example.com", "evil.example.com:" + port, "localhost.evil.com", "127.0.0.1.evil.com", "192.168.1.5:" + port, "evil@localhost"]) {
      for (const p of ["/", "/api/state", "/api/status"]) assert.equal((await raw(p, h)).status, 403, `Host ${h} ${p}`);
    }
    for (const h of ["localhost", "localhost:" + port, "127.0.0.1:" + port, "[::1]:" + port]) assert.equal((await raw("/api/status", h)).status, 200, `Host ${h}`);
    // običajne strani še delujejo; glave so na vseh odgovorih (tudi na napakah)
    for (const [p, status] of [["/", 200], ["/favicon.ico", 200], ["/stitch_projektai_workspace_design/06_dokumenti/code.html?q=a..b%5Cc", 200], ["/stitch_projektai_workspace_design/data.js", 200],
      ["/stitch_projektai_workspace_design/03_enodru_inska_hi_a_dom_ale/code.html", 200],
      ["/stitch_projektai_workspace_design/12_projektna_dokumentacija/code.html", 200],
      ["/dokumenti/Dokumenti.html", 200], ["/api/state", 200], ["/ni-strani", 404], ["/api/ni", 404]] as const) {
      const r = await raw(p);
      assert.equal(r.status, status, p);
      assert.equal(r.headers["x-content-type-options"], "nosniff", p);
      assert.equal(r.headers["x-frame-options"], "SAMEORIGIN", p);
      assert.equal(r.headers["referrer-policy"], "no-referrer", p);
      assert.equal(r.headers["permissions-policy"], "camera=(), microphone=(), geolocation=()", p);
      if (p === "/" || p.endsWith(".html")) {
        assert.match(String(r.headers["content-security-policy"]), /script-src 'self' 'nonce-/);
        if (/<script\b/i.test(r.body)) assert.match(r.body, /<script nonce="/);
        assert.doesNotMatch(r.body, /\bonclick\s*=/i, "CSP ne sme blokirati inline onclick obravnav");
      }
    }
  });
});

test("Zaklepanje aplikacije: podpisana seja, zaščita Origin, odjava in omejevanje poskusov", async () => {
  const { AccessAuth } = await import("../server/auth.ts");
  assert.throws(() => new AccessAuth("", "x".repeat(32)), /ACCESS_CODE/);
  assert.throws(() => new AccessAuth("1234567", "x".repeat(32)), /ACCESS_CODE/);
  assert.throws(() => new AccessAuth("dovolj-dolga-dostopna-koda", "kratko"), /SESSION_SECRET/);
  const auth = new AccessAuth("dovolj-dolga-dostopna-koda", "x".repeat(32));
  assert.equal(new AccessAuth("1234567", "x".repeat(32), 7).verifyCode("1234567"), true);
  assert.throws(() => new AccessAuth("1234567", "x".repeat(32), 16), /ACCESS_CODE/);
  assert.equal(auth.verifyCode("dovolj-dolga-dostopna-koda"), true);
  assert.equal(auth.verifyCode("napačna"), false);
  assert.match(auth.cookie("abc", true), /; HttpOnly; SameSite=Lax; Secure/);
  assert.doesNotMatch(auth.cookie("abc", false), /; Secure/);

  await withServer(async (port) => {
    const base = `http://127.0.0.1:${port}`;
    assert.equal((await nativeFetch(base + "/api/state")).status, 401);
    assert.match(await (await nativeFetch(base + "/")).text(), /Dostopna koda/);
    const directLogin = await nativeFetch(base + "/api/auth/login", { redirect: "manual" });
    assert.equal(directLogin.status, 303, "odpiranje prijavne poti v brskalniku preusmeri na obrazec");
    assert.equal(directLogin.headers.get("location"), "/");
    assert.deepEqual(await (await nativeFetch(base + "/api/auth/mode")).json(), { enabled: true });
    assert.equal((await nativeFetch(base + "/api/status")).status, 200);

    const form = (code: string, origin = base, next = "/") => nativeFetch(base + "/api/auth/login", {
      method: "POST", redirect: "manual", headers: { Origin: origin, "Content-Type": "application/x-www-form-urlencoded" },
      body: new URLSearchParams({ code, next }),
    });

    const opaqueSameOrigin = await nativeFetch(base + "/api/auth/login", {
      method: "POST",
      redirect: "manual",
      headers: { Origin: "null", "Sec-Fetch-Site": "same-origin", "Content-Type": "application/x-www-form-urlencoded" },
      body: new URLSearchParams({ code: "inpro-test-access-code-2026" }),
    });
    assert.equal(opaqueSameOrigin.status, 303, "Opaque Origin wird nur mit same-origin Fetch Metadata akzeptiert");
    const opaqueCrossSite = await nativeFetch(base + "/api/auth/login", {
      method: "POST",
      redirect: "manual",
      headers: { Origin: "null", "Sec-Fetch-Site": "cross-site", "Content-Type": "application/x-www-form-urlencoded" },
      body: new URLSearchParams({ code: "inpro-test-access-code-2026" }),
    });
    assert.equal(opaqueCrossSite.status, 403, "cross-site Origin null ostane zavrnjen");
    assert.equal((await form("wrong-code", "https://evil.example")).status, 403, "prijavo prepreči tuji Origin");
    assert.equal((await form("wrong-code")).status, 401);
    const login = await form("inpro-test-access-code-2026", base, "//evil.example");
    assert.equal(login.status, 303);
    assert.equal(login.headers.get("location"), "/", "prepreči preusmeritev na tuje mesto");
    const cookie = (login.headers.get("set-cookie") || "").split(";")[0];
    assert.match(login.headers.get("set-cookie") || "", /HttpOnly/);
    assert.match(login.headers.get("set-cookie") || "", /SameSite=Lax/);
    assert.equal((await nativeFetch(base + "/api/state", { headers: { Cookie: cookie } })).status, 200);

    const state = JSON.stringify({ rev: 0, projects: [], documents: [], emails: [], offers: [] });
    const crossSiteWrite = await nativeFetch(base + "/api/state", {
      method: "PUT", headers: { Cookie: cookie, Origin: "https://evil.example", "Content-Type": "application/json" }, body: state,
    });
    assert.equal(crossSiteWrite.status, 403);
    const logout = await nativeFetch(base + "/api/auth/logout", { method: "POST", headers: { Cookie: cookie, Origin: base } });
    assert.equal(logout.status, 200);
    assert.match(logout.headers.get("set-cookie") || "", /Max-Age=0/);
    assert.equal((await nativeFetch(base + "/api/state", { headers: { Cookie: cookie } })).status, 401, "odjava takoj prekliče sejo");

    for (let i = 0; i < 4; i++) assert.equal((await form("napačna-koda")).status, 401);
    const limited = await form("napačna-koda");
    assert.equal(limited.status, 429);
    assert.ok(Number(limited.headers.get("retry-after")) > 0);
    assert.equal((await form("inpro-test-access-code-2026")).status, 429, "omejitev velja tudi za pravilno kodo do izteka okna");
  });
});

test("Lokalni prijavni obrazec sprejme sedemznakovno dostopno kodo", async () => {
  await withServer(async (port) => {
    const base = `http://127.0.0.1:${port}`;
    const page = await (await nativeFetch(base + "/")).text();
    assert.match(page, /minlength="7"/);
    const response = await nativeFetch(base + "/api/auth/login", {
      method: "POST",
      redirect: "manual",
      headers: { Origin: base, "Content-Type": "application/x-www-form-urlencoded" },
      body: new URLSearchParams({ code: "1234567" }),
    });
    assert.equal(response.status, 303);
  }, "lokalna-kratka-koda", "development", "1234567");
});

test("Produkcijski strežnik: piškotek Secure in glava HSTS", async () => {
  await withServer(async (port, cookie) => {
    const response = await nativeFetch(`http://127.0.0.1:${port}/`, { headers: { Cookie: cookie } });
    assert.equal(response.status, 200);
    assert.equal(response.headers.get("strict-transport-security"), "max-age=31536000; includeSubDomains");
  }, "auth-production", "production");
});

test("P0-2: zaščiten PDF se nikoli ne združi v prazne strani (POST /api/merge in AI Asistent)", async () => {
  const fs = await import("node:fs");
  const path = await import("node:path");
  const dir = path.join(import.meta.dirname, "fixtures");
  const limited = fs.readFileSync(path.join(dir, "omejen-brez-gesla.pdf")), locked = fs.readFileSync(path.join(dir, "z-geslom.pdf"));
  const normal = Buffer.from(await createPdf({ title: "Običajen dokument", rows: [], paragraphs: ["vsebina"] }));
  const broken = Buffer.from("%PDF-1.4 pokvarjeno");
  assert.match(await pdfTextOf(limited), /412\/3/, "testni PDF se normalno odpre brez gesla");

  // AI Asistent: zaščitena in pokvarjena datoteka sta izločeni z opozorilom
  const r = await mergeParts([{ name: "omejen.pdf", buf: limited }, { name: "navaden.pdf", buf: normal }, { name: "geslo.pdf", buf: locked }, { name: "slab.pdf", buf: broken }]);
  assert.equal(r.pageCount, 1);
  assert.match(await pdfTextOf(r.pdf), /Običajen dokument/);
  assert.equal(r.warnings.length, 3);
  for (const n of ["omejen.pdf", "geslo.pdf"]) assert.ok(r.warnings.some((w) => w.includes(`»${n}«`) && /izločena/.test(w) && /zaščitena/.test(w)), n);
  assert.ok(r.warnings.some((w) => w.includes("»slab.pdf«") && /izločena/.test(w)));
  await assert.rejects(mergeParts([{ name: "omejen.pdf", buf: limited }, { name: "geslo.pdf", buf: locked }]), /Nobene strani.*omejen\.pdf.*geslo\.pdf/);

  // stran, ki se sklicuje na manjkajočo vsebino, ne sme postati prazna stran
  const { PDFName, PDFRef } = await import("pdf-lib");
  const d = await PDFDocument.create();
  d.addPage().node.set(PDFName.of("Contents"), PDFRef.of(9999));
  await assert.rejects(mergeParts([{ name: "brez-vsebine.pdf", buf: Buffer.from(await d.save()) }]), /brez-vsebine\.pdf/);

  // POST /api/merge: 422 s slovenskim sporočilom in imenom datoteke, nikoli PDF
  await withServer(async (port) => {
    const base = "http://127.0.0.1:" + port;
    const up = async (name: string, buf: Buffer) => (await (await fetch(base + "/api/upload", { method: "POST", headers: { "X-File-Name": name }, body: new Uint8Array(buf) })).json()) as { id: string };
    const merge = (items: { fileId: string; name: string }[]) => fetch(base + "/api/merge", { method: "POST", body: JSON.stringify({ name: "skupaj", items }) });
    const ok = { fileId: (await up("navaden.pdf", normal)).id, name: "navaden.pdf" };
    for (const [name, buf, re] of [["omejen.pdf", limited, /zaščitena/], ["geslo.pdf", locked, /zaščitena/], ["slab.pdf", broken, /poškodovana/]] as const) {
      const res = await merge([ok, { fileId: (await up(name, buf)).id, name }]);
      const { error } = await res.json();
      assert.equal(res.status, 422, name);
      assert.ok(error.includes(`»${name}«`) && re.test(error), error);
    }
    const res = await merge([ok]);
    assert.equal(res.status, 200);
    assert.match(await pdfTextOf(new Uint8Array(await res.arrayBuffer())), /Običajen dokument/);
  });
});

test("P0-3: cene v slovenskem zapisu (2.400 = dva tisoč štiristo), vse strani uporabljajo isto funkcijo", async () => {
  const fs = await import("node:fs");
  const path = await import("node:path");
  const vm = await import("node:vm");
  const ui = path.join(import.meta.dirname, "..", "stitch_projektai_workspace_design");
  const ctx: { INPRO_PRICE?: { parsePrice: (v: unknown, o?: { negative?: boolean }) => number | null } } = {};
  vm.runInNewContext(fs.readFileSync(path.join(ui, "price.js"), "utf8"), ctx);
  const parse = ctx.INPRO_PRICE!.parsePrice;
  for (const [s, n] of [["2.400", 2400], ["2.400,50", 2400.5], ["2,40", 2.4], ["1.250.000", 1250000], ["1.250.000,00", 1250000], ["2400,50", 2400.5], ["2400.50", 2400.5],
    ["2400", 2400], ["2.4", 2.4], ["0,5", 0.5], ["0", 0], ["2,400.50", 2400.5], ["2.400 €", 2400], ["2 400,00 EUR", 2400], ["2.400,-", 2400], ["2400,", 2400]] as const) {
    assert.equal(parse(s), n, `${s} → ${parse(s)}`);
  }
  for (const s of ["", "  ", "€", null, undefined]) assert.equal(parse(s), null);
  for (const s of ["abc", "1.2.3", "2.40.0", "2.4000", "1,2,3", "0.500", "12a", "-5"]) assert.ok(Number.isNaN(parse(s)), `${s} → ${parse(s)}`);
  assert.equal(parse("-100,50", { negative: true }), -100.5);
  for (const p of ["00_ai_asistent", "12_projektna_dokumentacija"]) {
    const html = fs.readFileSync(path.join(ui, p, "code.html"), "utf8");
    assert.ok(html.includes('src="../price.js"') && html.includes("INPRO_PRICE"), p);
  }
});

test("P0-4: ročno urejena besedila (texts) ostanejo prek PUT/GET /api/state in po ponovnem zagonu strežnika", async () => {
  const fs = await import("node:fs");
  const path = await import("node:path");
  const app = fs.readFileSync(path.join(import.meta.dirname, "..", "stitch_projektai_workspace_design", "app.js"), "utf8");
  assert.match(app, /const SHARED = \[[^\]]*"texts"/, "stran mora besedila pošiljati na strežnik");
  const lists = { projects: [], documents: [], emails: [], offers: [] };
  const texts = { "PRJ-2026-0001|Ponudba": "Rok izdelave: 60 dni.\nOpomba: čšž €", "PRJ-2026-0001|DGD": "" };
  const get = async (port: number) => (await fetch(`http://127.0.0.1:${port}/api/state`)).json();
  const put = (port: number, body: unknown) => fetch(`http://127.0.0.1:${port}/api/state`, { method: "PUT", body: JSON.stringify(body) });
  await withServer(async (port) => {
    assert.deepEqual((await get(port)).texts, {});
    assert.equal((await put(port, { rev: 0, ...lists, texts })).status, 200);
    assert.deepEqual((await get(port)).texts, texts);
    for (const bad of [[], "x", { a: 1 }, { a: null }, { a: { b: "c" } }, { "": "x" }]) assert.equal((await put(port, { rev: 1, ...lists, texts: bad })).status, 400, JSON.stringify(bad));
    assert.equal((await put(port, { rev: 1, ...lists, texts: { a: "x".repeat(100_001) } })).status, 413);
    assert.equal((await put(port, { rev: 1, ...lists })).status, 200); // stara odprta stran brez texts
    assert.deepEqual((await get(port)).texts, texts);
  }, "besedila");
  await withServer(async (port) => {
    assert.deepEqual((await get(port)).texts, texts, "po ponovnem zagonu");
    assert.equal((await put(port, { rev: 2, ...lists, texts: {} })).status, 200);
    assert.deepEqual((await get(port)).texts, {}, "uporabnik jih lahko ponastavi");
  }, "besedila");
});

test("P0-6: izbris vseh podatkov najprej ustvari varnostno kopijo; brez nje ne izbriše nič", async () => {
  const fs = await import("node:fs");
  const path = await import("node:path");
  const { createStore } = await import("../server/state.ts");
  const dataDir = path.join(TEST_DATA_DIR, "izbris"), uploads = path.join(dataDir, "uploads"), stateFile = path.join(dataDir, "projects.json");
  const id = "11111111-2222-4333-8444-555555555555", pdf = await pdfWith(1);
  const state = { projects: [{ id: "P1", name: "Hiša Čšž" }], documents: [{ id: "d1", fileId: id }], emails: [], offers: [{ id: "PON-1" }], texts: { "P1|Ponudba": "moje besedilo" } };
  await withServer(async (port) => {
    const base = "http://127.0.0.1:" + port;
    const post = (body: string, type = "application/json") => fetch(base + "/api/state/reset", { method: "POST", headers: { "Content-Type": type }, body });
    await fetch(base + "/api/state", { method: "PUT", body: JSON.stringify(state) });
    fs.writeFileSync(path.join(uploads, id + ".pdf"), pdf);
    fs.writeFileSync(path.join(uploads, id + ".json"), JSON.stringify({ id, ext: "pdf" }));
    fs.mkdirSync(path.join(dataDir, "templates"), { recursive: true });
    fs.writeFileSync(path.join(dataDir, "templates", "x.docx"), "predloga");
    const before = fs.readFileSync(stateFile, "utf8");

    // brez potrditve, brez JSON (obrazec na tuji strani) ali z GET se ne zgodi nič
    for (const r of [await post("{}"), await post("smeti"), await post('{"confirm":true}', "text/plain"), await post('{"confirm":"da"}')]) assert.equal(r.status, 400);
    assert.equal((await fetch(base + "/api/state/reset")).status, 405);
    assert.equal(fs.readFileSync(stateFile, "utf8"), before);
    assert.ok(!fs.existsSync(path.join(dataDir, "backups")));

    const r = await post('{"confirm":true}');
    assert.equal(r.status, 200);
    const j = await r.json();
    assert.match(j.backup, /^data\/backups\/backup-\d{4}-\d{2}-\d{2}_\d{2}-\d{2}-\d{2}$/);
    const dir = path.join(dataDir, "backups", path.basename(j.backup));
    assert.equal(fs.readFileSync(path.join(dir, "projects.json"), "utf8"), before);
    assert.deepEqual(fs.readFileSync(path.join(dir, "uploads", id + ".pdf")), pdf);
    assert.ok(fs.existsSync(path.join(dir, "uploads", id + ".json")));

    const s = await (await fetch(base + "/api/state")).json();
    for (const k of ["projects", "documents", "emails", "offers", "merge"]) assert.deepEqual(s[k], [], k);
    for (const k of ["fields", "checklist", "linked", "texts"]) assert.deepEqual(s[k], {}, k);
    assert.equal(s.rev, 2, "drugi odprti zavihki dobijo 409 in ne vrnejo starih podatkov");
    assert.equal((await fetch(base + "/api/state", { method: "PUT", body: JSON.stringify({ ...state, rev: 1 }) })).status, 409);
    assert.deepEqual(fs.readdirSync(uploads), []);
    assert.ok(fs.existsSync(path.join(dataDir, "templates", "x.docx")), "predloge ostanejo");
  }, "izbris");

  // dve kopiji v isti sekundi se ne prepišeta; če kopije ni mogoče ustvariti, ostane vse
  const d2 = path.join(TEST_DATA_DIR, "izbris2"), store = createStore(d2), at = new Date(2026, 11, 8, 9, 5, 7);
  store.write(state);
  assert.equal(store.reset(at).backup, "data/backups/backup-2026-12-08_09-05-07");
  store.write(state);
  assert.equal(store.reset(at).backup, "data/backups/backup-2026-12-08_09-05-07-2");
  const d3 = path.join(TEST_DATA_DIR, "izbris3"), s3 = createStore(d3);
  s3.write(state);
  fs.mkdirSync(s3.uploadDir); fs.writeFileSync(path.join(s3.uploadDir, id + ".pdf"), pdf);
  fs.writeFileSync(path.join(d3, "backups"), "datoteka namesto mape");
  assert.throws(() => s3.reset(), /ni bilo izbrisano nič/);
  assert.equal(s3.read().projects.length, 1);
  assert.ok(fs.existsSync(path.join(s3.uploadDir, id + ".pdf")));
});

// ---------- Cenovno varovalo (P0-5): pet lukenj ----------
test("P0-5/1 Word mušter: [DGD_CENA], [ENOTNA_CENA], [BREZ_DDV] … in ____ ob EUR so cenovna polja", async () => {
  const { guardDocxPrices } = await import("../src/lib/assistant/orchestrator.ts");
  const tpl = "Naročnik: [NAROČNIK]\nCena: ____ EUR\n| Postavka | Cena\n| DGD | .....\nRok: [ROK]\nPlačilo za [X1] €";
  const fields = ["[DGD_CENA]", "[ENOTNA_CENA]", "[BREZ_DDV]", "[Z_DDV]", "[ZNESEK_PZI]", "[CENA_DGD]", "[SKUPAJ]", "[STROŠEK]", "[SKUPAJ-Z-DDV]", "____", ".....", "[X1]"];
  for (const find of fields) for (const replace of ["9999", "9.999,00 €", "9999 evrov"]) {
    const w: string[] = [];
    const g = guardDocxPrices([{ find, replace }, { find: "[ROK]", replace: "30 dni" }, { find: "[PARCELA]", replace: "412/3" }], [], new Set(), w, tpl);
    assert.equal(g.replacements[0].replace, "", `${find} ← ${replace}`);
    assert.ok(w.some((x) => x.includes(find) && /ročno/.test(x)), `${find}: ${w.join(" | ")}`);
    assert.deepEqual(g.replacements.slice(1).map((r) => r.replace), ["30 dni", "412/3"], "ostala polja ostanejo");
  }
  // polja, ki niso ob ceni, ostanejo
  assert.equal(guardDocxPrices([{ find: "____", replace: "412" }], [], new Set(), [], "Parcela: ____").replacements[0].replace, "412");
  for (const find of ["[OCENA_STANJA]", "[CENTER]", "[ID_ZA_DDV]"])
    assert.equal(guardDocxPrices([{ find, replace: "5" }], [], new Set(), []).replacements[0].replace, "5", find);
  // vstavljeno besedilo in tabela brez cenovne glave
  const g = guardDocxPrices([], [{ paragraphs: ["Cena znaša 5000.", "Rok je 30 dni od 05.12.2026."], table: [["DGD", "5000"], ["Rok", "30 dni"]] }], new Set(), []);
  assert.deepEqual(g.inserts[0], { paragraphs: ["Cena znaša ____.", "Rok je 30 dni od 05.12.2026."], table: [["DGD", ""], ["Rok", "30 dni"]] });
  // DDV: toleranca ±0,02 €
  const vat = (ddv: string) => guardDocxPrices([{ find: "[CENA_DGD]", replace: "1000" }, { find: "[DDV]", replace: ddv }], [], new Set([100000]), []).replacements[1].replace;
  assert.equal(vat("220,02"), "220,02 €");
  assert.equal(vat("219,98"), "219,98 €");
  assert.equal(vat("220,03"), "");
});

test("P0-5/2 Nov PDF/Word: izmišljena cena v naslovu, vrstici ali odstavku je odstranjena", () => {
  const w: string[] = [];
  const d = guardDocument({ title: "Ponudba 8.000 €", paragraphs: ["Skupna cena izdelave znaša 3.500 €.", "Honorar je 4200 evrov, rok 30 dni.", "Parcela 412/3, 480 m², datum 05.12.2026, DDV 22 %."],
    rows: [{ label: "Cena", value: "5000" }, { label: "Površina", value: "480 m²" }], items: null }, new Set(), w);
  assert.equal(d.title, "Ponudba ____ €");
  assert.deepEqual(d.paragraphs, ["Skupna cena izdelave znaša ____ €.", "Honorar je ____ evrov, rok 30 dni.", "Parcela 412/3, 480 m², datum 05.12.2026, DDV 22 %."]);
  assert.deepEqual(d.rows.map((r) => r.value), ["", "480 m²"]);
  assert.ok(w.some((x) => /niso bile podane/.test(x) && /ročno/.test(x)), w.join(" | "));
  // podane cene ostanejo, tudi znesek z DDV
  const w2: string[] = [];
  const e = guardDocument({ title: "Ponudba", rows: [], paragraphs: ["Cena je 3.500 €, z DDV 4.270,00 €."], items: [{ text: "DGD", price: 3500 }] }, new Set([350000]), w2);
  assert.deepEqual(e.paragraphs, ["Cena je 3.500 €, z DDV 4.270,00 €."]);
  assert.deepEqual(w2, []);
});

test("P0-5/3 Excel: izmišljena cena v »Cena brez DDV« je izpraznjena, količina 320 ostane", async () => {
  const { guardSheet } = await import("../src/lib/assistant/orchestrator.ts");
  const sheet = () => ({ name: "Popis", columns: [{ header: "Opis" }, { header: "Enota" }, { header: "Količina", type: "number" as const }, { header: "Cena brez DDV", type: "number" as const }],
    rows: [["Izkop", "m³", 320, 4500], ["Beton", "m³", 118.5, "1.200,00"], ["Pavšal 700 EUR", "kom", 1, null]] });
  const w: string[] = [];
  assert.deepEqual(guardSheet(sheet(), new Set(), w).rows, [["Izkop", "m³", 320, null], ["Beton", "m³", 118.5, null], ["Pavšal ____ EUR", "kom", 1, null]]);
  assert.ok(w.some((x) => x.includes("Cena brez DDV") && /ročno/.test(x)), w.join(" | "));
  assert.equal(guardSheet(sheet(), new Set([450000]), []).rows[0][3], 4500, "podana cena ostane");
  const one = (header: string, v: number) => guardSheet({ name: "x", columns: [{ header: "Opis" }, { header }], rows: [["a", v]] }, new Set(), []).rows[0][1];
  for (const h of ["ENOTNA_CENA", "Znesek", "Vrednost del", "DDV", "Skupaj", "EUR", "Cena/m2 (€)", "Honorar", "Strošek", "STROSEK_DEL"]) assert.equal(one(h, 999), null, h);
  for (const h of ["Količina", "Površina (m²)", "Ocena", "Skupaj m³", "Rok (dni)", "Masa (t)"]) assert.equal(one(h, 320), 320, h);
});

test("P0-5/4 Ukaz: parcela, površina, rok, datum in odstotek niso dovoljene cene", async () => {
  const { promptPrices } = await import("../src/lib/assistant/orchestrator.ts");
  const p = (s: string) => [...promptPrices(s)].map((c) => c / 100).sort((a, b) => a - b);
  assert.deepEqual(p("Pripravi ponudbo za parcelo 412, površina 480 m2, rok 30 dni"), []);
  assert.deepEqual(p("Parcela 514/2, dne 05.12.2026, 22 % DDV, 3 objekti, 2 meseca, 40 ur"), []);
  assert.deepEqual(p("Cena za parcelo 412 in 514/2 z 480 m² v 30 dneh + 22 % DDV je 2.400 EUR do 05.12.2026."), [2400]);
  assert.deepEqual(p("Cena za DGD je 2.400 EUR, za PZI pa 3.100 EUR."), [2400, 3100]);
  assert.deepEqual(p("za DGD je 2400, za PZI pa 3100"), [2400, 3100]);
  assert.deepEqual(p("Honorar znaša 1 500 evrov"), [1500]);
  assert.deepEqual(p("DGD stane 1.800,50. Parcela 412."), [1800.5]);
  assert.deepEqual(p("€ 900 za PID"), [900]);
});

test("P0-5/5 ocena_stanja.pdf ni cenik: 1.500 v cenovnem polju je blokirano", async () => {
  const { guardDocxPrices, isPriceSource, knownNumbers, promptPrices } = await import("../src/lib/assistant/orchestrator.ts");
  for (const name of ["ocena_stanja.pdf", "procena_vrednosti.pdf", "scena.jpg", "Center.pdf"]) assert.equal(isPriceSource({ name, kind: "pdf" }, "Znesek 1.500 €"), false, name);
  for (const name of ["cenik_2026.pdf", "Cenik2026.pdf", "nase-cene.pdf", "Ponudba.DGD.pdf", "price list.pdf"]) assert.equal(isPriceSource({ name, kind: "pdf" }, ""), true, name);
  const f = { name: "ocena_stanja.pdf", kind: "pdf", text: "Ocenjeno: 1.500" };
  const allowed = new Set([...promptPrices("Izpolni ponudbo."), ...knownNumbers(isPriceSource(f, f.text) ? [f.text] : [])]);
  const w: string[] = [];
  assert.equal(guardDocxPrices([{ find: "[CENA_DGD]", replace: "1.500" }], [], allowed, w).replacements[0].replace, "");
  assert.ok(w.some((x) => x.includes("[CENA_DGD]")));
});

test("Gemini: plačljivi način je privzet, premor pod 1 s, hitri ponovni poskusi; varčni ostane 12 s", async () => {
  const { GAP_MS, BACKOFF_MS, geminiJson } = await import("../server/gemini.ts");
  assert.ok(GAP_MS.paid >= 300 && GAP_MS.paid < 1000, "premor paid");
  assert.equal(GAP_MS.free, 12_000);
  assert.deepEqual(BACKOFF_MS.paid, [1000, 3000]);

  const realFetch = globalThis.fetch, realTimeout = globalThis.setTimeout;
  const sleeps: number[] = [];
  let urls: string[] = [], status = 200, waits = 0, fail: Error | null = null;
  const run = async (tier: "paid" | "free") => {
    urls = []; sleeps.length = 0; waits = 0;
    return geminiJson([], { tier, onWait: () => waits++ }).then(() => "ok", (e: Error) => e.message);
  };
  try {
    globalThis.fetch = (async (u: string) => {
      urls.push(String(u)); if (fail) throw fail;
      return status === 200 ? new Response(JSON.stringify({ candidates: [{ content: { parts: [{ text: "{}" }] } }] })) : new Response("busy", { status });
    }) as typeof fetch;
    // čakanja se samo zabeležijo
    globalThis.setTimeout = ((fn: () => void, ms?: number) => { sleeps.push(ms ?? 0); return realTimeout(fn, 0); }) as typeof setTimeout;

    assert.equal(await run("paid"), "ok");
    assert.deepEqual(sleeps, [], "pred prvim klicem ni čakanja");
    assert.equal(await run("paid"), "ok");
    assert.ok(sleeps.every((ms) => ms < 1000) && Number(waits) === 0, `zaporedna klica: ${sleeps}`);
    assert.equal(await run("free"), "ok");
    assert.ok(sleeps[0] > 10_000 && Number(waits) === 1, `varčni način čaka: ${sleeps}`);

    for (const code of [429, 503]) {
      status = code;
      const msg = await run("paid");
      assert.match(msg, code === 429 ? /kvota/ : /preobremenjen/);
      assert.equal(urls.length, 3, "največ 3 poskusi");
      assert.deepEqual(sleeps.filter((ms) => ms >= 1000), [1000, 3000]);
      assert.ok(!urls[2].includes(urls[0].split("/models/")[1]), "zadnji poskus na rezervnem modelu");
    }
    fail = Object.assign(new Error("x"), { name: "TimeoutError" });
    assert.match(await run("paid"), /ni odgovoril pravočasno/);
    assert.equal(urls.length, 1, "po poteku časa brez ponovnih poskusov");
  } finally { globalThis.fetch = realFetch; globalThis.setTimeout = realTimeout; }
});

test("GEMINI_TIER: /api/status vrne paid (privzeto) ali free", async () => {
  const before = process.env.GEMINI_TIER;
  try {
    for (const [value, expected] of [["paid", "paid"], ["", "paid"], ["free", "free"]]) {
      process.env.GEMINI_TIER = value;
      await withServer(async (port) => {
        const s = await (await fetch(`http://localhost:${port}/api/status`)).json() as { tier: string };
        assert.equal(s.tier, expected, `GEMINI_TIER=${value}`);
      }, "tier");
    }
  } finally { if (before == null) delete process.env.GEMINI_TIER; else process.env.GEMINI_TIER = before; }
});

test("sanitizeAssistantText: odstrani notranja imena dejanj, ID-je, sheme in null/undefined", async () => {
  const { sanitizeAssistantText } = await import("../src/lib/assistant/orchestrator.ts");
  const fid = "11111111-2222-4333-8444-555555555555";
  const tid = "aaaaaaaa-bbbb-4ccc-8ddd-eeeeeeeeeeee";
  const unknownUuid = "99999999-8888-4777-8666-555555555555";
  const out = sanitizeAssistantText(
    `Dejanje update_existing_docx in merge_or_edit_pdf za ${fid} (templateFileId: ${tid}, ${unknownUuid}) je vrnilo null in undefined.`,
    [{ id: fid, name: "Ponudba.docx" }],
    [{ id: tid, name: "Predloga DGD" }],
  );
  assert.ok(!out.includes("update_existing_docx") && !out.includes("merge_or_edit_pdf"));
  assert.ok(!out.includes("templateFileId") && !out.includes(fid) && !out.includes(tid) && !out.includes(unknownUuid));
  assert.ok(!/\bnull\b|\bundefined\b/i.test(out));
  assert.ok(out.includes("»Ponudba.docx«") && out.includes("»Predloga DGD«"));
  assert.ok(out.includes("dopolnitve Word predloge") && out.includes("združevanja v PDF"));
});

test("OCR predpomnilnik: ponovna uporaba po SHA-256 vsebine in čiščenje zastarelih zapisov", async () => {
  const fs = await import("node:fs");
  const path = await import("node:path");
  const st = await import("../src/lib/assistant/store.ts");
  const sample = Buffer.from("skeniran-dokument-vsebina-123");
  const hash = st.contentHash(sample);
  assert.match(hash, /^[0-9a-f]{64}$/);
  assert.equal(st.readOcrCache("neveljaven"), null);
  st.writeOcrCache(hash, "Prebrano besedilo iz skena");
  assert.equal(st.readOcrCache(hash), "Prebrano besedilo iz skena");
  const cacheFile = path.join(st.OCR_CACHE_DIR, `${hash}.txt`);
  assert.ok(fs.existsSync(cacheFile));
  const oldTime = new Date(Date.now() - st.SESSION_TTL_MS - 10_000);
  fs.utimesSync(cacheFile, oldTime, oldTime);
  assert.ok(st.cleanupOcrCache(Date.now()) >= 1);
  assert.equal(st.readOcrCache(hash), null);
});

/** Zgradi veljaven binarni Word 97–2003 (.doc, OLE2/CFBF) z UTF-16LE in windows-1250 kosom besedila. */
function makeSampleWord97Doc(opts: { utf16: string; cp1250Bytes?: Buffer; encrypted?: boolean }): Buffer {
  const SEC = 512;
  const ENDOFCHAIN = 0xfffffffe;
  const FREESECT = 0xffffffff;
  const FATSECT = 0xfffffffd;
  const NOSTREAM = 0xffffffff;

  const wordDoc = Buffer.alloc(4096, 0);
  wordDoc.writeUInt16LE(0xa5ec, 0); // Word 97-2003 wIdent
  wordDoc.writeUInt16LE(0x0200 | (opts.encrypted ? 0x0100 : 0), 0x000a); // fWhichTblStm = 1Table

  const u16Off = 0x200;
  const u16Buf = Buffer.from(opts.utf16, "utf16le");
  u16Buf.copy(wordDoc, u16Off);

  const cpOff = 0x600;
  const cpBuf = opts.cp1250Bytes ?? Buffer.alloc(0);
  if (cpBuf.length) cpBuf.copy(wordDoc, cpOff);

  // PlcPcd: n+1 CP vrednosti (4 B) + n PCD (8 B)
  const hasCp = cpBuf.length > 0;
  const n = hasCp ? 2 : 1;
  const plcLen = (n + 1) * 4 + n * 8;
  const clx = Buffer.alloc(5 + plcLen, 0);
  clx[0] = 0x02; // clxt = Pcdt
  clx.writeUInt32LE(plcLen, 1);
  const p = 5;
  clx.writeUInt32LE(0, p);
  clx.writeUInt32LE(opts.utf16.length, p + 4);
  if (hasCp) clx.writeUInt32LE(opts.utf16.length + cpBuf.length, p + 8);
  const pcdBase = p + (n + 1) * 4;
  clx.writeUInt32LE(u16Off >>> 0, pcdBase + 2); // UTF-16LE (bit 30 = 0)
  if (hasCp) clx.writeUInt32LE(((cpOff * 2) | 0x40000000) >>> 0, pcdBase + 8 + 2); // compressed 8-bit

  wordDoc.writeUInt32LE(0, 0x01a2); // fcClx
  wordDoc.writeUInt32LE(clx.length, 0x01a6); // lcbClx

  const tableStream = Buffer.alloc(4096, 0);
  clx.copy(tableStream, 0);

  // Sektorji: 0=FAT, 1=DIR, 2..9=WordDocument, 10..17=1Table
  const totalSectors = 18;
  const file = Buffer.alloc((1 + totalSectors) * SEC, 0);
  file.set([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1], 0);
  file.writeUInt16LE(0x003e, 24);
  file.writeUInt16LE(0x0003, 26);
  file.writeUInt16LE(0xfffe, 28);
  file.writeUInt16LE(9, 30); // 512 B
  file.writeUInt16LE(6, 32); // 64 B mini
  file.writeUInt32LE(1, 44); // FAT sector count
  file.writeUInt32LE(1, 48); // first dir sector
  file.writeUInt32LE(4096, 56); // mini stream cutoff
  file.writeUInt32LE(ENDOFCHAIN, 60);
  file.writeUInt32LE(ENDOFCHAIN, 68);
  file.fill(0xff, 76, 512);
  file.writeUInt32LE(0, 76); // DIFAT[0] = sector 0

  const fatOff = SEC;
  for (let i = 0; i < 128; i++) file.writeUInt32LE(FREESECT, fatOff + i * 4);
  file.writeUInt32LE(FATSECT, fatOff + 0 * 4);
  file.writeUInt32LE(ENDOFCHAIN, fatOff + 1 * 4);
  for (let s = 2; s < 9; s++) file.writeUInt32LE(s + 1, fatOff + s * 4);
  file.writeUInt32LE(ENDOFCHAIN, fatOff + 9 * 4);
  for (let s = 10; s < 17; s++) file.writeUInt32LE(s + 1, fatOff + s * 4);
  file.writeUInt32LE(ENDOFCHAIN, fatOff + 17 * 4);

  const dirOff = 2 * SEC;
  const writeDir = (idx: number, name: string, type: number, start: number, size: number) => {
    const o = dirOff + idx * 128;
    const nb = Buffer.from(name + "\0", "utf16le");
    nb.copy(file, o);
    file.writeUInt16LE(nb.length, o + 64);
    file[o + 66] = type;
    file.writeUInt32LE(NOSTREAM, o + 68);
    file.writeUInt32LE(NOSTREAM, o + 72);
    file.writeUInt32LE(idx === 0 ? 1 : NOSTREAM, o + 76);
    file.writeUInt32LE(start, o + 116);
    file.writeUInt32LE(size, o + 120);
  };
  writeDir(0, "Root Entry", 5, ENDOFCHAIN, 0);
  writeDir(1, "WordDocument", 2, 2, wordDoc.length);
  writeDir(2, "1Table", 2, 10, tableStream.length);

  wordDoc.copy(file, 3 * SEC);
  tableStream.copy(file, 11 * SEC);
  return file;
}

test("Word 97–2003 (.doc) razčlenjevalnik in nalaganje prek HTTP (/api/upload, /api/extract, /api/assistant)", async () => {
  const { docText } = await import("../src/lib/assistant/doc-parser.ts");

  // 1. Binarni Word 97–2003 (.doc) z UTF-16LE šumniki + windows-1250 stisnjenim kosom
  const cp1250 = Buffer.from([0x20, 0x2d, 0x20, 0x9a, 0x74, 0x65, 0x76, 0x69, 0x6c, 0x6b, 0x61, 0x20, 0x34, 0x31, 0x32, 0x2f, 0x33]); // " - številka 412/3"
  const binDoc = makeSampleWord97Doc({
    utf16: "Naročnik: Občina Kočevje · ČŠŽčšž",
    cp1250Bytes: cp1250,
  });
  const binParsed = await parseFile("stari.doc", binDoc);
  assert.equal(binParsed.kind, "doc");
  assert.equal(binParsed.status, "Prebrano");
  assert.match(binParsed.text, /Naročnik: Občina Kočevje · ČŠŽčšž/);
  assert.match(binParsed.text, /številka 412\/3/);

  // 2. RTF-zavit .doc s šumniki (\'hh in \uN)
  const rtfDoc = Buffer.from(
    "{\\rtf1\\ansi\\ansicpg1250{\\fonttbl{\\f0 Arial;}}Naro\\'e8nik: Gradnje d.o.o.\\par Parcelna \\'9a\\u116?evilka: 514/2, k.o. Center.\\par Povr\\'9a\\u105?na: 320 m2\\par}",
    "latin1",
  );
  const rtfText = await docText(rtfDoc);
  assert.match(rtfText, /Naročnik: Gradnje d\.o\.o\./);
  assert.match(rtfText, /514\/2/);

  // 3. Zaščiten .doc zavrnjen z jasnim slovenskim sporočilom
  const lockedDoc = makeSampleWord97Doc({ utf16: "skrito", encrypted: true });
  await assert.rejects(docText(lockedDoc), /zaščiten z geslom/);

  // 4. HTTP nalaganje .doc v Dokumenti (/api/upload + /api/extract) in AI Asistenta (/api/assistant)
  await withServer(async (port, cookie) => {
    const base = `http://127.0.0.1:${port}`;
    const up = await nativeFetch(`${base}/api/upload`, {
      method: "POST",
      headers: { Cookie: cookie, Origin: base, "X-File-Name": encodeURIComponent("stari-popis.doc") },
      body: new Uint8Array(binDoc),
    });
    assert.equal(up.status, 201);
    const upJson = await up.json() as { id: string; name: string; pages: number };
    assert.equal(upJson.name, "stari-popis.doc");
    assert.equal(upJson.pages, 0);

    const ext = await nativeFetch(`${base}/api/extract`, {
      method: "POST",
      headers: { Cookie: cookie, Origin: base, "Content-Type": "application/json" },
      body: JSON.stringify({ fileId: upJson.id, tier: "free" }),
    });
    assert.equal(ext.status, 200);
    const extJson = await ext.json() as { data: { parcela?: string } };
    assert.ok(extJson.data);

    const sid = "99999999-aaaa-4bbb-8ccc-dddddddddddd";
    const aUp = await nativeFetch(`${base}/api/assistant/s/${sid}/upload`, {
      method: "POST",
      headers: { Cookie: cookie, Origin: base, "X-File-Name": encodeURIComponent("dopis97.doc"), "X-File-Path": encodeURIComponent("dopis97.doc") },
      body: new Uint8Array(rtfDoc),
    });
    assert.equal(aUp.status, 201);
    const aJson = await aUp.json() as { files: { id: string; kind: string; status: string }[]; warnings: string[] };
    assert.equal(aJson.warnings.length, 0);
    assert.equal(aJson.files[0].kind, "doc");
    assert.equal(aJson.files[0].status, "Prebrano");

    const txtRes = await nativeFetch(`${base}/api/assistant/s/${sid}/files/${aJson.files[0].id}/text`, {
      headers: { Cookie: cookie },
    });
    assert.equal(txtRes.status, 200);
    const txtJson = await txtRes.json() as { text: string };
    assert.match(txtJson.text, /Gradnje d\.o\.o\./);
  }, "word97-doc");
});

test("geminiJson: pošlje thinkingBudget za gemini-2.5 in izloči thought dele pred razčlenjevanjem JSON", async () => {
  const { geminiJson } = await import("../server/gemini.ts");
  const realFetch = globalThis.fetch;
  const sentBodies: { generationConfig?: { thinkingConfig?: { thinkingBudget?: number } } }[] = [];
  try {
    globalThis.fetch = (async (_url: string, init?: RequestInit) => {
      sentBodies.push(JSON.parse(String(init?.body || "{}")));
      return new Response(JSON.stringify({
        candidates: [{
          content: {
            parts: [
              { thought: true, text: "Interno razmišljanje: preverjam parcelo..." },
              { text: JSON.stringify({ ok: true, count: 3 }) },
            ],
          },
        }],
      }));
    }) as typeof fetch;

    const r = await geminiJson([{ text: "test" }], { tier: "paid", thinkingBudget: 2048 });
    assert.deepEqual(r.data, { ok: true, count: 3 });
    assert.equal(sentBodies[0]?.generationConfig?.thinkingConfig?.thinkingBudget, 2048);
  } finally {
    globalThis.fetch = realFetch;
  }
});

test("runAssistant: Temeljit pregled (privzeto) izvede 3 korake, navzkrižno primerjavo, thinkingBudget in cenovno varovalo", async () => {
  const { config } = await import("../server/config.ts");
  const st = await import("../src/lib/assistant/store.ts");
  const { runAssistant } = await import("../src/lib/assistant/orchestrator.ts");

  const sid = "77777777-1111-4222-8333-444444444444";
  st.loadSession(sid);
  const idA = st.writeInput(sid, Buffer.from("Lokacijska informacija\nNaročnik: Janez Novak\nParcela: 412/3\nPovršina: 180 m²\n"), "Lokacijska informacija\nNaročnik: Janez Novak\nParcela: 412/3\nPovršina: 180 m²\n");
  const idB = st.writeInput(sid, Buffer.from("Projektna naloga\nNaročnik: Janez Novak\nParcela: 412/8\n"), "Projektna naloga\nNaročnik: Janez Novak\nParcela: 412/8\n");
  st.updateSession(sid, (s) => {
    s.files.push(
      st.newFileMeta({ name: "lokacijska.txt", path: "lokacijska.txt", size: 80, kind: "txt", status: "Prebrano", readVia: "local", origin: "upload" }, idA),
      st.newFileMeta({ name: "naloga.txt", path: "naloga.txt", size: 55, kind: "txt", status: "Prebrano", readVia: "local", origin: "upload" }, idB),
    );
  });

  const realFetch = globalThis.fetch;
  const prevKey = config.geminiKey;
  const budgets: (number | undefined)[] = [];
  let callIndex = 0;

  try {
    config.geminiKey = "test-key";
    globalThis.fetch = (async (_url: string, init?: RequestInit) => {
      const req = JSON.parse(String(init?.body || "{}")) as { generationConfig?: { thinkingConfig?: { thinkingBudget?: number } } };
      budgets.push(req.generationConfig?.thinkingConfig?.thinkingBudget);
      callIndex++;
      // Klic 1 (Temeljit 2/3): navzkrižna primerjava
      if (callIndex === 1) {
        return new Response(JSON.stringify({
          candidates: [{
            content: {
              parts: [{
                text: JSON.stringify({
                  documents: [
                    { name: "lokacijska.txt", facts: "Naročnik: Janez Novak, parcela 412/3, površina 180 m²" },
                    { name: "naloga.txt", facts: "Naročnik: Janez Novak, parcela 412/8" },
                  ],
                  discrepancies: ["Parcelna številka se razlikuje: 412/3 (lokacijska.txt) in 412/8 (naloga.txt)."],
                  missing: ["Cene storitev niso navedene v priloženih dokumentih."],
                  notes: [],
                }),
              }],
            },
          }],
        }));
      }
      // Klic 2 (Temeljit 3/3): načrt s poskusom podtaknjene cene 9999 → cenovno varovalo jo mora odstraniti
      if (callIndex === 2) {
        return new Response(JSON.stringify({
          candidates: [{
            content: {
              parts: [{
                text: JSON.stringify({
                  reply: "Pripravil sem celovit pregled in ponudbo ter zaznal neskladje v parceli.",
                  warnings: ["Manjka potrjena cena storitev."],
                  sources: [idA, idB],
                  actions: [{
                    type: "create_docx",
                    outputName: "Ponudba_test",
                    document: {
                      title: "Ponudba",
                      rows: [{ label: "Naročnik", value: "Janez Novak" }],
                      paragraphs: ["Osnutek ponudbe"],
                      items: [{ text: "DGD dokumentacija", price: 9999 }],
                    },
                  }],
                }),
              }],
            },
          }],
        }));
      }
      // Klic 3 (Hitri pregled): enostopenjski odgovor
      return new Response(JSON.stringify({
        candidates: [{
          content: {
            parts: [{
              text: JSON.stringify({
                reply: "Kratek povzetek dokumentov.",
                warnings: [],
                sources: [idA],
                actions: [],
              }),
            }],
          },
        }],
      }));
    }) as typeof fetch;

    const events: { t: string; text?: string; step?: number; totalSteps?: number }[] = [];
    const thoroughMsg = await runAssistant({
      sid,
      prompt: "Preglej vse dokumente in pripravi osnutek ponudbe.",
      selected: [idA, idB],
      templates: [],
      history: [],
      tier: "paid",
      emit: (e) => events.push(e as { t: string; text?: string; step?: number; totalSteps?: number }),
    });

    assert.equal(thoroughMsg.stats.depth, "thorough");
    const stepPhases = events.filter((e) => e.t === "phase" && e.totalSteps === 3).map((e) => e.step);
    assert.ok(stepPhases.includes(1) && stepPhases.includes(2) && stepPhases.includes(3), `pričakovani koraki 1,2,3: ${JSON.stringify(stepPhases)}`);
    assert.deepEqual(budgets.slice(0, 2), [2048, 4096]);
    assert.ok(thoroughMsg.warnings.some((w) => w.includes("412/3") && w.includes("412/8")));
    assert.ok(thoroughMsg.warnings.some((w) => /ročno/i.test(w)), "cenovno varovalo označi izpuščeno ceno za ročni vnos");
    assert.equal(thoroughMsg.outputs.length, 1);

    const fastEvents: { t: string; totalSteps?: number }[] = [];
    const fastMsg = await runAssistant({
      sid,
      prompt: "Kaj piše na hitro?",
      selected: [idA, idB],
      templates: [],
      history: [],
      tier: "paid",
      depth: "fast",
      emit: (e) => fastEvents.push(e as { t: string; totalSteps?: number }),
    });
    assert.equal(fastMsg.stats.depth, "fast");
    assert.equal(fastEvents.some((e) => e.totalSteps === 3), false);
    assert.equal(budgets[2], 0);
  } finally {
    config.geminiKey = prevKey;
    globalThis.fetch = realFetch;
    st.deleteSession(sid);
  }
});

test("UI in CSP: osrednji drag & drop, gumb + Dodaj datoteke, preklopnik Temeljit/Hitri in brez inline handlerjev", async () => {
  const fs = await import("node:fs");
  const path = await import("node:path");
  const uiDir = path.join(import.meta.dirname, "..", "stitch_projektai_workspace_design");
  const asst = fs.readFileSync(path.join(uiDir, "00_ai_asistent", "code.html"), "utf8");
  const dok = fs.readFileSync(path.join(uiDir, "06_dokumenti", "code.html"), "utf8");
  const cad = fs.readFileSync(path.join(uiDir, "13_cad_popis", "code.html"), "utf8");
  const appJs = fs.readFileSync(path.join(uiDir, "app.js"), "utf8");

  assert.match(asst, /id="add-files-btn"/);
  assert.match(asst, /id="depth-toggle"/);
  assert.match(asst, /id="pending-steps"/);
  assert.match(asst, /id="drop-overlay"/);
  assert.ok(asst.indexOf("mergeOutputs(message.outputs)") < asst.indexOf("renderMsg(finalMsg"));
  assert.match(dok, /drop-overlay/);
  assert.match(cad, /drop-overlay/);
  assert.match(appJs, /inpro-asst-depth/);

  for (const [name, html] of [["00_ai_asistent", asst], ["06_dokumenti", dok], ["13_cad_popis", cad]] as const) {
    assert.equal(/\son(?:click|change|submit|input)\s*=/i.test(html), false, `${name} brez inline dogodkov`);
    for (const m of html.matchAll(/<script\b[^>]*>([\s\S]*?)<\/script>/gi)) {
      if (m[1].trim()) new Function(m[1]);
    }
  }
});

test("Brisanje dokumentov: gumbi v vseh 9 pogledih, brez inline handlerjev in veljavna JS skladnja", async () => {
  const fs = await import("node:fs");
  const path = await import("node:path");
  const uiDir = path.join(import.meta.dirname, "..", "stitch_projektai_workspace_design");
  const appJs = fs.readFileSync(path.join(uiDir, "app.js"), "utf8");
  new Function(appJs);
  for (const fn of ["confirmDelete", "deleteDocuments", "deleteEmails", "deleteOffers", "deleteProject", "revokeBlobUrl"]) {
    assert.ok(appJs.includes(fn), `app.js izvozi ${fn}`);
  }

  const pages: [string, RegExp[]][] = [
    ["00_ai_asistent", [/confirmBox\("Izbriši dokument"/, /confirmBox\("Izbriši rezultat"/]],
    ["01_pregled_dela", [/data-del-project=/, /data-ov-del=/, /id="ov-del-sel"/]],
    ["03_enodru_inska_hi_a_dom_ale", [/id="del-project-btn"/, /id="del-sel-docs"/, /data-del-doc=/, /data-del-offer=/, /data-del-draft=/, /data-del-mail=/]],
    ["04_e_po_ta", [/id="del-sel-mails"/, /data-del-mail=/, /id="act-del"/]],
    ["06_dokumenti", [/id="del-sel-btn"/, /data-del=/, /id="pv-del"/]],
    ["07_predloge", [/id="del-sel-tpl"/, /data-del=/, /id="tpl-pv-del"/]],
    ["08_zdru_evanje_dokumentov", [/data-del-doc=/, /deleteDocuments/]],
    ["12_projektna_dokumentacija", [/id="delete-doc-btn"/, /id="card-del-offer"/, /id="create-offer-btn"/]],
    ["13_cad_popis", [/id="btn-del-sel-sources"/, /id="btn-del-sel-rows"/, /data-del-source=/, /data-del-role=/, /id="cad-pv-del"/, /data-rm-item=/]],
  ];

  for (const [dir, patterns] of pages) {
    const html = fs.readFileSync(path.join(uiDir, dir, "code.html"), "utf8");
    for (const pat of patterns) assert.match(html, pat, `${dir} vsebuje ${pat}`);
    assert.equal(/\son(?:click|change|submit|input)\s*=/i.test(html), false, `${dir} brez inline dogodkov`);
    for (const m of html.matchAll(/<script\b[^>]*>([\s\S]*?)<\/script>/gi)) {
      if (m[1].trim()) new Function(m[1]);
    }
  }
});

test("Trajno brisanje dokumenta: DELETE /api/uploads + PUT /api/state ostane izbrisano po osvežitvi", async () => {
  await withServer(async (port) => {
    const base = `http://127.0.0.1:${port}`;
    const pdf = await pdfWith(1);
    const up = await fetch(base + "/api/upload", {
      method: "POST",
      headers: { "X-File-Name": encodeURIComponent("izbris.pdf") },
      body: new Uint8Array(pdf),
    });
    assert.equal(up.status, 201);
    const meta = await up.json() as { id: string; name: string; pages: number; size: number };

    const s0 = await (await fetch(base + "/api/state")).json() as { rev: number; projects: unknown[]; documents: unknown[]; emails: unknown[]; offers: unknown[] };
    const put1 = await fetch(base + "/api/state", {
      method: "PUT",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        rev: s0.rev,
        projects: [{ id: "PRJ-DEL-1", name: "Test brisanja", client: "Naročnik", location: "LJ", type: "DGD", status: "V pripravi", updated: "11.12.2026" }],
        documents: [{ id: "f-" + meta.id, fileId: meta.id, name: meta.name, ext: "pdf", project: "PRJ-DEL-1", kind: "Naložen dokument", pages: meta.pages, size: "1 KB", date: "11.12.2026", status: "Za pregled" }],
        emails: [],
        offers: [],
      }),
    });
    assert.equal(put1.status, 200);
    const r1 = await put1.json() as { rev: number };

    // Odstranitev zapisa in datoteke
    const put2 = await fetch(base + "/api/state", {
      method: "PUT",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        rev: r1.rev,
        projects: [{ id: "PRJ-DEL-1", name: "Test brisanja", client: "Naročnik", location: "LJ", type: "DGD", status: "V pripravi", updated: "11.12.2026" }],
        documents: [],
        emails: [],
        offers: [],
      }),
    });
    assert.equal(put2.status, 200);

    const delFile = await fetch(base + "/api/uploads/" + meta.id, { method: "DELETE" });
    assert.equal(delFile.status, 200);

    // Ponovna poizvedba (simulacija osvežitve strani)
    const after = await (await fetch(base + "/api/state")).json() as { documents: unknown[] };
    assert.equal(after.documents.length, 0);
    const fileRes = await fetch(base + "/api/files/" + meta.id);
    assert.equal(fileRes.status, 404);

    // Ponovni DELETE vrne 404 s čistim slovenskim sporočilom brez sistemskih poti
    const delMissing = await fetch(base + "/api/uploads/" + meta.id, { method: "DELETE" });
    assert.equal(delMissing.status, 404);
    const errBody = await delMissing.json() as { error: string };
    assert.equal(errBody.error, "Datoteka ne obstaja.");
  }, "brisanje-test");
});

test("Optimizacija shranjevanja: data/projekti/<id>/, migracija Base64/predpomnilnikov, izvozi in čisto brisanje", async () => {
  const fs = await import("node:fs");
  const path = await import("node:path");
  const { createStore } = await import("../server/state.ts");

  // 1. Samodejna migracija ob zagonu: Base64 in dolgi predpomnilniki gredo iz projects.json na disk
  const migDir = path.join(TEST_DATA_DIR, "migracija-test");
  fs.rmSync(migDir, { recursive: true, force: true });
  fs.mkdirSync(migDir, { recursive: true });
  const bigText = "Vsebina dokumenta ".repeat(2500);
  const sampleB64 = Buffer.from("Testna vsebina PDF").toString("base64");
  fs.writeFileSync(path.join(migDir, "projects.json"), JSON.stringify({
    version: 1,
    rev: 2,
    updatedAt: "2026-12-11T08:00:00.000Z",
    projects: [{ id: "PRJ-MIG-1", name: "Migracija", client: "Stranka", location: "MB", type: "DGD", status: "V pripravi", updated: "11.12.2026" }],
    documents: [{
      id: "doc-1",
      project: "PRJ-MIG-1",
      name: "nacrt.pdf",
      ext: "pdf",
      dataUrl: "data:application/pdf;base64," + sampleB64,
      extractedText: bigText,
      status: "Za pregled",
    }],
    emails: [],
    offers: [],
    fields: {},
    checklist: {},
    linked: {},
    merge: [],
    texts: {},
  }));
  const store = createStore(migDir);
  const rawAfter = fs.readFileSync(store.stateFile, "utf8");
  assert.ok(!rawAfter.includes(sampleB64), "projects.json ne sme vsebovati Base64 vsebine");
  assert.ok(!rawAfter.includes("Vsebina dokumenta Vsebina dokumenta"), "projects.json ne sme vsebovati dolgega besedila");
  const stateAfter = store.read();
  const docAfter = stateAfter.documents[0] as Record<string, unknown>;
  assert.equal(typeof docAfter.filePath, "string");
  assert.ok(String(docAfter.filePath).startsWith("projekti/PRJ-MIG-1/"), "relativna pot v mapo projekta");
  assert.equal(typeof docAfter.extractedTextPath, "string");
  assert.ok(fs.existsSync(path.join(migDir, String(docAfter.filePath))), "migrirana datoteka obstaja na disku");
  assert.equal(fs.readFileSync(path.join(migDir, String(docAfter.extractedTextPath)), "utf8"), bigText);
  fs.rmSync(migDir, { recursive: true, force: true });

  // 2. Nalaganje v mapo projekta, arhiviranje v izvozi/, prenos in čisto brisanje prek HTTP
  await withServer(async (port) => {
    const base = `http://127.0.0.1:${port}`;
    const dataRoot = path.join(TEST_DATA_DIR, "projekti-http");
    const pdf = await pdfWith(1);
    const up = await fetch(base + "/api/upload", {
      method: "POST",
      headers: { "X-File-Name": encodeURIComponent("situacija.pdf"), "X-Project-Id": "PRJ-2026-0009" },
      body: new Uint8Array(pdf),
    });
    assert.equal(up.status, 201);
    const meta = await up.json() as { id: string; filePath: string; projectId?: string };
    assert.equal(meta.projectId, "PRJ-2026-0009");
    assert.ok(meta.filePath.startsWith("projekti/PRJ-2026-0009/"));
    assert.ok(fs.existsSync(path.join(dataRoot, meta.filePath)), "naložena datoteka je v data/projekti/<projectId>/");

    const fileGet = await fetch(base + "/api/files/" + meta.id);
    assert.equal(fileGet.status, 200);

    const s0 = await (await fetch(base + "/api/state")).json() as { rev: number };
    const putRes = await fetch(base + "/api/state", {
      method: "PUT",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        rev: s0.rev,
        projects: [{ id: "PRJ-2026-0009", name: "Hiša Kranj", client: "Stranka", location: "Kranj", type: "DGD", status: "Arhivirano", archived: true, updated: "11.12.2026" }],
        documents: [{ id: "f-" + meta.id, fileId: meta.id, filePath: meta.filePath, name: "situacija.pdf", ext: "pdf", project: "PRJ-2026-0009", kind: "Naložen dokument", pages: 1, size: "1 KB", date: "11.12.2026", status: "Za pregled" }],
        emails: [],
        offers: [],
      }),
    });
    assert.equal(putRes.status, 200);

    const expRes = await fetch(base + "/api/export/pdf", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        title: "DGD pregled",
        number: "PRJ-2026-0009-DGD",
        date: "11.12.2026",
        fileName: "DGD_Kranj",
        projectId: "PRJ-2026-0009",
        company: { name: "INPRO GROUP d.o.o.", address: "Ljubljana" },
        rows: [["Naročnik", "Stranka"]],
        text: "Besedilo",
        author: "Projektant",
      }),
    });
    assert.equal(expRes.status, 200);
    assert.ok(fs.existsSync(path.join(dataRoot, "projekti", "PRJ-2026-0009", "izvozi", "DGD_Kranj.pdf")), "izvoz shranjen v mapo projekta");

    // Zavrnitev traversal napada pri brisanju projekta
    const badDel = await fetch(base + "/api/projects/..%2F..%2Fetc", { method: "DELETE" });
    assert.ok([400, 404].includes(badDel.status));
    const badDelSeg = await fetch(base + "/api/projects/neveljaven.id", { method: "DELETE" });
    assert.equal(badDelSeg.status, 400);

    // Čisto brisanje projekta izbriše zapis in celotno mapo data/projekti/PRJ-2026-0009/
    const delPrj = await fetch(base + "/api/projects/PRJ-2026-0009", { method: "DELETE" });
    assert.equal(delPrj.status, 200);
    const delJson = await delPrj.json() as { removedFolder: boolean; removedDocs: number };
    assert.equal(delJson.removedFolder, true);
    assert.equal(delJson.removedDocs, 1);
    assert.equal(fs.existsSync(path.join(dataRoot, "projekti", "PRJ-2026-0009")), false, "mapa projekta je izbrisana");

    const after = await (await fetch(base + "/api/state")).json() as { projects: unknown[]; documents: unknown[] };
    assert.equal(after.projects.length, 0);
    assert.equal(after.documents.length, 0);
  }, "projekti-http");
});

test("Arhiviranje projektov v UI: gumbi, filter Aktivni/Arhivirano, brez inline handlerjev", async () => {
  const fs = await import("node:fs");
  const path = await import("node:path");
  const uiDir = path.join(import.meta.dirname, "..", "stitch_projektai_workspace_design");
  const appJs = fs.readFileSync(path.join(uiDir, "app.js"), "utf8");
  const pregled = fs.readFileSync(path.join(uiDir, "01_pregled_dela", "code.html"), "utf8");
  const projekt = fs.readFileSync(path.join(uiDir, "03_enodru_inska_hi_a_dom_ale", "code.html"), "utf8");

  for (const fn of ["isArchived", "archiveProject", "unarchiveProject"]) {
    assert.ok(appJs.includes(fn), `app.js vsebuje ${fn}`);
  }
  assert.match(pregled, /data-prj-filter="active"/);
  assert.match(pregled, /data-prj-filter="archived"/);
  assert.match(pregled, /data-archive-project=/);
  assert.match(pregled, /data-unarchive-project=/);
  assert.match(projekt, /id="archive-project-btn"/);
  assert.match(projekt, /id="unarchive-project-btn"/);

  for (const [name, html] of [["01_pregled_dela", pregled], ["03_enodru_inska_hi_a_dom_ale", projekt]] as const) {
    assert.equal(/\son(?:click|change|submit|input)\s*=/i.test(html), false, `${name} brez inline dogodkov`);
    for (const m of html.matchAll(/<script\b[^>]*>([\s\S]*?)<\/script>/gi)) {
      if (m[1].trim()) new Function(m[1]);
    }
  }
});

test("Vercel / STORAGE_MODE=browser: brez pisanja na disk, ALLOWED_ORIGIN, Secure piškotek in konfiguracija repozitorija", async () => {
  const fs = await import("node:fs");
  const path = await import("node:path");
  const http = await import("node:http");
  const { spawn } = await import("node:child_process");
  const net = await import("node:net");

  const root = path.join(import.meta.dirname, "..");
  const gitignore = fs.readFileSync(path.join(root, ".gitignore"), "utf8");
  for (const pat of [".env", ".env.*", "!.env.example", "data/", "exports/", "dist/", "node_modules/", "*.zip"]) {
    assert.ok(gitignore.includes(pat), `.gitignore vključuje ${pat}`);
  }
  const envEx = fs.readFileSync(path.join(root, ".env.example"), "utf8");
  for (const key of ["GEMINI_API_KEY=", "GEMINI_TIER=paid", "ACCESS_CODE=", "SESSION_SECRET=", "NODE_ENV=production", "STORAGE_MODE=", "ALLOWED_ORIGIN="]) {
    assert.ok(envEx.includes(key), `.env.example vsebuje ${key}`);
  }
  const vercelJson = JSON.parse(fs.readFileSync(path.join(root, "vercel.json"), "utf8")) as {
    functions?: Record<string, { includeFiles?: string }>;
    rewrites?: { source: string; destination: string }[];
  };
  assert.ok(vercelJson.functions?.["api/index.ts"]?.includeFiles?.includes("stitch_projektai_workspace_design"));
  assert.equal(vercelJson.rewrites?.[0]?.destination, "/api/index");
  assert.ok(fs.existsSync(path.join(root, "api", "index.ts")));

  // Test strežnika z VERCEL=1 prek http.createServer(handleRequest) v ločenem procesu
  const port = await new Promise<number>((resolve) => {
    const s = net.createServer().listen(0, "127.0.0.1", () => {
      const p = (s.address() as { port: number }).port;
      s.close(() => resolve(p));
    });
  });
  const dataDir = path.join(TEST_DATA_DIR, "vercel-browser-mode");
  fs.rmSync(dataDir, { recursive: true, force: true });
  const script = `
    import http from "node:http";
    import { handleRequest } from "./server/index.ts";
    const srv = http.createServer((req, res) => { void handleRequest(req, res); });
    srv.listen(${port}, "127.0.0.1", () => console.log("READY:${port}"));
  `;
  const child = spawn(process.execPath, ["--input-type=module", "-e", script], {
    cwd: root,
    env: {
      ...process.env,
      VERCEL: "1",
      NODE_ENV: "production",
      ACCESS_CODE: "inpro-vercel-access-code-2026",
      SESSION_SECRET: "inpro-vercel-session-secret-0123456789-abcdef",
      ALLOWED_ORIGIN: "https://inpro-demo.example.si",
      INPRO_DATA_DIR: dataDir,
      GEMINI_API_KEY: "",
    },
    stdio: ["ignore", "pipe", "pipe"],
  });
  try {
    await new Promise<void>((resolve, reject) => {
      let log = "";
      const timer = setTimeout(() => reject(new Error("Vercel test strežnik se ni zagnal: " + log)), 15_000);
      const onData = (c: Buffer) => { log += c; if (log.includes("READY:" + port)) { clearTimeout(timer); resolve(); } };
      child.stdout.on("data", onData); child.stderr.on("data", onData);
      child.on("exit", () => { clearTimeout(timer); reject(new Error("Vercel test strežnik se je ustavil: " + log)); });
    });

    const req = (opts: { path: string; method?: string; host: string; headers?: Record<string, string>; body?: string }) =>
      new Promise<{ status: number; headers: Record<string, string | string[] | undefined>; body: string }>((resolve, reject) => {
        const r = http.request({
          host: "127.0.0.1", port, path: opts.path, method: opts.method || "GET",
          headers: { Host: opts.host, "X-Forwarded-Proto": "https", ...opts.headers },
        }, (res) => {
          const chunks: Buffer[] = [];
          res.on("data", (c: Buffer) => chunks.push(c));
          res.on("end", () => resolve({ status: res.statusCode || 0, headers: res.headers, body: Buffer.concat(chunks).toString("utf8") }));
        });
        r.on("error", reject);
        if (opts.body) r.write(opts.body);
        r.end();
      });

    // Tuj Host je zavrnjen, *.vercel.app in ALLOWED_ORIGIN sta dovoljena
    const evil = await req({ path: "/api/status", host: "evil.example" });
    assert.equal(evil.status, 403);

    const statusVercel = await req({ path: "/api/status", host: "inpro-app.vercel.app" });
    assert.equal(statusVercel.status, 200);
    assert.equal(JSON.parse(statusVercel.body).storageMode, "browser");
    assert.match(String(statusVercel.headers["strict-transport-security"] || ""), /max-age=31536000/);

    const login = await req({
      path: "/api/auth/login",
      method: "POST",
      host: "inpro-demo.example.si",
      headers: { Origin: "https://inpro-demo.example.si", "Content-Type": "application/x-www-form-urlencoded" },
      body: new URLSearchParams({ code: "inpro-vercel-access-code-2026" }).toString(),
    });
    assert.equal(login.status, 303);
    const setCookie = String(login.headers["set-cookie"] || "");
    assert.match(setCookie, /; Secure(?:;|$)/);
    const cookie = setCookie.split(";")[0];

    const stateGet = await req({ path: "/api/state", host: "inpro-demo.example.si", headers: { Cookie: cookie } });
    assert.equal(stateGet.status, 200);
    assert.equal(JSON.parse(stateGet.body).storageMode, "browser");

    const statePut = await req({
      path: "/api/state",
      method: "PUT",
      host: "inpro-demo.example.si",
      headers: { Cookie: cookie, Origin: "https://inpro-demo.example.si", "Content-Type": "application/json" },
      body: JSON.stringify({ rev: 0, projects: [{ id: "PRJ-WEB-1", name: "Spletni projekt", client: "Stranka", location: "LJ", type: "DGD", status: "V pripravi", updated: "11.12.2026" }], documents: [], emails: [], offers: [] }),
    });
    assert.equal(statePut.status, 200);
    assert.equal(JSON.parse(statePut.body).storageMode, "browser");
    assert.equal(fs.existsSync(path.join(dataDir, "projects.json")), false, "projects.json se v načinu browser ne zapiše");

    const expPdf = await req({
      path: "/api/export/pdf",
      method: "POST",
      host: "inpro-demo.example.si",
      headers: { Cookie: cookie, Origin: "https://inpro-demo.example.si", "Content-Type": "application/json" },
      body: JSON.stringify({ title: "Ponudba", number: "PON-1", date: "11.12.2026", projectId: "PRJ-WEB-1", company: { name: "INPRO GROUP d.o.o.", address: "" }, rows: [["Naročnik", "Test"]], text: "Opis", author: "Uporabnik" }),
    });
    assert.equal(expPdf.status, 200);
    assert.equal(fs.existsSync(path.join(dataDir, "projekti")), false, "v načinu browser ne ustvari mape projekti/ na disku");
  } finally {
    const done = new Promise((r) => child.once("exit", r));
    if (child.exitCode == null && child.kill()) await done;
    fs.rmSync(dataDir, { recursive: true, force: true });
  }
});

test("Izklop oblačnih map in samodejno čiščenje začasnih map ob odjavi, resetu ter /api/cleanup/temp", async () => {
  const fs = await import("node:fs");
  const path = await import("node:path");
  const uiDir = path.join(import.meta.dirname, "..", "stitch_projektai_workspace_design");
  const appJs = fs.readFileSync(path.join(uiDir, "app.js"), "utf8");
  new Function(appJs);
  assert.ok(appJs.includes("clearBrowserTempStorage"));
  assert.ok(appJs.includes('id="clean-temp-btn"'));

  await withServer(async (port) => {
    const base = `http://127.0.0.1:${port}`;
    const dataRoot = path.join(TEST_DATA_DIR, "izklop-oblak-test");
    const statusRes = await (await fetch(base + "/api/status")).json() as { cloudStorageEnabled: boolean };
    assert.equal(statusRes.cloudStorageEnabled, false, "shranjevanje v oblak je privzeto izklopljeno");

    // Zavrnitev zunanjih/oblačnih URL-jev v filePath
    const s0 = await (await fetch(base + "/api/state")).json() as { rev: number };
    for (const remoteUrl of ["https://oblak.primer.si/datoteka.pdf", "s3://bucket/datoteka.pdf"]) {
      const badPut = await fetch(base + "/api/state", {
        method: "PUT",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          rev: s0.rev,
          projects: [{ id: "PRJ-1", name: "Test", client: "Stranka", location: "LJ", type: "DGD", status: "V pripravi", updated: "11.12.2026" }],
          documents: [{ id: "doc-1", project: "PRJ-1", name: "test.pdf", filePath: remoteUrl, status: "Za pregled" }],
          emails: [],
          offers: [],
        }),
      });
      assert.equal(badPut.status, 400);
    }

    // Shrani veljaven lokalni projekt
    const okPut = await fetch(base + "/api/state", {
      method: "PUT",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        rev: s0.rev,
        projects: [{ id: "PRJ-1", name: "Lokalni", client: "Stranka", location: "LJ", type: "DGD", status: "V pripravi", updated: "11.12.2026" }],
        documents: [],
        emails: [],
        offers: [],
      }),
    });
    assert.equal(okPut.status, 200);

    const seedTemp = () => {
      fs.mkdirSync(path.join(dataRoot, "assistant-tmp", "11111111-1111-4111-8111-111111111111"), { recursive: true });
      fs.writeFileSync(path.join(dataRoot, "assistant-tmp", "11111111-1111-4111-8111-111111111111", "session.json"), "{}");
      fs.mkdirSync(path.join(dataRoot, "cad-tmp", "22222222-2222-4222-8222-222222222222"), { recursive: true });
      fs.writeFileSync(path.join(dataRoot, "cad-tmp", "22222222-2222-4222-8222-222222222222", "job.json"), "{}");
      fs.mkdirSync(path.join(dataRoot, "ocr-cache"), { recursive: true });
      fs.writeFileSync(path.join(dataRoot, "ocr-cache", "a".repeat(64) + ".txt"), "ocr");
    };

    // 1. Ročno čiščenje prek POST /api/cleanup/temp počisti začasne mape, projekt pa ostane
    seedTemp();
    const cleanRes = await fetch(base + "/api/cleanup/temp", { method: "POST" });
    assert.equal(cleanRes.status, 200);
    assert.deepEqual(fs.readdirSync(path.join(dataRoot, "assistant-tmp")), []);
    assert.deepEqual(fs.readdirSync(path.join(dataRoot, "cad-tmp")), []);
    assert.deepEqual(fs.readdirSync(path.join(dataRoot, "ocr-cache")), []);
    assert.equal((await (await fetch(base + "/api/state")).json() as { projects: unknown[] }).projects.length, 1);

    // 2. Odjava (POST /api/auth/logout) samodejno počisti začasne mape, projekt pa ostane
    seedTemp();
    const outRes = await fetch(base + "/api/auth/logout", { method: "POST" });
    assert.equal(outRes.status, 200);
    assert.deepEqual(fs.readdirSync(path.join(dataRoot, "assistant-tmp")), []);
    assert.deepEqual(fs.readdirSync(path.join(dataRoot, "cad-tmp")), []);
    assert.deepEqual(fs.readdirSync(path.join(dataRoot, "ocr-cache")), []);
    assert.equal(JSON.parse(fs.readFileSync(path.join(dataRoot, "projects.json"), "utf8")).projects.length, 1);
  }, "izklop-oblak-test");
});

test("AI Asistent podpira klepet in ukaze tudi brez priloženih datotek", async () => {
  const fs = await import("node:fs");
  const path = await import("node:path");
  const { config } = await import("../server/config.ts");
  const { loadSession, deleteSession } = await import("../src/lib/assistant/store.ts");
  const { runAssistant } = await import("../src/lib/assistant/orchestrator.ts");
  const sid = "33333333-3333-4333-8333-333333333333";
  const prevKey = config.geminiKey;
  config.geminiKey = "";
  loadSession(sid);
  try {
    const events: string[] = [];
    const msg = await runAssistant({
      sid,
      prompt: "Pozdravljen, kako poteka izdelava DGD dokumentacije?",
      selected: [],
      templates: [],
      history: [],
      depth: "thorough",
      emit: (e) => { if (e.t === "phase") events.push(e.text); },
    });
    assert.deepEqual(msg.sources, []);
    assert.equal(msg.stats.local, 0);
    assert.equal(msg.stats.ocr, 0);
    assert.doesNotMatch(msg.reply, /0 datotek/);
    assert.ok(events.includes("Pripravljam odgovor …"));
  } finally {
    config.geminiKey = prevKey;
    deleteSession(sid);
  }

  const html = fs.readFileSync(path.join(import.meta.dirname, "..", "stitch_projektai_workspace_design", "00_ai_asistent", "code.html"), "utf8");
  assert.doesNotMatch(html, /Najprej dodajte datoteke\./);
  assert.doesNotMatch(html, /\bon(?:click|change|submit|input)\s*=/i, "00_ai_asistent ne sme vsebovati inline handlerjev");
  for (const m of html.matchAll(/<script\b[^>]*>([\s\S]*?)<\/script>/gi)) {
    if (m[1].trim()) new Function(m[1]);
  }
});
