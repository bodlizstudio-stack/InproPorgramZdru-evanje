// Izvoz v Word (.docx) s knjižnico docx
import {
  AlignmentType, BorderStyle, Document, Packer, Paragraph, Table, TableCell, TableRow, TextRun, WidthType,
} from "docx";
import { MISSING_TOTALS, eur, type ExportDoc } from "./pdf.ts";

const TEAL = "0F766E";
const MUTED = "64748B";
const FONT = "Calibri";
const thin = { style: BorderStyle.SINGLE, size: 4, color: "E2E8F0" };
const none = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
const rowBorders = { top: none, left: none, right: none, bottom: thin };

const p = (text: string, opts: { bold?: boolean; color?: string; size?: number; align?: (typeof AlignmentType)[keyof typeof AlignmentType]; after?: number } = {}) =>
  new Paragraph({
    alignment: opts.align,
    spacing: { after: opts.after ?? 0 },
    children: [new TextRun({ text, bold: opts.bold, color: opts.color, size: opts.size ?? 21, font: FONT })],
  });

const cell = (text: string, width: number, o: { bold?: boolean; color?: string; right?: boolean; highlight?: boolean } = {}) =>
  new TableCell({
    width: { size: width, type: WidthType.PERCENTAGE },
    borders: rowBorders,
    margins: { top: 60, bottom: 60, left: 60, right: 60 },
    children: [new Paragraph({
      alignment: o.right ? AlignmentType.RIGHT : AlignmentType.LEFT,
      children: [new TextRun({ text, bold: o.bold, color: o.color, font: FONT, size: 20, highlight: o.highlight ? "yellow" : undefined })],
    })],
  });

export async function exportDocx(d: ExportDoc): Promise<Buffer> {
  const children: (Paragraph | Table)[] = [
    new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      borders: { top: none, left: none, right: none, bottom: { style: BorderStyle.SINGLE, size: 12, color: TEAL }, insideHorizontal: none, insideVertical: none },
      rows: [new TableRow({ children: [
        new TableCell({ borders: { top: none, left: none, right: none, bottom: { style: BorderStyle.SINGLE, size: 12, color: TEAL } }, width: { size: 60, type: WidthType.PERCENTAGE },
          children: [p(d.company.name, { bold: true, color: TEAL, size: 26 }), p(d.company.address, { color: MUTED, size: 18, after: 120 })] }),
        new TableCell({ borders: { top: none, left: none, right: none, bottom: { style: BorderStyle.SINGLE, size: 12, color: TEAL } }, width: { size: 40, type: WidthType.PERCENTAGE },
          children: [p(d.number, { color: MUTED, size: 18, align: AlignmentType.RIGHT }), p(d.date, { color: MUTED, size: 18, align: AlignmentType.RIGHT })] }),
      ] })],
    }),
    p("", { after: 200 }),
    p(d.title, { bold: true, size: 32 }),
    p("Projekt " + d.projectId, { color: MUTED, after: 240 }),
    new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      rows: d.rows.map(([label, value]) => new TableRow({ children: [
        cell(label, 40, { color: MUTED }),
        cell(value || "manjka", 60, { highlight: !value }),
      ] })),
    }),
    p("", { after: 200 }),
    ...d.text.split("\n").map((t) => p(t, { after: 80 })),
  ];

  if (d.items?.length) {
    // seštevek samo, ko imajo vse postavke ceno (delni znesek ni končna cena)
    const t = d.totals && d.items.every((i) => i.price != null) ? d.totals : null;
    children.push(
      p("", { after: 120 }),
      new Table({
        width: { size: 100, type: WidthType.PERCENTAGE },
        rows: [
          new TableRow({ tableHeader: true, children: [cell("Postavka", 75, { bold: true }), cell("Cena", 25, { bold: true, right: true })] }),
          ...d.items.map((i) => new TableRow({ children: [cell(i.text || "—", 75), cell(eur(i.price), 25, { right: true, highlight: i.price == null })] })),
          ...(t ? [
            new TableRow({ children: [cell("Skupaj brez DDV", 75), cell(eur(t.net), 25, { right: true })] }),
            new TableRow({ children: [cell("DDV 22 %", 75), cell(eur(t.vat), 25, { right: true })] }),
            new TableRow({ children: [cell("Skupaj z DDV", 75, { bold: true }), cell(eur(t.gross), 25, { bold: true, right: true })] }),
          ] : []),
        ],
      }),
      ...(t ? [] : [p(MISSING_TOTALS, { color: MUTED, size: 19 })]),
    );
  }
  children.push(p("", { after: 300 }), p("Pripravil(a): " + d.author + ", " + d.company.name, { color: MUTED, size: 18 }));

  const doc = new Document({
    creator: d.company.name,
    title: d.title,
    styles: { default: { document: { run: { font: FONT, size: 21 } } } },
    sections: [{ properties: { page: { margin: { top: 1000, bottom: 1000, left: 1100, right: 1100 } } }, children }],
  });
  return Packer.toBuffer(doc);
}
