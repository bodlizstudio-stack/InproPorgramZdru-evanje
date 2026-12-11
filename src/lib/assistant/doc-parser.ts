// Branje starejših Word dokumentov (.doc: OLE2/CFBF Word 97–2003, RTF, HTML/XML ali preimenovan .docx)
import { MAX_FILE_BYTES, ParseError, decodeText, docxText, xmlDecode } from "./file-parser.ts";

const CFBF_SIG = Buffer.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);
const MAXREGSECT = 0xfffffffa;
const ENDOFCHAIN = 0xfffffffe;
const MAX_CHAIN_STEPS = 200_000;

function stripHtmlDoc(raw: string): string {
  return xmlDecode(
    raw
      .replace(/<(script|style|head|xml)[\s\S]*?<\/\1>/gi, " ")
      .replace(/<br\s*\/?>|<\/p>|<\/div>|<\/tr>|<\/li>|<\/h[1-6]>/gi, "\n")
      .replace(/<\/t[dh]>/gi, " | ")
      .replace(/<[^>]+>/g, ""),
  )
    .replace(/[ \t]+\n/g, "\n")
    .replace(/\n{3,}/g, "\n\n")
    .trim();
}

const SKIP_RTF_DEST = new Set([
  "fonttbl", "colortbl", "stylesheet", "info", "pict", "object", "fldinst",
  "header", "footer", "headerl", "headerr", "headerf", "footerl", "footerr", "footerf",
  "listtable", "listoverridetable", "revtbl", "rsidtbl", "generator", "xmlopen", "themedata",
  "colorschememapping", "latentstyles", "datastore",
]);

function rtfToText(raw: string): string {
  const win1250 = new TextDecoder("windows-1250");
  const stack: { skip: boolean; uc: number }[] = [{ skip: false, uc: 1 }];
  let out = "";
  let skipChars = 0;
  let i = 0;

  while (i < raw.length) {
    const ch = raw[i];
    const cur = stack[stack.length - 1];
    if (ch === "{") {
      stack.push({ skip: cur.skip, uc: cur.uc });
      i++;
      continue;
    }
    if (ch === "}") {
      if (stack.length > 1) stack.pop();
      i++;
      continue;
    }
    if (ch === "\\") {
      i++;
      if (i >= raw.length) break;
      const next = raw[i];
      if (next === "\\" || next === "{" || next === "}") {
        if (!cur.skip && skipChars === 0) out += next;
        if (skipChars > 0) skipChars--;
        i++;
        continue;
      }
      if (next === "'") {
        const hex = raw.slice(i + 1, i + 3);
        if (/^[0-9a-fA-F]{2}$/.test(hex)) {
          if (!cur.skip && skipChars === 0) out += win1250.decode(Uint8Array.of(parseInt(hex, 16)));
          if (skipChars > 0) skipChars--;
          i += 3;
          continue;
        }
      }
      if (next === "*") {
        cur.skip = true;
        i++;
        continue;
      }
      if (next === "~") { if (!cur.skip) out += " "; i++; continue; }
      if (next === "-") { i++; continue; }
      if (next === "_") { if (!cur.skip) out += "-"; i++; continue; }
      if (next === "\r" || next === "\n") { if (!cur.skip) out += "\n"; i++; continue; }

      const m = /^([a-zA-Z]+)(-?\d+)?[ ]?/.exec(raw.slice(i));
      if (m) {
        const word = m[1];
        const param = m[2] !== undefined ? Number(m[2]) : null;
        i += m[0].length;
        if (SKIP_RTF_DEST.has(word)) { cur.skip = true; continue; }
        if (word === "uc" && param != null) { cur.uc = Math.max(0, param); continue; }
        if (word === "u" && param != null) {
          const code = param < 0 ? param + 65536 : param;
          if (!cur.skip) out += String.fromCodePoint(code);
          skipChars = cur.uc;
          continue;
        }
        if (!cur.skip) {
          if (word === "par" || word === "line" || word === "row") out += "\n";
          else if (word === "tab" || word === "cell") out += " | ";
          else if (word === "emdash") out += "—";
          else if (word === "endash") out += "–";
          else if (word === "bullet") out += "• ";
        }
        continue;
      }
      i++;
      continue;
    }
    if (ch === "\r" || ch === "\n") { i++; continue; }
    if (!cur.skip) {
      if (skipChars > 0) skipChars--;
      else out += ch;
    }
    i++;
  }
  return out.replace(/[ \t]+\n/g, "\n").replace(/\n{3,}/g, "\n\n").trim();
}

function cleanWordText(raw: string): string {
  // Odstrani skrite dele polj (\x13 koda \x14 prikaz \x15 → ostane samo prikaz)
  let s = "";
  let depth = 0;
  let showField = false;
  for (let i = 0; i < raw.length; i++) {
    const code = raw.charCodeAt(i);
    if (code === 0x13) { depth++; showField = false; continue; }
    if (code === 0x14 && depth > 0) { showField = true; continue; }
    if (code === 0x15 && depth > 0) { depth--; showField = depth > 0; continue; }
    if (depth > 0 && !showField) continue;
    s += raw[i];
  }
  return s
    .replace(/\x07\x07/g, "\n")
    .replace(/\x07/g, " | ")
    .replace(/[\r\x0b\x0c]/g, "\n")
    .replace(/[\x00-\x08\x0e-\x1f]/g, "")
    .replace(/[ \t]+\n/g, "\n")
    .replace(/\n{3,}/g, "\n\n")
    .trim();
}

function readCfbfStreams(buf: Buffer): Map<string, Buffer> {
  if (buf.length < 512 || !buf.subarray(0, 8).equals(CFBF_SIG)) {
    throw new ParseError("Datoteka ni veljaven Word (.doc) dokument.", 415);
  }
  const sectorShift = buf.readUInt16LE(30);
  const miniShift = buf.readUInt16LE(32);
  if (sectorShift < 7 || sectorShift > 16 || miniShift < 4 || miniShift > sectorShift) {
    throw new ParseError("Strukture Word (.doc) dokumenta ni mogoče prebrati.", 415);
  }
  const sectorSize = 1 << sectorShift;
  const miniSectorSize = 1 << miniShift;
  const firstDirSector = buf.readUInt32LE(48);
  const miniCutoff = buf.readUInt32LE(56);
  const firstMiniFatSector = buf.readUInt32LE(60);
  const firstDifatSector = buf.readUInt32LE(68);
  const numDifatSectors = buf.readUInt32LE(72);

  const sectorSlice = (sec: number): Buffer => {
    const off = (sec + 1) * sectorSize;
    if (sec > MAXREGSECT || off < 0 || off >= buf.length) return Buffer.alloc(0);
    return buf.subarray(off, Math.min(buf.length, off + sectorSize));
  };

  // Zberi sektorje FAT iz glave (109 vnosov) in veriženega DIFAT
  const fatSectors: number[] = [];
  for (let i = 0; i < 109; i++) {
    const sec = buf.readUInt32LE(76 + i * 4);
    if (sec <= MAXREGSECT) fatSectors.push(sec);
  }
  let difatSec = firstDifatSector;
  const seenDifat = new Set<number>();
  for (let d = 0; d < Math.min(numDifatSectors, 1024) && difatSec <= MAXREGSECT; d++) {
    if (seenDifat.has(difatSec)) break;
    seenDifat.add(difatSec);
    const s = sectorSlice(difatSec);
    if (s.length < 8) break;
    const entries = Math.floor((s.length - 4) / 4);
    for (let j = 0; j < entries; j++) {
      const sec = s.readUInt32LE(j * 4);
      if (sec <= MAXREGSECT) fatSectors.push(sec);
    }
    difatSec = s.readUInt32LE(entries * 4);
  }

  const fat: number[] = [];
  for (const sec of fatSectors) {
    const s = sectorSlice(sec);
    for (let off = 0; off + 4 <= s.length; off += 4) fat.push(s.readUInt32LE(off));
  }

  const readChain = (start: number, limitBytes = MAX_FILE_BYTES): Buffer => {
    if (start > MAXREGSECT) return Buffer.alloc(0);
    const chunks: Buffer[] = [];
    const seen = new Set<number>();
    let cur = start;
    let total = 0;
    for (let step = 0; step < MAX_CHAIN_STEPS && cur <= MAXREGSECT; step++) {
      if (seen.has(cur)) break;
      seen.add(cur);
      const s = sectorSlice(cur);
      if (!s.length) break;
      chunks.push(s);
      total += s.length;
      if (total >= limitBytes) break;
      cur = cur < fat.length ? fat[cur] : ENDOFCHAIN;
    }
    const joined = Buffer.concat(chunks);
    return joined.length > limitBytes ? joined.subarray(0, limitBytes) : joined;
  };

  const dirBuf = readChain(firstDirSector, MAX_FILE_BYTES);
  type DirEntry = { name: string; type: number; start: number; size: number };
  const entries: DirEntry[] = [];
  for (let off = 0; off + 128 <= dirBuf.length; off += 128) {
    const type = dirBuf[off + 66];
    if (type === 0) continue;
    const nameLen = Math.min(64, dirBuf.readUInt16LE(off + 64));
    const name = nameLen >= 2 ? dirBuf.subarray(off, off + nameLen - 2).toString("utf16le").replace(/\0+$/, "") : "";
    const start = dirBuf.readUInt32LE(off + 116);
    const size = dirBuf.readUInt32LE(off + 120);
    entries.push({ name, type, start, size });
  }

  const root = entries.find((e) => e.type === 5);
  const miniStream = root && root.size > 0 ? readChain(root.start, Math.min(root.size, MAX_FILE_BYTES)) : Buffer.alloc(0);
  const miniFatBuf = firstMiniFatSector <= MAXREGSECT ? readChain(firstMiniFatSector, MAX_FILE_BYTES) : Buffer.alloc(0);
  const miniFat: number[] = [];
  for (let off = 0; off + 4 <= miniFatBuf.length; off += 4) miniFat.push(miniFatBuf.readUInt32LE(off));

  const readMiniChain = (start: number, size: number): Buffer => {
    const chunks: Buffer[] = [];
    const seen = new Set<number>();
    let cur = start;
    let total = 0;
    for (let step = 0; step < MAX_CHAIN_STEPS && cur <= MAXREGSECT && total < size; step++) {
      if (seen.has(cur)) break;
      seen.add(cur);
      const off = cur * miniSectorSize;
      if (off < 0 || off >= miniStream.length) break;
      const slice = miniStream.subarray(off, Math.min(miniStream.length, off + miniSectorSize));
      chunks.push(slice);
      total += slice.length;
      cur = cur < miniFat.length ? miniFat[cur] : ENDOFCHAIN;
    }
    const joined = Buffer.concat(chunks);
    return joined.subarray(0, Math.min(joined.length, size));
  };

  const streams = new Map<string, Buffer>();
  for (const e of entries) {
    if (e.type !== 2 || !e.name) continue;
    const size = Math.min(e.size, MAX_FILE_BYTES);
    const data = size > 0 && size < miniCutoff && miniStream.length > 0
      ? readMiniChain(e.start, size)
      : readChain(e.start, size);
    streams.set(e.name, data);
  }
  return streams;
}

function parseWord97To2003(buf: Buffer): string {
  const streams = readCfbfStreams(buf);
  const wordDoc = streams.get("WordDocument");
  if (!wordDoc || wordDoc.length < 0x01AA) {
    throw new ParseError("Datoteka ni veljaven Word (.doc) dokument.", 415);
  }
  const wIdent = wordDoc.readUInt16LE(0);
  if (wIdent !== 0xa5ec) {
    throw new ParseError("Starejša oblika te datoteke ni podprta. Shranite jo v Wordu kot .docx ali .pdf in jo naložite znova.", 415);
  }
  const flags = wordDoc.readUInt16LE(0x000a);
  if ((flags & 0x0100) !== 0) {
    throw new ParseError("Word dokument (.doc) je zaščiten z geslom. Odklenite ga ali shranite kot .docx in ga naložite znova.", 422);
  }
  const tableName = (flags & 0x0200) !== 0 ? "1Table" : "0Table";
  const tableStream = streams.get(tableName);
  if (!tableStream) {
    throw new ParseError("Vsebina Word (.doc) dokumenta je nepopolna. Shranite ga kot .docx in ga naložite znova.", 415);
  }

  const fcClx = wordDoc.readUInt32LE(0x01a2);
  const lcbClx = wordDoc.readUInt32LE(0x01a6);
  if (lcbClx === 0 || fcClx + lcbClx > tableStream.length) {
    return "";
  }
  const clx = tableStream.subarray(fcClx, fcClx + lcbClx);
  let pos = 0;
  while (pos < clx.length && clx[pos] === 0x01) {
    if (pos + 3 > clx.length) break;
    const cb = clx.readUInt16LE(pos + 1);
    pos += 3 + cb;
  }
  if (pos + 5 > clx.length || clx[pos] !== 0x02) {
    throw new ParseError("Besedila iz Word (.doc) dokumenta ni bilo mogoče prebrati. Shranite ga kot .docx in poskusite znova.", 415);
  }
  const pcdtLen = clx.readUInt32LE(pos + 1);
  pos += 5;
  const plcPcd = clx.subarray(pos, Math.min(clx.length, pos + pcdtLen));
  if (plcPcd.length < 16) return "";

  const n = Math.floor((plcPcd.length - 4) / 12);
  const win1250 = new TextDecoder("windows-1250");
  const pieces: string[] = [];
  for (let k = 0; k < n; k++) {
    const cp0 = plcPcd.readUInt32LE(k * 4);
    const cp1 = plcPcd.readUInt32LE((k + 1) * 4);
    const charCount = cp1 - cp0;
    if (charCount <= 0 || charCount > 5_000_000) continue;
    const pcdOff = (n + 1) * 4 + k * 8;
    if (pcdOff + 8 > plcPcd.length) break;
    const fcField = plcPcd.readUInt32LE(pcdOff + 2);
    const compressed = (fcField & 0x40000000) !== 0;
    if (compressed) {
      const byteOff = (fcField & 0x3fffffff) >>> 1;
      if (byteOff >= wordDoc.length) continue;
      const slice = wordDoc.subarray(byteOff, Math.min(wordDoc.length, byteOff + charCount));
      pieces.push(win1250.decode(slice));
    } else {
      const byteOff = fcField & 0x3fffffff;
      if (byteOff >= wordDoc.length) continue;
      const byteEnd = Math.min(wordDoc.length, byteOff + charCount * 2);
      pieces.push(wordDoc.subarray(byteOff, byteEnd - ((byteEnd - byteOff) % 2)).toString("utf16le"));
    }
  }
  return cleanWordText(pieces.join(""));
}

/** Prebere besedilo iz datoteke .doc (Word 97–2003 OLE2, RTF, HTML/XML ali preimenovan .docx). */
export async function docText(buf: Buffer): Promise<string> {
  if (!buf.length) throw new ParseError("Word datoteka (.doc) je prazna.", 400);
  if (buf.length > MAX_FILE_BYTES) throw new ParseError("Word datoteka (.doc) je večja od 25 MB.", 413);
  if (buf[0] === 0x50 && buf[1] === 0x4b) return docxText(buf);

  const head = buf.subarray(0, 256).toString("latin1").trimStart().toLowerCase();
  if (head.startsWith("{\\rtf")) return rtfToText(buf.toString("latin1"));
  if (head.startsWith("<html") || head.startsWith("<!doctype") || head.startsWith("<?xml") || head.startsWith("<w:worddocument")) {
    return stripHtmlDoc(decodeText(buf));
  }
  if (buf.length >= 8 && buf.subarray(0, 8).equals(CFBF_SIG)) {
    return parseWord97To2003(buf);
  }
  throw new ParseError("Datoteka ni veljaven Word (.doc) dokument. Shranite jo v Wordu kot .docx ali .pdf in jo naložite znova.", 415);
}
