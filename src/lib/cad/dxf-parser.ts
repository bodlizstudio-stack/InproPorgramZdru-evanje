// Branje CAD načrtov: ASCII .dxf (sloji, bloki, besedila, kote, dolžine, površine, šrafure)
import { DWG_UNSUPPORTED_MESSAGE, MAX_FILE_BYTES, ParseError, decodeText, extOf } from "../assistant/file-parser.ts";

export { DWG_UNSUPPORTED_MESSAGE };

export type CadUnits = {
  code: number;
  name: string;
  lengthToMeters: number | null;
  areaToSqMeters: number | null;
};

export type CadLayerSummary = {
  name: string;
  entityCount: number;
  lineLengthRaw: number;
  lineLengthM: number | null;
  closedAreaRaw: number;
  closedAreaM2: number | null;
  hatchAreaRaw: number;
  hatchAreaM2: number | null;
  hatchPatterns: string[];
  blockCounts: Record<string, number>;
  sampleTexts: string[];
};

export type CadBlockSummary = {
  name: string;
  count: number;
  layers: string[];
  sampleAttributes: string[];
};

export type CadDimensionSummary = {
  layer: string;
  count: number;
  values: string[];
};

export type CadTextEntry = {
  layer: string;
  text: string;
  kind: "TEXT" | "MTEXT" | "ATTRIB";
};

export type CadParseResult = {
  format: "dxf";
  fileName: string;
  warning?: string;
  acadVer?: string;
  codepage?: string;
  units: CadUnits;
  totalEntities: number;
  layers: CadLayerSummary[];
  blocks: CadBlockSummary[];
  dimensions: CadDimensionSummary[];
  texts: CadTextEntry[];
  summaryText: string;
};

const MAX_ENTITIES = 250_000;

const INSUNITS_MAP: Record<number, { name: string; lengthToMeters: number | null }> = {
  0: { name: "Nedoločene enote", lengthToMeters: null },
  1: { name: "palci (in)", lengthToMeters: 0.0254 },
  2: { name: "čevlji (ft)", lengthToMeters: 0.3048 },
  3: { name: "milje (mi)", lengthToMeters: 1609.344 },
  4: { name: "milimetri (mm)", lengthToMeters: 0.001 },
  5: { name: "centimetri (cm)", lengthToMeters: 0.01 },
  6: { name: "metri (m)", lengthToMeters: 1 },
  7: { name: "kilometri (km)", lengthToMeters: 1000 },
  10: { name: "jardi (yd)", lengthToMeters: 0.9144 },
  14: { name: "decimetri (dm)", lengthToMeters: 0.1 },
};

export function unitsFromCode(code: number): CadUnits {
  const hit = INSUNITS_MAP[code] ?? { name: `Enota #${code}`, lengthToMeters: null };
  return {
    code,
    name: hit.name,
    lengthToMeters: hit.lengthToMeters,
    areaToSqMeters: hit.lengthToMeters != null ? hit.lengthToMeters * hit.lengthToMeters : null,
  };
}

/** Očisti DXF / MTEXT kontrolne kode, ubežna zaporedja \U+XXXX in posebne znake %%. */
export function cleanDxfText(raw: string): string {
  if (!raw) return "";
  let s = String(raw);
  // Zaščiti pobegle poševnice in zavite oklepaje pred odstranjevanjem MTEXT kod
  s = s
    .replace(/\\\\/g, "\u0001BS\u0001")
    .replace(/\\\{/g, "\u0001LB\u0001")
    .replace(/\\\}/g, "\u0001RB\u0001")
    .replace(/\\U\+([0-9A-Fa-f]{4})/g, (_, hex: string) => {
      const cp = parseInt(hex, 16);
      return Number.isFinite(cp) ? String.fromCodePoint(cp) : "";
    })
    .replace(/\\M\+([0-9A-Fa-f]{5})/gi, (_, hex: string) => {
      // DXF MIF zapis za šumnike (npr. Windows-1250 / ANSI): zadnja dva bajta v kodi
      const code = parseInt(hex.slice(1), 16);
      return Number.isFinite(code) && code <= 0xff ? new TextDecoder("windows-1250").decode(Uint8Array.of(code)) : "";
    });

  // Posebne DXF %% kode
  s = s
    .replace(/%%c/gi, "Ø")
    .replace(/%%d/gi, "°")
    .replace(/%%p/gi, "±")
    .replace(/%%[uo]/gi, "")
    .replace(/%%(\d{3})/g, (_, d: string) => String.fromCharCode(parseInt(d, 10)));

  // MTEXT prelomi in kontrolne oznake
  s = s
    .replace(/\\P/g, "\n")
    .replace(/\\~/g, " ")
    .replace(/\\S([^;]*);/g, (_, body: string) => body.replace(/\^/g, "/"))
    .replace(/\\[fFHCTWQA](?:[^;]*);/g, "")
    .replace(/\\[OoLlKk]/g, "")
    .replace(/[{}]/g, "")
    .replace(/\u0001BS\u0001/g, "\\")
    .replace(/\u0001LB\u0001/g, "{")
    .replace(/\u0001RB\u0001/g, "}");

  return s.replace(/[ \t]+\n/g, "\n").replace(/\n{3,}/g, "\n\n").replace(/[ \t]{2,}/g, " ").trim();
}

type Vertex2D = { x: number; y: number; bulge: number };

function segmentLengthAndArea(a: Vertex2D, b: Vertex2D): { len: number; signedArea2: number } {
  const dx = b.x - a.x;
  const dy = b.y - a.y;
  const chord = Math.hypot(dx, dy);
  const shoelace = a.x * b.y - b.x * a.y;
  if (!a.bulge || Math.abs(a.bulge) < 1e-9 || chord < 1e-12) {
    return { len: chord, signedArea2: shoelace };
  }
  const bulge = a.bulge;
  const theta = 4 * Math.atan(Math.abs(bulge));
  const halfSin = Math.sin(theta / 2);
  if (Math.abs(halfSin) < 1e-12) return { len: chord, signedArea2: shoelace };
  const radius = (chord / 2) / halfSin;
  const arcLen = radius * theta;
  const segArea = 0.5 * radius * radius * (theta - Math.sin(theta)) * Math.sign(bulge);
  return { len: arcLen, signedArea2: shoelace + 2 * segArea };
}

function polylineMetrics(pts: Vertex2D[], closedFlag: boolean): { length: number; closedArea: number } {
  if (pts.length < 2) return { length: 0, closedArea: 0 };
  const first = pts[0];
  const last = pts[pts.length - 1];
  const sameEndpoint = pts.length >= 3 && Math.hypot(first.x - last.x, first.y - last.y) < 1e-5;
  const closed = closedFlag || sameEndpoint;

  let length = 0;
  let area2 = 0;
  for (let i = 0; i < pts.length - 1; i++) {
    const seg = segmentLengthAndArea(pts[i], pts[i + 1]);
    length += seg.len;
    area2 += seg.signedArea2;
  }
  if (closed && !sameEndpoint) {
    const seg = segmentLengthAndArea(last, first);
    length += seg.len;
    area2 += seg.signedArea2;
  }
  const closedArea = closed && pts.length >= 3 ? Math.abs(area2) / 2 : 0;
  return { length, closedArea };
}

function loopArea(pts: Vertex2D[]): number {
  if (pts.length < 3) return 0;
  let area2 = 0;
  for (let i = 0; i < pts.length; i++) {
    const a = pts[i];
    const b = pts[(i + 1) % pts.length];
    area2 += segmentLengthAndArea(a, b).signedArea2;
  }
  return Math.abs(area2) / 2;
}

type LayerAcc = {
  name: string;
  entityCount: number;
  lineLengthRaw: number;
  closedAreaRaw: number;
  hatchAreaRaw: number;
  hatchPatterns: Set<string>;
  blockCounts: Map<string, number>;
  sampleTexts: string[];
  sampleSeen: Set<string>;
};

type BlockAcc = {
  name: string;
  count: number;
  layers: Set<string>;
  sampleAttributes: string[];
  attrSeen: Set<string>;
};

type DimAcc = {
  layer: string;
  count: number;
  values: string[];
  seen: Set<string>;
};

const round2 = (n: number): number => Math.round(n * 100) / 100;
const round3 = (n: number): number => Math.round(n * 1000) / 1000;

function decodeDxfBuffer(buf: Buffer): string {
  // Če datoteka nima UTF-8 BOM, preverimo, ali je ANSI_1250 ali UTF-8
  const raw = decodeText(buf);
  if (raw.includes("\uFFFD")) {
    return new TextDecoder("windows-1250").decode(buf);
  }
  return raw;
}

type DxfPair = { code: number; val: string };

function readPairs(text: string): DxfPair[] {
  const lines = text.split(/\r?\n/);
  const pairs: DxfPair[] = [];
  for (let i = 0; i + 1 < lines.length; i += 2) {
    const code = Number(lines[i].trim());
    if (!Number.isInteger(code)) continue;
    pairs.push({ code, val: lines[i + 1] ?? "" });
  }
  return pairs;
}

/** Razčleni ASCII DXF datoteko v strukturiran povzetek slojev, blokov, besedil, kot in geometrije. */
export function parseDxf(fileName: string, buf: Buffer): CadParseResult {
  if (!buf.length) throw new ParseError(`Datoteka »${fileName}« je prazna.`, 400);
  if (buf.length > MAX_FILE_BYTES) throw new ParseError(`Datoteka »${fileName}« je večja od 25 MB.`, 413);
  if (buf.subarray(0, 18).toString("latin1").startsWith("AutoCAD Binary DXF")) {
    throw new ParseError(
      `Datoteka »${fileName}« je v binarnem formatu DXF. V CAD programu jo shranite kot ASCII DXF (*.dxf).`,
      422,
    );
  }

  const text = decodeDxfBuffer(buf);
  const pairs = readPairs(text);
  if (!pairs.length || !pairs.some((p) => p.code === 0 && p.val.trim() === "SECTION")) {
    throw new ParseError(`Datoteka »${fileName}« ni veljaven ASCII DXF dokument.`, 422);
  }

  let acadVer: string | undefined;
  let codepage: string | undefined;
  let insunits = 0;

  const layersMap = new Map<string, LayerAcc>();
  const getLayer = (rawName: string): LayerAcc => {
    const name = cleanDxfText(rawName) || "0";
    let acc = layersMap.get(name);
    if (!acc) {
      acc = {
        name,
        entityCount: 0,
        lineLengthRaw: 0,
        closedAreaRaw: 0,
        hatchAreaRaw: 0,
        hatchPatterns: new Set(),
        blockCounts: new Map(),
        sampleTexts: [],
        sampleSeen: new Set(),
      };
      layersMap.set(name, acc);
    }
    return acc;
  };
  const pushLayerText = (acc: LayerAcc, t: string) => {
    if (!t || acc.sampleTexts.length >= 25 || acc.sampleSeen.has(t)) return;
    acc.sampleSeen.add(t);
    acc.sampleTexts.push(t);
  };

  const blocksMap = new Map<string, BlockAcc>();
  const definedBlocks = new Set<string>();
  const getBlock = (rawName: string): BlockAcc => {
    const name = cleanDxfText(rawName) || "(neznan blok)";
    let acc = blocksMap.get(name);
    if (!acc) {
      acc = { name, count: 0, layers: new Set(), sampleAttributes: [], attrSeen: new Set() };
      blocksMap.set(name, acc);
    }
    return acc;
  };

  const dimsMap = new Map<string, DimAcc>();
  const texts: CadTextEntry[] = [];
  const textSeen = new Set<string>();
  const pushText = (layer: string, txt: string, kind: CadTextEntry["kind"]) => {
    const clean = cleanDxfText(txt);
    if (!clean) return;
    const key = `${layer}|${kind}|${clean}`;
    if (!textSeen.has(key) && texts.length < 4000) {
      textSeen.add(key);
      texts.push({ layer, text: clean, kind });
    }
    pushLayerText(getLayer(layer), clean);
  };

  let section = "";
  let totalEntities = 0;
  let i = 0;

  while (i < pairs.length) {
    const p = pairs[i];
    if (p.code === 0 && p.val.trim() === "SECTION") {
      const namePair = pairs[i + 1];
      section = namePair && namePair.code === 2 ? namePair.val.trim().toUpperCase() : "";
      i += 2;
      continue;
    }
    if (p.code === 0 && p.val.trim() === "ENDSEC") {
      section = "";
      i++;
      continue;
    }

    if (section === "HEADER") {
      if (p.code === 9) {
        const varName = p.val.trim().toUpperCase();
        const next = pairs[i + 1];
        if (varName === "$ACADVER" && next) acadVer = next.val.trim();
        else if (varName === "$DWGCODEPAGE" && next) codepage = next.val.trim();
        else if (varName === "$INSUNITS" && next) {
          const n = Number(next.val.trim());
          if (Number.isInteger(n) && n >= 0) insunits = n;
        }
        i += 2;
        continue;
      }
      i++;
      continue;
    }

    if (section === "TABLES") {
      if (p.code === 0 && p.val.trim() === "LAYER") {
        let j = i + 1;
        while (j < pairs.length && pairs[j].code !== 0) {
          if (pairs[j].code === 2) getLayer(pairs[j].val);
          j++;
        }
        i = j;
        continue;
      }
      i++;
      continue;
    }

    if (section === "BLOCKS") {
      if (p.code === 0 && p.val.trim() === "BLOCK") {
        let j = i + 1;
        while (j < pairs.length && pairs[j].code !== 0) {
          if (pairs[j].code === 2) {
            const bname = cleanDxfText(pairs[j].val);
            if (bname && !/^\*(Model|Paper)_Space/i.test(bname)) definedBlocks.add(bname);
          }
          j++;
        }
        i = j;
        continue;
      }
      i++;
      continue;
    }

    if (section === "ENTITIES") {
      if (p.code !== 0) { i++; continue; }
      const type = p.val.trim().toUpperCase();
      let j = i + 1;
      const body: DxfPair[] = [];
      while (j < pairs.length && pairs[j].code !== 0) {
        body.push(pairs[j]);
        j++;
      }
      i = j;
      if (type === "SEQEND" || type === "VERTEX" || type === "ATTRIB") continue;
      if (++totalEntities > MAX_ENTITIES) break;

      const firstVal = (code: number): string | undefined => body.find((x) => x.code === code)?.val;
      const numVal = (code: number, def = 0): number => {
        const v = firstVal(code);
        const n = v == null ? NaN : Number(v.trim());
        return Number.isFinite(n) ? n : def;
      };

      const layerName = cleanDxfText(firstVal(8) ?? "0") || "0";
      const layer = getLayer(layerName);
      layer.entityCount++;

      if (type === "LINE") {
        const len = Math.hypot(
          numVal(11) - numVal(10),
          numVal(21) - numVal(20),
          numVal(31) - numVal(30),
        );
        layer.lineLengthRaw += len;
      } else if (type === "LWPOLYLINE") {
        const pts: Vertex2D[] = [];
        let cur: Vertex2D | null = null;
        for (const pair of body) {
          if (pair.code === 10) {
            if (cur) pts.push(cur);
            cur = { x: Number(pair.val) || 0, y: 0, bulge: 0 };
          } else if (pair.code === 20 && cur) {
            cur.y = Number(pair.val) || 0;
          } else if (pair.code === 42 && cur) {
            cur.bulge = Number(pair.val) || 0;
          }
        }
        if (cur) pts.push(cur);
        const closed = (numVal(70) & 1) !== 0;
        const m = polylineMetrics(pts, closed);
        layer.lineLengthRaw += m.length;
        layer.closedAreaRaw += m.closedArea;
      } else if (type === "POLYLINE") {
        const closed = (numVal(70) & 1) !== 0;
        const pts: Vertex2D[] = [];
        while (i < pairs.length) {
          if (pairs[i].code !== 0) { i++; continue; }
          const sub = pairs[i].val.trim().toUpperCase();
          if (sub === "SEQEND") { i++; break; }
          if (sub !== "VERTEX") break;
          let k = i + 1;
          const v: Vertex2D = { x: 0, y: 0, bulge: 0 };
          while (k < pairs.length && pairs[k].code !== 0) {
            if (pairs[k].code === 10) v.x = Number(pairs[k].val) || 0;
            else if (pairs[k].code === 20) v.y = Number(pairs[k].val) || 0;
            else if (pairs[k].code === 42) v.bulge = Number(pairs[k].val) || 0;
            k++;
          }
          pts.push(v);
          i = k;
        }
        const m = polylineMetrics(pts, closed);
        layer.lineLengthRaw += m.length;
        layer.closedAreaRaw += m.closedArea;
      } else if (type === "CIRCLE") {
        const r = Math.abs(numVal(40));
        layer.lineLengthRaw += 2 * Math.PI * r;
        layer.closedAreaRaw += Math.PI * r * r;
      } else if (type === "ARC") {
        const r = Math.abs(numVal(40));
        const a0 = numVal(50);
        const a1 = numVal(51);
        let span = (a1 - a0) % 360;
        if (span <= 0) span += 360;
        layer.lineLengthRaw += r * (span * Math.PI / 180);
      } else if (type === "ELLIPSE") {
        const a = Math.hypot(numVal(11), numVal(21), numVal(31));
        const ratio = Math.abs(numVal(40, 1));
        const b = a * ratio;
        const p0 = numVal(41, 0);
        const p1 = numVal(42, Math.PI * 2);
        const full = Math.abs(p1 - p0) >= Math.PI * 2 - 1e-3;
        // Ramanujanov približek obsega elipse
        const h = ((a - b) * (a - b)) / Math.max(1e-12, (a + b) * (a + b));
        const perim = Math.PI * (a + b) * (1 + (3 * h) / (10 + Math.sqrt(4 - 3 * h)));
        layer.lineLengthRaw += full ? perim : perim * (Math.abs(p1 - p0) / (Math.PI * 2));
        if (full) layer.closedAreaRaw += Math.PI * a * b;
      } else if (type === "HATCH") {
        const pattern = cleanDxfText(firstVal(2) ?? "");
        if (pattern) layer.hatchPatterns.add(pattern);
        const outerAreas: number[] = [];
        const innerAreas: number[] = [];
        let k = 0;
        while (k < body.length) {
          if (body[k].code !== 92) { k++; continue; }
          const pathType = Number(body[k].val) || 0;
          const isPoly = (pathType & 2) !== 0;
          const isOuter = (pathType & 1) !== 0 || (pathType & 16) !== 0;
          k++;
          let pts: Vertex2D[] = [];
          if (isPoly) {
            let count = 0;
            while (k < body.length && body[k].code !== 92 && body[k].code !== 75) {
              if (body[k].code === 93) { count = Number(body[k].val) || 0; k++; break; }
              k++;
            }
            let cur: Vertex2D | null = null;
            while (k < body.length && body[k].code !== 92 && body[k].code !== 97 && pts.length <= count) {
              const pair = body[k];
              if (pair.code === 10) {
                if (cur) pts.push(cur);
                if (pts.length >= count && count > 0) break;
                cur = { x: Number(pair.val) || 0, y: 0, bulge: 0 };
              } else if (pair.code === 20 && cur) {
                cur.y = Number(pair.val) || 0;
              } else if (pair.code === 42 && cur) {
                cur.bulge = Number(pair.val) || 0;
              } else if (pair.code === 97) break;
              k++;
            }
            if (cur && (count === 0 || pts.length < count)) pts.push(cur);
          } else {
            // Robne poti (edge path): beremo zaporedne robove tipa 1 (daljica)
            let edgeCount = 0;
            while (k < body.length && body[k].code !== 92 && body[k].code !== 93) k++;
            if (k < body.length && body[k].code === 93) { edgeCount = Number(body[k].val) || 0; k++; }
            let edgesRead = 0;
            while (k < body.length && body[k].code !== 92 && body[k].code !== 97 && (edgeCount === 0 || edgesRead < edgeCount)) {
              if (body[k].code === 72) {
                const edgeType = Number(body[k].val) || 0;
                edgesRead++;
                k++;
                if (edgeType === 1) {
                  let x1 = 0, y1 = 0;
                  while (k < body.length && body[k].code !== 72 && body[k].code !== 92 && body[k].code !== 97) {
                    if (body[k].code === 10) x1 = Number(body[k].val) || 0;
                    else if (body[k].code === 20) y1 = Number(body[k].val) || 0;
                    else if (body[k].code === 11 || body[k].code === 21) { /* končna točka naslednjega roba */ }
                    k++;
                  }
                  pts.push({ x: x1, y: y1, bulge: 0 });
                } else {
                  while (k < body.length && body[k].code !== 72 && body[k].code !== 92 && body[k].code !== 97) k++;
                }
              } else k++;
            }
          }
          const area = loopArea(pts);
          if (area > 0) {
            if (isOuter || outerAreas.length === 0) outerAreas.push(area);
            else innerAreas.push(area);
          }
        }
        const net = Math.max(0, outerAreas.reduce((a, b) => a + b, 0) - innerAreas.reduce((a, b) => a + b, 0));
        layer.hatchAreaRaw += net;
      } else if (type === "INSERT") {
        const bname = cleanDxfText(firstVal(2) ?? "");
        if (bname && !/^\*(Model|Paper)_Space/i.test(bname)) {
          const blk = getBlock(bname);
          blk.count++;
          blk.layers.add(layerName);
          layer.blockCounts.set(bname, (layer.blockCounts.get(bname) ?? 0) + 1);
          if (numVal(66, 0) === 1) {
            while (i < pairs.length) {
              if (pairs[i].code !== 0) { i++; continue; }
              const sub = pairs[i].val.trim().toUpperCase();
              if (sub === "SEQEND") { i++; break; }
              if (sub !== "ATTRIB") break;
              let k = i + 1;
              let attrLayer = layerName;
              let attrText = "";
              while (k < pairs.length && pairs[k].code !== 0) {
                if (pairs[k].code === 8) attrLayer = cleanDxfText(pairs[k].val) || layerName;
                else if (pairs[k].code === 1) attrText = pairs[k].val;
                k++;
              }
              const cleaned = cleanDxfText(attrText);
              if (cleaned) {
                if (blk.sampleAttributes.length < 15 && !blk.attrSeen.has(cleaned)) {
                  blk.attrSeen.add(cleaned);
                  blk.sampleAttributes.push(cleaned);
                }
                pushText(attrLayer, cleaned, "ATTRIB");
              }
              i = k;
            }
          }
        }
      } else if (type === "TEXT") {
        const txt = firstVal(1) ?? "";
        pushText(layerName, txt, "TEXT");
      } else if (type === "MTEXT") {
        const chunks = body.filter((x) => x.code === 3).map((x) => x.val);
        const tail = firstVal(1) ?? "";
        pushText(layerName, chunks.join("") + tail, "MTEXT");
      } else if (type === "DIMENSION") {
        let dim = dimsMap.get(layerName);
        if (!dim) {
          dim = { layer: layerName, count: 0, values: [], seen: new Set() };
          dimsMap.set(layerName, dim);
        }
        dim.count++;
        const override = cleanDxfText(firstVal(1) ?? "");
        const measured = firstVal(42) != null ? Number(firstVal(42)!.trim()) : NaN;
        let valText = "";
        if (override && override !== "<>") {
          valText = Number.isFinite(measured) && override.includes("<>")
            ? override.replace("<>", String(round3(measured)))
            : override;
        } else if (Number.isFinite(measured)) {
          valText = String(round3(measured));
        } else if (firstVal(13) != null && firstVal(14) != null) {
          const d = Math.hypot(numVal(14) - numVal(13), numVal(24) - numVal(23));
          if (d > 0) valText = String(round3(d));
        }
        if (valText && dim.values.length < 20 && !dim.seen.has(valText)) {
          dim.seen.add(valText);
          dim.values.push(valText);
        }
      }
      continue;
    }
    i++;
  }

  const units = unitsFromCode(insunits);
  const toM = (raw: number): number | null => units.lengthToMeters != null ? round3(raw * units.lengthToMeters) : null;
  const toM2 = (raw: number): number | null => units.areaToSqMeters != null ? round3(raw * units.areaToSqMeters) : null;

  const layers: CadLayerSummary[] = [...layersMap.values()]
    .map((l) => ({
      name: l.name,
      entityCount: l.entityCount,
      lineLengthRaw: round3(l.lineLengthRaw),
      lineLengthM: toM(l.lineLengthRaw),
      closedAreaRaw: round3(l.closedAreaRaw),
      closedAreaM2: toM2(l.closedAreaRaw),
      hatchAreaRaw: round3(l.hatchAreaRaw),
      hatchAreaM2: toM2(l.hatchAreaRaw),
      hatchPatterns: [...l.hatchPatterns].slice(0, 10),
      blockCounts: Object.fromEntries([...l.blockCounts.entries()].sort((a, b) => b[1] - a[1])),
      sampleTexts: l.sampleTexts,
    }))
    .sort((a, b) => (b.entityCount + b.closedAreaRaw + b.hatchAreaRaw) - (a.entityCount + a.closedAreaRaw + a.hatchAreaRaw));

  // Dodaj še definirane bloke brez INSERT ponovitev kot informacijo (count = 0), če sploh ni INSERT-ov
  const blocks: CadBlockSummary[] = [...blocksMap.values()]
    .map((b) => ({
      name: b.name,
      count: b.count,
      layers: [...b.layers],
      sampleAttributes: b.sampleAttributes,
    }))
    .sort((a, b) => b.count - a.count);

  if (!blocks.length && definedBlocks.size) {
    for (const name of [...definedBlocks].slice(0, 40)) {
      blocks.push({ name, count: 0, layers: [], sampleAttributes: [] });
    }
  }

  const dimensions: CadDimensionSummary[] = [...dimsMap.values()]
    .map((d) => ({ layer: d.layer, count: d.count, values: d.values }))
    .sort((a, b) => b.count - a.count);

  const result: CadParseResult = {
    format: "dxf",
    fileName,
    acadVer,
    codepage,
    units,
    totalEntities,
    layers,
    blocks,
    dimensions,
    texts,
    summaryText: "",
  };
  result.summaryText = summarizeCadForAi(result);
  return result;
}

/** Združi razčlenjene CAD podatke v jedrnat izvleček za Gemini API (omejen po velikosti). */
export function summarizeCadForAi(parsed: CadParseResult, maxChars = 48_000): string {
  const lines: string[] = [];
  lines.push(`CAD NAČRT: ${parsed.fileName} (${parsed.format.toUpperCase()})`);
  if (parsed.acadVer) lines.push(`Različica DXF: ${parsed.acadVer}${parsed.codepage ? `, kodna stran: ${parsed.codepage}` : ""}`);
  lines.push(`Enote risbe ($INSUNITS = ${parsed.units.code}): ${parsed.units.name}`);
  if (parsed.units.lengthToMeters == null) {
    lines.push("OPOZORILO ENOT: Enote v risbi niso določene ($INSUNITS = 0) – surove dolžine in površine NE predstavljajo nujno metrov ali m². Če enote niso razvidne iz kot/besedil, nastavi kolicina = null!");
  }
  lines.push(`Skupaj entitet: ${parsed.totalEntities} · Slojev: ${parsed.layers.length} · Vrste blokov: ${parsed.blocks.length} · Besedil: ${parsed.texts.length}`);

  lines.push("\n## SLOJI (LAYER)");
  for (const l of parsed.layers.slice(0, 80)) {
    const parts = [`Sloj »${l.name}« (${l.entityCount} entitet)`];
    if (l.lineLengthRaw > 0) parts.push(l.lineLengthM != null ? `dolžina=${round2(l.lineLengthM)} m` : `dolžina_surova=${round2(l.lineLengthRaw)}`);
    if (l.closedAreaRaw > 0) parts.push(l.closedAreaM2 != null ? `zaprta_površina=${round2(l.closedAreaM2)} m²` : `površina_surova=${round2(l.closedAreaRaw)}`);
    if (l.hatchAreaRaw > 0) {
      const pat = l.hatchPatterns.length ? ` [${l.hatchPatterns.join(", ")}]` : "";
      parts.push((l.hatchAreaM2 != null ? `šrafura=${round2(l.hatchAreaM2)} m²` : `šrafura_surova=${round2(l.hatchAreaRaw)}`) + pat);
    }
    const blkEntries = Object.entries(l.blockCounts).slice(0, 6);
    if (blkEntries.length) parts.push(`bloki: ${blkEntries.map(([k, v]) => `${k}×${v}`).join(", ")}`);
    if (l.sampleTexts.length) parts.push(`besedila: ${l.sampleTexts.slice(0, 5).join(" | ")}`);
    lines.push("- " + parts.join(" · "));
  }
  if (parsed.layers.length > 80) lines.push(`(… še ${parsed.layers.length - 80} slojev)`);

  if (parsed.blocks.length) {
    lines.push("\n## BLOKI IN PONOVITVE (BLOCK / INSERT)");
    for (const b of parsed.blocks.slice(0, 80)) {
      const attr = b.sampleAttributes.length ? ` · atributi: ${b.sampleAttributes.slice(0, 5).join(", ")}` : "";
      lines.push(`- ${b.name}: ${b.count} kos (sloji: ${b.layers.slice(0, 5).join(", ") || "—"})${attr}`);
    }
  }

  if (parsed.dimensions.length) {
    lines.push("\n## KOTE / MERE (DIMENSION)");
    for (const d of parsed.dimensions.slice(0, 40)) {
      lines.push(`- Sloj »${d.layer}« (${d.count} kot): ${d.values.slice(0, 20).join(", ") || "(brez izpisanih vrednosti)"}`);
    }
  }

  if (parsed.texts.length) {
    lines.push("\n## BESEDILA V NAČRTU (TEXT / MTEXT / ATTRIB)");
    const byLayer = new Map<string, string[]>();
    for (const t of parsed.texts) {
      if (!byLayer.has(t.layer)) byLayer.set(t.layer, []);
      byLayer.get(t.layer)!.push(t.text.replace(/\r?\n/g, " / "));
    }
    for (const [layer, items] of byLayer) {
      lines.push(`- [${layer}] ${items.slice(0, 40).join(" | ")}`);
    }
  }

  const out = lines.join("\n");
  return out.length > maxChars ? out.slice(0, maxChars - 60) + "\n… (izvleček skrajšan zaradi omejitve velikosti)" : out;
}

/** Ovojnik nad parseDxf za neposreden izvleček besedila in povzetka DXF risbe. */
export function extractDxfText(fileName: string, buf: Buffer): { text: string; parsed: CadParseResult } {
  const parsed = parseDxf(fileName, buf);
  return { text: parsed.summaryText, parsed };
}

/** Razčleni CAD datoteko (podprta je samo ASCII .dxf; binarni .dwg takoj zavrne z jasnim navodilom). */
export async function parseCadFile(fileName: string, buf: Buffer): Promise<CadParseResult> {
  const ext = extOf(fileName);
  if (!buf.length) throw new ParseError(`Datoteka »${fileName}« je prazna.`, 400);
  if (buf.length > MAX_FILE_BYTES) throw new ParseError(`Datoteka »${fileName}« je večja od 25 MB.`, 413);

  if (ext === "dxf") return parseDxf(fileName, buf);
  if (ext === "dwg") {
    throw new ParseError(DWG_UNSUPPORTED_MESSAGE, 415);
  }
  throw new ParseError(`Datoteka »${fileName}« ni podprt CAD format. Dovoljena je končnica .dxf.`, 415);
}
