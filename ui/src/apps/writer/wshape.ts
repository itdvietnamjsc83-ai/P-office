/* =====================================================================
   Hình vẽ Word (W13): đường thẳng, đường nối, hình khối, hộp văn bản, nhóm hình, khung vẽ –
   DrawingML (wps/wpg/wpc) và VML của tệp cũ (v:line, v:rect, v:roundrect, v:oval, v:shape, v:group…).
   - Đọc → span.shape.wsh: SVG (hình) + div.wsh-tx (chữ trong hình, sửa được), data-ws (hình) và data-anc (neo).
   - Đặt vị trí như Word (placeShapes): ngang theo trang/lề/cột/ký tự/lề trái/lề phải, dọc theo
     trang/lề/đoạn/dòng/lề trên/lề dưới, căn trái/giữa/phải; neo trong ô bảng (layoutInCell) tính theo ô;
     sau chữ (behindDoc) / trước chữ; thứ tự lớp theo relativeHeight.
   - Người dùng kéo/đổi cỡ/xoay/lật/đổi ngắt chữ → cập nhật neo (reanchor) như Word (vị trí mới tính lại
     theo đúng mốc của neo).
   - Ghi DOCX: chưa sửa → XML gốc; sửa vị trí/cỡ/màu/chữ → vá XML gốc; hình mới → wps trong mc:AlternateContent.
   ===================================================================== */
import { smartOf } from '../slide/smart-art';
import type { DCtx, Fill, Line } from '../slide/dml';
import { cmCuts, adjOf, custPath, fillElIn, fillOfEl, fillOfRef, lineOfEl, lineOfRef, prstPath, shadowOf, shadowOfRef, shadowXml } from '../slide/dml';
import { NS_DECL, at, atn, escHtml, kid, parseXml, ser } from './docx-common';

/* ---------- kiểu dữ liệu ---------- */
export type WLine = Line & { dn?: string };
export type Tx = { l: number; t: number; r: number; b: number; va?: 't' | 'ctr' | 'b'; vert?: string };
/** Hình: sp = hình đơn, grp = nhóm (cw×ch = hộp tọa độ con), pic = ảnh trong nhóm */
export type WS = {
  k: 'sp' | 'grp' | 'pic';
  prst?: string; adj?: number[];
  /** đường tự vẽ, chuẩn hóa về hộp 1000×1000 */
  d?: string; nf?: 1;
  w: number; h: number; x?: number; y?: number;
  rot?: number; fh?: 1; fv?: 1;
  /** n: ảnh tô người dùng vừa chọn (ảnh của tệp thì không có); sh: bóng đổ (CSS drop-shadow) */
  fill?: Fill & { n?: number }; ln?: WLine | null; sh?: string;
  tx?: Tx;
  cw?: number; ch?: number; kids?: WS[];
  src?: string;
};
export type Wrap = 'none' | 'square' | 'tight' | 'through' | 'topBottom';
/** Neo: mốc ngang hr (page, margin, column, character, leftMargin, rightMargin, insideMargin, outsideMargin),
    căn ha hoặc lệch x (px); mốc dọc vr (page, margin, paragraph, line, topMargin, bottomMargin…), va hoặc y */
export type Anc = {
  hr: string; ha?: string; x: number; px?: number;
  vr: string; va?: string; y: number; py?: number;
  cell?: 1; wrap: Wrap; side?: string; behind?: 1; z: number;
  dist?: [number, number, number, number];
  /** đường bao để chữ ôm theo (kiểu Khít, Xuyên qua): x0,y0,x1,y1… theo hộp hình chia 21600 phần như wrapPolygon của Word */
  poly?: number[];
  /** hình vừa chèn: lần đặt đầu tiên quy đổi vị trí đang thấy ra cột/đoạn */
  nw?: 1;
};
type TxOut = { html: string; box: [number, number, number, number] | null; tx: Tx };
export type ReadShape = { ws: WS; anc: Anc | null; tx: TxOut[]; vml?: boolean };
export type ReadCtx = { dc: DCtx; txHtml: (txbxContent: Element) => string };

const EMU = 9525;
const px = (emu?: number) => (emu ?? 0) / EMU;
const r2 = (n: number) => Math.round(n * 100) / 100;
const emu = (p: number) => Math.round(p * EMU);

/* ---------- DrawingML ---------- */
function xfrmOf(sp: Element | null) {
  const x = kid(sp, 'xfrm');
  const off = kid(x, 'off'), ext = kid(x, 'ext'), co = kid(x, 'chOff'), ce = kid(x, 'chExt');
  const on = (v?: string) => v === '1' || v === 'true';
  return {
    x: px(atn(off, 'x')), y: px(atn(off, 'y')), w: px(atn(ext, 'cx')), h: px(atn(ext, 'cy')),
    rot: (atn(x, 'rot') ?? 0) / 60000, fh: on(at(x, 'flipH')), fv: on(at(x, 'flipV')),
    cx: px(atn(co, 'x')), cy: px(atn(co, 'y')), cw: px(atn(ce, 'cx')), ch: px(atn(ce, 'cy')),
  };
}
type Map4 = (x: number, y: number, w: number, h: number) => [number, number, number, number];
type RC = { rc: ReadCtx; tx: TxOut[] };

function bodyTx(bp: Element | null): Tx {
  const ins = (n: string, d: number) => { const v = atn(bp, n); return r2(px(v ?? d)); };
  const a = at(bp, 'anchor');
  const t: Tx = { l: ins('lIns', 91440), t: ins('tIns', 45720), r: ins('rIns', 91440), b: ins('bIns', 45720) };
  if (a === 'ctr' || a === 'b') t.va = a;
  const v = at(bp, 'vert'); if (v && v !== 'horz') t.vert = v;
  return t;
}
function readSp(sp: Element, c: RC, map: Map4 | null): WS {
  const spPr = kid(sp, 'spPr'); const xf = xfrmOf(spPr);
  const st = kid(sp, 'style');
  const pg = kid(spPr, 'prstGeom'), cg = kid(spPr, 'custGeom');
  const ws: WS = { k: 'sp', w: r2(xf.w), h: r2(xf.h) };
  if (map) { ws.x = r2(xf.x); ws.y = r2(xf.y); }
  if (cg) { ws.d = custPath(cg, 1000, 1000); if (Array.from(cg.getElementsByTagNameNS('*', 'path')).every((p) => at(p, 'fill') === 'none')) ws.nf = 1; }
  else { ws.prst = at(pg, 'prst') ?? 'rect'; const a = adjOf(pg); if (a.length) ws.adj = a; }
  if (xf.rot) ws.rot = r2(xf.rot);
  if (xf.fh) ws.fh = 1;
  if (xf.fv) ws.fv = 1;
  const dc = c.rc.dc;
  const fe = fillElIn(spPr);
  const fill = fe ? fillOfEl(fe, dc) : st ? fillOfRef(kid(st, 'fillRef'), dc) : undefined;
  if (fill) ws.fill = fe?.localName === 'noFill' ? { kind: 'none' } : fill;
  const base = st ? lineOfRef(kid(st, 'lnRef'), dc) : undefined;
  const ln = lineOfEl(kid(spPr, 'ln'), dc, undefined, base ?? undefined);
  ws.ln = ln ?? null;
  const ef = kid(spPr, 'effectLst'), sh = ef ? shadowOf(ef, dc) : st ? shadowOfRef(kid(st, 'effectRef'), dc) : undefined;
  if (sh) ws.sh = sh;
  const txbx = kid(sp, 'txbx'); const tc = kid(txbx, 'txbxContent');
  if (tc) {
    const t = bodyTx(kid(sp, 'bodyPr'));
    ws.tx = t;
    c.tx.push({ html: c.rc.txHtml(tc), box: map ? map(xf.x, xf.y, xf.w, xf.h) : null, tx: t });
  }
  return ws;
}
function readPic(p: Element, c: RC, map: Map4 | null): WS {
  const xf = xfrmOf(kid(p, 'spPr'));
  const blip = p.getElementsByTagNameNS('*', 'blip')[0];
  const rid = blip ? (at(blip, 'embed') ?? at(blip, 'link')) : undefined;
  const ws: WS = { k: 'pic', w: r2(xf.w), h: r2(xf.h), src: rid ? c.rc.dc.img?.(rid) : undefined };
  if (map) { ws.x = r2(xf.x); ws.y = r2(xf.y); }
  if (xf.rot) ws.rot = r2(xf.rot);
  if (xf.fh) ws.fh = 1;
  if (xf.fv) ws.fv = 1;
  return ws;
}
function readGrp(g: Element, c: RC, map: Map4 | null, canvas?: { w: number; h: number }): WS {
  const xf = canvas ? { x: 0, y: 0, w: canvas.w, h: canvas.h, rot: 0, fh: false, fv: false, cx: 0, cy: 0, cw: canvas.w, ch: canvas.h } : xfrmOf(kid(g, 'grpSpPr'));
  const cw = xf.cw || xf.w || 1, ch = xf.ch || xf.h || 1;
  const ws: WS = { k: 'grp', w: r2(xf.w), h: r2(xf.h), cw: r2(cw), ch: r2(ch), kids: [] };
  if (map) { ws.x = r2(xf.x); ws.y = r2(xf.y); }
  if (xf.rot) ws.rot = r2(xf.rot);
  if (xf.fh) ws.fh = 1;
  if (xf.fv) ws.fv = 1;
  const sx = xf.w / cw, sy = xf.h / ch;
  const my: Map4 = map
    ? (x, y, w, h) => map(xf.x + (x - xf.cx) * sx, xf.y + (y - xf.cy) * sy, w * sx, h * sy)
    : (x, y, w, h) => [(x - xf.cx) / cw, (y - xf.cy) / ch, w / cw, h / ch];
  for (const k of Array.from(g.children)) {
    const w = readKid(k, c, my);
    if (w) { w.x = r2((w.x ?? 0) - xf.cx); w.y = r2((w.y ?? 0) - xf.cy); ws.kids!.push(w); }
  }
  return ws;
}
function readKid(el: Element, c: RC, map: Map4 | null): WS | null {
  const ln = el.localName;
  if (ln === 'wsp' || ln === 'sp' || ln === 'cxnSp') return readSp(el, c, map);
  if (ln === 'grpSp' || ln === 'wgp') return readGrp(el, c, map);
  if (ln === 'pic') return readPic(el, c, map);
  return null;
}
export function readAnc(a: Element): Anc {
  const ph = kid(a, 'positionH'), pv = kid(a, 'positionV');
  const txt = (p: Element | null, n: string) => kid(p, n)?.textContent?.trim();
  const anc: Anc = { hr: at(ph, 'relativeFrom') ?? 'column', x: r2(px(+(txt(ph, 'posOffset') ?? 0))), vr: at(pv, 'relativeFrom') ?? 'paragraph', y: r2(px(+(txt(pv, 'posOffset') ?? 0))), wrap: 'none', z: atn(a, 'relativeHeight') ?? 0 };
  const ha = txt(ph, 'align'); if (ha) anc.ha = ha;
  const va = txt(pv, 'align'); if (va) anc.va = va;
  const pH = txt(ph, 'pctPosHOffset'), pV = txt(pv, 'pctPosVOffset');
  if (pH) anc.px = +pH / 100000;
  if (pV) anc.py = +pV / 100000;
  if (at(a, 'simplePos') === '1') { const sp = kid(a, 'simplePos'); Object.assign(anc, { hr: 'page', vr: 'page', x: r2(px(atn(sp, 'x'))), y: r2(px(atn(sp, 'y'))) }); delete anc.ha; delete anc.va; }
  if (at(a, 'layoutInCell') !== '0') anc.cell = 1;
  if (at(a, 'behindDoc') === '1' || at(a, 'behindDoc') === 'true') anc.behind = 1;
  const wr = Array.from(a.children).find((k) => k.localName.startsWith('wrap'));
  const wn = wr?.localName;
  anc.wrap = wn === 'wrapSquare' ? 'square' : wn === 'wrapTight' ? 'tight' : wn === 'wrapThrough' ? 'through' : wn === 'wrapTopAndBottom' ? 'topBottom' : 'none';
  const side = at(wr, 'wrapText'); if (side && side !== 'bothSides') anc.side = side;
  if ((anc.wrap === 'tight' || anc.wrap === 'through') && wr) {
    const pts = Array.from(wr.getElementsByTagNameNS('*', '*')).filter((k) => k.localName === 'start' || k.localName === 'lineTo').flatMap((k) => [Math.round(atn(k, 'x') ?? 0), Math.round(atn(k, 'y') ?? 0)]);
    if (pts.length >= 6 && pts.some((v) => v > 300 && v < 21300)) anc.poly = pts; // đường bao chữ nhật thì để như Hình vuông
  }
  anc.dist = [r2(px(atn(a, 'distT'))), r2(px(atn(a, 'distB'))), r2(px(atn(a, 'distL'))), r2(px(atn(a, 'distR')))];
  return anc;
}
/** w:drawing có hình vẽ (wps), nhóm (wpg), khung vẽ (wpc) → hình + neo; ảnh/biểu đồ/sơ đồ → null */
export function readDml(d: Element, rc: ReadCtx): ReadShape | null {
  const box = kid(d, 'inline') ?? kid(d, 'anchor'); if (!box) return null;
  const gd = box.getElementsByTagNameNS('*', 'graphicData')[0]; const uri = gd?.getAttribute('uri') ?? '';
  const ext = kid(box, 'extent'); const W = r2(px(atn(ext, 'cx'))), H = r2(px(atn(ext, 'cy')));
  const c: RC = { rc, tx: [] };
  let ws: WS | null = null;
  if (uri.includes('wordprocessingShape')) { const sp = kid(gd, 'wsp'); if (sp) ws = readSp(sp, c, null); }
  else if (uri.includes('wordprocessingGroup')) { const g = kid(gd, 'wgp'); if (g) ws = readGrp(g, c, null); }
  else if (uri.includes('wordprocessingCanvas')) {
    const cv = kid(gd, 'wpc');
    if (cv) {
      ws = readGrp(cv, c, null, { w: W, h: H });
      const bg = kid(cv, 'bg'); const f = bg ? fillOfEl(fillElIn(bg), rc.dc) : undefined;
      if (f && f.kind !== 'none') ws.kids!.unshift({ k: 'sp', prst: 'rect', x: 0, y: 0, w: W, h: H, fill: f, ln: null });
    }
  }
  if (!ws) return null;
  ws.w = W; ws.h = H;
  return { ws, anc: box.localName === 'anchor' ? readAnc(box) : null, tx: c.tx };
}

/* ---------- VML (tệp Word 2003–2007 và phần dự phòng) ---------- */
const NAMED: Record<string, string> = { black: '#000000', white: '#FFFFFF', red: '#FF0000', green: '#008000', blue: '#0000FF', yellow: '#FFFF00', gray: '#808080', grey: '#808080', silver: '#C0C0C0', navy: '#000080', maroon: '#800000', purple: '#800080', teal: '#008080', olive: '#808000', lime: '#00FF00', aqua: '#00FFFF', fuchsia: '#FF00FF', windowtext: '#000000', window: '#FFFFFF' };
export function vColor(s: string | null | undefined, def?: string): string | undefined {
  if (!s) return def;
  const t = s.trim().split(/\s+/)[0];
  if (/^#[0-9a-f]{6}$/i.test(t)) return t.toUpperCase();
  if (/^#[0-9a-f]{3}$/i.test(t)) return ('#' + t.slice(1).split('').map((x) => x + x).join('')).toUpperCase();
  return NAMED[t.toLowerCase()] ?? def;
}
/** độ dài VML → px (không đơn vị: nhân unitless) */
export function vLen(s: string | null | undefined, unitless = 1): number | undefined {
  if (s == null || s === '') return undefined;
  const m = /^\s*(-?[\d.]+)\s*(pt|px|in|cm|mm|pc|emu|f)?\s*$/i.exec(s); if (!m) return undefined;
  const v = parseFloat(m[1]); const u = (m[2] ?? '').toLowerCase();
  return u === 'pt' ? (v * 96) / 72 : u === 'in' ? v * 96 : u === 'cm' ? (v * 96) / 2.54 : u === 'mm' ? (v * 96) / 25.4 : u === 'pc' ? v * 16 : u === 'px' ? v : u === 'emu' ? v / EMU : u === 'f' ? v / 65536 : v * unitless;
}
const frac = (s: string | null | undefined, def: number) => { if (!s) return def; const t = s.trim(); if (t.endsWith('f')) return parseFloat(t) / 65536; if (t.endsWith('%')) return parseFloat(t) / 100; const v = parseFloat(t); return isNaN(v) ? def : v; };
export function vStyle(s: string | null | undefined): Record<string, string> {
  const o: Record<string, string> = {};
  for (const part of (s ?? '').split(';')) { const i = part.indexOf(':'); if (i > 0) o[part.slice(0, i).trim().toLowerCase()] = part.slice(i + 1).trim(); }
  return o;
}
const styleStr = (o: Record<string, string>) => Object.entries(o).map(([k, v]) => `${k}:${v}`).join(';');
const VDASH: Record<string, number[]> = { shortdash: [3, 1], shortdot: [1, 1], shortdashdot: [3, 1, 1, 1], shortdashdotdot: [3, 1, 1, 1, 1, 1], dot: [1, 3], dash: [4, 3], longdash: [8, 3], dashdot: [4, 3, 1, 3], longdashdot: [8, 3, 1, 3], longdashdotdot: [8, 3, 1, 3, 1, 3] };
const VARROW: Record<string, string> = { block: 'triangle', classic: 'stealth', open: 'arrow', oval: 'oval', diamond: 'diamond' };
/** o:spt của VML → hình có sẵn DrawingML */
const SPT: Record<number, string> = { 1: 'rect', 2: 'roundRect', 3: 'ellipse', 4: 'diamond', 5: 'triangle', 6: 'rtTriangle', 7: 'parallelogram', 8: 'trapezoid', 9: 'hexagon', 10: 'octagon', 11: 'plus', 12: 'star5', 13: 'rightArrow', 15: 'homePlate', 16: 'cube', 20: 'line', 21: 'plaque', 22: 'can', 23: 'donut', 32: 'straightConnector1', 33: 'bentConnector2', 34: 'bentConnector3', 37: 'curvedConnector2', 38: 'curvedConnector3', 55: 'chevron', 56: 'pentagon', 57: 'noSmoking', 61: 'wedgeRectCallout', 62: 'wedgeRoundRectCallout', 63: 'wedgeEllipseCallout', 66: 'leftArrow', 67: 'downArrow', 68: 'upArrow', 69: 'leftRightArrow', 70: 'upDownArrow', 73: 'lightningBolt', 74: 'heart', 75: 'rect', 85: 'leftBracket', 86: 'rightBracket', 87: 'leftBrace', 88: 'rightBrace', 96: 'smileyFace', 106: 'cloudCallout', 183: 'sun', 184: 'moon', 202: 'rect' };

/** đường VML (m, l, c, x, e, t, r, v, qx, qy, at, ar, wa, wr, nf, ns) → SVG chuẩn hóa 1000×1000 */
export function vmlPath(path: string, cw: number, ch: number): { d: string; nf: boolean } | null {
  if (!path || /@/.test(path)) return null;
  const toks = path.match(/[a-z]+|-?\d*\.?\d+/gi) ?? [];
  const sx = 1000 / (cw || 21600), sy = 1000 / (ch || 21600);
  const P = (x: number, y: number) => `${r2(x * sx)},${r2(y * sy)}`;
  const out: string[] = []; let cx = 0, cy = 0, nf = false; let i = 0;
  while (i < toks.length) {
    const cmd = toks[i++].toLowerCase();
    const a: number[] = [];
    while (i < toks.length && /^-?\d*\.?\d+$/.test(toks[i])) a.push(parseFloat(toks[i++]));
    const g = (k: number) => a[k] ?? 0;
    switch (cmd) {
      case 'm': cx = g(0); cy = g(1); out.push('M' + P(cx, cy)); break;
      case 't': cx += g(0); cy += g(1); out.push('M' + P(cx, cy)); break;
      case 'l': for (let k = 0; k < Math.max(2, a.length); k += 2) { cx = g(k); cy = g(k + 1); out.push('L' + P(cx, cy)); } break;
      case 'r': for (let k = 0; k < Math.max(2, a.length); k += 2) { cx += g(k); cy += g(k + 1); out.push('L' + P(cx, cy)); } break;
      case 'c': for (let k = 0; k + 5 < a.length + 0.5 && k < a.length; k += 6) { out.push('C' + [P(g(k), g(k + 1)), P(g(k + 2), g(k + 3)), P(g(k + 4), g(k + 5))].join(' ')); cx = g(k + 4); cy = g(k + 5); } break;
      case 'v': for (let k = 0; k < a.length; k += 6) { out.push('C' + [P(cx + g(k), cy + g(k + 1)), P(cx + g(k + 2), cy + g(k + 3)), P(cx + g(k + 4), cy + g(k + 5))].join(' ')); cx += g(k + 4); cy += g(k + 5); } break;
      case 'qx': case 'qy': {
        let xFirst = cmd === 'qx';
        for (let k = 0; k < Math.max(2, a.length); k += 2) { const x = g(k), y = g(k + 1); out.push('Q' + (xFirst ? P(x, cy) : P(cx, y)) + ' ' + P(x, y)); cx = x; cy = y; xFirst = !xFirst; }
        break;
      }
      case 'at': case 'ar': case 'wa': case 'wr': {
        for (let k = 0; k + 7 < a.length; k += 8) {
          const [l, t, rr, b, x1, y1, x2, y2] = a.slice(k, k + 8);
          const ex = (l + rr) / 2, ey = (t + b) / 2, rx = Math.abs(rr - l) / 2, ry = Math.abs(b - t) / 2;
          const ang = (x: number, y: number) => Math.atan2((y - ey) / (ry || 1), (x - ex) / (rx || 1));
          const a1 = ang(x1, y1), a2 = ang(x2, y2);
          const s = [ex + rx * Math.cos(a1), ey + ry * Math.sin(a1)], e = [ex + rx * Math.cos(a2), ey + ry * Math.sin(a2)];
          const cwise = cmd === 'wa' || cmd === 'wr';
          let sweep = cwise ? a2 - a1 : a1 - a2; while (sweep < 0) sweep += Math.PI * 2;
          out.push((cmd === 'at' || cmd === 'wa' ? 'L' : 'M') + P(s[0], s[1]));
          out.push(`A${r2(rx * sx)},${r2(ry * sy)} 0 ${sweep > Math.PI ? 1 : 0} ${cwise ? 1 : 0} ${P(e[0], e[1])}`);
          cx = e[0]; cy = e[1];
        }
        break;
      }
      case 'x': out.push('Z'); break;
      case 'nf': nf = true; break;
      default: break; // e, ns, các lệnh khác
    }
  }
  const d = out.join(' ').replace(/^L/, 'M');
  return d ? { d, nf } : null;
}

type VBox = { x: number; y: number; w: number; h: number; fh: boolean; fv: boolean; rot: number };
function vBox(el: Element, st: Record<string, string>, unitless: number, top: boolean): VBox {
  const fl = (st.flip ?? '').toLowerCase();
  let rot = 0; if (st.rotation) { const r = st.rotation.trim(); rot = r.endsWith('fd') ? parseFloat(r) / 65536 : parseFloat(r) || 0; }
  const ox = (vLen(st['margin-left'], unitless) ?? 0) + (top ? 0 : vLen(st.left, unitless) ?? 0) + (top ? vLen(st.left, unitless) ?? 0 : 0);
  const oy = (vLen(st['margin-top'], unitless) ?? 0) + (vLen(st.top, unitless) ?? 0);
  if (el.localName === 'line') {
    const pt = (s: string | null, def: string) => (s ?? def).split(',').map((v) => vLen(v, unitless) ?? 0);
    const [x1, y1] = pt(el.getAttribute('from'), '0,0'), [x2, y2] = pt(el.getAttribute('to'), '10,10');
    return { x: ox + Math.min(x1, x2), y: oy + Math.min(y1, y2), w: Math.abs(x2 - x1), h: Math.abs(y2 - y1), fh: x2 < x1, fv: y2 < y1, rot };
  }
  return { x: ox, y: oy, w: vLen(st.width, unitless) ?? 0, h: vLen(st.height, unitless) ?? 0, fh: fl.includes('x'), fv: fl.includes('y'), rot };
}
function vFillLine(el: Element, ws: WS, rc: ReadCtx, tp: Element | null) {
  const A = (n: string) => el.getAttribute(n) ?? tp?.getAttribute(n) ?? null;
  const fEl = Array.from(el.children).find((k) => k.localName === 'fill');
  const sEl = Array.from(el.children).find((k) => k.localName === 'stroke');
  const isLine = el.localName === 'line' || ws.prst === 'line' || ws.prst?.includes('Connector') || el.localName === 'polyline';
  const filledA = A('filled'); const fillOn = fEl?.getAttribute('on');
  const filled = !isLine && !ws.nf && filledA !== 'f' && filledA !== 'false' && fillOn !== 'f' && fillOn !== 'false';
  if (filled) {
    const c1 = vColor(fEl?.getAttribute('color') ?? A('fillcolor'), '#FFFFFF')!;
    const op = fEl?.getAttribute('opacity');
    const ty = fEl?.getAttribute('type');
    if (ty === 'gradient' || ty === 'gradientRadial') {
      const c2 = vColor(fEl?.getAttribute('color2'), '#FFFFFF')!;
      const ang = parseFloat(fEl?.getAttribute('angle') ?? '0') || 0;
      ws.fill = { kind: 'grad', stops: [[0, c2], [1, c1]], ang: (90 - ang + 360) % 360, ...(ty === 'gradientRadial' ? { path: 'circle' as const } : {}) };
    } else if (fEl?.getAttribute('type') === 'frame' || fEl?.getAttribute('type') === 'tile') {
      const rid = Array.from(fEl.attributes).find((x) => x.localName === 'id')?.value; const src = rid ? rc.dc.img?.(rid) : undefined;
      ws.fill = src ? { kind: 'img', src, tile: fEl.getAttribute('type') === 'tile' } : { kind: 'solid', c: c1 };
    } else {
      const o = op ? frac(op, 1) : 1;
      ws.fill = { kind: 'solid', c: o < 0.999 ? hexA(c1, o) : c1 };
    }
  } else ws.fill = { kind: 'none' };
  const strokedA = A('stroked'); const sOn = sEl?.getAttribute('on');
  if (strokedA === 'f' || strokedA === 'false' || sOn === 'f' || sOn === 'false') { ws.ln = null; return; }
  const wpt = sEl?.getAttribute('weight') ?? A('strokeweight');
  const w = wpt ? (/[a-z]/i.test(wpt) ? vLen(wpt) ?? 1 : parseFloat(wpt) > 100 ? parseFloat(wpt) / EMU : (parseFloat(wpt) * 96) / 72) : 1;
  const ln: WLine = { c: vColor(sEl?.getAttribute('color') ?? A('strokecolor'), '#000000')!, w: Math.max(0.5, r2(w)) };
  const ds = (sEl?.getAttribute('dashstyle') ?? '').toLowerCase();
  if (ds && ds !== 'solid') {
    const arr = VDASH[ds] ?? (/^[\d.\s]+$/.test(ds) ? ds.trim().split(/\s+/).map(Number) : null);
    if (arr) ln.dash = arr.map((x) => r2(x * ln.w)).join(' ');
  }
  const ha = sEl?.getAttribute('startarrow'), ta = sEl?.getAttribute('endarrow');
  if (ha && VARROW[ha]) ln.head = VARROW[ha];
  if (ta && VARROW[ta]) ln.tail = VARROW[ta];
  if (sEl?.getAttribute('endcap') === 'round') ln.cap = 'round';
  ws.ln = ln;
}
const hexA = (hex: string, a: number) => { const n = parseInt(hex.slice(1), 16); return `rgba(${(n >> 16) & 255},${(n >> 8) & 255},${n & 255},${r2(a)})`; };

const V_SHAPES = ['line', 'rect', 'roundrect', 'oval', 'shape', 'group', 'polyline', 'arc', 'curve', 'image'];
function vKid(el: Element, rc: ReadCtx, c: RC, types: Map<string, Element>, unitless: number, map: Map4 | null, top: boolean): WS | null {
  const st = vStyle(el.getAttribute('style'));
  const bx = vBox(el, st, unitless, top);
  const ln = el.localName;
  if (ln === 'group') {
    const [cxs, cys] = (el.getAttribute('coordsize') ?? '1000,1000').split(',').map((v) => parseFloat(v) || 1000);
    const [ox, oy] = (el.getAttribute('coordorigin') ?? '0,0').split(',').map((v) => parseFloat(v) || 0);
    const ws: WS = { k: 'grp', w: r2(bx.w), h: r2(bx.h), cw: cxs, ch: cys, kids: [] };
    if (!top) { ws.x = r2(bx.x); ws.y = r2(bx.y); }
    if (bx.rot) ws.rot = r2(bx.rot);
    if (bx.fh) ws.fh = 1;
    if (bx.fv) ws.fv = 1;
    const sx = bx.w / cxs, sy = bx.h / cys;
    const my: Map4 = map && !top
      ? (x, y, w, h) => map(bx.x + (x - ox) * sx, bx.y + (y - oy) * sy, w * sx, h * sy)
      : (x, y, w, h) => [(x - ox) / cxs, (y - oy) / cys, w / cxs, h / cys];
    for (const k of Array.from(el.children)) {
      if (!V_SHAPES.includes(k.localName)) continue;
      const w = vKid(k, rc, c, types, 1, my, false);
      if (w) { w.x = r2((w.x ?? 0) - ox); w.y = r2((w.y ?? 0) - oy); ws.kids!.push(w); }
    }
    return ws;
  }
  const typeId = (el.getAttribute('type') ?? '').replace(/^#/, '');
  const tp = typeId ? types.get(typeId) ?? null : null;
  const sptA = Array.from(el.attributes).find((a) => a.localName === 'spt')?.value ?? (tp ? Array.from(tp.attributes).find((a) => a.localName === 'spt')?.value : undefined);
  const spt = sptA ? +sptA : /_x0000_t(\d+)/.exec(typeId)?.[1] ? +/_x0000_t(\d+)/.exec(typeId)![1] : undefined;
  const ws: WS = { k: 'sp', w: r2(bx.w), h: r2(bx.h) };
  if (!top) { ws.x = r2(bx.x); ws.y = r2(bx.y); }
  if (bx.rot) ws.rot = r2(bx.rot);
  if (bx.fh) ws.fh = 1;
  if (bx.fv) ws.fv = 1;
  const imgd = Array.from(el.children).find((k) => k.localName === 'imagedata');
  if (ln === 'image' || imgd) {
    const rid = imgd ? Array.from(imgd.attributes).find((a) => a.localName === 'id' || a.localName === 'relid')?.value : undefined;
    const src = rid ? rc.dc.img?.(rid) : undefined;
    if (src) return { ...ws, k: 'pic', src };
  }
  if (ln === 'line') ws.prst = 'line';
  else if (ln === 'rect') ws.prst = 'rect';
  else if (ln === 'oval') ws.prst = 'ellipse';
  else if (ln === 'roundrect') { ws.prst = 'roundRect'; ws.adj = [Math.round(Math.min(1, frac(el.getAttribute('arcsize'), 0.2)) * 50000)]; }
  else if (ln === 'polyline') {
    const nums = (el.getAttribute('points') ?? '').split(/[\s,]+/).filter(Boolean).map((v) => vLen(v, unitless) ?? 0);
    const pts: [number, number][] = []; for (let k = 0; k + 1 < nums.length; k += 2) pts.push([nums[k], nums[k + 1]]);
    if (pts.length > 1) {
      const xs = pts.map((p) => p[0]), ys = pts.map((p) => p[1]); const x0 = Math.min(...xs), y0 = Math.min(...ys); const w = Math.max(...xs) - x0 || 1, h = Math.max(...ys) - y0 || 1;
      ws.d = pts.map(([x, y], k) => `${k ? 'L' : 'M'}${r2(((x - x0) / w) * 1000)},${r2(((y - y0) / h) * 1000)}`).join(' ');
      ws.w = r2(w); ws.h = r2(h);
      if (!top) { ws.x = r2(bx.x + x0); ws.y = r2(bx.y + y0); }
      const closed = pts.length > 2 && pts[0][0] === pts[pts.length - 1][0] && pts[0][1] === pts[pts.length - 1][1];
      if (!closed) ws.nf = 1;
    } else ws.prst = 'line';
  } else {
    const p = el.getAttribute('path') ?? tp?.getAttribute('path');
    const known = spt !== undefined ? SPT[spt] : undefined;
    if (known) {
      ws.prst = known;
      const adjA = el.getAttribute('adj');
      if (known === 'roundRect' && adjA) ws.adj = [Math.round((parseFloat(adjA) / 21600) * 100000)];
    } else if (p) {
      const [cw, ch] = (el.getAttribute('coordsize') ?? tp?.getAttribute('coordsize') ?? '21600,21600').split(',').map((v) => parseFloat(v) || 21600);
      const vp = vmlPath(p, cw, ch);
      if (vp) { ws.d = vp.d; if (vp.nf) ws.nf = 1; } else ws.prst = 'rect';
    } else ws.prst = 'rect';
  }
  vFillLine(el, ws, rc, tp);
  const tb = Array.from(el.children).find((k) => k.localName === 'textbox');
  const tc = tb ? Array.from(tb.children).find((k) => k.localName === 'txbxContent') : undefined;
  if (tc) {
    const ins = (tb!.getAttribute('inset') ?? '').split(',');
    const L = (k: number, d: number) => r2(vLen(ins[k]?.trim(), 1) ?? d);
    const t: Tx = { l: L(0, 9.6), t: L(1, 4.8), r: L(2, 9.6), b: L(3, 4.8) };
    const va = st['v-text-anchor'];
    if (va?.startsWith('middle')) t.va = 'ctr'; else if (va?.startsWith('bottom')) t.va = 'b';
    ws.tx = t;
    c.tx.push({ html: rc.txHtml(tc), box: map && !top ? map(bx.x, bx.y, bx.w, bx.h) : null, tx: t });
  }
  return ws;
}
const VREL_H: Record<string, string> = { text: 'column', char: 'character', margin: 'margin', page: 'page', 'left-margin-area': 'leftMargin', 'right-margin-area': 'rightMargin', 'inner-margin-area': 'insideMargin', 'outer-margin-area': 'outsideMargin' };
const VREL_V: Record<string, string> = { text: 'paragraph', line: 'line', margin: 'margin', page: 'page', 'top-margin-area': 'topMargin', 'bottom-margin-area': 'bottomMargin', 'inner-margin-area': 'insideMargin', 'outer-margin-area': 'outsideMargin' };
const HREL_V: Record<string, string> = Object.fromEntries(Object.entries(VREL_H).map(([k, v]) => [v, k]));
const VREL_VB: Record<string, string> = Object.fromEntries(Object.entries(VREL_V).map(([k, v]) => [v, k]));
/** w:pict (VML) → hình + neo; null nếu không có hình */
export function readVml(pict: Element, rc: ReadCtx): ReadShape | null {
  const types = new Map<string, Element>();
  for (const t of Array.from(pict.getElementsByTagNameNS('*', 'shapetype'))) { const id = t.getAttribute('id'); if (id) types.set(id, t); }
  const el = Array.from(pict.children).find((k) => V_SHAPES.includes(k.localName)); if (!el) return null;
  if (Array.from(el.children).some((k) => k.localName === 'imagedata') && !/position:\s*absolute/i.test(el.getAttribute('style') ?? '')) return null; // ảnh nội dòng: để bộ đọc ảnh xử lý
  const st = vStyle(el.getAttribute('style'));
  const c: RC = { rc, tx: [] };
  const ws = vKid(el, rc, c, types, 1, null, true); if (!ws) return null;
  const bx = vBox(el, st, 1, true);
  let anc: Anc | null = null;
  if ((st.position ?? '').toLowerCase() === 'absolute') {
    const zi = parseInt(st['z-index'] ?? '0', 10) || 0;
    const wr = Array.from(el.children).find((k) => k.localName === 'wrap');
    const ty = wr?.getAttribute('type');
    anc = {
      hr: VREL_H[st['mso-position-horizontal-relative'] ?? 'text'] ?? 'column', x: r2(bx.x),
      vr: VREL_V[st['mso-position-vertical-relative'] ?? 'text'] ?? 'paragraph', y: r2(bx.y),
      wrap: ty === 'square' ? 'square' : ty === 'tight' ? 'tight' : ty === 'through' ? 'through' : ty === 'topAndBottom' ? 'topBottom' : 'none',
      z: Math.abs(zi), cell: 1,
    };
    const ha = st['mso-position-horizontal'], va = st['mso-position-vertical'];
    if (ha && ha !== 'absolute') anc.ha = ha;
    if (va && va !== 'absolute') anc.va = va;
    if (zi < 0) anc.behind = 1;
    const side = wr?.getAttribute('side'); if (side && side !== 'both') anc.side = side === 'largest' ? 'largest' : side;
    const d = (k: string) => r2(vLen(st[k]) ?? 0);
    anc.dist = [d('mso-wrap-distance-top'), d('mso-wrap-distance-bottom'), d('mso-wrap-distance-left') || 12, d('mso-wrap-distance-right') || 12];
  }
  return { ws, anc, tx: c.tx, vml: true };
}

/* ---------- vẽ SVG ---------- */
let UID = 0;
const ATTR = (s: string) => s.replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/</g, '&lt;');
function marker(id: string, type: string, c: string) {
  const d = type === 'oval' ? '' : type === 'diamond' ? 'M0,5 L5,0 L10,5 L5,10 Z' : type === 'stealth' ? 'M0,0 L10,5 L0,10 L3,5 Z' : type === 'arrow' ? 'M0,0 L10,5 L0,10' : 'M0,0 L10,5 L0,10 Z';
  const body = d ? `<path d="${d}" fill="${type === 'arrow' ? 'none' : c}" stroke="${type === 'arrow' ? c : 'none'}" stroke-width="${type === 'arrow' ? 1.6 : 0}"/>` : `<circle cx="5" cy="5" r="4.5" fill="${c}"/>`;
  return `<marker id="${id}" viewBox="0 0 10 10" refX="${type === 'oval' || type === 'diamond' ? 5 : 9}" refY="5" markerWidth="3.2" markerHeight="3.2" orient="auto-start-reverse" markerUnits="strokeWidth">${body}</marker>`;
}
function fillAttr(f: Fill | undefined, id: string, w: number, h: number, defs: string[]): string {
  if (!f || f.kind === 'none') return 'none';
  if (f.kind === 'solid') return f.c;
  if (f.kind === 'grad') {
    const stops = f.stops.map(([p, c]) => `<stop offset="${p}" stop-color="${c}"/>`).join('');
    defs.push(f.path ? `<radialGradient id="${id}f" cx="50%" cy="50%" r="70%">${stops}</radialGradient>` : `<linearGradient id="${id}f" gradientTransform="rotate(${r2(f.ang)}, 0.5, 0.5)">${stops}</linearGradient>`);
    return `url(#${id}f)`;
  }
  if (!f.src) return 'none';
  defs.push(`<pattern id="${id}f" patternUnits="userSpaceOnUse" width="${w}" height="${h}"><image href="${ATTR(f.src)}" width="${w}" height="${h}" preserveAspectRatio="none"/></pattern>`);
  return `url(#${id}f)`;
}
/** một hình (không gồm xoay của chính nó ở cấp ngoài cùng – xoay đó do CSS của phần tử) */
function spSvg(ws: WS, kid: boolean): string {
  const id = 'wz' + (++UID).toString(36) + Math.random().toString(36).slice(2, 5);
  const w = Math.max(0, ws.w), h = Math.max(0, ws.h);
  const tf: string[] = [];
  if (kid) { tf.push(`translate(${ws.x ?? 0} ${ws.y ?? 0})`); if (ws.rot) tf.push(`rotate(${ws.rot} ${r2(w / 2)} ${r2(h / 2)})`); }
  if (ws.fh) tf.push(`translate(${w} 0) scale(-1 1)`);
  if (ws.fv) tf.push(`translate(0 ${h}) scale(1 -1)`);
  const T = tf.length ? ` transform="${tf.join(' ')}"` : '';
  if (ws.k === 'pic') return ws.src ? `<image href="${ATTR(ws.src)}" width="${w}" height="${h}" preserveAspectRatio="none"${T}/>` : '';
  if (ws.k === 'grp') {
    const sx = w / (ws.cw || 1), sy = h / (ws.ch || 1);
    const inner = (ws.kids ?? []).map((k) => spSvg(k, true)).join('');
    return `<g${T}><g transform="scale(${r2(sx * 1e4) / 1e4} ${r2(sy * 1e4) / 1e4})">${inner}</g></g>`;
  }
  const defs: string[] = [];
  const geo = ws.d ? { d: ws.d, open: !!ws.nf, inner: undefined as string | undefined, nb: undefined as 0 | 1 | undefined } : prstPath(ws.prst ?? 'rect', w, h, ws.adj);
  const pT = ws.d ? ` transform="scale(${r2((w / 1000) * 1e5) / 1e5} ${r2((h / 1000) * 1e5) / 1e5})"` : '';
  const ln = ws.ln;
  const fill = geo.open ? 'none' : fillAttr(ws.fill, id, w, h, defs);
  let stroke = ' stroke="none"';
  if (ln) {
    // nét mảnh hơn 1px vẽ đủ 1px như Word trên màn hình (không bị mờ xám); đường ngang/dọc vẽ sắc nét
    const axis = !ws.d && (h < 0.5 || w < 0.5);
    stroke = ` stroke="${ln.c}" stroke-width="${Math.max(ln.cm ? 3 : 1, ln.w)}"${axis ? ' shape-rendering="crispEdges"' : ''}${ln.dash ? ` stroke-dasharray="${ln.dash}"` : ''} stroke-linecap="${ln.cap ?? 'butt'}" stroke-linejoin="round" vector-effect="non-scaling-stroke"`;
    if (ln.head) { defs.push(marker(id + 'h', ln.head, ln.c)); stroke += ` marker-start="url(#${id}h)"`; }
    if (ln.tail) { defs.push(marker(id + 't', ln.tail, ln.c)); stroke += ` marker-end="url(#${id}t)"`; }
  }
  let one = `<path d="${geo.d}"${pT} fill="${fill}"${geo.nb === 1 ? ' stroke="none"' : stroke}/>`;
  if (ln?.cm && geo.nb !== 1) { // nét ghép: khoét khe giữa bằng mặt nạ
    const box = `x="${-w - 99}" y="${-h - 99}" width="${3 * w + 198}" height="${3 * h + 198}"`, plain = stroke.replace(/ marker-(start|end)="[^"]*"/g, '');
    defs.push(`<mask id="${id}c" maskUnits="userSpaceOnUse" ${box}><rect ${box} fill="#fff"/>${cmCuts(ln).map(([cw, c]) => `<path d="${geo.d}"${pT} fill="none"${plain.replace(/ stroke="[^"]*"/, ` stroke="${c}"`).replace(/ stroke-width="[^"]*"/, ` stroke-width="${cw}"`)}/>`).join('')}</mask>`);
    one = `<path d="${geo.d}"${pT} fill="${fill}" stroke="none"/><g mask="url(#${id}c)"><path d="${geo.d}"${pT} fill="none"${stroke}/></g>`;
  }
  const hit = geo.open || h < 4 || w < 4 ? `<path class="wsh-hit" d="${geo.d}"${pT} fill="none" stroke="transparent" stroke-width="9" vector-effect="non-scaling-stroke"/>` : '';
  return `<g${T}${kid && ws.sh ? ` style="filter:${ws.sh}"` : ''}>${defs.length ? `<defs>${defs.join('')}</defs>` : ''}${one}${geo.inner && ln ? `<path d="${geo.inner}" fill="none"${stroke.replace(/ marker-(start|end)="[^"]*"/g, '')}/>` : ''}${hit}</g>`;
}
/** SVG của hình ở cấp ngoài cùng (vừa khung phần tử) */
export function shapeSvg(ws: WS): string {
  const w = Math.max(0, ws.w), h = Math.max(0, ws.h);
  // SVG cao/rộng 0 không được vẽ (đường nằm ngang/dọc) → khung tối thiểu 1px, nét vẽ tràn ra ngoài (overflow visible)
  return `<svg class="wsh-g" xmlns="http://www.w3.org/2000/svg" width="${Math.max(1, w)}" height="${Math.max(1, h)}" overflow="visible" style="position:absolute;left:0;top:0;overflow:visible${ws.sh && ws.k === 'sp' ? `;filter:${ws.sh}` : ''}">${spSvg({ ...ws, rot: undefined, x: 0, y: 0 }, false)}</svg>`;
}
/** hướng chữ trong hình: xoay 90° (vert), 270° (vert270) */
export const vertCss = (v?: string) => (!v || v === 'horz' ? '' : ';writing-mode:vertical-rl' + (v === 'vert270' ? ';rotate:180deg' : ''));
function txDiv(t: TxOut, i: number): string {
  const pos = t.box ? `left:${r2(t.box[0] * 100)}%;top:${r2(t.box[1] * 100)}%;width:${r2(t.box[2] * 100)}%;height:${r2(t.box[3] * 100)}%` : 'left:0;top:0;width:100%;height:100%';
  const jc = t.tx.va === 'ctr' ? 'center' : t.tx.va === 'b' ? 'flex-end' : 'flex-start';
  return `<span class="wsh-tx" contenteditable="true" data-i="${i}" data-txh="?" style="${pos};padding:${t.tx.t}px ${t.tx.r}px ${t.tx.b}px ${t.tx.l}px;justify-content:${jc}${vertCss(t.tx.vert)}">${spanBlocks(t.html) || '<span data-b="p"><br></span>'}</span>`;
}
/* Chữ trong hình nằm trong đoạn neo (<p>): trình phân tích HTML không cho <p>/<div>/<table> lồng trong <p> (tự đóng đoạn ngoài),
   nên các khối của hộp văn bản được biểu diễn bằng <span data-b="p|h1|li|table|tr|td…"> (CSS hiển thị như khối) và đổi lại khi ghi DOCX. */
const BLOCK_TAGS = /^(P|H[1-6]|LI|UL|OL|BLOCKQUOTE|PRE|DIV|TABLE|THEAD|TBODY|TFOOT|TR|TD|TH|COLGROUP|COL|FIGURE|FIGCAPTION|HR)$/;
function convTags(html: string, toSpan: boolean): string {
  if (!html) return html;
  const doc = new DOMParser().parseFromString(`<!doctype html><body>${html}</body>`, 'text/html');
  const walk = (el: Element) => {
    for (const k of Array.from(el.children)) walk(k);
    if (el === doc.body) return;
    const tag = toSpan ? (BLOCK_TAGS.test(el.tagName) ? 'span' : '') : el.tagName === 'SPAN' && el.getAttribute('data-b') ? el.getAttribute('data-b')! : '';
    if (!tag) return;
    const n = doc.createElement(tag);
    for (const a of Array.from(el.attributes)) if (toSpan || a.name !== 'data-b') n.setAttribute(a.name, a.value);
    if (toSpan) n.setAttribute('data-b', el.tagName.toLowerCase());
    while (el.firstChild) n.appendChild(el.firstChild);
    el.replaceWith(n);
  };
  walk(doc.body);
  return doc.body.innerHTML;
}
export const spanBlocks = (html: string) => convTags(html, true);
export const unspanBlocks = (html: string) => convTags(html, false);
export const wrapAttr = (anc: Anc | null) => (!anc ? '' : anc.wrap === 'none' ? (anc.behind ? 'behind' : 'front') : anc.wrap);
/** chữ ôm theo đường bao của hình (shape-outside), cách đường bao bằng khoảng cách chữ của neo */
export function hugCss(anc: Anc, w: number, h: number, right: boolean): string {
  if (!anc.poly || (anc.wrap !== 'tight' && anc.wrap !== 'through')) return '';
  const p: string[] = []; for (let i = 0; i + 1 < anc.poly.length; i += 2) p.push(`${r2((anc.poly[i] * w) / 21600)}px ${r2((anc.poly[i + 1] * h) / 21600)}px`);
  return `shape-outside:polygon(${p.join(', ')}) border-box;shape-margin:${anc.dist?.[right ? 2 : 3] ?? 12}px`;
}
/** đường bao của hình, sơ đồ, nhóm hình: đo nét vẽ thật (kể cả xoay, hình con), chia dải ngang rồi lấy mép trái, mép phải từng dải */
export function outlineOf(el: HTMLElement): number[] | undefined {
  const r = el.getBoundingClientRect(), N = 24, lo = Array<number>(N + 1).fill(1e9), hi = Array<number>(N + 1).fill(-1e9); if (r.width < 4 || r.height < 4) return undefined;
  const put = (x: number, y: number) => { const k = Math.max(0, Math.min(N, Math.round(((y - r.top) / r.height) * N))); lo[k] = Math.min(lo[k], x); hi[k] = Math.max(hi[k], x); };
  const seg = (a: DOMPoint, b: DOMPoint) => { const n = Math.max(1, Math.ceil((Math.abs(b.y - a.y) / r.height) * N * 2)); for (let i = 0; i <= n; i++) put(a.x + ((b.x - a.x) * i) / n, a.y + ((b.y - a.y) * i) / n); };
  el.querySelectorAll<SVGGeometryElement>('svg.wsh-g :is(path, rect, ellipse, circle, polygon, polyline, line):not(.wsh-hit, defs *)').forEach((g) => {
    const m = g.getScreenCTM(); let len = 0; try { len = g.getTotalLength(); } catch { return; } if (!m || !len) return;
    const n = 64; let a = g.getPointAtLength(0).matrixTransform(m); for (let i = 1; i <= n; i++) { const b = g.getPointAtLength((len * i) / n).matrixTransform(m); seg(a, b); a = b; }
  });
  el.querySelectorAll('img, .wsh-tx').forEach((t) => { if (t.tagName !== 'IMG' && (!t.textContent?.trim() || t.parentElement?.querySelector(':scope > svg.wsh-g path, :scope > svg.wsh-g rect'))) return; const q = t.getBoundingClientRect(); for (let i = 0; i <= N; i++) { const y = r.top + (r.height * i) / N; if (y >= q.top && y <= q.bottom) { put(q.left, y); put(q.right, y); } } });
  const X = (x: number) => Math.max(0, Math.min(21600, Math.round(((x - r.left) / r.width) * 21600))), on = lo.map((_, k) => k).filter((k) => hi[k] >= lo[k]); if (on.length < 2) return undefined;
  const L: number[] = [], R: number[] = []; for (const k of on) { const y = Math.round((k / N) * 21600); R.push(X(hi[k]), y); L.unshift(X(lo[k]), y); }
  const p = [...R, ...L, R[0], R[1]]; return p.some((v, i) => i % 2 === 0 && v > 300 && v < 21300) ? p : undefined;
}
/** Word không xếp chữ vào khe hẹp hơn 1 inch cạnh hình: hình chiếm trọn bề ngang, chữ xuống dưới. Viết lại đường bao, lề theo cỡ hiện tại của hình */
export function flowSide(el: HTMLElement): void {
  if (!el.style.float || !/^(square|tight|through)$/.test(el.dataset.wrap ?? '') || !el.dataset.anc) return;
  let anc: Anc; try { anc = JSON.parse(el.dataset.anc); } catch { return; }
  const host = el.parentElement?.closest<HTMLElement>('p, li, h1, h2, h3, h4, h5, h6, td, th'); if (!host) return;
  const cs = getComputedStyle(host), W = host.clientWidth - parseFloat(cs.paddingLeft) - parseFloat(cs.paddingRight), w = boxW(el), h = boxH(el), right = el.style.float === 'right', s = el.style; if (!(W > 0) || !(w > 0)) return;
  const gap = anc.dist?.[right ? 2 : 3] ?? 12, used = w + (parseFloat(right ? s.marginRight : s.marginLeft) || 0), thin = W - used - gap < 96 && W - used > 0, k = right ? 'marginLeft' : 'marginRight', v = r2(thin ? W - used : gap) + 'px';
  if (s[k] !== v) s[k] = v;
  const hug = thin ? '' : hugCss(anc, w, h, right), m = /shape-outside:(.*);shape-margin:(.*)$/.exec(hug), y = anc.vr === 'paragraph' ? r2(Math.max(0, anc.y)) : 0, so = m ? m[1] : y > 0 ? `inset(${y}px 0px 0px)` : '';
  if (el.dataset.hug !== hug + y) { el.dataset.hug = hug + y; s.shapeOutside = so; if (m) s.setProperty('shape-margin', m[2]); else s.removeProperty('shape-margin'); }
}
/** kiểu CSS ban đầu của phần tử hình theo neo (nổi → tuyệt đối; bao chữ → float gần đúng; nội dòng) */
function boxCss(ws: WS, anc: Anc | null): string {
  const size = `width:${ws.w}px;height:${ws.h}px`;
  const rot = ws.rot ? `;transform:rotate(${ws.rot}deg)` : '';
  if (!anc) return `${size};position:relative;display:inline-block;vertical-align:baseline${rot}`;
  if (anc.wrap === 'none') return `${size};position:absolute;z-index:${anc.behind ? -90 : 20}${rot}`;
  const [dt, db, dl, dr] = anc.dist ?? [0, 0, 12, 12];
  if (anc.wrap === 'topBottom' && (anc.ha === 'center' || anc.ha === 'right')) return `${size};display:block;position:relative;margin:${r2(Math.max(0, anc.vr === 'paragraph' ? anc.y : 0) + dt)}px ${anc.ha === 'right' ? 0 : 'auto'} ${db}px auto${rot}`;
  if (anc.wrap === 'topBottom') return `${size};display:block;position:relative;margin:${r2(Math.max(0, anc.vr === 'paragraph' ? anc.y : 0) + dt)}px 0 ${db}px ${r2(Math.max(0, anc.hr === 'column' || anc.hr === 'margin' ? anc.x : 0))}px${rot}`;
  const right = anc.ha === 'right' || anc.ha === 'outside' || anc.side === 'left';
  // hình bên phải: sát mép phải vùng chữ (distR không đẩy hình vào trong – Word chỉ cách chữ bên trái distL); bên trái: cách chữ distR.
  // Lệch dọc y so với đoạn: các dòng phía trên y chạy hết bề rộng (shape-outside thu vùng tránh chữ từ y xuống) như Word
  const y = r2(Math.max(0, anc.vr === 'paragraph' ? anc.y : 0));
  const hug = hugCss(anc, ws.w, ws.h, right);
  if (hug) return `${size};position:relative;float:${right ? 'right' : 'left'};margin:${r2(y + dt)}px ${right ? 0 : dr}px ${db}px ${right ? dl : r2(Math.max(0, anc.hr === 'column' || anc.hr === 'margin' ? anc.x : 0))}px;${hug}${rot}`;
  return `${size};position:relative;float:${right ? 'right' : 'left'};margin:${r2(y + dt)}px ${right ? 0 : dr}px ${db}px ${right ? dl : r2(Math.max(0, anc.hr === 'column' || anc.hr === 'margin' ? anc.x : 0) + 0)}px${y > 0 ? `;shape-outside:inset(${y}px 0 0 0)` : ''}${rot}`;
}
/** băm ngắn (FNV-1a) – chữ ký so sánh "đã sửa chưa" */
export function hash(s: string): string { let h = 0x811c9dc5; for (let i = 0; i < s.length; i++) { h ^= s.charCodeAt(i); h = Math.imul(h, 0x01000193); } return (h >>> 0).toString(36); }
const wsJson = (ws: WS) => JSON.stringify(ws, (k, v) => (k === 'src' ? undefined : v));
const noSrc = (k: string, v: unknown) => (k === 'src' ? undefined : v);
export const styleSig = (ws: WS) => hash(JSON.stringify([ws.fill ?? null, ws.ln ?? null, ws.prst ?? '', ws.adj ?? null, ...(ws.sh ? [ws.sh] : [])], noSrc));
const geoKey = (ws: WS) => (ws.d ? 'd' : ws.prst ?? 'rect');
/** ảnh tô không nằm trong data-ws (nặng, nhân đôi mỗi bước Hoàn tác): lấy lại từ hình đang vẽ */
export function withImg(el: HTMLElement, ws: WS): WS {
  if (ws.fill?.kind !== 'img' || ws.fill.src) return ws;
  return { ...ws, fill: { ...ws.fill, src: el.querySelector(':scope > svg.wsh-g pattern image')?.getAttribute('href') ?? '' } };
}
/** ghi mô tả hình (không kèm ảnh tô) rồi vẽ lại */
export function putWs(el: HTMLElement, ws: WS) { const full = withImg(el, ws); el.dataset.ws = wsJson(full); rerender(el, full); }
/** chữ ký hiện tại của phần tử (hình + neo + ngắt chữ + xoay/lật) */
export function sigOf(el: HTMLElement): string {
  const d = el.dataset;
  return hash([d.ws ?? '', d.anc ?? '', d.wrap ?? '', +(d.rot ?? 0), d.fh ?? '', d.fv ?? ''].join('|')); // thứ tự lớp đổi → foldShape đã ghi vào anc.z
}
/** HTML phần tử hình (span.shape.wsh) */
export function shapeHtml(r: ReadShape, kobj?: string, extra = ''): string {
  const { ws, anc } = r;
  const wsS = wsJson(ws), ancS = anc ? JSON.stringify(anc) : '';
  const wrap = wrapAttr(anc);
  const rot = ws.rot ? String(ws.rot) : '';
  const sig = hash([wsS, ancS, wrap, +(rot || 0), '', ''].join('|'));
  const attrs = [`class="shape wsh${ws.tx || r.tx.length ? ' wsh-text' : ''}"`, 'contenteditable="false"', `data-ws="${escHtml(wsS)}"`, anc ? `data-anc="${escHtml(ancS)}"` : '', wrap ? `data-wrap="${wrap}"` : '', anc && anc.wrap !== 'none' && (anc.ha === 'right' || anc.ha === 'outside') ? 'data-side="right"' : '', rot ? `data-rot="${rot}"` : '', kobj ? `data-kobj="${kobj}"` : '', `data-sig="${sig}"`, `data-st0="${styleSig(ws)}"`, `data-g0="${geoKey(ws)}"`, ws.sh ? `data-sh0="${escHtml(ws.sh)}"` : '', r.vml ? 'data-vml="1"' : '', extra, `style="${boxCss(ws, anc)}"`].filter(Boolean).join(' ');
  return `<span ${attrs}>${shapeSvg(ws)}${r.tx.map(txDiv).join('')}</span>`;
}
/** vẽ lại SVG sau khi đổi cỡ/màu (giữ nguyên phần chữ) */
export function rerender(el: HTMLElement, full?: WS) {
  let ws: WS; try { ws = full ?? withImg(el, JSON.parse(el.dataset.ws ?? '')); } catch { return; }
  const old = el.querySelector(':scope > svg.wsh-g');
  if (ws.k === 'grp' || ws.k === 'pic') {
    // nhóm/ảnh: giữ SVG gốc (có ảnh), co giãn theo khung
    if (old) { old.setAttribute('viewBox', `0 0 ${old.getAttribute('data-w') ?? old.getAttribute('width')} ${old.getAttribute('data-h') ?? old.getAttribute('height')}`); if (!old.getAttribute('data-w')) { old.setAttribute('data-w', old.getAttribute('width') ?? ''); old.setAttribute('data-h', old.getAttribute('height') ?? ''); } old.setAttribute('width', String(ws.w)); old.setAttribute('height', String(ws.h)); old.setAttribute('preserveAspectRatio', 'none'); (old as SVGElement).style.width = ''; (old as SVGElement).style.height = ''; }
    return;
  }
  const tmp = document.createElement('div'); tmp.innerHTML = shapeSvg(ws);
  const svg = tmp.firstElementChild!;
  if (old) old.replaceWith(svg); else el.prepend(svg);
}

/* ---------- đặt vị trí như Word ---------- */
export type SGeo = {
  z: number; pitch: number; t0: number; ph: number; pw: number; ml: number; mr: number; mt: number; mb: number; paged: boolean;
  /** tài liệu nhiều khổ (W29): trang chứa tọa độ y (tính từ đầu khung trang) và khổ, mép trái/đỉnh trang k theo tọa độ vùng chữ */
  /** Chế độ đọc: chữ chảy qua các cột cao h, cách nhau step – vị trí tính theo dòng chảy (cột sau nối dưới cột trước) */
  col?: { step: number; h: number };
  at?: (y: number) => number; pg?: (k: number) => { top: number; x0: number; w: number; h: number; ml: number; mr: number; mt: number; mb: number };
};
export const isAbsShape = (el: HTMLElement) => !!el.dataset.anc && (el.dataset.wrap === 'front' || el.dataset.wrap === 'behind');
const ANC_BLOCK = 'p, h1, h2, h3, h4, h5, h6, li, td, th, blockquote, pre';
type Meas = { el: HTMLElement; anc: Anc; st: { x: number; y: number }; blk: { x: number; y: number; w: number; h: number }; cell: { x: number; w: number } | null; cb: { x: number; y: number }; oldL: number; oldT: number; pl?: string; raw: string };
type Fr = { hx: number; hw: number; vy: number; vh: number };
function frame(m: Meas, g: SGeo, W: number): Fr {
  const { anc } = m;
  const y0 = m.blk.y + g.t0 + 0.5;
  const k = g.paged ? Math.max(0, g.at ? g.at(y0) : Math.floor(y0 / g.pitch)) : 0;
  // khổ của trang chứa neo (trang ngang xen trang dọc: mỗi trang một khổ, lề; vùng chữ dời theo trang)
  const P = g.paged && g.pg ? g.pg(k) : null;
  const pageTop = P ? P.top : k * g.pitch - g.t0;
  const ph = P?.h ?? g.ph, pw = P?.w ?? g.pw, ml = P?.ml ?? g.ml, mr = P?.mr ?? g.mr, mt = P?.mt ?? g.mt, mb = P?.mb ?? g.mb;
  const x0 = P ? P.x0 : -g.ml, xm = x0 + ml, Wk = P ? pw - ml - mr : W;
  let hx = xm, hw = Wk, vy = m.blk.y, vh = m.blk.h;
  switch (anc.hr) {
    case 'page': hx = x0; hw = pw; break;
    case 'margin': hx = xm; hw = Wk; break;
    case 'character': hx = m.st.x; hw = 0; break;
    case 'leftMargin': case 'insideMargin': hx = x0; hw = ml; break;
    case 'rightMargin': case 'outsideMargin': hx = xm + Wk; hw = mr; break;
    default: if (m.cell) { hx = m.cell.x; hw = m.cell.w; } // column
  }
  switch (anc.vr) {
    case 'page': vy = pageTop; vh = ph; break;
    case 'margin': vy = pageTop + mt; vh = ph - mt - mb; break;
    case 'line': vy = m.st.y; vh = 0; break;
    case 'topMargin': case 'insideMargin': vy = pageTop; vh = mt; break;
    case 'bottomMargin': case 'outsideMargin': vy = pageTop + ph - mb; vh = mb; break;
    default: break; // paragraph
  }
  return { hx, hw, vy, vh };
}
const alignOf = (a: string, ref: number, len: number, size: number) => (a === 'center' ? ref + (len - size) / 2 : a === 'right' || a === 'bottom' || a === 'outside' ? ref + len - size : ref);
function measure(ed: HTMLElement, els: HTMLElement[], g: SGeo): Meas[] {
  const er = ed.getBoundingClientRect(); const z = g.z || 1;
  const rel = (r: DOMRect) => {
    const o = { x: (r.left - er.left) / z, y: (r.top - er.top) / z, w: r.width / z, h: r.height / z };
    if (g.col) { const i = Math.floor((o.x + 3) / g.col.step); if (i > 0) { o.x -= i * g.col.step; o.y += i * g.col.h; } }
    return o;
  };
  const box = (e: HTMLElement) => (g.col ? Array.from(e.getClientRects()).find((r) => r.height > 0) ?? e.getBoundingClientRect() : e.getBoundingClientRect()); // khối vắt qua hai cột: lấy mảnh đầu
  const saved = els.map((el) => ({ l: el.style.left, t: el.style.top, tf: el.style.transform }));
  els.forEach((el) => { el.style.left = 'auto'; el.style.top = 'auto'; el.style.transform = 'none'; });
  const out: Meas[] = els.map((el, i) => {
    let anc: Anc; try { anc = JSON.parse(el.dataset.anc ?? ''); } catch { anc = { hr: 'column', x: 0, vr: 'paragraph', y: 0, wrap: 'none', z: 0 }; }
    const blkEl = el.parentElement?.closest<HTMLElement>(ANC_BLOCK);
    const blk = blkEl && ed.contains(blkEl) ? rel(box(blkEl)) : rel(el.getBoundingClientRect());
    // "Đoạn văn" của Word tính từ đỉnh đoạn KỂ CẢ khoảng Trước (đo trên PDF Word: đường kẻ dưới Tiêu ngữ, đoạn Trước 3 pt), trừ phần đã gộp với khoảng Sau của đoạn trên
    if (blkEl && blkEl.tagName !== 'TD' && blkEl.tagName !== 'TH' && (anc.vr ?? 'paragraph') === 'paragraph' && !anc.va && blkEl.dataset.push === undefined && blkEl.previousElementSibling) {
      const up = parseFloat(getComputedStyle(blkEl).marginTop) || 0; if (up > 0) blk.y -= Math.max(0, up - Math.max(0, parseFloat(getComputedStyle(blkEl.previousElementSibling).marginBottom) || 0));
    }
    const td = anc.cell ? el.parentElement?.closest<HTMLElement>('td, th') : null;
    let cell: Meas['cell'] = null;
    if (td && ed.contains(td)) { const r = rel(td.getBoundingClientRect()); const cs = getComputedStyle(td); const pl = parseFloat(cs.paddingLeft) || 0, pr = parseFloat(cs.paddingRight) || 0; const bl = parseFloat(cs.borderLeftWidth) || 0; cell = { x: r.x + bl + pl, w: r.w - pl - pr - bl }; }
    const op = (el.offsetParent as HTMLElement | null) ?? ed;
    const orr = rel(op.getBoundingClientRect());
    const cb = { x: orr.x + op.clientLeft, y: orr.y + op.clientTop };
    const st = rel(el.getBoundingClientRect());
    return { el, anc, st: { x: st.x, y: st.y }, blk, cell, cb, oldL: parseFloat(saved[i].l), oldT: parseFloat(saved[i].t), pl: el.dataset.pl, raw: `${saved[i].l},${saved[i].t}` };
  });
  els.forEach((el, i) => { el.style.transform = saved[i].tf; });
  return out;
}
const boxW = (el: HTMLElement) => parseFloat(el.style.width) || 0, boxH = (el: HTMLElement) => parseFloat(el.style.height) || 0;
/** gộp thay đổi người dùng vừa làm (ngắt chữ, thứ tự lớp, cỡ, xoay, lật) vào data-ws/data-anc (không đo) */
export function foldShape(el: HTMLElement): void {
  if (!el.classList.contains('wsh') && !el.dataset.anc) return;
  let ws: WS | null = null; try { ws = el.dataset.ws ? JSON.parse(el.dataset.ws) : null; } catch { ws = null; }
  let anc: Anc | null = null; try { anc = el.dataset.anc ? JSON.parse(el.dataset.anc) : null; } catch { anc = null; }
  const wrap = el.dataset.wrap;
  if (anc) {
    const nw: Wrap = !wrap || wrap === 'front' || wrap === 'behind' || wrap === 'inline' ? 'none' : (wrap as Wrap);
    if (nw !== anc.wrap) anc.wrap = nw;
    if ((wrap === 'behind') !== !!anc.behind) { if (wrap === 'behind') anc.behind = 1; else delete anc.behind; }
    if (el.dataset.z && el.dataset.z0 !== undefined && el.dataset.z !== el.dataset.z0) { anc.z = 251658240 + 1024 * +el.dataset.z; el.dataset.z0 = el.dataset.z; }
    const s = JSON.stringify(anc); if (s !== el.dataset.anc) el.dataset.anc = s;
  }
  if (ws) {
    let ch = false;
    const w = boxW(el), h = boxH(el);
    if (el.style.width && Math.abs(w - ws.w) > 0.5) { ws.w = ws.w < 1 && w <= 12 ? ws.w : r2(w); ch = true; }
    if (el.style.height && Math.abs(h - ws.h) > 0.5) { ws.h = ws.h < 1 && h <= 12 ? ws.h : r2(h); ch = true; }
    const rot = +(el.dataset.rot ?? 0) || 0; if (rot !== (ws.rot ?? 0)) { if (rot) ws.rot = rot; else delete ws.rot; ch = true; }
    if (el.dataset.fh === '1' || el.dataset.fv === '1') {
      if (el.dataset.fh === '1') { if (ws.fh) delete ws.fh; else ws.fh = 1; }
      if (el.dataset.fv === '1') { if (ws.fv) delete ws.fv; else ws.fv = 1; }
      delete el.dataset.fh; delete el.dataset.fv; ch = true;
    }
    if (ch) {
      el.dataset.ws = wsJson(ws);
      el.style.width = ws.w + 'px'; el.style.height = ws.h + 'px';
      el.style.transform = ws.rot ? `rotate(${ws.rot}deg)` : '';
      rerender(el);
    }
  }
}
/** Đặt mọi hình nổi theo neo (gọi sau mỗi lần chia trang). Hình người dùng vừa kéo → tính lại neo trước. */
export function placeShapes(ed: HTMLElement, g: SGeo): void {
  ed.querySelectorAll<HTMLElement>('.wsh-tx[data-txh="?"]').forEach((t) => { strut(t); t.dataset.txh = hash(t.innerHTML); });
  const all = Array.from(ed.querySelectorAll<HTMLElement>('[data-anc]')).filter((e) => !e.parentElement?.closest('.wsh, .obj-group'));
  all.forEach(foldShape);
  ed.querySelectorAll<HTMLElement>('.obj-group .wsh').forEach(foldShape); // hình trong nhóm vừa đổi cỡ theo nhóm → vẽ lại
  all.forEach((e) => { if (e.matches('.wsh, .obj-group')) flowSide(e); });
  const els = all.filter(isAbsShape);
  if (!els.length) return;
  // thứ tự lớp theo relativeHeight (hình mở từ tệp chưa có data-z)
  const ranked = [...els].sort((a, b) => { const za = JSON.parse(a.dataset.anc!).z ?? 0, zb = JSON.parse(b.dataset.anc!).z ?? 0; return za - zb; });
  const zs = els.map((e) => +(e.dataset.z ?? 0)); const maxZ = Math.max(0, ...zs);
  ranked.forEach((e, i) => { if (e.dataset.z === undefined) { e.dataset.z = String(maxZ + i + 1); e.dataset.z0 = e.dataset.z; } e.style.zIndex = String(e.dataset.wrap === 'behind' ? -100 + +e.dataset.z! : 10 + +e.dataset.z!); });
  const W = ed.clientWidth;
  const ms = measure(ed, els, g);
  for (const m of ms) {
    const w = boxW(m.el), h = boxH(m.el);
    const fr = frame(m, g, W);
    // hình bị kéo/dời (vị trí khác chỗ đã đặt) → đổi neo. So đúng chuỗi đã ghi: trình duyệt chỉ giữ 6 chữ số có nghĩa của top/left
    // (vd 58683.04px đọc lại là 58683px) – so theo số thì hình ở các trang sau bị coi là "đã kéo", neo trôi theo mỗi lần chia trang
    const moved = m.pl !== undefined ? m.pl !== m.raw && !isNaN(m.oldL) : !isNaN(m.oldL) && !!m.el.style.left && m.el.style.left !== 'auto';
    if (m.anc.nw || moved) {
      // vị trí đang thấy → lệch so với mốc của neo (như Word khi kéo hình)
      if (m.anc.nw) { m.anc.hr = m.cell ? 'column' : 'column'; m.anc.vr = 'paragraph'; const f2 = frame(m, g, W); m.anc.x = r2(isNaN(m.oldL) ? m.st.x - f2.hx : m.cb.x + m.oldL - f2.hx); m.anc.y = r2(isNaN(m.oldT) ? m.st.y - f2.vy : m.cb.y + m.oldT - f2.vy); delete m.anc.nw; }
      else { m.anc.x = r2(m.cb.x + m.oldL - fr.hx); m.anc.y = r2(m.cb.y + m.oldT - fr.vy); }
      delete m.anc.ha; delete m.anc.va; delete m.anc.px; delete m.anc.py;
      m.el.dataset.anc = JSON.stringify(m.anc);
    }
    const f = frame(m, g, W);
    const x = m.anc.ha ? alignOf(m.anc.ha, f.hx, f.hw, w) : m.anc.px !== undefined ? f.hx + m.anc.px * f.hw : f.hx + m.anc.x;
    const y = m.anc.va ? alignOf(m.anc.va === 'center' ? 'center' : m.anc.va, f.vy, f.vh, h) : m.anc.py !== undefined ? f.vy + m.anc.py * f.vh : f.vy + m.anc.y;
    const L = r2(x - m.cb.x), T = r2(y - m.cb.y);
    m.el.style.left = L + 'px'; m.el.style.top = T + 'px';
    m.el.dataset.pl = `${m.el.style.left},${m.el.style.top}`;
  }
}

/* ---------- ghi DOCX ---------- */
export type WCtx = { orig?: string; txXml: (html: string) => string; nextId: () => number; geo?: { pw: number; cw: number }; /** bản sao (dán) của hình gốc đã ghi → đổi docPr id */ dup?: boolean; /** ảnh tô hình → rId trong phần đang ghi */ addImg?: (src: string) => string };
const COL = (c: string) => {
  const m = /^#?([0-9a-f]{6})$/i.exec(c); if (m) return { hex: m[1].toUpperCase(), a: 1 };
  const r = /rgba?\((\d+),\s*(\d+),\s*(\d+)(?:,\s*([\d.]+))?\)/.exec(c);
  if (r) return { hex: [r[1], r[2], r[3]].map((v) => (+v).toString(16).padStart(2, '0')).join('').toUpperCase(), a: r[4] !== undefined ? +r[4] : 1 };
  return { hex: '000000', a: 1 };
};
const clrXml = (c: string) => { const { hex, a } = COL(c); return `<a:srgbClr val="${hex}">${a < 0.999 ? `<a:alpha val="${Math.round(a * 100000)}"/>` : ''}</a:srgbClr>`; };
export function fillXml(f?: Fill, addImg?: (src: string) => string): string {
  if (!f || f.kind === 'none') return '<a:noFill/>';
  if (f.kind === 'solid') return `<a:solidFill>${clrXml(f.c)}</a:solidFill>`;
  if (f.kind === 'grad') return `<a:gradFill rotWithShape="1"><a:gsLst>${f.stops.map(([p, c]) => `<a:gs pos="${Math.round(p * 100000)}">${clrXml(c)}</a:gs>`).join('')}</a:gsLst>${f.path ? '<a:path path="circle"><a:fillToRect l="50000" t="50000" r="50000" b="50000"/></a:path>' : `<a:lin ang="${Math.round(f.ang * 60000)}" scaled="0"/>`}</a:gradFill>`;
  const rid = f.src ? addImg?.(f.src) : '';
  return rid ? `<a:blipFill dpi="0" rotWithShape="1"><a:blip xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:embed="${rid}"/><a:srcRect/>${f.tile ? '<a:tile tx="0" ty="0" sx="100000" sy="100000" flip="none" algn="tl"/>' : '<a:stretch><a:fillRect/></a:stretch>'}</a:blipFill>` : '<a:noFill/>';
}
export const DN_OF = (ln: WLine) => ln.dn ?? (ln.dash ? (() => { const a = ln.dash!.split(' ').map((v) => +v / (ln.w || 1)); return a.length === 2 ? (a[0] < 2 ? 'sysDot' : a[0] > 6 ? 'lgDash' : 'dash') : 'dashDot'; })() : undefined);
export function lnXml(ln: WLine | null | undefined): string {
  if (!ln) return '<a:ln><a:noFill/></a:ln>';
  const dn = DN_OF(ln);
  return `<a:ln w="${emu(ln.w)}"${ln.cap === 'round' ? ' cap="rnd"' : ''}${ln.cm ? ` cmpd="${ln.cm}"` : ''}><a:solidFill>${clrXml(ln.c)}</a:solidFill>${dn && dn !== 'solid' ? `<a:prstDash val="${dn}"/>` : ''}${ln.head ? `<a:headEnd type="${ln.head}"/>` : ''}${ln.tail ? `<a:tailEnd type="${ln.tail}"/>` : ''}</a:ln>`;
}
const isLineGeom = (ws: WS) => ws.prst === 'line' || !!ws.prst?.includes('Connector');
function wrapXml(anc: Anc): string {
  const side = anc.side ?? 'bothSides';
  if (anc.wrap === 'square') return `<wp:wrapSquare wrapText="${side}"/>`;
  if (anc.wrap === 'topBottom') return '<wp:wrapTopAndBottom/>';
  if (anc.wrap === 'tight' || anc.wrap === 'through') return `<wp:wrap${anc.wrap === 'tight' ? 'Tight' : 'Through'} wrapText="${side}"><wp:wrapPolygon edited="0">${anc.poly ? anc.poly.flatMap((v, i, a) => (i % 2 ? [] : [`<wp:${i ? 'lineTo' : 'start'} x="${v}" y="${a[i + 1]}"/>`])).join('') : '<wp:start x="0" y="0"/><wp:lineTo x="0" y="21600"/><wp:lineTo x="21600" y="21600"/><wp:lineTo x="21600" y="0"/><wp:lineTo x="0" y="0"/>'}</wp:wrapPolygon></wp:wrap${anc.wrap === 'tight' ? 'Tight' : 'Through'}>`;
  return '<wp:wrapNone/>';
}
export function anchorXml(anc: Anc, cx: number, cy: number, p: { eff: string; docPr: string; cnv: string; graphic: string }, geo?: WCtx['geo']): string {
  const z = Math.max(1, Math.round(anc.z || 251658240 + 1024));
  const off = (v: number, pct: number | undefined, full: number | undefined) => `<wp:posOffset>${emu(pct !== undefined && full ? pct * full : v)}</wp:posOffset>`;
  const posH = anc.ha ? `<wp:align>${anc.ha}</wp:align>` : off(anc.x, anc.px, anc.hr === 'page' ? geo?.pw : geo?.cw);
  const posV = anc.va ? `<wp:align>${anc.va}</wp:align>` : off(anc.y, anc.py, undefined);
  const [dt, db, dl, dr] = anc.dist ?? [0, 0, 12, 12];
  return `<wp:anchor distT="${emu(dt)}" distB="${emu(db)}" distL="${emu(dl)}" distR="${emu(dr)}" simplePos="0" relativeHeight="${z}" behindDoc="${anc.behind ? 1 : 0}" locked="0" layoutInCell="${anc.cell ? 1 : 0}" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="${anc.hr}">${posH}</wp:positionH><wp:positionV relativeFrom="${anc.vr}">${posV}</wp:positionV><wp:extent cx="${cx}" cy="${cy}"/>${p.eff}${wrapXml(anc)}${p.docPr}${p.cnv}${p.graphic}</wp:anchor>`;
}
const inlineXmlOf = (cx: number, cy: number, p: { eff: string; docPr: string; cnv: string; graphic: string }) => `<wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/>${p.eff}${p.docPr}${p.cnv}${p.graphic}</wp:inline>`;
/** dựng lại vỏ wp:anchor/wp:inline của một w:drawing gốc (giữ docPr, effectExtent, đồ họa bên trong) */
function rewrap(box: Element, anc: Anc | null, cx: number, cy: number, id?: number, geo?: WCtx['geo']): string {
  const S = (n: string) => { const e = kid(box, n); return e ? ser(e) : ''; };
  const docPr = S('docPr');
  const parts = { eff: S('effectExtent') || EFF0, docPr: id ? docPr.replace(/ id="\d+"/, ` id="${id}"`) : docPr, cnv: S('cNvGraphicFramePr') || '<wp:cNvGraphicFramePr/>', graphic: S('graphic') };
  return `<w:drawing>${anc ? anchorXml(anc, cx, cy, parts, geo) : inlineXmlOf(cx, cy, parts)}</w:drawing>`;
}
/** chữ ký neo của ảnh nổi (so với lúc mở tệp) */
export const imgSig = (anc: string, wrap: string, rot: string) => hash([anc, wrap, rot].join('|'));
/** ảnh gốc đã đổi neo/ngắt chữ/cỡ → vá vỏ wp:anchor (w:drawing) */
export function patchPicDrawing(orig: string, el: HTMLElement, cx: number, cy: number, id?: number): string {
  foldShape(el);
  const d = el.dataset;
  if (d.sig && d.sig === imgSig(d.anc ?? '', d.wrap ?? '', d.rot ?? '') && !id) return orig;
  const doc = parseXml(orig); const dr = doc.documentElement.localName === 'drawing' ? doc.documentElement : doc.getElementsByTagNameNS(W_NS, 'drawing')[0];
  const box = dr ? (kid(dr, 'anchor') ?? kid(dr, 'inline')) : null;
  if (!box) return orig;
  let anc: Anc | null = null; try { anc = d.anc ? JSON.parse(d.anc) : null; } catch { anc = null; }
  if (!d.wrap || d.wrap === 'inline') anc = null;
  return rewrap(box, anc, cx, cy, id);
}
const EFF0 = '<wp:effectExtent l="0" t="0" r="0" b="0"/>';
const WPS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';
/** chuỗi XML các khối (w:p…) → nút để chèn vào w:txbxContent */
function blocksNodes(doc: Document, xml: string): Node[] {
  const d = parseXml(`<w:r xmlns:w="${W_NS}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="${A_NS}" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:wps="${WPS}" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">${xml || '<w:p/>'}</w:r>`);
  return Array.from(d.documentElement.childNodes).map((n) => doc.importNode(n, true));
}
function setTxbx(doc: Document, tcs: Element[], txs: (string | null)[]) {
  tcs.forEach((tc, i) => {
    const x = txs[i]; if (x === null || x === undefined) return;
    while (tc.firstChild) tc.removeChild(tc.firstChild);
    for (const n of blocksNodes(doc, x)) tc.appendChild(n);
  });
}
/** chữ trong hình gốc: thêm wps:txbx khi người dùng vừa thêm chữ, bỏ khi xóa chữ, và vị trí chữ trên/giữa/dưới */
function patchTxBody(doc: Document, sp: Element, ws: WS, n: number) {
  const had = kid(sp, 'txbx'); let bp = kid(sp, 'bodyPr');
  if (!n) { had?.remove(); return; }
  if (!bp) { bp = doc.createElementNS(WPS, 'wps:bodyPr'); sp.appendChild(bp); }
  if (!had) {
    const t = doc.createElementNS(WPS, 'wps:txbx'); t.appendChild(doc.createElementNS(W_NS, 'w:txbxContent')); bp.before(t);
    const m = ws.tx; if (m) { bp.setAttribute('wrap', 'square'); bp.setAttribute('lIns', String(emu(m.l))); bp.setAttribute('tIns', String(emu(m.t))); bp.setAttribute('rIns', String(emu(m.r))); bp.setAttribute('bIns', String(emu(m.b))); }
  }
  const a = at(bp, 'anchor') ?? 't', want = ws.tx?.va ?? 't';
  if ((a === 'ctr' || a === 'b' ? a : 't') !== want) bp.setAttribute('anchor', want);
}
const geomXml = (ws: WS) => (ws.d ? `<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/><a:pathLst><a:path w="1000" h="1000"${ws.nf ? ' fill="none"' : ''}>${dToDml(ws.d)}</a:path></a:pathLst></a:custGeom>` : `<a:prstGeom prst="${ws.prst ?? 'rect'}"><a:avLst>${(ws.adj ?? []).map((v, i) => `<a:gd name="adj${ws.adj!.length > 1 ? i + 1 : ''}" fmla="val ${Math.round(v)}"/>`).join('')}</a:avLst></a:prstGeom>`);
/** vá phần tử a:ln/tô/dạng hình/bóng của spPr theo hình hiện tại */
function patchSpStyle(doc: Document, spPr: Element, ws: WS, ch: { geo: boolean; sh: boolean }, addImg?: (src: string) => string) {
  const FILLS = ['noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill'];
  const wrapA = (xml: string) => { const d = parseXml(`<x xmlns:a="${A_NS}">${xml}</x>`); return doc.importNode(d.documentElement.firstElementChild!, true); };
  const geomOf = () => Array.from(spPr.children).find((k) => k.localName === 'prstGeom' || k.localName === 'custGeom');
  if (ch.geo) geomOf()?.replaceWith(wrapA(geomXml(ws)));
  if (!isLineGeom(ws) && !ws.nf && (ws.fill?.kind !== 'img' || ws.fill.n)) { // tô bằng ảnh: người dùng chưa đổi nền thì giữ nguyên ảnh của tệp
    Array.from(spPr.children).filter((k) => FILLS.includes(k.localName)).forEach((k) => k.remove());
    const geom = geomOf(), nf = wrapA(fillXml(ws.fill, addImg));
    if (geom) geom.after(nf); else spPr.appendChild(nf);
  }
  const old = kid(spPr, 'ln');
  const nl = wrapA(lnXml(ws.ln));
  if (old) {
    // giữ nét đứt/kiểu nối cũ nếu người dùng không đổi
    if (ws.ln && !ws.ln.dn && !ws.ln.dash) { /* nét liền */ } else if (ws.ln && !ws.ln.dn) { const pd = kid(old, 'prstDash'); const npd = kid(nl, 'prstDash'); if (pd && npd) npd.replaceWith(pd.cloneNode(true)); }
    old.replaceWith(nl);
  } else {
    const after = Array.from(spPr.children).filter((k) => FILLS.includes(k.localName) || k.localName === 'prstGeom' || k.localName === 'custGeom' || k.localName === 'xfrm').pop();
    if (after) after.after(nl); else spPr.appendChild(nl);
  }
  if (ch.sh) {
    // bóng: thay danh sách hiệu ứng; bỏ bóng thì ghi danh sách trống để không theo kiểu hình
    Array.from(spPr.children).filter((k) => k.localName === 'effectLst' || k.localName === 'effectDag').forEach((k) => k.remove());
    kid(spPr, 'ln')!.after(wrapA(shadowXml(ws.sh, emu)));
  }
}
function patchXfrm(x: Element | null, ws: WS, setRot: boolean) {
  if (!x) return;
  const ext = kid(x, 'ext'); if (ext) { ext.setAttribute('cx', String(emu(ws.w))); ext.setAttribute('cy', String(emu(ws.h))); }
  if (setRot) {
    if (ws.rot) x.setAttribute('rot', String(Math.round(ws.rot * 60000))); else x.removeAttribute('rot');
    if (ws.fh) x.setAttribute('flipH', '1'); else x.removeAttribute('flipH');
    if (ws.fv) x.setAttribute('flipV', '1'); else x.removeAttribute('flipV');
  }
}
/** XML (w:drawing trong mc:AlternateContent / w:pict) của một phần tử hình hiện tại */
export function shapeXml(el: HTMLElement, w: WCtx): string {
  foldShape(el);
  let ws: WS; try { ws = withImg(el, JSON.parse(el.dataset.ws ?? '')); } catch { return ''; }
  let anc: Anc | null = null; try { anc = el.dataset.anc ? JSON.parse(el.dataset.anc) : null; } catch { anc = null; }
  const inline = !el.dataset.wrap || el.dataset.wrap === 'inline';
  if (inline) anc = null;
  else if (!anc) anc = { hr: 'column', x: 0, vr: 'paragraph', y: 0, wrap: 'none', z: 0, cell: 1 };
  const txEls = Array.from(el.querySelectorAll<HTMLElement>(':scope > .wsh-tx'));
  const txs: (string | null)[] = txEls.map((t) => (t.dataset.txh && t.dataset.txh !== '?' && hash(t.innerHTML) === t.dataset.txh ? null : w.txXml(unspanBlocks(t.innerHTML))));
  const txChanged = txs.some((x) => x !== null);
  const orig = w.orig;
  const sameSig = el.dataset.sig === sigOf(el) && !!el.dataset.anc === !!anc;
  if (orig && sameSig && !txChanged) return w.dup ? orig.replace(/(<wp:docPr\b[^>]*?\bid=")\d+/, `$1${w.nextId()}`) : orig;
  const styleChanged = el.dataset.st0 !== styleSig(ws);
  const ch = { geo: el.dataset.g0 !== undefined && el.dataset.g0 !== geoKey(ws), sh: (el.dataset.sh0 ?? '') !== (ws.sh ?? '') };
  const cx = emu(ws.w), cy = emu(ws.h);
  if (orig) {
    const doc = parseXml(orig);
    const root = doc.documentElement;
    // hình VML mà tô chuyển màu, trong suốt hoặc vừa có thêm/bỏ chữ: ghi thành hình DrawingML mới (VML không đủ các thuộc tính này)
    const vmlNew = root.localName === 'pict' && ws.k === 'sp' && ((styleChanged && (ch.geo || ch.sh || (ws.fill?.kind === 'img' && !!ws.fill.n) || ws.fill?.kind === 'grad' || (ws.fill?.kind === 'solid' && COL(ws.fill.c).a < 0.999))) || root.getElementsByTagNameNS(W_NS, 'txbxContent').length !== txEls.length);
    if (root.localName === 'pict' && !vmlNew) return patchVml(doc, ws, anc, txs, styleChanged);
    const drawing = root.localName === 'drawing' ? root : (root.getElementsByTagNameNS(W_NS, 'drawing')[0] ?? null);
    const box = drawing ? (kid(drawing, 'anchor') ?? kid(drawing, 'inline')) : null;
    if (drawing && box) {
      const gd = box.getElementsByTagNameNS('*', 'graphicData')[0];
      const top = gd?.firstElementChild ?? null;
      const sp = top ? (kid(top, 'spPr') ?? kid(top, 'grpSpPr')) : null;
      patchXfrm(kid(sp, 'xfrm'), ws, true);
      if (styleChanged && top?.localName === 'wsp' && sp) patchSpStyle(doc, sp, ws, ch, w.addImg);
      if (top?.localName === 'wsp') patchTxBody(doc, top, ws, txEls.length);
      if (txChanged) setTxbx(doc, Array.from(box.getElementsByTagNameNS(W_NS, 'txbxContent')), txs);
      const dr = rewrap(box, anc, cx, cy, w.dup ? w.nextId() : undefined, w.geo);
      if (root.localName === 'AlternateContent') {
        const ch = kid(root, 'Choice'); const req = at(ch, 'Requires') ?? 'wps';
        return `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="${req}">${dr}</mc:Choice></mc:AlternateContent>`;
      }
      return dr;
    }
  }
  // hình mới (hoặc gốc không vá được) → wps
  if (ws.k !== 'sp') return orig ?? '';
  const id = w.nextId();
  const line = isLineGeom(ws) || !!ws.nf;
  const xf = `<a:xfrm${ws.rot ? ` rot="${Math.round(ws.rot * 60000)}"` : ''}${ws.fh ? ' flipH="1"' : ''}${ws.fv ? ' flipV="1"' : ''}><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>`;
  const tx = txEls.length ? `<wps:txbx><w:txbxContent>${w.txXml(unspanBlocks(txEls[0].innerHTML)) || '<w:p/>'}</w:txbxContent></wps:txbx>` : '';
  const t = ws.tx ?? { l: 9.6, t: 4.8, r: 9.6, b: 4.8 };
  const body = `<wps:bodyPr rot="0" vert="${t.vert ?? 'horz'}" wrap="square" lIns="${emu(t.l)}" tIns="${emu(t.t)}" rIns="${emu(t.r)}" bIns="${emu(t.b)}" anchor="${t.va ?? 't'}" anchorCtr="0" upright="1"><a:noAutofit/></wps:bodyPr>`;
  const graphic = `<a:graphic xmlns:a="${A_NS}"><a:graphicData uri="${WPS}"><wps:wsp>${line ? '<wps:cNvCnPr/>' : '<wps:cNvSpPr/>'}<wps:spPr>${xf}${geomXml(ws)}${line ? '' : fillXml(ws.fill, w.addImg)}${lnXml(ws.ln)}${ws.sh ? shadowXml(ws.sh, emu) : ''}</wps:spPr>${tx}${body}</wps:wsp></a:graphicData></a:graphic>`;
  const name = el.dataset.name || (txEls.length ? `Hộp văn bản ${id}` : `Hình ${id}`);
  const parts = { eff: EFF0, docPr: `<wp:docPr id="${id}" name="${escHtml(name)}"/>`, cnv: '<wp:cNvGraphicFramePr/>', graphic };
  const geo = anc ? anchorXml(anc, cx, cy, parts, w.geo) : inlineXmlOf(cx, cy, parts);
  return `<mc:AlternateContent><mc:Choice Requires="wps"><w:drawing>${geo}</w:drawing></mc:Choice></mc:AlternateContent>`;
}
const WPG = 'http://schemas.microsoft.com/office/word/2010/wordprocessingGroup';
const isGrp = (el: Element) => el.classList.contains('obj-group');
/** ruột nhóm (wpg:wgp / wpg:grpSp): từng con giữ ảnh, hình, xoay và chỗ đứng trong nhóm; con không đưa vào nhóm Word được → null */
function groupBody(doc: Document, g: HTMLElement, w: WCtx, kidXml: (el: HTMLElement) => string, top: boolean): Element | null {
  const E = (n: string) => doc.createElementNS(WPG, 'wpg:' + n), A = (n: string) => doc.createElementNS(A_NS, 'a:' + n);
  const cx = emu(boxW(g)), cy = emu(boxH(g)), rot = +(g.dataset.rot ?? 0) || 0;
  const root = E(top ? 'wgp' : 'grpSp');
  if (!top) { const id = w.nextId(), nv = E('cNvPr'); nv.setAttribute('id', String(id)); nv.setAttribute('name', `Nhóm ${id}`); root.appendChild(nv); }
  root.appendChild(E('cNvGrpSpPr'));
  const pr = root.appendChild(E('grpSpPr')), xf = pr.appendChild(A('xfrm'));
  if (rot) xf.setAttribute('rot', String(Math.round(rot * 60000)));
  if (g.dataset.fh === '1') xf.setAttribute('flipH', '1');
  if (g.dataset.fv === '1') xf.setAttribute('flipV', '1');
  const pt = (n: string, a: string, b: string, x: number, y: number) => { const e = A(n); e.setAttribute(a, String(x)); e.setAttribute(b, String(y)); xf.appendChild(e); };
  const L = top ? 0 : emu(parseFloat(g.style.left) || 0), T = top ? 0 : emu(parseFloat(g.style.top) || 0);
  pt('off', 'x', 'y', L, T); pt('ext', 'cx', 'cy', cx, cy); pt('chOff', 'x', 'y', 0, 0); pt('chExt', 'cx', 'cy', cx, cy);
  const kids = (Array.from(g.children) as HTMLElement[]).sort((a, b) => +(a.dataset.z ?? 0) - +(b.dataset.z ?? 0));
  for (const k of kids) {
    if (isGrp(k)) { const n = groupBody(doc, k, w, kidXml, false); if (!n) return null; root.appendChild(n); continue; }
    const holder = doc.createElementNS(W_NS, 'w:x'); for (const n of blocksNodes(doc, kidXml(k))) holder.appendChild(n);
    const gd = holder.getElementsByTagNameNS(A_NS, 'graphicData')[0]; let body = gd?.firstElementChild ?? null;
    if (!body || !['pic', 'wsp', 'wgp'].includes(body.localName)) return null;
    if (body.localName === 'wgp') { // nhóm có sẵn của tệp nằm trong nhóm mới
      const n = E('grpSp'); const id = w.nextId(), nv = E('cNvPr'); nv.setAttribute('id', String(id)); nv.setAttribute('name', `Nhóm ${id}`);
      n.appendChild(nv); while (body.firstChild) { if ((body.firstChild as Element).localName === 'cNvPr') body.firstChild.remove(); else n.appendChild(body.firstChild); }
      body = n;
    } else if (body.localName === 'wsp' && !kid(body, 'cNvPr')) { const id = w.nextId(), nv = doc.createElementNS(WPS, 'wps:cNvPr'); nv.setAttribute('id', String(id)); nv.setAttribute('name', `Hình ${id}`); body.insertBefore(nv, body.firstChild); }
    const kx = kid(kid(body, 'spPr') ?? kid(body, 'grpSpPr'), 'xfrm'); if (!kx) return null;
    let off = kid(kx, 'off'); if (!off) { off = A('off'); kx.insertBefore(off, kx.firstChild); }
    off.setAttribute('x', String(emu(parseFloat(k.style.left) || 0))); off.setAttribute('y', String(emu(parseFloat(k.style.top) || 0)));
    root.appendChild(body);
  }
  return root;
}
/** Nhóm đối tượng vừa tạo (span.obj-group) → w:drawing nổi chứa wpg:wgp như lệnh Nhóm của Word. Không đưa vào nhóm được (biểu đồ, hình VML) → null */
export function groupXml(g: HTMLElement, w: WCtx, kidXml: (el: HTMLElement) => string): string | null {
  let anc: Anc = { hr: 'column', x: parseFloat(g.style.left) || 0, vr: 'paragraph', y: 0, wrap: 'none', z: 0, cell: 1 };
  if (g.dataset.anc) { foldShape(g); try { anc = JSON.parse(g.dataset.anc); } catch { /* neo hỏng: dùng neo theo cột */ } }
  const doc = parseXml(`<x xmlns:w="${W_NS}"/>`);
  const body = groupBody(doc, g, w, kidXml, true); if (!body) return null;
  const id = w.nextId();
  const parts = { eff: EFF0, docPr: `<wp:docPr id="${id}" name="${escHtml(g.dataset.name || `Nhóm ${id}`)}"/>`, cnv: '<wp:cNvGraphicFramePr/>', graphic: `<a:graphic xmlns:a="${A_NS}"><a:graphicData uri="${WPG}">${ser(body)}</a:graphicData></a:graphic>` };
  const cx = emu(boxW(g)), cy = emu(boxH(g)), inl = (g.dataset.wrap ?? 'inline') === 'inline'; // sơ đồ, nhóm đặt cùng dòng với chữ
  return `<mc:AlternateContent><mc:Choice Requires="wpg"><w:drawing xmlns:wpg="${WPG}">${inl ? inlineXmlOf(cx, cy, parts) : anchorXml(anc, cx, cy, parts, w.geo)}</w:drawing></mc:Choice></mc:AlternateContent>`;
}
/** SmartArt của tệp vừa đổi cỡ, xoay hay sửa chữ → nhóm hình thường (khung SmartArt không mang được các sửa này). Chỉ dời chỗ hoặc chưa sửa → null, ghi theo XML gốc */
export function smartToGroup(el: HTMLElement, orig: string | undefined, w: WCtx, kidXml: (k: HTMLElement) => string): string | null {
  if (!orig || !/graphicData\b[^>]*\/diagram"/.test(orig)) return null;
  foldShape(el); const ws = wsOf0(el), ext = /<wp:extent\b[^>]*?\bcx="(\d+)"[^>]*?\bcy="(\d+)"/.exec(orig); if (!ws || !ext) return null;
  const tx = Array.from(el.querySelectorAll<HTMLElement>(':scope > .wsh-tx')).some((t) => t.dataset.txh && t.dataset.txh !== '?' && hash(t.innerHTML) !== t.dataset.txh);
  if (!tx && !ws.rot && !ws.fh && !ws.fv && Math.abs(emu(ws.w) - +ext[1]) < 2 * EMU && Math.abs(emu(ws.h) - +ext[2]) < 2 * EMU) return null;
  const copy = el.cloneNode(true) as HTMLElement, holder = el.ownerDocument.createElement('div'); holder.appendChild(copy);
  const g = wshToGroup(copy), x = g ? groupXml(g, w, kidXml) : null; if (!x || (el.dataset.wrap && el.dataset.wrap !== 'inline')) return x;
  const root = parseXml(`<x ${NS_DECL}>${x}</x>`).documentElement, box = root.getElementsByTagNameNS('*', 'anchor')[0]; // SmartArt nằm cùng dòng chữ thì nhóm cũng nằm cùng dòng
  return box ? `<mc:AlternateContent><mc:Choice Requires="wpg">${rewrap(box, null, emu(ws.w), emu(ws.h))}</mc:Choice></mc:AlternateContent>` : x;
}
const wsOf0 = (el: HTMLElement): WS | null => { try { return JSON.parse(el.dataset.ws ?? ''); } catch { return null; } };
/** dòng chữ nhỏ trong ô của sơ đồ cao theo đúng cỡ chữ (như Word), không theo cỡ chữ của đoạn chứa sơ đồ */
function strut(t: HTMLElement) {
  let g = t.parentElement; while (g && !(g.dataset.name && smartOf(g.dataset.name))) g = g.parentElement?.closest<HTMLElement>('.wsh, .obj-group') ?? null;
  if (!g) return;
  t.querySelectorAll<HTMLElement>('[data-b="p"]').forEach((p) => {
    const l = Array.from(p.children).map((e) => /^([\d.]+)pt$/.exec((e as HTMLElement).style.fontSize)?.[1]); if (!l.length || l.some((v) => !v)) return;
    const v = Math.max(...l.map(Number)) + 'pt'; if (p.style.fontSize !== v) p.style.fontSize = v;
  });
}
type TxKeep = { w: number; h: number; w1: number; h1: number; k: number; fs: [HTMLElement, string, number, string][]; pads: [HTMLElement, number[]][]; ws: [HTMLElement, string][] };
const TXK = new WeakMap<HTMLElement, TxKeep>();
const TXP = ['font-size', 'margin-left', 'text-indent', 'padding-left'];
/** Sơ đồ SmartArt đổi cỡ: chữ và lề chữ trong các ô co giãn theo khung như Word, tính từ cỡ trước lần kéo đầu nên kéo đi kéo lại không sai dần.
    w, h: cỡ trước khi đổi; w1, h1: cỡ mới. Người dùng đổi cỡ chữ giữa chừng thì lấy cỡ đó làm gốc mới. */
export function fitSmartText(g: HTMLElement, w: number, h: number, w1: number, h1: number) {
  if (!w || !h) return;
  const txs = () => Array.from(g.querySelectorAll<HTMLElement>('.wsh-tx'));
  let b = TXK.get(g);
  if (!b) txs().forEach(strut);
  if (!b || Math.abs(b.w1 - w) > 1 || Math.abs(b.h1 - h) > 1 || b.fs.some(([e, n, , now]) => !g.contains(e) || e.style.getPropertyValue(n) !== now)) {
    const fs: TxKeep['fs'] = [], pads: TxKeep['pads'] = [];
    txs().forEach((t) => {
      pads.push([t, ['Top', 'Right', 'Bottom', 'Left'].map((d) => parseFloat(t.style['padding' + d as 'paddingTop']) || 0)]);
      t.querySelectorAll<HTMLElement>('[style]').forEach((e) => TXP.forEach((n) => { const v = e.style.getPropertyValue(n); if (/^-?[\d.]+(pt|px)$/.test(v) && parseFloat(v)) fs.push([e, n, parseFloat(v), v]); }));
    });
    b = { w, h, w1: w, h1: h, k: 1, fs, pads, ws: [g, ...Array.from(g.querySelectorAll<HTMLElement>('.wsh'))].filter((e) => e.dataset.ws).map((e) => [e, e.dataset.ws!]) }; TXK.set(g, b);
  }
  b.w1 = w1; b.h1 = h1;
  const k = Math.min(w1 / b.w, h1 / b.h); if (!(k > 0) || Math.abs(k - b.k) < 1e-4) return; b.k = k;
  b.fs.forEach((f) => { const u = f[3].replace(/^-?[\d.]+/, ''), v = f[2] * k; f[0].style.setProperty(f[1], (f[1] === 'font-size' && u === 'pt' ? Math.max(1, Math.floor(v * 2 + 0.01) / 2) : r2(v)) + u); f[3] = f[0].style.getPropertyValue(f[1]); });
  b.pads.forEach(([t, q]) => { t.style.padding = q.map((v) => r2(v * k) + 'px').join(' '); });
  const ins = (x: WS, x0: WS) => { if (x.tx && x0.tx) (['l', 't', 'r', 'b'] as const).forEach((d) => { x.tx![d] = r2(x0.tx![d] * k); }); x.kids?.forEach((y, i) => { if (x0.kids?.[i]) ins(y, x0.kids[i]); }); };
  b.ws.forEach(([e, j]) => { const x = wsOf0(e); if (x) { ins(x, JSON.parse(j)); e.dataset.ws = wsJson(x); } });
}
/** Nhóm mở từ tệp (một hình vẽ nhiều con) → nhóm gồm từng đối tượng riêng, để Bỏ nhóm được như Word */
export function wshToGroup(el: HTMLElement): HTMLElement | null {
  let ws: WS; try { ws = JSON.parse(el.dataset.ws ?? ''); } catch { return null; }
  if (ws.k !== 'grp' || !ws.kids?.length) return null;
  const imgs = Array.from(el.querySelectorAll<SVGImageElement>(':scope > svg image')).filter((i) => !i.closest('pattern')), pats = Array.from(el.querySelectorAll<SVGImageElement>(':scope > svg pattern image')), txs = Array.from(el.querySelectorAll<HTMLElement>(':scope > .wsh-tx'));
  const d = el.ownerDocument; let z = 0;
  const NW: Anc = { hr: 'column', x: 0, vr: 'paragraph', y: 0, wrap: 'none', z: 0, cell: 1, nw: 1 };
  const put = (e: HTMLElement, w: WS, x: number, y: number, fx: number, fy: number) => {
    Object.assign(e.style, { position: 'absolute', left: r2(x * fx) + 'px', top: r2(y * fy) + 'px', width: r2(w.w * fx) + 'px', height: r2(w.h * fy) + 'px' });
    e.dataset.wrap = 'front'; e.dataset.anc = JSON.stringify(NW); e.dataset.z = String(++z);
  };
  const turn = (e: HTMLElement, w: WS) => { if (w.rot) e.dataset.rot = String(w.rot); if (w.fh) e.dataset.fh = '1'; if (w.fv) e.dataset.fv = '1'; if (w.rot || w.fh || w.fv) e.style.transform = `rotate(${w.rot ?? 0}deg) scale(${w.fh ? -1 : 1}, ${w.fv ? -1 : 1})`; };
  const fill = (g: HTMLElement, w: WS, fx: number, fy: number) => {
    const sx = (w.w * fx) / (w.cw || 1), sy = (w.h * fy) / (w.ch || 1);
    for (const k of w.kids ?? []) {
      let e: HTMLElement;
      if (k.k === 'pic') { const src = imgs.shift()?.getAttribute('href'); if (!src) continue; const i = d.createElement('img'); i.src = src; i.style.maxWidth = 'none'; e = i; turn(e, k); }
      else if (k.k === 'grp') { e = d.createElement('span'); e.className = 'obj-group'; e.contentEditable = 'false'; fill(e, k, sx, sy); turn(e, k); }
      else {
        const one: WS = { ...k, w: r2(k.w * sx), h: r2(k.h * sy) }; delete one.x; delete one.y; if (one.fill?.kind === 'img') one.fill = { ...one.fill, src: pats.shift()?.getAttribute('href') ?? '' };
        const t = k.tx ? txs.shift() : undefined, tmp = d.createElement('div');
        tmp.innerHTML = shapeHtml({ ws: one, anc: NW, tx: t && k.tx ? [{ html: unspanBlocks(t.innerHTML), box: null, tx: k.tx }] : [] });
        e = tmp.firstElementChild as HTMLElement;
      }
      put(e, k, k.x ?? 0, k.y ?? 0, sx, sy); g.appendChild(e);
    }
  };
  const g = d.createElement('span'); g.className = 'obj-group'; g.contentEditable = 'false';
  fill(g, ws, 1, 1);
  if (!g.children.length) return null;
  g.dataset.wrap = el.dataset.wrap === 'behind' ? 'behind' : 'front';
  for (const k of ['anc', 'z', 'z0', 'pl', 'name', 'alt']) if (el.dataset[k] !== undefined) g.dataset[k] = el.dataset[k];
  Object.assign(g.style, { position: 'absolute', left: el.style.left, top: el.style.top, zIndex: el.style.zIndex, width: el.style.width, height: el.style.height });
  turn(g, ws);
  el.replaceWith(g);
  return g;
}
/** nhóm mở từ tệp → nhóm gồm từng hình con chọn được, giữ nguyên chỗ, kiểu chữ bao quanh */
export function openGroup(el: HTMLElement): HTMLElement | null {
  const css = el.style.cssText, d = { ...el.dataset }, g = wshToGroup(el); if (!g) return null;
  g.style.cssText = css; for (const k of ['wrap', 'side', 'wc', 'rot', 'tbq', 'otb', 'hidden'] as const) if (d[k] !== undefined) g.dataset[k] = d[k]; else if (k === 'wrap') delete g.dataset.wrap;
  return g;
}
/** đường SVG (M/L/C/Q/Z tuyệt đối, đã chuẩn hóa 1000×1000) → a:path */
function dToDml(d: string): string {
  const out: string[] = []; const re = /([MLCQAZ])([^MLCQAZ]*)/gi; let m: RegExpExecArray | null;
  const pts = (s: string) => (s.match(/-?\d*\.?\d+/g) ?? []).map((v) => Math.round(+v));
  const pt = (x: number, y: number) => `<a:pt x="${x}" y="${y}"/>`;
  while ((m = re.exec(d))) {
    const c = m[1].toUpperCase(); const a = pts(m[2]);
    if (c === 'M') out.push(`<a:moveTo>${pt(a[0], a[1])}</a:moveTo>`);
    else if (c === 'L') out.push(`<a:lnTo>${pt(a[0], a[1])}</a:lnTo>`);
    else if (c === 'C') out.push(`<a:cubicBezTo>${pt(a[0], a[1])}${pt(a[2], a[3])}${pt(a[4], a[5])}</a:cubicBezTo>`);
    else if (c === 'Q') out.push(`<a:quadBezTo>${pt(a[0], a[1])}${pt(a[2], a[3])}</a:quadBezTo>`);
    else if (c === 'A') out.push(`<a:lnTo>${pt(a[5], a[6])}</a:lnTo>`);
    else out.push('<a:close/>');
  }
  return out.join('');
}
const PT = (p: number) => `${r2((p * 72) / 96)}pt`;
function patchVml(doc: Document, ws: WS, anc: Anc | null, txs: (string | null)[], styleChanged: boolean): string {
  const pict = doc.documentElement;
  const el = Array.from(pict.children).find((k) => V_SHAPES.includes(k.localName));
  if (!el) return ser(pict);
  const st = vStyle(el.getAttribute('style'));
  if (anc) {
    st.position = 'absolute';
    if (el.localName === 'line') {
      delete st['margin-left']; delete st['margin-top']; delete st.left; delete st.top;
      const x1 = ws.fh ? anc.x + ws.w : anc.x, x2 = ws.fh ? anc.x : anc.x + ws.w, y1 = ws.fv ? anc.y + ws.h : anc.y, y2 = ws.fv ? anc.y : anc.y + ws.h;
      el.setAttribute('from', `${PT(x1)},${PT(y1)}`); el.setAttribute('to', `${PT(x2)},${PT(y2)}`);
    } else {
      delete st.left; delete st.top;
      st['margin-left'] = PT(anc.x); st['margin-top'] = PT(anc.y);
      st.width = PT(ws.w); st.height = PT(ws.h);
    }
    st['mso-position-horizontal'] = anc.ha ?? 'absolute';
    st['mso-position-vertical'] = anc.va ?? 'absolute';
    st['mso-position-horizontal-relative'] = HREL_V[anc.hr] ?? 'text';
    st['mso-position-vertical-relative'] = VREL_VB[anc.vr] ?? 'text';
    const zi = Math.abs(parseInt(st['z-index'] ?? '0', 10)) || 251659264;
    st['z-index'] = String(anc.behind ? -zi : zi);
    const W10 = 'urn:schemas-microsoft-com:office:word';
    let wr = Array.from(el.children).find((k) => k.localName === 'wrap') ?? null;
    const ty = anc.wrap === 'topBottom' ? 'topAndBottom' : anc.wrap;
    if (ty === 'none') { if (wr) wr.setAttribute('type', 'none'); }
    else { if (!wr) { wr = doc.createElementNS(W10, 'w10:wrap'); el.appendChild(wr); } wr.setAttribute('type', ty); }
  } else {
    for (const k of Object.keys(st)) if (k === 'position' || k.startsWith('margin-') || k.startsWith('mso-position') || k === 'z-index' || k === 'left' || k === 'top') delete st[k];
    if (el.localName !== 'line') { st.width = PT(ws.w); st.height = PT(ws.h); }
  }
  if (ws.rot) st.rotation = String(ws.rot); else delete st.rotation;
  const fl = [ws.fh ? 'x' : '', ws.fv ? 'y' : ''].filter(Boolean).join(' ');
  if (fl && el.localName !== 'line') st.flip = fl; else delete st.flip;
  el.setAttribute('style', styleStr(st));
  if (styleChanged) {
    if (!isLineGeom(ws)) { if (ws.fill?.kind === 'solid') { el.setAttribute('fillcolor', '#' + COL(ws.fill.c).hex); el.setAttribute('filled', 't'); } else if (!ws.fill || ws.fill.kind === 'none') el.setAttribute('filled', 'f'); }
    if (ws.ln) { el.setAttribute('strokecolor', '#' + COL(ws.ln.c).hex); el.setAttribute('strokeweight', PT(ws.ln.w)); el.setAttribute('stroked', 't'); } else el.setAttribute('stroked', 'f');
  }
  if (txs.some((x) => x !== null)) setTxbx(doc, Array.from(el.getElementsByTagNameNS(W_NS, 'txbxContent')), txs);
  return ser(pict);
}
