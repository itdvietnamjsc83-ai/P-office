/* Mở bản trình bày PowerPoint 97–2003 (.ppt, nhị phân trong tệp ghép CFB): dựng thành gói PPTX tương đương
   (trang chiếu, hình, chữ nhiều định dạng, ảnh, nền, kích thước trang) rồi đọc bằng bộ đọc PPTX sẵn có.
   Khi lưu, tệp được ghi thành .pptx (S43, góp ý 18/12/2026). Tham chiếu định dạng: [MS-PPT], [MS-ODRAW]. */
import JSZip from 'jszip';
import { readCfb } from '../ooxml/cfb';

type Rec = { ver: number; inst: number; type: number; len: number; off: number; end: number };
const EMU = 914400 / 576; // 1 đơn vị chủ (master unit) = 1/576 inch

const recAt = (b: Uint8Array, v: DataView, o: number): Rec | null => {
  if (o + 8 > b.length) return null;
  const vi = v.getUint16(o, true), type = v.getUint16(o + 2, true), len = v.getUint32(o + 4, true);
  return { ver: vi & 0xf, inst: vi >> 4, type, len, off: o + 8, end: Math.min(b.length, o + 8 + len) };
};
const kidsOf = (b: Uint8Array, v: DataView, r: Rec): Rec[] => {
  const out: Rec[] = []; let o = r.off;
  while (o + 8 <= r.end) { const k = recAt(b, v, o); if (!k) break; out.push(k); o = k.end; if (k.len === 0 && k.end === o && o === k.off) { /* bản ghi rỗng */ } }
  return out;
};
const esc = (s: string) => s.replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]!).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, '');
const hex = (r: number, g: number, bl: number) => [r, g, bl].map((x) => x.toString(16).padStart(2, '0')).join('').toUpperCase();

/* ---------- thuộc tính chữ ---------- */
type CF = { b?: boolean; i?: boolean; u?: boolean; font?: number; size?: number; color?: number[]; pos?: number };
type PF = { bullet?: boolean; buChar?: string; buFont?: number; buSize?: number; buColor?: number[]; align?: number; line?: number; before?: number; after?: number; left?: number; indent?: number };

function readPF(v: DataView, o: number): { pf: PF; o: number } {
  const m = v.getUint32(o, true); o += 4; const pf: PF = {};
  if (m & 0xf) { const f = v.getUint16(o, true); o += 2; if (m & 1) pf.bullet = !!(f & 1); }
  if (m & 0x80) { pf.buChar = String.fromCharCode(v.getUint16(o, true)); o += 2; }
  if (m & 0x10) { pf.buFont = v.getUint16(o, true); o += 2; }
  if (m & 0x40) { pf.buSize = v.getInt16(o, true); o += 2; }
  if (m & 0x20) { pf.buColor = [v.getUint8(o), v.getUint8(o + 1), v.getUint8(o + 2), v.getUint8(o + 3)]; o += 4; }
  if (m & 0x800) { pf.align = v.getUint16(o, true); o += 2; }
  if (m & 0x1000) { pf.line = v.getInt16(o, true); o += 2; }
  if (m & 0x2000) { pf.before = v.getInt16(o, true); o += 2; }
  if (m & 0x4000) { pf.after = v.getInt16(o, true); o += 2; }
  if (m & 0x100) { pf.left = v.getInt16(o, true); o += 2; }
  if (m & 0x400) { pf.indent = v.getInt16(o, true); o += 2; }
  if (m & 0x8000) o += 2;
  if (m & 0x100000) { const n = v.getUint16(o, true); o += 2 + n * 4; }
  if (m & 0x10000) o += 2;
  if (m & 0xe0000) o += 2;
  if (m & 0x200000) o += 2;
  return { pf, o };
}
function readCF(v: DataView, o: number): { cf: CF; o: number } {
  const m = v.getUint32(o, true); o += 4; const cf: CF = {};
  if (m & (0x1 | 0x2 | 0x4 | 0x10 | 0x20 | 0x80 | 0x200 | 0x3c00)) { const s = v.getUint16(o, true); o += 2; if (m & 1) cf.b = !!(s & 1); if (m & 2) cf.i = !!(s & 2); if (m & 4) cf.u = !!(s & 4); }
  if (m & 0x10000) { cf.font = v.getUint16(o, true); o += 2; }
  if (m & 0x200000) o += 2;
  if (m & 0x400000) o += 2;
  if (m & 0x800000) o += 2;
  if (m & 0x20000) { cf.size = v.getUint16(o, true); o += 2; }
  if (m & 0x40000) { cf.color = [v.getUint8(o), v.getUint8(o + 1), v.getUint8(o + 2), v.getUint8(o + 3)]; o += 4; }
  if (m & 0x80000) { cf.pos = v.getInt16(o, true); o += 2; }
  if (m & 0x100000) o += 4;
  if (m & 0x1000000) o += 2;
  if (m & 0x2000000) o += 2;
  if (m & 0x4000000) o += 4;
  return { cf, o };
}
type Txt = { type: number; text: string; pruns: { n: number; lvl: number; pf: PF }[]; cruns: { n: number; cf: CF }[] };
type MasterStyle = Map<number, { pf: PF; cf: CF }[]>;

/* ---------- hình ---------- */
type Opt = Map<number, { v: number; cx?: Uint8Array }>;
type Shape = {
  type: number; flags: number; anchor?: [number, number, number, number]; child?: [number, number, number, number];
  grp?: [number, number, number, number]; opt: Opt; ph?: number; txt?: Txt; kids?: Shape[]; group?: boolean;
};

export async function pptToPptx(buf: ArrayBuffer | Uint8Array): Promise<{ pptx: ArrayBuffer; notes: string[] }> {
  const cfb = readCfb(buf);
  const doc = cfb.read('PowerPoint Document');
  const cu = cfb.read('Current User');
  if (!doc || !cu) throw new Error('Không phải bản trình bày PowerPoint 97–2003');
  const pics = cfb.read('Pictures');
  const v = new DataView(doc.buffer, doc.byteOffset, doc.byteLength);
  const cv = new DataView(cu.buffer, cu.byteOffset, cu.byteLength);
  const notes = new Set<string>();
  // CurrentUserAtom → UserEditAtom mới nhất → thư mục lưu trữ (persist directory)
  const offEdit = cv.getUint32(8 + 8, true);
  const persist = new Map<number, number>();
  let docRef = 0, e = offEdit, guard = 0;
  while (e > 0 && e < doc.length && guard++ < 1000) {
    const r = recAt(doc, v, e); if (!r || r.type !== 0x0ff5) break;
    const last = v.getUint32(r.off + 8, true), pd = v.getUint32(r.off + 12, true);
    if (!docRef) docRef = v.getUint32(r.off + 16, true);
    const pr = recAt(doc, v, pd);
    if (pr && pr.type === 0x1772) {
      let o = pr.off;
      while (o + 4 <= pr.end) { const h = v.getUint32(o, true); o += 4; const id0 = h & 0xfffff, n = h >>> 20; for (let k = 0; k < n && o + 4 <= pr.end; k++, o += 4) if (!persist.has(id0 + k)) persist.set(id0 + k, v.getUint32(o, true)); }
    }
    if (last === 0 || last === e) break;
    e = last;
  }
  const at = (id: number) => { const o = persist.get(id); return o === undefined ? null : recAt(doc, v, o); };
  const docRec = at(docRef);
  if (!docRec || docRec.type !== 0x03e8) throw new Error('Không đọc được cấu trúc bản trình bày (có thể tệp được đặt mật khẩu)');
  const dk = kidsOf(doc, v, docRec);
  const da = dk.find((r) => r.type === 0x03e9);
  const sw = da ? v.getInt32(da.off, true) : 5760, sh = da ? v.getInt32(da.off + 4, true) : 4320;
  // phông chữ
  const fonts: string[] = [];
  const env = dk.find((r) => r.type === 0x03f2);
  let envStyle: MasterStyle | undefined;
  if (env) for (const k of kidsOf(doc, v, env)) {
    if (k.type === 0x07d5) for (const f of kidsOf(doc, v, k)) if (f.type === 0x0fb7) { let s = ''; for (let i = 0; i < 32; i++) { const c = v.getUint16(f.off + i * 2, true); if (!c) break; s += String.fromCharCode(c); } fonts[f.inst] = s; }
    if (k.type === 0x0fa3) { envStyle ??= new Map(); readMasterStyle(k, envStyle); }
  }
  function readMasterStyle(r: Rec, into: MasterStyle) {
    try {
      const n = v.getUint16(r.off, true); let o = r.off + 2; const lv: { pf: PF; cf: CF }[] = [];
      for (let i = 0; i < n && i < 5; i++) { if (r.inst >= 5) o += 2; const p = readPF(v, o); const c = readCF(v, p.o); o = c.o; lv.push({ pf: p.pf, cf: c.cf }); }
      into.set(r.inst, lv);
    } catch { /* bỏ qua kiểu hỏng */ }
  }
  // kho ảnh (BStore) → ảnh trong luồng Pictures
  const blips: ({ data: Uint8Array; ext: string } | null)[] = [];
  const dgg = dk.find((r) => r.type === 0x040b);
  const zip = new JSZip();
  const pending: Promise<void>[] = [];
  if (dgg) {
    const dc = kidsOf(doc, v, dgg).find((r) => r.type === 0xf000);
    const bs = dc ? kidsOf(doc, v, dc).find((r) => r.type === 0xf001) : undefined;
    if (bs) for (const f of kidsOf(doc, v, bs)) {
      if (f.type !== 0xf007) { blips.push(null); continue; }
      const fo = v.getUint32(f.off + 28, true), size = v.getUint32(f.off + 20, true);
      let blip: Uint8Array | undefined, bv: DataView | undefined, bo = 0;
      if (f.len > 36) { blip = doc; bv = v; bo = f.off + 36; }
      else if (pics && fo < pics.length) { blip = pics; bv = new DataView(pics.buffer, pics.byteOffset, pics.byteLength); bo = fo; }
      void size;
      if (!blip || !bv) { blips.push(null); continue; }
      const br = recAt(blip, bv, bo);
      if (!br) { blips.push(null); continue; }
      const slot = blips.length; blips.push(null);
      pending.push(decodeBlip(blip, br).then((x) => { blips[slot] = x; }).catch(() => { blips[slot] = null; }));
    }
  }
  await Promise.all(pending);
  // danh sách trang chiếu + chữ của các chỗ giữ chỗ (SlideListWithText)
  type SlideRef = { persist: number; id: number; texts: Txt[] };
  const lists: Record<number, SlideRef[]> = {};
  for (const l of dk.filter((r) => r.type === 0x0ff0)) {
    const arr: SlideRef[] = []; let cur: SlideRef | null = null; let t: Txt | null = null;
    for (const k of kidsOf(doc, v, l)) {
      if (k.type === 0x03f3) { cur = { persist: v.getUint32(k.off, true), id: v.getUint32(k.off + 12, true), texts: [] }; arr.push(cur); t = null; continue; }
      if (!cur) continue;
      const x = readTextRec(k, t); if (x === 'new') { t = { type: v.getUint32(k.off, true), text: '', pruns: [], cruns: [] }; cur.texts.push(t); }
    }
    lists[l.inst] = arr;
  }
  function readTextRec(k: Rec, t: Txt | null): 'new' | void {
    if (k.type === 0x0f9f) return 'new';
    if (!t) return;
    if (k.type === 0x0fa0) { let s = ''; for (let o = k.off; o + 1 < k.end; o += 2) s += String.fromCharCode(v.getUint16(o, true)); t.text = s; }
    else if (k.type === 0x0fa8) { let s = ''; for (let o = k.off; o < k.end; o++) s += String.fromCharCode(doc![o]); t.text = s; }
    else if (k.type === 0x0fa1) {
      try {
        const total = t.text.length + 1; let o = k.off, n = 0;
        while (n < total && o + 6 <= k.end) { const c = v.getUint32(o, true), lvl = v.getUint16(o + 4, true); const r = readPF(v, o + 6); o = r.o; t.pruns.push({ n: c, lvl, pf: r.pf }); n += c; if (!c) break; }
        n = 0;
        while (n < total && o + 4 <= k.end) { const c = v.getUint32(o, true); const r = readCF(v, o + 4); o = r.o; t.cruns.push({ n: c, cf: r.cf }); n += c; if (!c) break; }
      } catch { /* bỏ qua định dạng hỏng */ }
    }
  }
  // ---------- đọc hình trong PPDrawing ----------
  const readSp = (r: Rec): Shape => {
    const s: Shape = { type: 0, flags: 0, opt: new Map() };
    let tbox: Txt | null = null;
    for (const k of kidsOf(doc, v, r)) {
      if (k.type === 0xf00a) { s.type = k.inst; s.flags = v.getUint32(k.off + 4, true); }
      else if (k.type === 0xf009) s.grp = [v.getInt32(k.off, true), v.getInt32(k.off + 4, true), v.getInt32(k.off + 8, true), v.getInt32(k.off + 12, true)];
      else if (k.type === 0xf00b || k.type === 0xf122) readOpt(k, s.opt);
      else if (k.type === 0xf010) s.anchor = k.len >= 16 ? [v.getInt32(k.off, true), v.getInt32(k.off + 4, true), v.getInt32(k.off + 8, true), v.getInt32(k.off + 12, true)] : [v.getInt16(k.off, true), v.getInt16(k.off + 2, true), v.getInt16(k.off + 4, true), v.getInt16(k.off + 6, true)];
      else if (k.type === 0xf00f) s.child = [v.getInt32(k.off, true), v.getInt32(k.off + 4, true), v.getInt32(k.off + 8, true), v.getInt32(k.off + 12, true)];
      else if (k.type === 0xf011) { for (const c of kidsOf(doc, v, k)) if (c.type === 0x0bc3) s.ph = doc[c.off + 4]; }
      else if (k.type === 0xf00d) {
        for (const c of kidsOf(doc, v, k)) {
          if (c.type === 0x0f9e) { s.txt = { type: -1, text: '', pruns: [], cruns: [], ...{ ref: v.getUint32(c.off, true) } } as Txt; continue; }
          const x = readTextRec(c, tbox); if (x === 'new') { tbox = { type: v.getUint32(c.off, true), text: '', pruns: [], cruns: [] }; s.txt = tbox; }
        }
      }
    }
    return s;
  };
  const readGroup = (r: Rec): Shape => {
    const ks = kidsOf(doc, v, r);
    const g = ks[0] && ks[0].type === 0xf004 ? readSp(ks[0]) : { type: 0, flags: 0, opt: new Map() } as Shape;
    g.group = true; g.kids = [];
    for (const k of ks.slice(1)) { if (k.type === 0xf004) g.kids.push(readSp(k)); else if (k.type === 0xf003) g.kids.push(readGroup(k)); }
    return g;
  };
  function readOpt(k: Rec, m: Opt) {
    const n = k.inst; let o = k.off, cx = k.off + n * 6;
    for (let i = 0; i < n && o + 6 <= k.end; i++, o += 6) {
      const id = v.getUint16(o, true), val = v.getUint32(o + 2, true);
      const pid = id & 0x3fff;
      if (id & 0x8000) { const data = doc!.subarray(cx, Math.min(k.end, cx + val)); cx += val; m.set(pid, { v: val, cx: data }); }
      else m.set(pid, { v: val });
    }
  }
  const drawingOf = (rec: Rec) => {
    const pd = kidsOf(doc, v, rec).find((r) => r.type === 0x040c);
    const dg = pd ? kidsOf(doc, v, pd).find((r) => r.type === 0xf002) : undefined;
    if (!dg) return { shapes: [] as Shape[], bg: undefined as Shape | undefined };
    let shapes: Shape[] = [], bg: Shape | undefined;
    for (const k of kidsOf(doc, v, dg)) {
      if (k.type === 0xf003) { const g = readGroup(k); shapes = g.kids ?? []; }
      else if (k.type === 0xf004) { const s = readSp(k); if (s.flags & 0x400) bg = s; }
    }
    return { shapes, bg };
  };
  const schemeOf = (rec: Rec): string[] | undefined => {
    const s = kidsOf(doc, v, rec).find((r) => r.type === 0x07f0);
    if (!s) return undefined;
    const out: string[] = []; for (let i = 0; i < 8; i++) out.push(hex(doc[s.off + i * 4], doc[s.off + i * 4 + 1], doc[s.off + i * 4 + 2]));
    return out;
  };
  // ---------- master ----------
  type MasterInfo = { scheme: string[]; style: MasterStyle; deco: Shape[]; bg?: Shape };
  const masters = new Map<number, MasterInfo>();
  for (const m of lists[1] ?? []) {
    const r = at(m.persist); if (!r) continue;
    const style: MasterStyle = new Map(envStyle ?? []);
    for (const k of kidsOf(doc, v, r)) if (k.type === 0x0fa3) readMasterStyle(k, style);
    const d = drawingOf(r);
    masters.set(m.id, { scheme: schemeOf(r) ?? ['FFFFFF', '000000', '808080', '000000', 'BBE0E3', '333399', '009999', '99CC00'], style, deco: d.shapes.filter((s) => s.ph === undefined || s.ph === 0), bg: d.bg });
  }
  const firstMaster = masters.values().next().value as MasterInfo | undefined;

  // ---------- chuyển một hình sang DrawingML ----------
  let ctx = { scheme: firstMaster?.scheme ?? [], style: firstMaster?.style ?? new Map() as MasterStyle, texts: [] as Txt[], rels: [] as string[], id: 2 };
  const color = (c: number, fallback?: string): string | undefined => {
    const fl = (c >>> 24) & 0xff, r = c & 0xff, g = (c >> 8) & 0xff, b2 = (c >> 16) & 0xff;
    if (fl & 0x08) return ctx.scheme[r] ?? fallback;
    if (fl & 0x10) return fallback;
    return hex(r, g, b2);
  };
  const tcolor = (c?: number[]): string | undefined => { if (!c) return undefined; if (c[3] !== 0xfe && c[3] < 8) return ctx.scheme[c[3]]; return hex(c[0], c[1], c[2]); };
  const ov = (s: Shape, id: number) => s.opt.get(id)?.v;
  const boolOpt = (s: Shape, id: number, bit: number, def: boolean) => { const x = ov(s, id); if (x === undefined) return def; const use = (x >>> 16) & bit, val = x & bit; return use ? !!val : def; };
  const fillXml = (s: Shape): string => {
    if (!boolOpt(s, 0x01bf, 0x10, s.type !== 202 && s.type !== 75 && s.type !== 20 && s.type !== 0 || s.opt.has(0x0181))) return '<a:noFill/>';
    const ft = ov(s, 0x0180) ?? 0;
    const c1 = color(ov(s, 0x0181) ?? 0xffffff, 'FFFFFF') ?? 'FFFFFF';
    const op = ov(s, 0x0182); const alpha = op !== undefined && op < 65536 ? `<a:alpha val="${Math.round((op / 65536) * 100000)}"/>` : '';
    if (ft === 3 || ft === 2) {
      const pib = ov(s, 0x0186); const bl = pib ? blips[pib - 1] : null;
      if (bl) { const rid = addMedia(bl); return `<a:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></a:blipFill>`; }
    }
    if (ft >= 4 && ft <= 8) {
      const c2 = color(ov(s, 0x0183) ?? 0xffffff, 'FFFFFF') ?? 'FFFFFF';
      const ang = ((ov(s, 0x018b) ?? 0) >> 16);
      return `<a:gradFill rotWithShape="1"><a:gsLst><a:gs pos="0"><a:srgbClr val="${c1}"/></a:gs><a:gs pos="100000"><a:srgbClr val="${c2}"/></a:gs></a:gsLst><a:lin ang="${(((ang + 90) % 360 + 360) % 360) * 60000}" scaled="0"/></a:gradFill>`;
    }
    return `<a:solidFill><a:srgbClr val="${c1}">${alpha}</a:srgbClr></a:solidFill>`;
  };
  const lineXml = (s: Shape): string => {
    const def = !(s.type === 202 || s.type === 75 || (s.ph !== undefined && s.ph > 0));
    if (!boolOpt(s, 0x01ff, 0x8, def || s.opt.has(0x01c0))) return '<a:ln><a:noFill/></a:ln>';
    const w = ov(s, 0x01cb) ?? 9525;
    const c = color(ov(s, 0x01c0) ?? 0, '000000') ?? '000000';
    const dash = ['solid', 'sysDash', 'sysDot', 'sysDashDot', 'sysDashDotDot', 'dot', 'dash', 'lgDash', 'dashDot', 'lgDashDot', 'lgDashDotDot'][ov(s, 0x01ce) ?? 0] ?? 'solid';
    const arrow = (x?: number) => (x ? ['none', 'triangle', 'stealth', 'diamond', 'oval', 'arrow'][x] ?? 'triangle' : '');
    const he = arrow(ov(s, 0x01d0)), te = arrow(ov(s, 0x01d1));
    return `<a:ln w="${w}"><a:solidFill><a:srgbClr val="${c}"/></a:solidFill>${dash !== 'solid' ? `<a:prstDash val="${dash}"/>` : ''}${he ? `<a:headEnd type="${he}"/>` : ''}${te ? `<a:tailEnd type="${te}"/>` : ''}</a:ln>`;
  };
  const PRST: Record<number, string> = { 1: 'rect', 2: 'roundRect', 3: 'ellipse', 4: 'diamond', 5: 'triangle', 6: 'rtTriangle', 7: 'parallelogram', 8: 'trapezoid', 9: 'hexagon', 10: 'octagon', 11: 'plus', 12: 'star5', 13: 'rightArrow', 15: 'homePlate', 16: 'cube', 20: 'line', 21: 'plaque', 22: 'can', 23: 'donut', 32: 'straightConnector1', 33: 'bentConnector2', 34: 'bentConnector3', 35: 'bentConnector4', 37: 'curvedConnector2', 38: 'curvedConnector3', 55: 'chevron', 56: 'pentagon', 58: 'star8', 59: 'star16', 60: 'star32', 61: 'wedgeRectCallout', 62: 'wedgeRoundRectCallout', 63: 'wedgeEllipseCallout', 64: 'wave', 65: 'foldedCorner', 66: 'leftArrow', 67: 'downArrow', 68: 'upArrow', 69: 'leftRightArrow', 70: 'upDownArrow', 73: 'lightningBolt', 74: 'heart', 76: 'quadArrow', 84: 'bevel', 85: 'leftBracket', 86: 'rightBracket', 87: 'leftBrace', 88: 'rightBrace', 92: 'star24', 96: 'smileyFace', 109: 'flowChartProcess', 110: 'flowChartDecision', 111: 'flowChartInputOutput', 112: 'flowChartPredefinedProcess', 113: 'flowChartInternalStorage', 114: 'flowChartDocument', 115: 'flowChartMultidocument', 116: 'flowChartTerminator', 117: 'flowChartPreparation', 118: 'flowChartManualInput', 119: 'flowChartManualOperation', 120: 'flowChartConnector', 121: 'flowChartPunchedCard', 122: 'flowChartPunchedTape', 123: 'flowChartSummingJunction', 124: 'flowChartOr', 125: 'flowChartCollate', 126: 'flowChartSort', 127: 'flowChartExtract', 128: 'flowChartMerge', 130: 'flowChartOnlineStorage', 131: 'flowChartMagneticTape', 132: 'flowChartMagneticDisk', 133: 'flowChartMagneticDrum', 134: 'flowChartDisplay', 135: 'flowChartDelay', 176: 'flowChartAlternateProcess', 177: 'flowChartOffpageConnector', 183: 'sun', 184: 'moon', 187: 'star4', 189: 'actionButtonBlank', 202: 'rect' };
  const custGeom = (s: Shape): string | null => {
    const vt = s.opt.get(0x0145)?.cx; if (!vt || vt.length < 6) return null;
    const dv = new DataView(vt.buffer, vt.byteOffset, vt.byteLength);
    const n = dv.getUint16(0, true), cb = dv.getUint16(4, true); const sz = cb === 0xfff0 ? 4 : cb;
    const pts: [number, number][] = [];
    for (let i = 0; i < n && 6 + (i + 1) * sz <= vt.length; i++) { const o = 6 + i * sz; pts.push(sz === 8 ? [dv.getInt32(o, true), dv.getInt32(o + 4, true)] : [dv.getInt16(o, true), dv.getInt16(o + 2, true)]); }
    if (!pts.length) return null;
    const gl = ov(s, 0x0140) ?? 0, gt = ov(s, 0x0141) ?? 0, gr = ov(s, 0x0142) ?? 21600, gb = ov(s, 0x0143) ?? 21600;
    const W = Math.max(1, gr - gl), H = Math.max(1, gb - gt);
    // đỉnh tham chiếu công thức (bảng guide) – không tính được → để hình chữ nhật
    if (pts.some(([px, py]) => (sz !== 8 && ((px >= -32768 && px < -32512) || (py >= -32768 && py < -32512))) || px < gl - 4 * W || px > gr + 4 * W || py < gt - 4 * H || py > gb + 4 * H)) return null;
    const pt = (p: [number, number]) => `<a:pt x="${p[0] - gl}" y="${p[1] - gt}"/>`;
    const sg = s.opt.get(0x0146)?.cx;
    let path = '', k = 0;
    if (sg && sg.length >= 6) {
      const sv = new DataView(sg.buffer, sg.byteOffset, sg.byteLength); const ns = sv.getUint16(0, true);
      for (let i = 0; i < ns && 6 + i * 2 + 2 <= sg.length; i++) {
        const w = sv.getUint16(6 + i * 2, true); const t = (w >> 13) & 7; let c = w & 0x1fff;
        if (t === 0) { if (!c) c = 1; for (let j = 0; j < c && k < pts.length; j++) path += `<a:lnTo>${pt(pts[k++])}</a:lnTo>`; }
        else if (t === 1) { if (!c) c = 1; for (let j = 0; j < c && k + 2 < pts.length; j++) { path += `<a:cubicBezTo>${pt(pts[k])}${pt(pts[k + 1])}${pt(pts[k + 2])}</a:cubicBezTo>`; k += 3; } }
        else if (t === 2) { if (k < pts.length) path += `<a:moveTo>${pt(pts[k++])}</a:moveTo>`; }
        else if (t === 3) path += '<a:close/>';
        else if (t === 4) { /* hết một đường */ }
      }
    } else { path = `<a:moveTo>${pt(pts[0])}</a:moveTo>` + pts.slice(1).map((p) => `<a:lnTo>${pt(p)}</a:lnTo>`).join(''); }
    if (!path.startsWith('<a:moveTo>')) path = `<a:moveTo>${pt(pts[0])}</a:moveTo>` + path;
    return `<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/><a:pathLst><a:path w="${W}" h="${H}">${path}</a:path></a:pathLst></a:custGeom>`;
  };
  let mediaN = 0;
  const mediaRid = new Map<object, string>();
  function addMedia(bl: { data: Uint8Array; ext: string }): string {
    const got = mediaRid.get(bl); if (got) return got;
    const name = `media/ppt${++mediaN}.${bl.ext}`;
    zip.file('ppt/' + name, bl.data);
    const rid = `rId${ctx.rels.length + 2}`;
    ctx.rels.push(`<Relationship Id="${rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../${name}"/>`);
    mediaRid.set(bl, rid);
    return rid;
  }
  // chữ: kiểu chủ (master) theo loại chữ và cấp
  const TBASE: Record<number, number> = { 5: 1, 6: 0, 7: 1, 8: 1 };
  const lvStyle = (type: number, lvl: number) => {
    const own = ctx.style.get(type)?.[lvl] ?? ctx.style.get(type)?.[0];
    const base = TBASE[type] !== undefined ? ctx.style.get(TBASE[type])?.[lvl] ?? ctx.style.get(TBASE[type])?.[0] : undefined;
    const other = ctx.style.get(4)?.[lvl] ?? ctx.style.get(4)?.[0];
    const pf: PF = { ...(other?.pf ?? {}), ...(base?.pf ?? {}), ...(own?.pf ?? {}) };
    const cf: CF = { ...(other?.cf ?? {}), ...(base?.cf ?? {}), ...(own?.cf ?? {}) };
    return { pf, cf };
  };
  const txBody = (s: Shape, t: Txt, isTitle: boolean): string => {
    const type = t.type >= 0 ? t.type : isTitle ? 0 : 1;
    const ins = (id: number, d: number) => ov(s, id) ?? d;
    const anchor = ['t', 'ctr', 'b', 't', 'ctr', 'b', 't', 'ctr', 'b', 't'][ov(s, 0x0087) ?? (isTitle ? 1 : 0)] ?? 't';
    const wrap = (ov(s, 0x0085) ?? 0) === 2 ? 'none' : 'square';
    let paras = '';
    const text = t.text.replace(/\r$/, '');
    const parts = text.split('\r');
    let pos = 0, pi = 0, pAcc = 0, ci = 0, cAcc = 0;
    const pAt = (p: number) => { while (pi < t.pruns.length && pAcc + t.pruns[pi].n <= p) { pAcc += t.pruns[pi].n; pi++; } return t.pruns[Math.min(pi, t.pruns.length - 1)]; };
    const cAt = (p: number) => { while (ci < t.cruns.length && cAcc + t.cruns[ci].n <= p) { cAcc += t.cruns[ci].n; ci++; } return t.cruns[Math.min(ci, t.cruns.length - 1)]; };
    for (const line of parts) {
      const pr = pAt(pos);
      const lvl = Math.min(4, pr?.lvl ?? 0);
      const ms = lvStyle(type, lvl);
      const pf: PF = { ...ms.pf, ...(pr?.pf ?? {}) };
      const algn = ['l', 'ctr', 'r', 'just', 'dist', 'thaiDist', 'just'][pf.align ?? 0] ?? 'l';
      const spc = (x: number | undefined, tag: string) => x === undefined ? '' : x >= 0 ? `<a:${tag}><a:spcPct val="${x * 1000}"/></a:${tag}>` : `<a:${tag}><a:spcPts val="${Math.round((-x / 8) * 100)}"/></a:${tag}>`;
      const marL = pf.left !== undefined ? Math.round(pf.left * EMU) : 0, ind = pf.indent !== undefined ? Math.round(pf.indent * EMU) - marL : 0;
      let bu = '<a:buNone/>';
      if (pf.bullet && line.length) {
        const ch = pf.buChar && pf.buChar !== '\0' ? pf.buChar : '•';
        const bf = pf.buFont !== undefined ? fonts[pf.buFont] : undefined;
        const bc = tcolor(pf.buColor);
        bu = `${bc ? `<a:buClr><a:srgbClr val="${bc}"/></a:buClr>` : ''}${pf.buSize && pf.buSize > 0 ? `<a:buSzPct val="${pf.buSize * 1000}"/>` : ''}${bf ? `<a:buFont typeface="${esc(bf)}"/>` : ''}<a:buChar char="${esc(ch)}"/>`;
      }
      let runs = '';
      let i = 0;
      const rpr = (cf: CF, tag = 'a:rPr') => {
        const sz = cf.size ? ` sz="${cf.size * 100}"` : '';
        const col = tcolor(cf.color) ?? (isTitle ? ctx.scheme[3] : ctx.scheme[1]);
        const fnt = cf.font !== undefined ? fonts[cf.font] : undefined;
        return `<${tag} lang="vi-VN"${sz}${cf.b ? ' b="1"' : ' b="0"'}${cf.i ? ' i="1"' : ''}${cf.u ? ' u="sng"' : ''}${cf.pos ? ` baseline="${cf.pos * 1000}"` : ''} dirty="0">${col ? `<a:solidFill><a:srgbClr val="${col}"/></a:solidFill>` : ''}${fnt ? `<a:latin typeface="${esc(fnt)}"/><a:cs typeface="${esc(fnt)}"/>` : ''}</${tag}>`;
      };
      while (i < line.length) {
        const cr = cAt(pos + i);
        const start = cAcc, n = cr ? cr.n : line.length;
        const j = Math.min(line.length, Math.max(i + 1, start + n - pos));
        const cf: CF = { ...ms.cf, ...(cr?.cf ?? {}) };
        const seg = line.slice(i, j);
        const bits = seg.split('\v');
        bits.forEach((x, k) => { if (k) runs += '<a:br>' + rpr(cf) + '</a:br>'; if (x) runs += `<a:r>${rpr(cf)}<a:t>${esc(x.replace(/\u2029/g, ''))}</a:t></a:r>`; });
        i = j;
      }
      const endCf: CF = { ...ms.cf, ...(cAt(pos + line.length)?.cf ?? {}) };
      paras += `<a:p><a:pPr${lvl ? ` lvl="${lvl}"` : ''} marL="${marL}" indent="${ind}" algn="${algn}">${spc(pf.line, 'lnSpc')}${spc(pf.before, 'spcBef')}${spc(pf.after, 'spcAft')}${bu}</a:pPr>${runs}${rpr(endCf, 'a:endParaRPr')}</a:p>`;
      pos += line.length + 1;
    }
    return `<p:txBody><a:bodyPr wrap="${wrap}" lIns="${ins(0x0081, 91440)}" tIns="${ins(0x0082, 45720)}" rIns="${ins(0x0083, 91440)}" bIns="${ins(0x0084, 45720)}" anchor="${anchor}" rtlCol="0"><a:noAutofit/></a:bodyPr><a:lstStyle/>${paras || '<a:p><a:endParaRPr lang="vi-VN"/></a:p>'}</p:txBody>`;
  };
  const PH: Record<number, string> = { 0x0d: 'title', 0x0e: 'body', 0x0f: 'ctrTitle', 0x10: 'subTitle', 0x11: 'title', 0x12: 'body', 0x13: 'obj', 0x14: 'chart', 0x15: 'tbl', 0x16: 'clipArt', 0x17: 'dgm', 0x18: 'media', 0x19: 'obj', 0x1a: 'pic', 0x07: 'dt', 0x08: 'sldNum', 0x09: 'ftr' };
  const spXml = (s: Shape, box: [number, number, number, number]): string => {
    const [x, y, w, h] = box.map((q) => Math.round(q));
    const id = ctx.id++;
    const rot = ov(s, 0x0004); const rotA = rot ? ` rot="${Math.round(((rot | 0) / 65536) * 60000)}"` : '';
    const flip = `${s.flags & 0x40 ? ' flipH="1"' : ''}${s.flags & 0x80 ? ' flipV="1"' : ''}`;
    const xfrm = `<a:xfrm${rotA}${flip}><a:off x="${x}" y="${y}"/><a:ext cx="${Math.max(0, w)}" cy="${Math.max(0, h)}"/></a:xfrm>`;
    if (s.group && s.kids) {
      const g = s.grp ?? [0, 0, 1, 1];
      const gw = g[2] - g[0] || 1, gh = g[3] - g[1] || 1;
      const inner = s.kids.map((k) => { const c = k.child ?? k.grp ?? [g[0], g[1], g[2], g[3]]; return spXml(k, [x + ((c[0] - g[0]) * w) / gw, y + ((c[1] - g[1]) * h) / gh, ((c[2] - c[0]) * w) / gw, ((c[3] - c[1]) * h) / gh]); }).join('');
      return `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${id}" name="Nhóm ${id}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${w}" cy="${h}"/><a:chOff x="${x}" y="${y}"/><a:chExt cx="${w}" cy="${h}"/></a:xfrm></p:grpSpPr>${inner}</p:grpSp>`;
    }
    const pib = ov(s, 0x0104);
    if (pib && (s.type === 75 || !s.txt)) {
      const bl = blips[pib - 1];
      if (!bl) { notes.add('ảnh dạng chưa hiển thị được'); return ''; }
      const rid = addMedia(bl);
      const cr = (pid: number) => { const q = ov(s, pid); return q ? Math.round(((q | 0) / 65536) * 100000) : 0; };
      const ct = cr(0x0100), cb = cr(0x0101), cl = cr(0x0102), crr = cr(0x0103);
      return `<p:pic><p:nvPicPr><p:cNvPr id="${id}" name="Ảnh ${id}"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="${rid}"/>${ct || cb || cl || crr ? `<a:srcRect l="${cl}" t="${ct}" r="${crr}" b="${cb}"/>` : ''}<a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>${xfrm}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${lineXml({ ...s, type: 75 })}</p:spPr></p:pic>`;
    }
    let txt = s.txt;
    const ref = (txt as unknown as { ref?: number })?.ref;
    if (ref !== undefined) txt = ctx.texts[ref];
    const phT = s.ph !== undefined ? PH[s.ph] : undefined;
    if (s.ph !== undefined && s.ph > 0 && (!txt || !txt.text.replace(/[\r\s]/g, ''))) return ''; // chỗ giữ chỗ trống: PowerPoint chỉ hiện khi soạn
    const isTitle = phT === 'title' || phT === 'ctrTitle' || txt?.type === 0 || txt?.type === 6;
    const isLine = s.type === 20 || (s.type >= 32 && s.type <= 40);
    const geom = s.type === 0 || s.type === 0xfff ? custGeom(s) : null;
    const prst = PRST[s.type] ?? 'rect';
    const nv = `<p:nvSpPr><p:cNvPr id="${id}" name="${phT ? 'Chỗ giữ chỗ' : 'Hình'} ${id}"/><p:cNvSpPr${s.type === 202 ? ' txBox="1"' : ''}/><p:nvPr>${phT && (phT === 'title' || phT === 'ctrTitle' || phT === 'subTitle' || phT === 'body') ? `<p:ph type="${phT}"${phT === 'body' ? ' idx="1"' : ''}/>` : ''}</p:nvPr></p:nvSpPr>`;
    const adj = ov(s, 0x0147);
    const av = adj !== undefined && (s.type === 2 || s.type === 15 || s.type === 55) ? `<a:gd name="adj" fmla="val ${Math.round((adj / 21600) * (s.type === 2 ? 100000 : 100000))}"/>` : '';
    const spPr = `<p:spPr>${xfrm}${geom ?? `<a:prstGeom prst="${prst}"><a:avLst>${av}</a:avLst></a:prstGeom>`}${isLine ? '<a:noFill/>' : fillXml(s)}${lineXml(s)}</p:spPr>`;
    const body = txt && txt.text ? txBody(s, txt, isTitle) : `<p:txBody><a:bodyPr rtlCol="0" anchor="ctr"/><a:lstStyle/><a:p><a:pPr algn="ctr"/><a:endParaRPr lang="vi-VN"/></a:p></p:txBody>`;
    if (isLine && !(txt && txt.text)) return `<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="${id}" name="Đường ${id}"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr>${spPr}</p:cxnSp>`;
    return `<p:sp>${nv}${spPr}${body}</p:sp>`;
  };
  const anchorBox = (s: Shape): [number, number, number, number] | null => {
    const a = s.anchor; if (!a) return null;
    // ClientAnchor: top, left, right, bottom
    return [a[1] * EMU, a[0] * EMU, (a[2] - a[1]) * EMU, (a[3] - a[0]) * EMU];
  };
  const bgXml = (bg: Shape | undefined): string => {
    if (!bg) return '';
    const f = fillXml({ ...bg, type: 1 });
    return f === '<a:noFill/>' ? '' : `<p:bg><p:bgPr>${f}<a:effectLst/></p:bgPr></p:bg>`;
  };

  // ---------- dựng các trang chiếu ----------
  const slides = lists[0] ?? [];
  const slideXmls: { xml: string; rels: string[] }[] = [];
  for (const sl of slides) {
    const r = at(sl.persist); if (!r || r.type !== 0x03ee) continue;
    const ks = kidsOf(doc, v, r);
    const sa = ks.find((k) => k.type === 0x03ef);
    const masterId = sa ? v.getUint32(sa.off + 12, true) : 0;
    const flags = sa ? v.getUint16(sa.off + 20, true) : 7;
    const m = masters.get(masterId) ?? firstMaster;
    ctx = { scheme: (flags & 2 ? undefined : schemeOf(r)) ?? m?.scheme ?? [], style: m?.style ?? new Map(), texts: sl.texts, rels: [], id: 2 };
    const d = drawingOf(r);
    let tree = '';
    if (m && flags & 1) for (const s of m.deco) { const bx = anchorBox(s); if (bx) tree += spXml(s, bx); }
    for (const s of d.shapes) { const bx = anchorBox(s); if (bx) tree += spXml(s, bx); }
    const bg = bgXml(flags & 4 ? m?.bg : d.bg ?? m?.bg);
    slideXmls.push({ rels: ctx.rels, xml: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld>${bg}<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>${tree}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>` });
  }
  // ghi chú người thuyết trình: chỉ báo khi có chữ (trang ghi chú trống thì bỏ qua)
  const hasText = (sh: Shape[]): boolean => sh.some((x) => (x.txt && x.txt.text.replace(/[\r\s*]/g, '') && x.ph !== 0x05) || (x.kids && hasText(x.kids)));
  for (const nt of lists[2] ?? []) { const r = at(nt.persist); if (r && (nt.texts.some((t) => t.text.trim()) || hasText(drawingOf(r).shapes))) { notes.add('ghi chú người thuyết trình'); break; } }
  if (dk.some((r) => r.type === 0x0fd9)) { /* đầu/chân trang: bỏ qua */ }

  // ---------- gói PPTX ----------
  const cx = Math.round(sw * EMU), cy = Math.round(sh * EMU);
  const sc = firstMaster?.scheme ?? ['FFFFFF', '000000', '808080', '000000', 'BBE0E3', '333399', '009999', '99CC00'];
  const mainFont = fonts[0] || 'Arial';
  const NS = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
  const X = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
  const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const rels = (items: string[]) => `${X}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${items.join('')}</Relationships>`;
  const theme = `${X}<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="PowerPoint 97-2003"><a:themeElements><a:clrScheme name="Tệp gốc"><a:dk1><a:srgbClr val="${sc[1]}"/></a:dk1><a:lt1><a:srgbClr val="${sc[0]}"/></a:lt1><a:dk2><a:srgbClr val="${sc[3]}"/></a:dk2><a:lt2><a:srgbClr val="${sc[2]}"/></a:lt2><a:accent1><a:srgbClr val="${sc[4]}"/></a:accent1><a:accent2><a:srgbClr val="${sc[5]}"/></a:accent2><a:accent3><a:srgbClr val="${sc[6]}"/></a:accent3><a:accent4><a:srgbClr val="${sc[7]}"/></a:accent4><a:accent5><a:srgbClr val="4BACC6"/></a:accent5><a:accent6><a:srgbClr val="F79646"/></a:accent6><a:hlink><a:srgbClr val="${sc[6]}"/></a:hlink><a:folHlink><a:srgbClr val="${sc[7]}"/></a:folHlink></a:clrScheme><a:fontScheme name="Tệp gốc"><a:majorFont><a:latin typeface="${esc(mainFont)}"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont><a:minorFont><a:latin typeface="${esc(mainFont)}"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme><a:fmtScheme name="Office"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst><a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="25400"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="38100"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst><a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst><a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>`;
  const lvlStyles = (type: number) => [0, 1, 2, 3, 4].map((l) => { ctx.style = firstMaster?.style ?? new Map(); const s = lvStyle(type, l); return `<a:lvl${l + 1}pPr marL="${Math.round((s.pf.left ?? 0) * EMU)}" indent="${Math.round(((s.pf.indent ?? 0) - (s.pf.left ?? 0)) * EMU)}" algn="${['l', 'ctr', 'r', 'just'][s.pf.align ?? 0] ?? 'l'}">${s.pf.bullet ? `<a:buChar char="${esc(s.pf.buChar && s.pf.buChar !== '\0' ? s.pf.buChar : '•')}"/>` : '<a:buNone/>'}<a:defRPr sz="${(s.cf.size ?? (type === 0 ? 44 : 24)) * 100}"${s.cf.b ? ' b="1"' : ''}${s.cf.i ? ' i="1"' : ''}><a:solidFill><a:srgbClr val="${tcolor(s.cf.color) ?? (type === 0 ? sc[3] : sc[1])}"/></a:solidFill></a:defRPr></a:lvl${l + 1}pPr>`; }).join('');
  ctx.scheme = sc;
  const masterXml = `${X}<p:sldMaster ${NS}><p:cSld>${bgXml(firstMaster?.bg) || `<p:bg><p:bgPr><a:solidFill><a:srgbClr val="${sc[0]}"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>`}<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id="2" name="Tiêu đề"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="${Math.round(cx * 0.07)}" y="${Math.round(cy * 0.05)}"/><a:ext cx="${Math.round(cx * 0.86)}" cy="${Math.round(cy * 0.18)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/><a:p><a:endParaRPr lang="vi-VN"/></a:p></p:txBody></p:sp><p:sp><p:nvSpPr><p:cNvPr id="3" name="Nội dung"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="${Math.round(cx * 0.07)}" y="${Math.round(cy * 0.26)}"/><a:ext cx="${Math.round(cx * 0.86)}" cy="${Math.round(cy * 0.66)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="vi-VN"/></a:p></p:txBody></p:sp></p:spTree></p:cSld><p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/><p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst><p:txStyles><p:titleStyle>${lvlStyles(0)}</p:titleStyle><p:bodyStyle>${lvlStyles(1)}</p:bodyStyle><p:otherStyle>${lvlStyles(4)}</p:otherStyle></p:txStyles></p:sldMaster>`;
  const layoutXml = `${X}<p:sldLayout ${NS} type="blank" preserve="1"><p:cSld name="Trống"><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>`;
  zip.file('ppt/theme/theme1.xml', theme);
  zip.file('ppt/slideMasters/slideMaster1.xml', masterXml);
  zip.file('ppt/slideMasters/_rels/slideMaster1.xml.rels', rels([`<Relationship Id="rId1" Type="${REL}/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>`, `<Relationship Id="rId2" Type="${REL}/theme" Target="../theme/theme1.xml"/>`]));
  zip.file('ppt/slideLayouts/slideLayout1.xml', layoutXml);
  zip.file('ppt/slideLayouts/_rels/slideLayout1.xml.rels', rels([`<Relationship Id="rId1" Type="${REL}/slideMaster" Target="../slideMasters/slideMaster1.xml"/>`]));
  const presRels = [`<Relationship Id="rId1" Type="${REL}/slideMaster" Target="slideMasters/slideMaster1.xml"/>`, `<Relationship Id="rId2" Type="${REL}/theme" Target="theme/theme1.xml"/>`];
  const ids: string[] = [];
  slideXmls.forEach((s, i) => {
    zip.file(`ppt/slides/slide${i + 1}.xml`, s.xml);
    zip.file(`ppt/slides/_rels/slide${i + 1}.xml.rels`, rels([`<Relationship Id="rId1" Type="${REL}/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>`, ...s.rels]));
    presRels.push(`<Relationship Id="rId${i + 3}" Type="${REL}/slide" Target="slides/slide${i + 1}.xml"/>`);
    ids.push(`<p:sldId id="${256 + i}" r:id="rId${i + 3}"/>`);
  });
  zip.file('ppt/presentation.xml', `${X}<p:presentation ${NS} saveSubsetFonts="1"><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst><p:sldIdLst>${ids.join('')}</p:sldIdLst><p:sldSz cx="${cx}" cy="${cy}"/><p:notesSz cx="${cy}" cy="${cx}"/></p:presentation>`);
  zip.file('ppt/_rels/presentation.xml.rels', rels(presRels));
  zip.file('_rels/.rels', rels([`<Relationship Id="rId1" Type="${REL}/officeDocument" Target="ppt/presentation.xml"/>`]));
  const exts = new Set<string>(); zip.forEach((p) => { const m = /\.(\w+)$/.exec(p); if (m && p.startsWith('ppt/media/')) exts.add(m[1]); });
  const MIME: Record<string, string> = { png: 'image/png', jpeg: 'image/jpeg', jpg: 'image/jpeg', bmp: 'image/bmp', emf: 'image/x-emf', wmf: 'image/x-wmf', tiff: 'image/tiff', pict: 'image/pict' };
  zip.file('[Content_Types].xml', `${X}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${[...exts].map((e2) => `<Default Extension="${e2}" ContentType="${MIME[e2] ?? 'application/octet-stream'}"/>`).join('')}<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/><Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/><Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/><Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>${slideXmls.map((_, i) => `<Override PartName="/ppt/slides/slide${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`).join('')}</Types>`);
  if (blips.some((b) => b && (b.ext === 'emf' || b.ext === 'wmf' || b.ext === 'pict'))) notes.add('ảnh vẽ dạng WMF/EMF');
  if (persist.size && dk.some((r) => r.type === 0x2f14)) { /* mật khẩu đã kiểm ở trên */ }
  const out = await zip.generateAsync({ type: 'arraybuffer' });
  return { pptx: out, notes: [...notes] };
}

/** Một ảnh trong kho ảnh: JPEG/PNG/DIB (thêm đầu tệp BMP) giữ nguyên; WMF/EMF/PICT giải nén */
async function decodeBlip(b: Uint8Array, r: Rec): Promise<{ data: Uint8Array; ext: string } | null> {
  const two = (a: number, x: number) => (r.inst === x ? 16 : r.inst === a ? 0 : 0);
  const d = b.subarray(r.off, r.end);
  switch (r.type) {
    case 0xf01d: case 0xf02a: { const skip = 16 + two(0x46a, 0x46b) + two(0x6e2, 0x6e3) + 1; return { data: d.slice(skip), ext: 'jpeg' }; }
    case 0xf01e: { const skip = 16 + (r.inst === 0x6e1 ? 16 : 0) + 1; return { data: d.slice(skip), ext: 'png' }; }
    case 0xf029: { const skip = 16 + (r.inst === 0x6e5 ? 16 : 0) + 1; return { data: d.slice(skip), ext: 'tiff' }; }
    case 0xf01f: {
      const skip = 16 + (r.inst === 0x7a9 ? 16 : 0) + 1; const dib = d.slice(skip);
      const dv = new DataView(dib.buffer, dib.byteOffset, dib.byteLength);
      const hs = dv.getUint32(0, true), bpp = dv.getUint16(14, true), clr = dv.getUint32(32, true);
      const pal = bpp <= 8 ? (clr || 1 << bpp) * 4 : 0;
      const out = new Uint8Array(14 + dib.length); const ov = new DataView(out.buffer);
      out[0] = 0x42; out[1] = 0x4d; ov.setUint32(2, out.length, true); ov.setUint32(10, 14 + hs + pal, true); out.set(dib, 14);
      return { data: out, ext: 'bmp' };
    }
    case 0xf01a: case 0xf01b: case 0xf01c: {
      const ext = r.type === 0xf01a ? 'emf' : r.type === 0xf01b ? 'wmf' : 'pict';
      const skip = 16 + ((r.type === 0xf01a && r.inst === 0x3d5) || (r.type === 0xf01b && r.inst === 0x217) || (r.type === 0xf01c && r.inst === 0x543) ? 16 : 0);
      const hdr = new DataView(d.buffer, d.byteOffset + skip, 34);
      const comp = hdr.getUint8(32);
      let data: Uint8Array = d.slice(skip + 34);
      if (comp === 0) data = await inflate(data);
      return { data, ext };
    }
  }
  return null;
}
async function inflate(data: Uint8Array): Promise<Uint8Array> {
  const ds = new DecompressionStream('deflate');
  const s = new Response(data as BodyInit).body!.pipeThrough(ds);
  return new Uint8Array(await new Response(s).arrayBuffer());
}
