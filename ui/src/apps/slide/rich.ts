/* =====================================================================
   Chữ nhiều định dạng của PowerPoint: đọc a:txBody theo chuỗi kế thừa
   (kiểu chữ master → chỗ giữ chỗ master → bố cục → hình → đoạn → đoạn chữ),
   chuyển ra/vào chữ thường (dàn ý, tìm kiếm), đọc lại sau khi sửa trên trang,
   ghi lại a:txBody giữ nguyên XML gốc của những phần không sửa.
   ===================================================================== */
import { POF_SYM, symToUnicode } from '../../shell/dingbats';
import type { CSSProperties } from 'react';
import { at, atn, kid, kids, ser, esc, escT } from '../writer/docx-common';
import { colorIn, type DCtx } from './dml';
import { fxDml, fxStyle, readFx } from './text-fx';
import type { Bullet, Para, Rich, Run, Spacing } from './model';

const A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const BU_TYPE = ['buNone', 'buChar', 'buAutoNum', 'buBlip'];

export interface TextBase { color?: string; font?: string }
export interface RichOpts {
  ctx: DCtx;
  /** các khối kiểu mức đoạn (titleStyle/bodyStyle/lstStyle…) từ thấp đến cao */
  chain: (Element | null | undefined)[];
  /** chỉ số trong chain mà sau đó áp màu/phông của fontRef (hình thường: sau defaultTextStyle) */
  baseAt?: number; base?: TextBase;
  /** các a:bodyPr từ thấp đến cao (master → bố cục → hình) */
  bodies: (Element | null | undefined)[];
  /** 1 pt = ? px canvas */
  ptPx: number;
  /** chỗ giữ chỗ tiêu đề: mặc định không có dấu đầu dòng */
}

const fontName = (f: string | undefined, ctx: DCtx) => (!f ? undefined : f.startsWith('+mj') ? ctx.theme.major : f.startsWith('+mn') ? ctx.theme.minor : f);
const spacing = (el: Element | null | undefined): Spacing | undefined => {
  if (!el) return undefined;
  const p = atn(kid(el, 'spcPct'), 'val'), t = atn(kid(el, 'spcPts'), 'val');
  return p !== undefined ? { pct: p / 100000 } : t !== undefined ? { pts: t / 100 } : undefined;
};

type RunProps = { sz?: number; b?: boolean; i?: boolean; u?: boolean; strike?: boolean; color?: string; font?: string; base?: number };
/** gộp thuộc tính chữ của một a:defRPr / a:rPr / a:endParaRPr vào o */
function mergeRPr(o: RunProps, el: Element | null | undefined, ctx: DCtx) {
  if (!el) return;
  const sz = atn(el, 'sz'); if (sz !== undefined) o.sz = sz / 100;
  const b = at(el, 'b'); if (b !== undefined) o.b = b === '1' || b === 'true';
  const i = at(el, 'i'); if (i !== undefined) o.i = i === '1' || i === 'true';
  const u = at(el, 'u'); if (u !== undefined) o.u = u !== 'none';
  const st = at(el, 'strike'); if (st !== undefined) o.strike = st !== 'noStrike';
  const bl = atn(el, 'baseline'); if (bl !== undefined) o.base = bl / 1000;
  const sf = kid(el, 'solidFill'); if (sf) { const c = colorIn(sf, ctx); if (c) o.color = c; }
  if (kid(el, 'noFill')) o.color = 'transparent';
  const gf = kid(el, 'gradFill'); if (gf) { const gs = gf.getElementsByTagNameNS('*', 'gs')[0]; const c = gs ? colorIn(gs, ctx) : undefined; if (c) o.color = c; }
  const lat = at(kid(el, 'latin'), 'typeface') ?? at(kid(el, 'cs'), 'typeface'); const fn = fontName(lat, ctx); if (fn) o.font = fn;
}
type ParaProps = { marL?: number; indent?: number; algn?: Para['algn']; ln?: Spacing; bef?: Spacing; aft?: Spacing; buType?: Element; buFont?: string | null; buClr?: string | null; buSzPct?: number | null; buSzPts?: number | null; run: RunProps };
function mergePPr(o: ParaProps, el: Element | null | undefined, ctx: DCtx) {
  if (!el) return;
  const ml = atn(el, 'marL'); if (ml !== undefined) o.marL = ml * ctx.scale;
  const ind = atn(el, 'indent'); if (ind !== undefined) o.indent = ind * ctx.scale;
  const al = at(el, 'algn'); if (al) o.algn = (al === 'ctr' ? 'ctr' : al === 'r' ? 'r' : al === 'just' || al === 'justLow' ? 'just' : al === 'dist' || al === 'thaiDist' ? 'dist' : 'l');
  for (const c of Array.from(el.children)) {
    switch (c.localName) {
      case 'lnSpc': o.ln = spacing(c) ?? o.ln; break;
      case 'spcBef': o.bef = spacing(c) ?? o.bef; break;
      case 'spcAft': o.aft = spacing(c) ?? o.aft; break;
      case 'buFontTx': o.buFont = null; break;
      case 'buFont': o.buFont = at(c, 'typeface') ?? null; break;
      case 'buClrTx': o.buClr = null; break;
      case 'buClr': o.buClr = colorIn(c, ctx) ?? null; break;
      case 'buSzTx': o.buSzPct = null; o.buSzPts = null; break;
      case 'buSzPct': o.buSzPct = (atn(c, 'val') ?? 100000) / 100000; o.buSzPts = null; break;
      case 'buSzPts': o.buSzPts = (atn(c, 'val') ?? 0) / 100; o.buSzPct = null; break;
      case 'defRPr': mergeRPr(o.run, c, ctx); break;
      default: if (BU_TYPE.includes(c.localName)) o.buType = c;
    }
  }
}
/** ký tự đầu dòng của phông Wingdings/Symbol → Unicode (máy không có phông đó vẫn hiện đúng hình) */
const WINGDINGS: Record<string, string> = { '§': '▪', 'Ø': '➢', 'ü': '✔', 'q': '❑', 'v': '❖', 'n': '■', 'l': '●', 'o': '○', 'à': '➔', 'è': '➜', 'Ü': '➤', 'ð': '⇨', 'Þ': '➢', 'w': '⬥', 'u': '◆', 'Ÿ': '•', 'ª': '✦', '': '▪', '': '➢', '': '✔', '': '●', '': '■', '': '❖', '': '❑' };
const SYMBOL: Record<string, string> = { '·': '•', '': '•', '-': '–', '': '–', 'Ø': '⇒' };
export function bulletChar(b: Bullet): string {
  const ch = b.ch ?? '•';
  const f = (b.font ?? '').toLowerCase();
  if (f === 'wingdings') return WINGDINGS[ch] ?? symToUnicode(f, ch);
  if (f.startsWith('wingdings') || f === 'webdings') return symToUnicode(f, ch);
  if (f === 'symbol') return SYMBOL[ch] ?? symToUnicode(f, ch);
  return ch;
}

/** đọc a:txBody → Rich */
export function readRich(txBody: Element | null | undefined, o: RichOpts): Rich {
  const { ctx } = o;
  // thân chữ: neo, lề trong, xuống dòng, co chữ
  let anchor: Rich['anchor'] = 't'; const ins: [number, number, number, number] = [91440, 45720, 91440, 45720]; let wrap = true; let vert: string | undefined; let scale: number | undefined, lnRed: number | undefined, fit: Rich['fit'];
  const bodyEls = [...o.bodies, kid(txBody, 'bodyPr')];
  for (const b of bodyEls) {
    if (!b) continue;
    const an = at(b, 'anchor'); if (an) anchor = an === 'ctr' ? 'ctr' : an === 'b' ? 'b' : 't';
    (['lIns', 'tIns', 'rIns', 'bIns'] as const).forEach((k, i) => { const v = atn(b, k); if (v !== undefined) ins[i] = v; });
    const wr = at(b, 'wrap'); if (wr) wrap = wr !== 'none';
    const vt = at(b, 'vert'); if (vt) vert = vt === 'horz' ? undefined : vt;
    const na = kid(b, 'normAutofit');
    if (na) { const fs = atn(na, 'fontScale'), lr = atn(na, 'lnSpcReduction'); scale = fs !== undefined ? fs / 100000 : scale; lnRed = lr !== undefined ? lr / 100000 : lnRed; fit = 'text'; }
    else if (kid(b, 'noAutofit') || kid(b, 'spAutoFit')) { scale = undefined; lnRed = undefined; fit = kid(b, 'spAutoFit') ? 'shape' : undefined; }
  }
  const lvlOf = (blk: Element | null | undefined, n: number) => (blk ? kid(blk, `lvl${n + 1}pPr`) : null);
  const paras: Para[] = [];
  for (const p of kids(txBody, 'p')) {
    const pPr = kid(p, 'pPr');
    const lvl = Math.min(8, atn(pPr, 'lvl') ?? 0);
    const pp: ParaProps = { run: {} };
    o.chain.forEach((blk, i) => {
      mergePPr(pp, kid(blk, 'defPPr'), ctx);
      mergePPr(pp, lvlOf(blk, lvl), ctx);
      if (o.baseAt === i && o.base) { if (o.base.color) pp.run.color = o.base.color; if (o.base.font) pp.run.font = o.base.font; }
    });
    if (o.baseAt === undefined && o.base) { if (o.base.color && !pp.run.color) pp.run.color = o.base.color; if (o.base.font && !pp.run.font) pp.run.font = o.base.font; }
    mergePPr(pp, pPr, ctx);
    const def: Required<Pick<RunProps, 'sz' | 'color' | 'font'>> & RunProps = { ...pp.run, sz: pp.run.sz ?? 18, color: pp.run.color ?? '#' + (ctx.theme.colors[ctx.clrMap?.tx1 ?? 'dk1'] ?? '000000'), font: pp.run.font ?? ctx.theme.minor };
    // dấu đầu dòng
    let bu: Bullet | null = null;
    const bt = pp.buType;
    if (bt && bt.localName === 'buChar') bu = { ch: at(bt, 'char') ?? '•' };
    else if (bt && bt.localName === 'buAutoNum') bu = { auto: at(bt, 'type') ?? 'arabicPeriod', start: atn(bt, 'startAt') ?? 1 };
    else if (bt && bt.localName === 'buBlip') bu = { ch: '•' };
    if (bu) { if (pp.buFont) bu.font = fontName(pp.buFont, ctx); if (pp.buClr) bu.color = pp.buClr; if (pp.buSzPct) bu.szPct = pp.buSzPct; if (pp.buSzPts) bu.szPts = pp.buSzPts; }
    const runs: Run[] = [];
    for (const n of Array.from(p.children)) {
      if (n.localName !== 'r' && n.localName !== 'br' && n.localName !== 'fld') continue;
      const rPr = kid(n, 'rPr');
      const rp: RunProps = { ...def }; mergeRPr(rp, rPr, ctx);
      const r: Run = { t: n.localName === 'br' ? '' : kid(n, 't')?.textContent ?? '', sz: rp.sz!, color: rp.color!, font: rp.font!, ...(rp.b ? { b: true } : {}), ...(rp.i ? { i: true } : {}), ...(rp.u ? { u: true } : {}), ...(rp.strike ? { strike: true } : {}), ...(rp.base ? { base: rp.base } : {}) };
      if (n.localName === 'br') r.br = true;
      if (n.localName === 'fld') r.fld = { id: at(n, 'id') ?? '{00000000-0000-0000-0000-000000000000}', type: at(n, 'type') ?? '' };
      if (rPr) { r.raw = ser(rPr); const fx = readFx(rPr, r.color, (e) => colorIn(e, ctx)); if (fx) r.fx = fx; }
      // chữ có liên kết: màu liên kết của chủ đề + gạch chân, trừ khi tệp ghi dùng màu chữ (hlinkClr val="tx")
      const hl = kid(rPr, 'hlinkClick');
      if (hl) {
        const to = ctx.link?.(hl); if (to) r.href = to;
        r.u = true;
        if (at(hl.getElementsByTagNameNS('*', 'hlinkClr')[0], 'val') !== 'tx') r.color = '#' + (ctx.theme.colors[ctx.clrMap?.hlink ?? 'hlink'] ?? '0563C1');
      }
      r.o = runPrint(r);
      runs.push(r);
    }
    const end = kid(p, 'endParaRPr');
    const para: Para = {
      runs, lvl, algn: pp.algn ?? 'l', marL: pp.marL ?? 0, indent: pp.indent ?? 0, bu,
      ...(pp.ln ? { ln: pp.ln } : {}), ...(pp.bef ? { bef: pp.bef } : {}), ...(pp.aft ? { aft: pp.aft } : {}),
      sz: def.sz, color: def.color, font: def.font, ...(def.b ? { b: true } : {}), ...(def.i ? { i: true } : {}), ...(def.u ? { u: true } : {}),
    };
    if (!runs.length && end) { const e: RunProps = { ...def }; mergeRPr(e, end, ctx); para.sz = e.sz!; }
    if (pPr) para.pRaw = ser(pPr);
    if (end) para.eRaw = ser(end);
    para.o = paraPrint(para);
    paras.push(para);
  }
  const r: Rich = { paras, anchor, ins: ins.map((v) => v * ctx.scale) as Rich['ins'], wrap, ...(vert ? { vert } : {}), ...(scale !== undefined ? { scale } : {}), ...(lnRed !== undefined ? { lnRed } : {}), ...(fit ? { fit } : {}), ptPx: o.ptPx };
  const bp = kid(txBody, 'bodyPr'); if (bp) r.bRaw = ser(bp);
  const ls = kid(txBody, 'lstStyle'); if (ls) r.lRaw = ser(ls);
  return r;
}
export const runPrint = (r: Run) => [r.t, r.sz, r.b ? 1 : 0, r.i ? 1 : 0, r.u ? 1 : 0, r.strike ? 1 : 0, r.color, r.font, r.base ?? 0, r.br ? 1 : 0].join('|');
const runStylePrint = (r: Run) => [r.sz, r.b ? 1 : 0, r.i ? 1 : 0, r.u ? 1 : 0, r.strike ? 1 : 0, r.color, r.font, r.base ?? 0].join('|');
const buKey = (b: Bullet | null) => (!b ? 'none' : b.auto ? 'n:' + b.auto + ':' + (b.start ?? 1) : 'c:' + (b.ch ?? '•'));
const lnKey = (l: Spacing | undefined) => (!l ? '' : l.pct !== undefined ? 'p' + Math.round(l.pct * 1000) : 't' + (l.pts ?? 0));
export const paraPrint = (p: Para) => [p.lvl, p.algn, buKey(p.bu), Math.round(p.marL * 100) / 100, Math.round(p.indent * 100) / 100, lnKey(p.ln)].join('|');
/** dấu vân tay nội dung + định dạng (so sánh có sửa hay không) */
export const richPrint = (r: Rich | undefined) => (r ? r.paras.map((p) => paraPrint(p) + '#' + p.runs.map(runPrint).join('~')).join('¶') + (r.scale || r.lnRed ? `§${r.scale ?? 1}|${r.lnRed ?? 0}` : '') : '');

/* ---------- chữ thường (dàn ý, tìm kiếm, hình thu nhỏ cũ) ---------- */
export const paraText = (p: Para) => p.runs.map((r) => (r.br ? '\v' : r.t)).join('');
/** chữ thường như mô hình cũ: mỗi đoạn một dòng, đoạn cấp ≥ 1 có "  – " ở đầu */
export const plainOf = (r: Rich) => r.paras.map((p) => (p.lvl > 0 ? '  '.repeat(p.lvl) + '– ' : '') + paraText(p).replace(/\v/g, '\n')).join('\n');
/** người dùng sửa chữ ở chỗ khác (dàn ý, tìm/thay): dựng lại Rich theo từng dòng, giữ định dạng đoạn/đoạn chữ đầu tương ứng */
export function richFromPlain(r: Rich, text: string): Rich {
  if (plainOf(r) === text) return r;
  const lines = text.split('\n');
  const paras = lines.map((line, i): Para => {
    const m = /^(\s*)– (.*)$/.exec(line);
    const lvl = m ? Math.min(8, Math.floor(m[1].length / 2)) : 0; const t = m ? m[2] : line;
    const src = r.paras.find((p, k) => k >= i && p.lvl === lvl) ?? [...r.paras].reverse().find((p) => p.lvl === lvl) ?? r.paras[Math.min(i, r.paras.length - 1)];
    if (src && paraText(src) === t && src.lvl === lvl) return src;
    const base: Para = src ? { ...src, lvl } : { runs: [], lvl, algn: 'l', marL: 0, indent: 0, bu: null, sz: 18, color: '#000000', font: 'Calibri' };
    const r0 = src?.runs.find((x) => !x.br);
    const parts = t.split('\v');
    const runs: Run[] = [];
    const def: Run = { t: '', sz: base.sz, color: base.color, font: base.font, ...(base.b ? { b: true } : {}), ...(base.i ? { i: true } : {}), ...(base.u ? { u: true } : {}) };
    parts.forEach((pt, k) => { if (k) runs.push({ ...def, br: true }); if (pt) runs.push({ ...(r0 ?? def), t: pt, br: undefined, fld: undefined, o: undefined }); });
    return { ...base, runs, o: src?.o };
  });
  return { ...r, paras };
}

/** áp định dạng chữ cho mọi đoạn chữ (Kiểu nhanh, Chép định dạng của hình) */
/** đổi vị trí chữ theo chiều dọc, ghi cả vào thuộc tính khung chữ của tệp */
export function withAnchor(r: Rich, anchor: Rich['anchor']): Rich {
  const b = r.bRaw ?? '<a:bodyPr wrap="square" rtlCol="0"/>';
  return { ...r, anchor, bRaw: /^<[^>]*\sanchor="/.test(b) ? b.replace(/\sanchor="[^"]*"/, ` anchor="${anchor}"`) : b.replace(/^<(?:\w+:)?bodyPr/, (m) => `${m} anchor="${anchor}"`) };
}
export function restyleRich(r: Rich, st: { color?: string; sz?: number; b?: boolean; i?: boolean; font?: string }): Rich {
  const f = <T extends Run | Para>(x: T): T => ({ ...x, ...(st.color !== undefined ? { color: st.color } : {}), ...(st.sz !== undefined ? { sz: st.sz } : {}), ...(st.b !== undefined ? { b: st.b || undefined } : {}), ...(st.i !== undefined ? { i: st.i || undefined } : {}), ...(st.font !== undefined ? { font: st.font } : {}) });
  return { ...r, paras: r.paras.map((p) => ({ ...p, runs: p.runs.map(f) })) };
}

/* ---------- vẽ ---------- */
const ROMAN = (n: number) => { const t: [number, string][] = [[1000, 'm'], [900, 'cm'], [500, 'd'], [400, 'cd'], [100, 'c'], [90, 'xc'], [50, 'l'], [40, 'xl'], [10, 'x'], [9, 'ix'], [5, 'v'], [4, 'iv'], [1, 'i']]; let s = ''; for (const [v, r] of t) while (n >= v) { s += r; n -= v; } return s; };
const ALPHA = (n: number) => { let s = ''; while (n > 0) { n--; s = String.fromCharCode(97 + (n % 26)) + s; n = Math.floor(n / 26); } return s; };
export function autoNumText(type: string, n: number): string {
  const lower = type.includes('Lc'), upper = type.includes('Uc');
  let core = type.startsWith('alpha') ? ALPHA(n) : type.startsWith('roman') ? ROMAN(n) : String(n);
  if (upper) core = core.toUpperCase(); else if (lower) core = core.toLowerCase();
  if (type.endsWith('ParenBoth')) return `(${core})`;
  if (type.endsWith('ParenR')) return `${core})`;
  if (type.endsWith('Period')) return `${core}.`;
  if (type.endsWith('Plain')) return core;
  return `${core}.`;
}
/** chữ của dấu đầu dòng cho từng đoạn (tự đánh số theo cấp); empties: kể cả đoạn trống (khi đang soạn) */
export function bulletTexts(r: Rich, empties = false): (string | null)[] {
  const count = new Map<number, { type: string; n: number }>();
  return r.paras.map((p) => {
    for (const k of [...count.keys()]) if (k > p.lvl) count.delete(k);
    if (!p.bu || !p.runs.some((x) => x.t)) {
      if (!p.bu) { count.delete(p.lvl); return null; }
      if (!empties) return null;
      // đang soạn: đoạn trống vẫn có dấu mờ chờ chữ, không chiếm số thứ tự
      const c = count.get(p.lvl); return p.bu.auto ? autoNumText(p.bu.auto, c && c.type === p.bu.auto ? c.n + 1 : p.bu.start ?? 1) : bulletChar(p.bu);
    }
    if (p.bu.auto) {
      const c = count.get(p.lvl);
      const n = c && c.type === p.bu.auto ? c.n + 1 : p.bu.start ?? 1;
      count.set(p.lvl, { type: p.bu.auto, n });
      return autoNumText(p.bu.auto, n);
    }
    count.delete(p.lvl);
    return bulletChar(p.bu);
  });
}
const LINE = 1.2; // giãn dòng "một dòng" của PowerPoint ≈ 1,2 × cỡ chữ
export function paraCss(r: Rich, p: Para, first: boolean, bu: string | null): CSSProperties & Record<string, string | number | undefined> {
  const k = r.scale ?? 1, ptPx = r.ptPx;
  const sz0 = (p.runs.find((x) => !x.br)?.sz ?? p.sz) * k;
  const lnPct = p.ln?.pct !== undefined ? Math.max(0.5, p.ln.pct - (r.lnRed ?? 0)) : p.ln?.pts === undefined && p.lnView ? p.lnView : 1 - (r.lnRed ?? 0);
  const sp = (s: Spacing | undefined) => (!s ? 0 : s.pts !== undefined ? s.pts * ptPx * k : (s.pct ?? 0) * sz0 * LINE * ptPx);
  const css: CSSProperties & Record<string, string | number | undefined> = {
    textAlign: p.algn === 'ctr' ? 'center' : p.algn === 'r' ? 'right' : p.algn === 'just' ? 'justify' : p.algn === 'dist' ? 'justify' : 'left',
    paddingLeft: p.marL, textIndent: bu ? 0 : p.indent,
    lineHeight: p.ln?.pts !== undefined ? `${p.ln.pts * ptPx * k}px` : String(+(lnPct * LINE).toFixed(3)),
    marginTop: first ? 0 : sp(p.bef), marginBottom: sp(p.aft),
    fontSize: sz0 * ptPx, color: p.color, fontFamily: cssFont(p.font),
    ...(p.b ? { fontWeight: 700 } : {}), ...(p.i ? { fontStyle: 'italic' } : {}), // đoạn trống: chữ gõ vào theo mẫu
  };
  if (bu) {
    const bsz = p.bu?.szPts !== undefined ? p.bu.szPts * ptPx * k : sz0 * ptPx * (p.bu?.szPct ?? 1);
    css['--bu-l'] = `${p.marL + p.indent}px`; css['--bu-c'] = p.bu?.color ?? p.runs.find((x) => !x.br)?.color ?? p.color;
    css['--bu-f'] = p.bu?.font && !/^(wingdings|webdings|symbol)/i.test(p.bu.font) ? cssFont(p.bu.font) : 'inherit'; css['--bu-s'] = `${bsz}px`;
    if (p.marL + p.indent < 0) css.paddingLeft = Math.max(p.marL, -p.indent);
    if (p.indent >= 0) css['--bu-inl'] = 1;
  }
  return css;
}
export const cssFont = (f: string) => `"${f.replace(/"/g, '')}", "Segoe UI", Arial, ${POF_SYM}, sans-serif`;
export function runCss(r: Rich, x: Run): CSSProperties {
  const k = r.scale ?? 1;
  const deco = [x.u ? 'underline' : '', x.strike ? 'line-through' : ''].filter(Boolean).join(' ');
  return {
    fontSize: x.sz * k * r.ptPx * (x.base ? 0.65 : 1), color: x.color, fontFamily: cssFont(x.font),
    fontWeight: x.b ? 700 : 400, fontStyle: x.i ? 'italic' : 'normal', textDecoration: deco || 'none',
    ...(x.base ? { verticalAlign: x.base > 0 ? 'super' : 'sub' } : {}), ...(x.fx ? fxStyle(x.fx, k * r.ptPx, x.color) : {}),
  };
}

/* ---------- đọc lại sau khi sửa trên trang (contentEditable) ---------- */
const rgbHex = (c: string) => { const m = c.match(/rgba?\((\d+),\s*(\d+),\s*(\d+)(?:,\s*([\d.]+))?/); if (!m) return c; if (m[4] !== undefined && +m[4] < 0.999) return `rgba(${m[1]},${m[2]},${m[3]},${m[4]})`; return '#' + [m[1], m[2], m[3]].map((v) => (+v).toString(16).padStart(2, '0')).join('').toUpperCase(); };
const sameColor = (a: string, b: string) => a.toUpperCase() === b.toUpperCase();
/** đọc khối chữ đang sửa (div.rt) → Rich mới; định dạng lấy từ kiểu tính toán của từng đoạn chữ (gồm cả Đậm/Nghiêng của Ribbon) */
export function richFromDom(el: HTMLElement, prev: Rich): Rich {
  const k = (prev.scale ?? 1) * prev.ptPx;
  // khối đoạn: div con trực tiếp; chữ/thẻ rời nằm thẳng trong gốc (trình duyệt để lại khi xóa hết) gộp thành một đoạn
  type Blk = { pi: number; nodes: Node[]; el?: HTMLElement };
  const blocks: Blk[] = [];
  let lastPi = 0;
  for (const n of Array.from(el.childNodes)) {
    if (n instanceof HTMLElement && (n.tagName === 'DIV' || n.tagName === 'P')) { const pi = n.dataset.pi !== undefined ? +n.dataset.pi : lastPi; lastPi = pi; blocks.push({ pi, nodes: Array.from(n.childNodes), el: n }); continue; }
    if (n instanceof HTMLElement && n.classList.contains('fx-badge')) continue;
    const tail = blocks[blocks.length - 1];
    if (tail && !tail.el) tail.nodes.push(n); else blocks.push({ pi: lastPi, nodes: [n] });
  }
  const paras: Para[] = [];
  const fallback = { runs: [], lvl: 0, algn: 'l', marL: 0, indent: 0, bu: null, sz: 18, color: '#000000', font: 'Calibri' } as Para;
  for (const blk of blocks) {
    const src: Para = prev.paras[blk.pi] ?? prev.paras[prev.paras.length - 1] ?? fallback;
    const runs: Run[] = [];
    const walk = (n: Node) => {
      if (n.nodeType === Node.TEXT_NODE) {
        const t = (n.textContent ?? '').replace(/\u200b/g, ''); if (!t) return;
        const host = n.parentElement!; const cs = getComputedStyle(host);
        const span = host.closest('[data-ri]') as HTMLElement | null;
        const base = span && (!blk.el || blk.el.contains(span)) ? src.runs[+span.dataset.ri!] : undefined;
        const sz = Math.round((parseFloat(cs.fontSize) / k) * 2) / 2;
        const deco = cs.textDecorationLine || '';
        const r: Run = {
          t, sz: base && Math.abs(base.sz * (base.base ? 0.65 : 1) - sz) < 0.6 ? base.sz : sz, color: rgbHex(cs.color), font: (cs.fontFamily.split(',')[0] ?? '').replace(/["']/g, '').trim() || src.font,
          ...(parseInt(cs.fontWeight) >= 600 ? { b: true } : {}), ...(cs.fontStyle === 'italic' ? { i: true } : {}), ...(deco.includes('underline') ? { u: true } : {}), ...(deco.includes('line-through') ? { strike: true } : {}),
          ...(base?.base ? { base: base.base } : {}), ...(base?.fld ? { fld: base.fld } : {}),
        };
        if (base && sameColor(base.color, r.color)) r.color = base.color;
        if (base) { r.raw = base.raw; r.o = base.o; if (base.fx) r.fx = base.fx; }
        const prevRun = runs[runs.length - 1];
        if (prevRun && !prevRun.br && !prevRun.fld && !r.fld && runStylePrint(prevRun) === runStylePrint(r) && prevRun.raw === r.raw && prevRun.fx === r.fx) prevRun.t += t;
        else runs.push(r);
        return;
      }
      if (n instanceof HTMLBRElement) { runs.push({ t: '', br: true, sz: src.sz, color: src.color, font: src.font }); return; }
      if (n instanceof HTMLElement && n.classList.contains('fx-badge')) return;
      n.childNodes.forEach(walk);
    };
    blk.nodes.forEach(walk);
    // <br> cuối đoạn là chỗ giữ dòng trống của trình duyệt – bỏ
    while (runs.length && runs[runs.length - 1].br) runs.pop();
    const para: Para = { ...src, runs };
    const ta = blk.el?.style.textAlign; // Căn trái/giữa/phải của Ribbon (execCommand) đặt text-align lên khối đoạn
    if (ta) para.algn = ta === 'center' ? 'ctr' : ta === 'right' ? 'r' : ta === 'justify' ? (src.algn === 'dist' ? 'dist' : 'just') : 'l';
    paras.push(para);
  }
  if (!paras.length) paras.push({ ...(prev.paras[0] ?? fallback), runs: [] });
  return { ...prev, paras };
}

/* ---------- ghi a:txBody ---------- */
const parseFrag = (xml: string): Element | null => {
  const wrapped = xml.replace(/^<a:(\w+)/, `<a:$1 xmlns:a="${A_NS}"`).replace(/^(<a:\w+ xmlns:a="[^"]*")(.*?) xmlns:a="[^"]*"/, '$1$2');
  const d = new DOMParser().parseFromString(wrapped, 'application/xml');
  return d.getElementsByTagName('parsererror').length ? null : d.documentElement;
};
/** bỏ khai báo không gian tên mà gốc p:sld đã có (a, r, p) – giữ các khai báo khác (a14, a16…) */
const cleanNs = (xml: string) => xml.replace(/\s+xmlns:(a|r|p)="[^"]*"/g, '');
const hex6 = (c: string) => (/^#[0-9a-f]{6}$/i.test(c) ? c.slice(1).toUpperCase() : undefined);
/** a:rPr cho một đoạn chữ: giữ XML gốc, chỉ sửa thuộc tính đã đổi so với lúc đọc */
function rPrXml(r: Run, p0: Para, tag = 'rPr'): string {
  const p: Para = p0.own ? { ...p0, sz: 0, color: '', font: '', b: false, i: false, u: false } : p0;
  if (r.raw && r.o && r.o.split('|').slice(1).join('|') === runPrint(r).split('|').slice(1).join('|')) return cleanNs(tag === 'rPr' ? r.raw : r.raw.replace(/^<a:\w+/, `<a:${tag}`).replace(/<\/a:\w+>$/, `</a:${tag}>`));
  const el = (r.raw ? parseFrag(r.raw) : null) ?? parseFrag(`<a:${tag} lang="vi-VN"/>`)!;
  const doc = el.ownerDocument;
  const set = (k: string, v: string | undefined) => { if (v === undefined) el.removeAttribute(k); else el.setAttribute(k, v); };
  set('sz', Math.abs(r.sz - p.sz) > 0.01 ? String(Math.round(r.sz * 100)) : undefined);
  set('b', !!r.b !== !!p.b ? (r.b ? '1' : '0') : undefined);
  set('i', !!r.i !== !!p.i ? (r.i ? '1' : '0') : undefined);
  set('u', !!r.u !== !!p.u ? (r.u ? 'sng' : 'none') : undefined);
  set('strike', r.strike ? 'sngStrike' : undefined);
  if (r.base) set('baseline', String(Math.round(r.base * 1000)));
  const fills = Array.from(el.children).filter((c) => ['solidFill', 'noFill', 'gradFill', 'pattFill'].includes(c.localName));
  const old = r.o?.split('|');
  const colorChanged = !old || old[6] !== r.color;
  if (colorChanged) {
    fills.forEach((c) => c.remove());
    const h = hex6(r.color);
    if (h && !sameColor(r.color, p.color)) {
      const sf = doc.createElementNS(A_NS, 'a:solidFill'); const c = doc.createElementNS(A_NS, 'a:srgbClr'); c.setAttribute('val', h); sf.appendChild(c);
      // thứ tự lược đồ: ln, (fill), effect…, latin – chèn trước phần tử đầu tiên không phải ln
      const after = Array.from(el.children).find((x) => x.localName !== 'ln'); el.insertBefore(sf, after ?? null);
    }
  }
  if (r.fx && !r.raw) { // chữ nghệ thuật chưa có XML gốc: ghi đủ viền, tô, bóng (đứng trước a:latin)
    Array.from(el.children).filter((c) => ['ln', 'solidFill', 'effectLst'].includes(c.localName)).forEach((c) => c.remove());
    const box = parseFrag(`<a:rPr>${fxDml(r.fx, r.color)}</a:rPr>`), first = el.firstChild; Array.from(box?.children ?? []).forEach((c) => el.insertBefore(doc.importNode(c, true), first));
  }
  const fontChanged = !old || old[7] !== r.font;
  if (fontChanged) {
    Array.from(el.children).filter((c) => c.localName === 'latin' || c.localName === 'cs').forEach((c) => c.remove());
    if (r.font !== p.font) {
      const la = doc.createElementNS(A_NS, 'a:latin'); la.setAttribute('typeface', r.font);
      const after = Array.from(el.children).find((x) => ['ea', 'cs', 'sym', 'hlinkClick', 'hlinkMouseOver', 'rtl', 'extLst'].includes(x.localName)); el.insertBefore(la, after ?? null);
      const cs = doc.createElementNS(A_NS, 'a:cs'); cs.setAttribute('typeface', r.font); el.insertBefore(cs, Array.from(el.children).find((x) => ['sym', 'hlinkClick', 'hlinkMouseOver', 'rtl', 'extLst'].includes(x.localName)) ?? null);
    }
  }
  return cleanNs(new XMLSerializer().serializeToString(el));
}
const BU_EL = ['buNone', 'buAutoNum', 'buChar', 'buBlip'];
function pPrXml(p: Para, ptPx: number): string {
  if (p.pRaw && (!p.o || p.o === paraPrint(p))) return cleanNs(p.pRaw);
  const el = (p.pRaw ? parseFrag(p.pRaw) : null) ?? parseFrag('<a:pPr/>')!;
  const doc = el.ownerDocument;
  const old = p.o?.split('|');
  const emu = (px: number) => String(Math.round((px * 12700) / ptPx));
  if (p.lvl) el.setAttribute('lvl', String(p.lvl)); else el.removeAttribute('lvl');
  const lvlChanged = !!old && old[0] !== String(p.lvl);
  if (!old || old[1] !== p.algn) el.setAttribute('algn', p.algn === 'ctr' ? 'ctr' : p.algn === 'r' ? 'r' : p.algn === 'just' ? 'just' : p.algn === 'dist' ? 'dist' : 'l');
  if (lvlChanged) { el.removeAttribute('marL'); el.removeAttribute('indent'); } // đổi cấp: kế thừa lề của cấp mới
  else if (old ? old[3] !== String(Math.round(p.marL * 100) / 100) || old[4] !== String(Math.round(p.indent * 100) / 100) : p.marL || p.indent) { el.setAttribute('marL', emu(p.marL)); el.setAttribute('indent', emu(p.indent)); }
  // giãn dòng (Đoạn văn › Giãn dòng): a:lnSpc đứng đầu a:pPr
  if (old ? (old[5] ?? '') !== lnKey(p.ln) : !!p.ln) {
    Array.from(el.children).filter((c) => c.localName === 'lnSpc').forEach((c) => c.remove());
    if (p.ln) {
      const ls = doc.createElementNS(A_NS, 'a:lnSpc');
      const v = doc.createElementNS(A_NS, p.ln.pct !== undefined ? 'a:spcPct' : 'a:spcPts'); v.setAttribute('val', String(Math.round(p.ln.pct !== undefined ? p.ln.pct * 100000 : (p.ln.pts ?? 0) * 100))); ls.appendChild(v);
      el.insertBefore(ls, el.firstChild);
    }
  }
  // đoạn mới (không có dấu vân tay lúc đọc) hoặc đổi dấu đầu dòng: ghi rõ dấu đầu dòng
  if ((!old || old[2] !== buKey(p.bu)) && !lvlChanged) {
    Array.from(el.children).filter((c) => BU_EL.includes(c.localName) || c.localName === 'buFont' || c.localName === 'buFontTx').forEach((c) => c.remove());
    const before = Array.from(el.children).find((c) => ['tabLst', 'defRPr', 'extLst'].includes(c.localName)) ?? null;
    const add = (tag: string, attrs: Record<string, string>) => { const e = doc.createElementNS(A_NS, 'a:' + tag); for (const [k, v] of Object.entries(attrs)) e.setAttribute(k, v); el.insertBefore(e, before); };
    if (!p.bu) add('buNone', {});
    else if (p.bu.auto) { if (p.bu.font) add('buFont', { typeface: p.bu.font }); add('buAutoNum', { type: p.bu.auto, ...(p.bu.start && p.bu.start !== 1 ? { startAt: String(p.bu.start) } : {}) }); }
    else { add('buFont', { typeface: p.bu.font ?? 'Arial' }); add('buChar', { char: p.bu.ch ?? '•' }); }
  }
  return cleanNs(new XMLSerializer().serializeToString(el));
}
/** Rich → a:txBody (tag p:txBody cho hình, a:txBody cho ô bảng) */
export function richXml(r: Rich, tag = 'p:txBody'): string {
  const body = r.bRaw ? cleanNs(r.bRaw) : '<a:bodyPr/>';
  const lst = r.lRaw ? cleanNs(r.lRaw) : '<a:lstStyle/>';
  const ps = r.paras.map((p) => {
    const runs = p.runs.map((x) => {
      if (x.br) return `<a:br>${rPrXml(x, p)}</a:br>`;
      if (x.fld) return `<a:fld id="${esc(x.fld.id)}" type="${esc(x.fld.type)}">${rPrXml(x, p)}<a:t>${escT(x.t)}</a:t></a:fld>`;
      return `<a:r>${rPrXml(x, p)}<a:t>${escT(x.t)}</a:t></a:r>`;
    }).join('');
    const end = p.eRaw ? cleanNs(p.eRaw) : `<a:endParaRPr lang="vi-VN"${p.runs.length ? '' : ` sz="${Math.round(p.sz * 100)}"`} dirty="0"/>`;
    return `<a:p>${pPrXml(p, r.ptPx)}${runs}${end}</a:p>`;
  }).join('');
  return `<${tag}>${body}${lst}${ps || '<a:p><a:endParaRPr lang="vi-VN"/></a:p>'}</${tag}>`;
}
