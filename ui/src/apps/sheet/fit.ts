/* =====================================================================
   Tự vừa kích thước ô (Sheet): đo chữ thật bằng canvas theo phông, cỡ, đậm/nghiêng
   của từng ô – thay cho ước lượng "số ký tự × 7,4 px" (góp ý chạy thử 1.0.0:
   chọn vùng/cả trang rồi bấm đúp đường chia cột/hàng → vừa khít dữ liệu).
   ===================================================================== */
import { indentOf, type SheetData, type Style } from './model';
import { fontVMetrics } from '../writer/lineh';
import { parseAddr } from '../formula';

let ctx: CanvasRenderingContext2D | null | undefined;
const cache = new Map<string, number>();
/** Phông mặc định của lưới = phông Normal của sổ (mặc định Arial 11 pt như thanh công cụ); Sheet đặt lại khi đổi trang tính/mở tệp */
let DEF = { name: 'Arial', size: 11 };
export const setFitFont = (f: { name: string; size: number }) => { if (f.name !== DEF.name || f.size !== DEF.size) { DEF = { ...f }; cache.clear(); } };
export const BASE_PX = (11 * 96) / 72;
/** Lề trong của ô: padding 5 px mỗi bên + viền + 2 px để chữ không chạm viền */
export const CELL_PAD_X = 14;
/** Lề trên/dưới của ô khi tính chiều cao hàng */
export const CELL_PAD_Y = 8;


export const fontPx = (s?: Style) => ((s?.size ?? DEF.size) * 96) / 72;
const fontOf = (s?: Style) => `${s?.i ? 'italic ' : ''}${s?.b ? '700 ' : '400 '}${fontPx(s).toFixed(2)}px "${s?.font ?? DEF.name}", Arial, sans-serif`;
/** Chiều cao hàng một dòng chữ như Excel (px ở 96 dpi): phần trên + phần dưới của phông (winAscent/winDescent, làm tròn từng phần) + 2 px.
 *  Calibri 11 → 20 px (15 pt), Arial 10 → 17 px (12,75 pt), Arial 11 → 18 px; không phụ thuộc máy có cài phông hay không. */
const FALLBACK_VM = { a: 1950 / 2048, d: 550 / 2048 };
export const lineHeight = (s?: Style, def: { name: string; size: number } = DEF) => {
  const px = ((s?.size ?? def.size) * 96) / 72;
  const m = fontVMetrics(s?.font ?? def.name) ?? fontVMetrics(def.name) ?? FALLBACK_VM;
  return Math.round(m.a * px) + Math.round(m.d * px) + 2;
};

/** Độ rộng (px, ở 100%) của một dòng chữ */
export function textWidth(t: string, s?: Style): number {
  if (!t) return 0;
  const font = fontOf(s);
  const key = font + '\u0000' + t;
  const hit = cache.get(key);
  if (hit !== undefined) return hit;
  if (ctx === undefined) ctx = typeof document !== 'undefined' ? document.createElement('canvas').getContext('2d') : null;
  let w: number;
  if (ctx) { ctx.font = font; w = ctx.measureText(t).width; }
  else w = t.length * fontPx(s) * 0.55 * (s?.b ? 1.08 : 1);
  if (cache.size > 20000) cache.clear();
  cache.set(key, w);
  return w;
}

/** Độ rộng cần cho cả ô (dòng dài nhất, kể cả lề trong và thụt lề) */
export function cellWidthNeed(t: string, s?: Style, extra = 0): number {
  // ô không xuống dòng hiển thị trên một dòng (ký tự xuống dòng thành khoảng trắng)
  const longest = Math.max(0, ...(s?.wrap ? t.split('\n') : [t.replace(/\n/g, ' ')]).map((ln) => textWidth(ln, s)));
  return Math.ceil(longest + CELL_PAD_X + indentOf(s) * 10 + extra);
}

/** Số dòng khi xuống dòng trong độ rộng w (ngắt theo từ, từ quá dài thì ngắt theo ký tự) */
export function wrapLines(t: string, s: Style | undefined, w: number): number {
  const avail = Math.max(8, w - CELL_PAD_X - indentOf(s) * 10);
  let n = 0;
  for (const para of t.split('\n')) {
    const words = para.split(/(\s+)/).filter((x) => x.length);
    let line = 0, lines = 1;
    for (const wd of words) {
      const ww = textWidth(wd, s);
      if (/^\s+$/.test(wd)) { line += ww; continue; }
      if (line > 0 && line + ww > avail) { lines++; line = 0; }
      if (ww > avail) {
        // từ dài hơn ô: trình duyệt (overflow-wrap: anywhere) ngắt theo ký tự – đếm đúng như vậy để hàng không thiếu dòng
        if (line > 0) { lines++; line = 0; }
        for (const ch of wd) { const cw = textWidth(ch, s); if (line > 0 && line + cw > avail) { lines++; line = 0; } line += cw; }
      }
      else line += ww;
    }
    n += lines;
  }
  return Math.max(1, n);
}

/** Chiều cao hàng cần cho một ô (px) như Excel tự giãn: số dòng × chiều cao dòng của phông (2 dòng Calibri 11 = 40 px = 30 pt) */
export function cellHeightNeed(t: string, s: Style | undefined, colWidth: number, def?: { name: string; size: number }): number {
  const lh = lineHeight(s, def), fh = lh - 2;
  // chữ xoay / xếp dọc: chiều cao theo hình chiếu của dòng chữ (Excel: bề rộng chữ × sin + chiều cao phông × cos + 2 px)
  if (s?.rot === 255) return Math.max(...t.split('\n').map((ln) => ln.length), 1) * fh + 2;
  if (s?.rot) { const a = (Math.abs(s.rot) * Math.PI) / 180; const w = Math.max(...t.split('\n').map((ln) => textWidth(ln, s)), 0); return Math.ceil(w * Math.sin(a) + fh * Math.cos(a)) + 2; }
  const lines = s?.wrap ? wrapLines(t, s, colWidth) : 1;
  return lines * lh;
}

/** Khi mở tệp: hàng không ghi chiều cao được Excel tự tính theo ô cao nhất – ô xuống dòng/xoay (theo nội dung) hoặc phông cao hơn
 *  hàng mặc định (kể cả ô trống có định dạng); ô thuộc vùng gộp không tính. Kết quả ghi vào rowH và đánh dấu autoRows
 *  (khi lưu ghi ht không kèm customHeight như Excel). */
export function autofitLoadedRows(sd: SheetData, defPx: number, colW: (c: number) => number, /** tính cả ô gộp trong một hàng (bản in: lưới giãn hàng theo ô đó) */ mergedToo = false): void {
  const def = { name: sd.defFont?.name ?? 'Calibri', size: sd.defFont?.size ?? 11 };
  const out: Record<number, number> = {};
  for (const a in sd.cells) {
    const cell = sd.cells[a];
    const s = cell.s; if (!s && !cell.v.includes('\n')) continue;
    if (!s?.wrap && !s?.rot && lineHeight(s, def) <= defPx) continue; // phần lớn ô: một dòng, không cao hơn hàng mặc định
    const p = parseAddr(a); if (!p) continue;
    const [r, c] = p;
    if (sd.rowH?.[r] !== undefined) continue;
    const mg = sd.merges?.find((m) => r >= m.r0 && r <= m.r1 && c >= m.c0 && c <= m.c1);
    if (mg && !(mergedToo && mg.r0 === mg.r1 && mg.c0 === c)) continue;
    let w = 0; for (let k = c; k <= (mg ? mg.c1 : c); k++) w += colW(k);
    const t = cell.v.startsWith('=') ? cell.cv ?? '' : cell.v;
    const need = (s?.wrap || s?.rot) && t ? cellHeightNeed(t, s, w, def) : lineHeight(s, def);
    if (need > defPx && need > (out[r] ?? 0)) out[r] = Math.min(546, Math.ceil(need));
  }
  const rows = Object.keys(out); if (!rows.length) return;
  sd.rowH = { ...(sd.rowH ?? {}) }; sd.autoRows = { ...(sd.autoRows ?? {}) };
  for (const k of rows) { sd.rowH[+k] = out[+k]; sd.autoRows[+k] = 1; }
}

/** Số không vừa cột: số để định dạng Chung thì bớt chữ số thập phân, rồi viết dạng mũ (1,2E+10); số có định dạng riêng thì hiện chuỗi # đầy ô như Excel */
export function fitNumber(text: string, w: number, s?: Style): string {
  if (!s?.fmt) w -= 6; // định dạng Chung: Excel chừa lề, bớt số lẻ sớm hơn
  if (w <= 0 || text.length * (s?.size ?? DEF.size) * 1.4 <= w || numTextWidth(text, s) <= w) return text;
  if (!s?.fmt && /^-?\d+(,\d+)?$/.test(text)) {
    const v = Number(text.replace(',', '.')), dot = text.indexOf(',');
    if (dot > 0) for (let d = text.length - dot - 2; d >= 0; d--) { const t = v.toFixed(d).replace('.', ','); if (numTextWidth(t, s) <= w && (Math.abs(v) >= 0.0001 || Number(t.replace(',', '.')) !== 0)) return d ? t.replace(/,?0+$/, '') : t; }
    for (let d = 5; d >= 0; d--) { const t = v.toExponential(d).replace(/(\.\d*?)0+e/, '$1e').replace('.e', 'e').replace(/e([+-])(\d)$/, 'e$10$2').replace('.', ',').toUpperCase(); if (numTextWidth(t, s) <= w && (d === 0 || textWidth(t, s) <= w)) return t; } // dạng mũ: đo thêm chữ thật để không bị cắt ở mép ô
  }
  return '#'.repeat(Math.max(1, Math.floor((w + (s?.fmt ? 0 : 6) - 4) / Math.max(1, numTextWidth('#', s)))));
}
/** Bề rộng ước tính của một số đã định dạng theo đơn vị em của PHÔNG GHI TRONG Ô (không phụ thuộc máy có cài phông hay không):
 *  chữ số/chữ cái = bề rộng chữ số của phông (Calibri 0,507 em, Arial 0,556…), dấu chấm/phẩy 0,25 em, cách 0,23 em.
 *  Dùng cho luật #### (số không vừa cột) để Windows, Mac, di động cùng cho một kết quả như Excel. */
const DIGIT_EM: [RegExp, number][] = [[/calibri|carlito/i, 0.507], [/times|tinos|cambria|caladea|georgia|garamond/i, 0.5], [/tahoma|segoe/i, 0.546], [/verdana/i, 0.636], [/courier|cousine|consolas|mono/i, 0.6], [/arial|helvetica|arimo|liberation sans|dejavu/i, 0.556]];
export function numTextWidth(t: string, s?: Style): number {
  const name = s?.font ?? DEF.name;
  const d = DIGIT_EM.find(([re]) => re.test(name))?.[1] ?? 0.55;
  const em = fontPx(s); // chữ số đậm của Calibri/Arial rộng bằng chữ thường (Excel cũng không nới)
  // Excel đo bề rộng ký tự theo ĐIỂM ẢNH NGUYÊN (Calibri 11: chữ số 7 px, dấu chấm 3 px) → làm tròn như Excel
  const dig = Math.round(d * em), pun = Math.max(2, Math.floor(0.25 * em)), sp = Math.max(2, Math.floor(0.23 * em)), sym = Math.round(0.7 * em);
  let w = 0;
  const sl = Math.max(3, Math.floor(0.3 * em)); // dấu / và - của ngày tháng (Calibri 11: 4 px)
  for (const ch of t) w += ch === '.' || ch === ',' || ch === ':' ? pun : ch === '/' || ch === '-' ? sl : ch === ' ' || ch === '\u00a0' ? sp : /[%₫$€£]/.test(ch) ? sym : dig;
  return w;
}

/** chiều cao một dòng chữ trình duyệt vẽ ở 100 % (line-height: normal). Bản in thu nhỏ theo tỉ lệ nên trình duyệt làm tròn lại dòng theo cỡ đã thu
 *  → dòng thấp hơn lưới; bản in đặt thẳng số này để dòng nằm đúng chỗ như trên lưới */
const lhMemo = new Map<string, number>();
export function lineBox(s: Style | undefined, def: { name: string; size: number } = DEF): number {
  if (typeof document === 'undefined' || !document.body) return 0;
  const fam = s?.font ? `'${s.font.replace(/'/g, '')}','PO Symbols'` : `'${def.name.replace(/'/g, '')}',Arial,'PO Symbols',sans-serif`, k = `${fam}|${s?.size ?? def.size}|${s?.b ? 1 : 0}|${s?.i ? 1 : 0}`;
  const hit = lhMemo.get(k); if (hit !== undefined) return hit;
  const e = document.createElement('div');
  e.style.cssText = `position:absolute;visibility:hidden;left:0;top:0;padding:0;border:0;white-space:nowrap;line-height:normal;font-family:${fam};font-size:${s?.size ?? def.size}pt;font-weight:${s?.b ? 700 : 400};font-style:${s?.i ? 'italic' : 'normal'}`;
  e.textContent = 'Ag'; document.body.appendChild(e); const h = e.getBoundingClientRect().height; e.remove();
  if (h > 0) { if (lhMemo.size > 500) lhMemo.clear(); lhMemo.set(k, h); }
  return h;
}

/** các dòng của ô Xuống dòng đúng như trình duyệt ngắt trên lưới ở 100 % (w = bề rộng chữ của ô). Bản in ghi thẳng từng dòng: khi in, chữ thu nhỏ và
 *  vẽ theo máy in nên mỗi chữ rộng hẹp khác màn hình một chút, để trình in tự ngắt thì từ cuối dòng nhảy lên hoặc rớt xuống */
const brMemo = new Map<string, string[]>();
let brBox: HTMLDivElement | null = null;
export function wrapBreaks(text: string, s: Style | undefined, w: number, def: { name: string; size: number } = DEF): string[] {
  if (typeof document === 'undefined' || !document.body || w <= 0) return text.split('\n');
  const out: string[] = [];
  const fam = s?.font ? `'${s.font.replace(/'/g, '')}','PO Symbols'` : `'${def.name.replace(/'/g, '')}',Arial,'PO Symbols',sans-serif`, size = s?.size ?? def.size;
  for (const para of text.split('\n')) {
    if (textWidth(para, { ...s, font: s?.font ?? def.name, size }) < w * 0.9) { out.push(para); continue; }
    const k = `${fam}|${size}|${s?.b ? 1 : 0}|${s?.i ? 1 : 0}|${w}|${para}`, hit = brMemo.get(k);
    if (hit) { out.push(...hit); continue; }
    if (!brBox?.isConnected) { brBox = document.createElement('div'); brBox.setAttribute('aria-hidden', 'true'); document.body.appendChild(brBox); }
    brBox.style.cssText = `position:absolute;visibility:hidden;left:0;top:0;padding:0;border:0;letter-spacing:normal;white-space:pre-wrap;overflow-wrap:anywhere;line-height:normal;text-align:left;width:${w}px;font-family:${fam};font-size:${size}pt;font-weight:${s?.b ? 700 : 400};font-style:${s?.i ? 'italic' : 'normal'}`;
    brBox.textContent = para;
    const n = brBox.firstChild as Text, g = document.createRange(), half = lineBox({ ...s, font: s?.font ?? def.name, size }) / 2 || 6;
    const top = (i: number) => { g.setStart(n, i); g.setEnd(n, i + 1); const q = g.getClientRects(); return q.length ? q[q.length - 1].top : NaN; };
    const lines: string[] = []; let a = 0;
    while (a < para.length && lines.length < 2000) {
      const t = top(a); let lo = a, hi = para.length - 1;
      while (lo < hi) { const m = (lo + hi + 1) >> 1, y = top(m); if (Number.isNaN(y) || y - t < half) lo = m; else hi = m - 1; }
      lines.push(para.slice(a, lo + 1).replace(/ +$/, '')); a = lo + 1;
    }
    if (brMemo.size > 5000) brMemo.clear();
    brMemo.set(k, lines); out.push(...lines);
  }
  if (brBox) brBox.textContent = '';
  return out;
}
