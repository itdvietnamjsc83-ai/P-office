/* =====================================================================
   Tự vừa kích thước ô (Sheet): đo chữ thật bằng canvas theo phông, cỡ, đậm/nghiêng
   của từng ô – thay cho ước lượng "số ký tự × 7,4 px" (góp ý chạy thử 1.0.0:
   chọn vùng/cả trang rồi bấm đúp đường chia cột/hàng → vừa khít dữ liệu).
   ===================================================================== */
import type { Style } from './model';

/** Cỡ chữ mặc định của lưới (.cells: Arial 12,5 px) */
export const BASE_PX = 12.5;
/** Lề trong của ô: padding 5 px mỗi bên + viền + 2 px để chữ không chạm viền */
export const CELL_PAD_X = 14;
/** Lề trên/dưới của ô khi tính chiều cao hàng */
export const CELL_PAD_Y = 8;

let ctx: CanvasRenderingContext2D | null | undefined;
const cache = new Map<string, number>();

export const fontPx = (s?: Style) => (s?.size ? (s.size * 96) / 72 : BASE_PX);
const fontOf = (s?: Style) => `${s?.i ? 'italic ' : ''}${s?.b ? '700 ' : '400 '}${fontPx(s).toFixed(2)}px ${s?.font ? `"${s.font}", ` : ''}Arial, sans-serif`;
/** Chiều cao một dòng chữ (px) theo cỡ chữ */
export const lineHeight = (s?: Style) => Math.round(fontPx(s) * 1.25);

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
  return Math.ceil(longest + CELL_PAD_X + (s?.indent ?? 0) * 10 + extra);
}

/** Số dòng khi xuống dòng trong độ rộng w (ngắt theo từ, từ quá dài thì ngắt theo ký tự) */
export function wrapLines(t: string, s: Style | undefined, w: number): number {
  const avail = Math.max(8, w - CELL_PAD_X - (s?.indent ?? 0) * 10);
  let n = 0;
  for (const para of t.split('\n')) {
    const words = para.split(/(\s+)/).filter((x) => x.length);
    let line = 0, lines = 1;
    for (const wd of words) {
      const ww = textWidth(wd, s);
      if (/^\s+$/.test(wd)) { line += ww; continue; }
      if (line > 0 && line + ww > avail) { lines++; line = 0; }
      if (ww > avail) { lines += Math.floor(ww / avail); line = ww % avail; }
      else line += ww;
    }
    n += lines;
  }
  return Math.max(1, n);
}

/** Chiều cao hàng cần cho một ô (px) */
export function cellHeightNeed(t: string, s: Style | undefined, colWidth: number): number {
  const lines = s?.wrap ? wrapLines(t, s, colWidth) : 1;
  return lines * lineHeight(s) + CELL_PAD_Y;
}
