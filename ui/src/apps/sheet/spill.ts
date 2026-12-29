/* Chữ tràn sang ô trống bên cạnh (Excel): căn trái tràn phải, căn phải tràn trái, căn giữa tràn hai phía; dừng ở ô có nội dung và ô gộp.
   Dùng chung cho lưới và bản in để hai nơi hiện giống nhau. */
import { textWidth } from './fit';
import type { Style } from './model';

/** bề rộng lề trong hai bên và đường kẻ của ô trên lưới (px) – bản in dùng đúng số này để chữ xuống dòng cùng chỗ */
export const CELL_IN = 10;
export interface Spill { /** phần lấn sang trái, bề rộng cả khung, khoảng đẩy chữ trong khung (px) */ l: number; w: number; m: number }
/** ô này có thể tràn chữ không (chữ một dòng, không gộp, không xoay…) */
export const canSpill = (s: Style | undefined) => !s?.wrap && !s?.shrink && !s?.rot && !s?.va && s?.fmt !== 'checkbox'
  && (!s?.align || s.align === 'left' || s.align === 'right' || s.align === 'center') && s?.valign !== 'justify' && s?.valign !== 'dist';
export function spillOf(text: string, s: Style | undefined, c: number, colW: (c: number) => number, free: (c: number) => boolean, lo = 0, hi = 1e9): Spill | null {
  const w = colW(c), size = s?.size ?? 11;
  if (w <= 0 || text.length * Math.max(size, 11) * 1.4 + CELL_IN <= w) return null; // lọc nhanh bằng cận trên
  const need = Math.ceil(textWidth(text.replace(/\n/g, ' '), s)) + (s?.indent ? s.indent * 10 : 0) + CELL_IN;
  if (need <= w) return null;
  const more = need - w, a = s?.align ?? 'left', wantL = a === 'right' ? more : a === 'center' ? more / 2 : 0, wantR = a === 'left' ? more : a === 'center' ? more / 2 : 0;
  let l = 0, r = 0;
  for (let k = c - 1; k >= Math.max(lo, c - 60) && l < wantL && free(k); k--) l += colW(k);
  for (let k = c + 1; k < Math.min(hi, c + 60) && r < wantR && free(k); k++) r += colW(k);
  if (!l && !r) return null;
  return { l, w: l + w + r, m: l - wantL };
}
