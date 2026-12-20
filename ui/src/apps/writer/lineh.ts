/* =====================================================================
   Giãn dòng theo cách tính của Word
   "Dòng đơn" của Word = chiều cao tự nhiên của phông (ascent + descent + line gap),
   không bằng cỡ chữ. Writer lưu giãn dòng bội số theo đơn vị của Word
   (line-height: calc(var(--lhf) * N)), --lhf là hệ số của phông tài liệu.
   ===================================================================== */

/** Hệ số dòng đơn / cỡ chữ của các phông thông dụng (theo số đo hhea/OS2 của phông) */
const FACTORS: Record<string, number> = {
  'times new roman': 1.15, 'liberation serif': 1.15, 'tinos': 1.15,
  arial: 1.15, 'liberation sans': 1.15, arimo: 1.15, helvetica: 1.15,
  calibri: 1.22, 'calibri light': 1.22, carlito: 1.22,
  cambria: 1.17, caladea: 1.17, aptos: 1.2, 'aptos display': 1.2,
  tahoma: 1.21, verdana: 1.22, 'segoe ui': 1.33, 'courier new': 1.13, 'liberation mono': 1.13, cousine: 1.13,
  georgia: 1.14, garamond: 1.12, 'book antiqua': 1.17, 'palatino linotype': 1.17, 'century gothic': 1.23,
  'trebuchet ms': 1.16, consolas: 1.17, 'noto sans': 1.36, 'noto serif': 1.36, roboto: 1.17, 'open sans': 1.36,
};
export const DEFAULT_LHF = 1.15;

export function fontLineFactor(font?: string | null): number {
  if (!font) return DEFAULT_LHF;
  const f = font.split(',')[0].replace(/["']/g, '').trim().toLowerCase();
  return FACTORS[f] ?? DEFAULT_LHF;
}

/**
 * Số đo dọc của phông (tỉ lệ cỡ chữ) cho vị trí chữ TRONG dòng (styles.css): a, d = ascent/descent trình duyệt dùng (Windows
 * DirectWrite, Linux FreeType: winAscent/winDescent – bằng hhea ở các phông này; trình duyệt làm tròn từng giá trị ra điểm ảnh),
 * w = chân chữ dòng đơn của Word cách đỉnh dòng = winAscent + external leading (phần lineGap thừa của hhea nằm TRÊN chữ).
 * Đo trên PDF Word: Times 13 pt chân chữ cách đỉnh dòng 16,25 px = (1825 + 87) / 2048 em.
 */
const VMETRICS: Record<string, { a: number; d: number; w: number }> = {};
const vm = (names: string[], a: number, d: number, gap: number, upm = 2048) => names.forEach((n) => { VMETRICS[n] = { a: a / upm, d: d / upm, w: (a + gap) / upm }; });
vm(['times new roman', 'liberation serif', 'tinos'], 1825, 443, 87);
vm(['arial', 'liberation sans', 'arimo', 'helvetica'], 1854, 434, 67);
vm(['calibri', 'calibri light', 'carlito'], 1950, 550, 0);
vm(['courier new', 'liberation mono', 'cousine'], 1705, 615, 0);
export function fontVMetrics(font?: string | null) {
  if (!font) return undefined;
  return VMETRICS[font.split(',')[0].replace(/["']/g, '').trim().toLowerCase()];
}
const r4 = (n: number) => Math.round(n * 10000) / 10000;
/** biến CSS --lfa/--lfd/--lwa của số đo dọc */
export const vmetricVars = (m: { a: number; d: number; w: number }): Record<string, string> => ({ '--lfa': String(r4(m.a)), '--lfd': String(r4(m.d)), '--lwa': String(r4(m.w)) });

const r3 = (n: number) => Math.round(n * 1000) / 1000;

/** Giá trị CSS cho giãn dòng bội số N (đơn vị Word) */
export const lhCss = (n: number) => `calc(var(--lhf) * ${r3(n)})`;

/**
 * line-height nội tuyến → bội số theo Word (null nếu không phải bội số):
 * calc(var(--lhf) * N) → N; số trơn (nội dung cũ/dán vào, đơn vị CSS) → N / hệ số phông
 */
export function lhWord(v: string | null | undefined, lhf = DEFAULT_LHF): number | null {
  if (!v) return null;
  const s = v.trim();
  const m = s.match(/^calc\(\s*var\(--lhf[^)]*\)\s*\*\s*([\d.]+)\s*\)$/);
  if (m) return +m[1];
  if (/^[\d.]+$/.test(s)) return r3(+s / (lhf || DEFAULT_LHF));
  return null;
}
