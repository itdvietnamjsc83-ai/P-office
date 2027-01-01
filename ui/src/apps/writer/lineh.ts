/* =====================================================================
   Giãn dòng theo cách tính của Word
   "Dòng đơn" của Word = chiều cao tự nhiên của phông (ascent + descent + line gap),
   không bằng cỡ chữ. Writer lưu giãn dòng bội số theo đơn vị của Word
   (line-height: calc(var(--lhf) * N)), --lhf là hệ số của phông tài liệu.
   ===================================================================== */

/** Hệ số dòng đơn / cỡ chữ của các phông thông dụng (theo số đo hhea/OS2 của phông) */
const FACTORS: Record<string, number> = {
  // (winAscent + winDescent + external leading) / unitsPerEm – đo lại trên PDF Word 22/12/2026 (tệp mẫu 01-phong-chu, 12 phông)
  'times new roman': 1.15, 'liberation serif': 1.15, 'tinos': 1.15,
  arial: 1.15, 'liberation sans': 1.15, arimo: 1.15, helvetica: 1.15,
  calibri: 1.2207, 'calibri light': 1.2207, carlito: 1.2207,
  cambria: 1.1714, caladea: 1.1714, aptos: 1.2, 'aptos display': 1.2,
  tahoma: 1.207, verdana: 1.2153, 'segoe ui': 1.3301, 'courier new': 1.1328, 'liberation mono': 1.1328, cousine: 1.1328,
  georgia: 1.1426, gelasio: 1.1426, garamond: 1.1963, 'book antiqua': 1.2246, 'palatino linotype': 1.3174, 'tex gyre pagella': 1.3174, 'century gothic': 1.23,
  'trebuchet ms': 1.16, consolas: 1.17, 'noto sans': 1.36, 'noto serif': 1.36, roboto: 1.17, 'open sans': 1.36,
};
/** Giãn dòng thừa hưởng từ tài liệu nhưng tính theo phông của chính đoạn (--lhf đặt tại đoạn) */
export const LH_OWN = 'calc(var(--lh, 1.25) * var(--lhf))';
/** đoạn vừa đổi phông theo kiểu hoặc phông mặc định: lần chia trang tới phải tính lại chiều cao dòng theo phông mới */
export const fontTouched = new Set<HTMLElement>();
/** Bỏ giãn dòng trực tiếp; chiều cao dòng theo phông của đoạn tính lại ở lần chia trang tới */
export function dropLineHeight(b: HTMLElement) {
  for (const k of ['line-height', '--lhf', '--lfa', '--lfd', '--lwa']) b.style.removeProperty(k);
  fontTouched.add(b);
}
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
// các phông dưới: winAscent/winDescent của phông (lineGap 0); Georgia, Garamond theo số đo trên PDF Word (Mac) 22/12/2026
vm(['cambria', 'caladea'], 1946, 453, 0);
vm(['tahoma'], 2049, 423, 0);
vm(['verdana'], 2059, 430, 0);
vm(['segoe ui'], 2210, 514, 0);
vm(['georgia', 'gelasio'], 1890, 450, 0);
vm(['garamond'], 1950, 500, 0);
vm(['book antiqua'], 1912, 596, 0);
vm(['palatino linotype', 'tex gyre pagella'], 2109, 589, 0);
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
