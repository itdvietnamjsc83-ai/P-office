/* =====================================================================
   CSS dùng chung cho định dạng ô (lưới, bản in, ô mẫu Kiểu ô, hộp thoại Định dạng ô):
   13 kiểu đường viền của Excel, đường chéo, mẫu tô (pattern), gạch chân/gạch ngang, chỉ số trên/dưới, xoay chữ.
   ===================================================================== */
import type { BorderK, PatternK, Style } from './model';
import { gradImage } from './gradient';

/** độ dày + kiểu CSS gần nhất của từng kiểu viền Excel (CSS không có nét gạch-chấm → dùng nét đứt) */
const BORDER_CSS: Record<BorderK, [number, string]> = {
  hair: [1, 'dotted'], dotted: [1, 'dotted'], dashDotDot: [1, 'dashed'], dashDot: [1, 'dashed'], dashed: [1, 'dashed'], thin: [1, 'solid'],
  mediumDashDotDot: [2, 'dashed'], slantDashDot: [2, 'dashed'], mediumDashDot: [2, 'dashed'], mediumDashed: [2, 'dashed'], medium: [2, 'solid'], thick: [3, 'solid'], double: [3, 'double'],
};
/** độ dày (px) của kiểu viền; dữ liệu cũ không rõ kiểu coi như nét mảnh */
export const borderWidth = (k?: BorderK) => (k ? (BORDER_CSS[k] ?? BORDER_CSS.thin)[0] : 0);
/** giá trị CSS border cho một cạnh (undefined = không viền) */
export function borderCss(k?: BorderK, col?: string): string | undefined {
  if (!k) return undefined;
  const [w, st] = BORDER_CSS[k] ?? BORDER_CSS.thin;
  return `${w}px ${st} ${col ?? '#111'}`;
}
/** nét vẽ SVG (độ dày, dasharray) để vẽ mẫu đường viền đúng như danh sách Kiểu đường của Excel */
export const BORDER_DASH: Record<BorderK, [number, string]> = {
  hair: [1, '1 1'], dotted: [1, '1 2'], dashDotDot: [1, '6 2 1 2 1 2'], dashDot: [1, '6 2 1 2'], dashed: [1, '3 1'], thin: [1, ''],
  mediumDashDotDot: [2, '7 2 2 2 2 2'], slantDashDot: [2, '8 2 3 2'], mediumDashDot: [2, '8 3 2 3'], mediumDashed: [2, '7 3'], medium: [2, ''], thick: [3, ''], double: [1, ''],
};

/* ---------- mẫu tô (Pattern Style của Excel) ---------- */
/** thứ tự như danh sách Kiểu mẫu của Excel (sau ô Đặc) */
export const PATTERNS: [PatternK, string][] = [
  ['darkGray', 'Xám 75%'], ['mediumGray', 'Xám 50%'], ['lightGray', 'Xám 25%'], ['gray125', 'Xám 12,5%'], ['gray0625', 'Xám 6,25%'],
  ['darkHorizontal', 'Sọc ngang'], ['darkVertical', 'Sọc dọc'], ['darkDown', 'Sọc chéo ngược'], ['darkUp', 'Sọc chéo'], ['darkGrid', 'Lưới chéo'], ['darkTrellis', 'Lưới chéo dày'],
  ['lightHorizontal', 'Sọc ngang mảnh'], ['lightVertical', 'Sọc dọc mảnh'], ['lightDown', 'Sọc chéo ngược mảnh'], ['lightUp', 'Sọc chéo mảnh'], ['lightGrid', 'Lưới ngang mảnh'], ['lightTrellis', 'Lưới chéo mảnh'],
];
const md = (a: number, n: number) => ((a % n) + n) % n;
/** điểm ảnh bật của ô mẫu (kích thước n×n) */
const PAT_FN: Record<PatternK, [number, (x: number, y: number) => boolean]> = {
  darkGray: [2, (x, y) => !(x === 0 && y === 1)], mediumGray: [2, (x, y) => x === y], lightGray: [2, (x, y) => x === 0 && y === 0],
  gray125: [4, (x, y) => (x === 0 && y === 0) || (x === 2 && y === 2)], gray0625: [4, (x, y) => x === 0 && y === 0],
  darkHorizontal: [4, (_x, y) => y < 2], darkVertical: [4, (x) => x < 2],
  darkDown: [4, (x, y) => md(x - y, 4) < 2], darkUp: [4, (x, y) => md(x + y, 4) < 2],
  darkGrid: [4, (x, y) => (Math.floor(x / 2) + Math.floor(y / 2)) % 2 === 0], darkTrellis: [4, (x, y) => md(x - y, 4) < 2 || md(x + y, 4) < 2],
  lightHorizontal: [4, (_x, y) => y === 0], lightVertical: [4, (x) => x === 0],
  lightDown: [4, (x, y) => md(x - y, 4) === 0], lightUp: [4, (x, y) => md(x + y, 4) === 0],
  lightGrid: [4, (x, y) => x === 0 || y === 0], lightTrellis: [4, (x, y) => md(x - y, 4) === 0 || md(x + y, 4) === 0],
};
const PAT_CACHE = new Map<string, string>();
/** ảnh nền CSS của mẫu tô với màu mẫu (nền = màu tô của ô) */
export function patternImage(p: PatternK, color = '#000000'): string {
  const key = p + color;
  const hit = PAT_CACHE.get(key); if (hit) return hit;
  const [n, on] = PAT_FN[p] ?? PAT_FN.gray125;
  let d = '';
  for (let y = 0; y < n; y++) for (let x = 0; x < n; x++) if (on(x, y)) d += `M${x} ${y}h1v1h-1z`;
  const svg = `<svg xmlns='http://www.w3.org/2000/svg' width='${n}' height='${n}' shape-rendering='crispEdges'><path d='${d}' fill='${color}'/></svg>`;
  const url = `url("data:image/svg+xml,${svg.replace(/#/g, '%23').replace(/</g, '%3C').replace(/>/g, '%3E')}")`;
  PAT_CACHE.set(key, url);
  return url;
}
/** ảnh nền đường chéo (vẽ trên nền/mẫu tô) */
function diagImage(k: BorderK, col: string, down: boolean): string {
  const w = Math.max(0.6, borderWidth(k) / 2);
  // "to top right": các đường màu song song với đường chéo trên trái → dưới phải (chéo xuống), và ngược lại
  return `linear-gradient(${down ? 'to top right' : 'to bottom right'}, transparent calc(50% - ${w}px), ${col} calc(50% - ${w}px), ${col} calc(50% + ${w}px), transparent calc(50% + ${w}px))`;
}
/** background-image của ô: đường chéo (trên) + mẫu tô hoặc tô chuyển màu (dưới) */
export function cellBgImage(s?: Style): string | undefined {
  if (!s) return undefined;
  const out: string[] = [];
  if (s.dgD) out.push(diagImage(s.dgD, s.dgC ?? '#111', true));
  if (s.dgU) out.push(diagImage(s.dgU, s.dgC ?? '#111', false));
  if (s.grad) out.push(gradImage(s.grad));
  else if (s.pat) out.push(patternImage(s.pat, s.patC ?? '#000000'));
  return out.length ? out.join(',') : undefined;
}
/** text-decoration của ô: gạch chân (đơn/kép/kế toán) và gạch ngang */
export function textDeco(s?: Style): { textDecorationLine?: string; textDecorationStyle?: 'double'; textUnderlineOffset?: string } {
  if (!s?.u && !s?.strike) return {};
  const line = [s.u ? 'underline' : '', s.strike ? 'line-through' : ''].filter(Boolean).join(' ');
  return {
    textDecorationLine: line,
    ...(s.u && (s.ul === 'double' || s.ul === 'dacc') ? { textDecorationStyle: 'double' as const } : {}),
    ...(s.u && (s.ul === 'acc' || s.ul === 'dacc') ? { textUnderlineOffset: '3px' } : {}),
  };
}
/** CSS nội dung chữ trong ô (span bên trong): xoay, chữ xếp dọc, chỉ số trên/dưới */
export function innerTextCss(s?: Style): Record<string, string> | null {
  if (!s) return null;
  const o: Record<string, string> = {};
  if (s.va) { o.verticalAlign = s.va === 'sup' ? 'super' : 'sub'; o.fontSize = '0.7em'; o.lineHeight = '0'; } // lineHeight 0: chỉ số không đẩy hàng cao lên (lưới, bản in cùng chiều cao ở mọi mức phóng)
  if (s.rot === 255) { o.writingMode = 'vertical-lr'; o.textOrientation = 'upright'; o.display = 'inline-block'; o.whiteSpace = 'pre'; }
  else if (s.rot) { o.display = 'inline-block'; o.transform = `rotate(${-s.rot}deg)`; o.whiteSpace = 'pre'; }
  return Object.keys(o).length ? o : null;
}
/** chuỗi CSS (cho bản in HTML) từ đối tượng kiểu React */
export const cssText = (o: Record<string, string | number | undefined>) => Object.entries(o).filter(([, v]) => v !== undefined && v !== '').map(([k, v]) => `${k.replace(/[A-Z]/g, (m) => '-' + m.toLowerCase())}:${v}`).join(';');
