/* Hình minh họa các cách bố trí hình với chữ (hộp Bố trí): mỗi ô là một trang thu nhỏ vẽ đúng kết quả nhận được trên trang thật. */
import type { ReactNode } from 'react';

export type WrapCard = { key: string; wrap: string; side?: 'left' | 'right'; name: string; tip: string };
export const WRAP_CARDS: WrapCard[] = [
  { key: 'inline', wrap: 'inline', name: 'Cùng dòng với chữ', tip: 'Hình nằm trong dòng như một chữ cái lớn, đi theo chữ khi gõ thêm. Căn trái, giữa, phải theo đoạn chứa hình.' },
  { key: 'left', wrap: 'square', side: 'left', name: 'Hình bên trái, chữ bên phải', tip: 'Hình sát lề trái, chữ chạy thẳng mép bên phải hình rồi tràn hết dòng ở dưới, như trình bày báo.' },
  { key: 'right', wrap: 'square', side: 'right', name: 'Hình bên phải, chữ bên trái', tip: 'Hình sát lề phải, chữ chạy thẳng mép bên trái hình rồi tràn hết dòng ở dưới, như trình bày báo.' },
  { key: 'topBottom', wrap: 'topBottom', name: 'Chữ ở trên và dưới', tip: 'Hình chiếm riêng một khoảng, không có chữ ở hai bên.' },
  { key: 'tight', wrap: 'tight', name: 'Chữ ôm theo viền hình', tip: 'Chữ chạy sát đường viền thật của hình tròn, hình thoi, sơ đồ. Hình chữ nhật và ảnh thì giống kiểu chữ thẳng mép.' },
  { key: 'through', wrap: 'through', name: 'Chữ vào cả chỗ trống trong hình', tip: 'Như kiểu ôm theo viền, thêm chữ ở khoảng trống bên trong hình khi mở bằng Word. Trên P.Office chữ ôm theo viền ngoài.' },
  { key: 'behind', wrap: 'behind', name: 'Hình nằm sau chữ', tip: 'Hình làm nền, chữ viết đè lên trên và không chạy tránh hình.' },
  { key: 'front', wrap: 'front', name: 'Hình che lên chữ', tip: 'Hình nằm trên chữ, phần chữ dưới hình bị che. Kéo hình tới chỗ bất kỳ trên trang.' },
];

const W = 108, H = 78, A = 9, B = 99, T = '#4b5563';
const ROWS = [10, 18.3, 26.6, 34.9, 43.2, 51.5, 59.8, 68.1];
const line = (x1: number, x2: number, y: number, c = T) => <line key={`${x1}-${y}`} x1={x1} x2={x2} y1={y} y2={y} stroke={c} strokeWidth={2.4} strokeLinecap="round" />;
const rows = (from: number, to: number, x1 = A, x2 = B) => ROWS.slice(from, to).map((y) => line(x1, x2, y));
/** ảnh phong cảnh: nhìn là biết đó là hình, không lẫn với chữ */
const pic = (x: number, y: number, w: number, h: number, op = 1) => (
  <g opacity={op}>
    <rect x={x} y={y} width={w} height={h} rx={1.5} fill="#bfdbfe" stroke="#1d4ed8" strokeWidth={1.3} />
    <circle cx={x + w * 0.74} cy={y + h * 0.28} r={Math.min(w, h) * 0.12} fill="#f59e0b" />
    <path d={`M${x + 1} ${y + h - 1}L${x + w * 0.34} ${y + h * 0.42}L${x + w * 0.56} ${y + h * 0.72}L${x + w * 0.7} ${y + h * 0.56}L${x + w - 1} ${y + h - 1}Z`} fill="#16a34a" />
  </g>
);
const CX = 31, CY = 39, R = 19;
const arc = (y: number, gap: number) => { const d = Math.abs(y - CY), r = R + gap; return d >= r ? null : CX + Math.sqrt(r * r - d * d); };
const hug = ROWS.map((y) => line(Math.max(A, (arc(y, 5) ?? A) + 1), B, y));
const DEMO: Record<string, ReactNode> = {
  inline: <>{rows(0, 2)}{line(A, 31, 43.2)}{pic(36, 24, 28, 20.5)}{line(69, B, 43.2)}{rows(5, 8)}</>,
  left: <>{rows(0, 1)}{pic(A, 16, 40, 31)}{rows(1, 5, 56)}{rows(5, 8)}</>,
  right: <>{rows(0, 1)}{pic(B - 40, 16, 40, 31)}{rows(1, 5, A, 52)}{rows(5, 8)}</>,
  topBottom: <>{rows(0, 2)}{pic(33, 23.5, 42, 31)}{rows(6, 8)}</>,
  tight: <>{hug}<circle cx={CX} cy={CY} r={R} fill="#bfdbfe" stroke="#1d4ed8" strokeWidth={1.3} /></>,
  through: <>{hug}<circle cx={CX} cy={CY} r={R - 3} fill="none" stroke="#1d4ed8" strokeWidth={6} />{line(24, 38, 34.9)}{line(24, 38, 43.2)}</>,
  behind: <>{pic(22, 14, 64, 48, 0.5)}{rows(0, 8)}</>,
  front: <>{rows(0, 8)}{pic(26, 17, 56, 40)}</>,
};
export const WrapDemo = ({ k }: { k: string }) => (
  <svg className="wrap-demo" viewBox={`0 0 ${W} ${H}`} aria-hidden="true"><rect x={0.7} y={0.7} width={W - 1.4} height={H - 1.4} rx={3} fill="#fff" stroke="#94a3b8" strokeWidth={1.2} />{DEMO[k]}</svg>
);
