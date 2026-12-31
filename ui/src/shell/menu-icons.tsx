import type { ReactNode } from 'react';
import { ListOrdered,
  Scissors, Copy, ClipboardPaste, ClipboardPen, ClipboardCheck, ClipboardType, Type, Pilcrow, MessageSquarePlus, Link, Trash2, Eraser, BetweenVerticalStart, BetweenVerticalEnd,
  BetweenHorizontalStart, BetweenHorizontalEnd, TableCellsMerge, TableCellsSplit, Scaling, BringToFront, SendToBack, Group, Ungroup, ListTree,
  RotateCw, RotateCcw, FlipVertical2, FlipHorizontal2, Settings2, AlignStartVertical, AlignCenterVertical, AlignEndVertical,
  AlignStartHorizontal, AlignCenterHorizontal, AlignEndHorizontal, AlignHorizontalDistributeCenter, AlignVerticalDistributeCenter,
  IndentIncrease, IndentDecrease, Lightbulb, FolderOpen, Images, Calendar, Table, RefreshCw, MessageSquareX, MessageSquareDashed,
  MessagesSquare, Users, UserRound, Lock, LockOpen, Eye, EyeOff, MessageSquare, PencilLine, FileDiff, GitMerge, ZoomIn, ZoomOut, Search,
  CopyPlus, Grid3x3, Crosshair, FolderPlus, FolderPen, FolderMinus, FolderX, FolderUp, FolderDown, ChevronsDownUp, ChevronsUpDown,
  ListRestart, ListEnd, ListMinus, ListPlus, ListCheck, ArrowLeftFromLine, ArrowRightFromLine, ArrowUpFromLine, ArrowDownFromLine, Tag, Info, Palette, Star, Unlink, ExternalLink,
  type LucideIcon,
} from 'lucide-react';

/* =====================================================================
   Biểu tượng minh họa cho mục menu (phong cách Word/Excel: hình nhỏ 16 px
   bên trái nhãn). Hình vẽ tay bằng SVG cho các lệnh bố cục (viền, lề, cột,
   ngắt, đầu/chân trang…) để người dùng hình dung ngay kết quả.
   autoIcon(nhãn) tra biểu tượng theo nhãn – PopupMenu dùng khi mục menu
   không tự khai icon (khai icon: null để không có biểu tượng).
   ===================================================================== */

const D = '#1f2937'; // nét chính
const G = '#9aa3ae'; // dòng chữ minh họa
const LG = '#c3c9d1'; // nét chấm (viền chưa bật)
const A = 'var(--acc)';
const RED = '#dc2626';
const GREEN = '#16a34a';

const L = (C: LucideIcon, color?: string) => <C size={16} strokeWidth={1.36} color={color} />;
const S = (c: ReactNode, w = 16, h = 16) => <svg width={w} height={h} viewBox={`0 0 ${w} ${h}`} fill="none" aria-hidden>{c}</svg>;
const ln = (x1: number, y1: number, x2: number, y2: number, c = G, w = 0.8) => <line x1={x1} y1={y1} x2={x2} y2={y2} stroke={c} strokeWidth={w} strokeLinecap="round" />;
const tx = (t: string, x: number, y: number, size = 7, c = D, w = 700, anchor: 'middle' | 'start' | 'end' = 'middle') =>
  <text x={x} y={y} fontSize={size} fontWeight={w} fill={c} textAnchor={anchor} fontFamily="Arial, sans-serif">{t}</text>;
/** trang dọc (x 2.5–13.5, y 1–15) */
const page = (x = 2.5, y = 1, w = 11, h = 14) => <rect x={x} y={y} width={w} height={h} rx={0.8} fill="#fff" stroke={D} strokeWidth={0.8} />;
/** dòng chữ mờ trong khoảng [x1,x2], từ y1 tới y2 cách nhau step */
const lines = (x1: number, x2: number, y1: number, y2: number, step = 2, c = G) => {
  const out: ReactNode[] = [];
  for (let y = y1, i = 0; y <= y2 + 0.01; y += step, i++) out.push(<line key={i} x1={x1} y1={y} x2={i % 3 === 2 ? x1 + (x2 - x1) * 0.65 : x2} y2={y} stroke={c} strokeWidth={0.72} strokeLinecap="round" />);
  return out;
};

/** dấu phụ ở góc dưới phải: thêm, xóa, sửa, đi tới, cài đặt */
type Badge = 'plus' | 'x' | 'pen' | 'arrow' | 'gear';
const badge = (b?: Badge) => {
  if (!b) return null;
  const bg = <circle cx={12.2} cy={12.2} r={3.6} fill="#fff" stroke={b === 'x' ? RED : A} strokeWidth={0.8} />;
  const c = b === 'x' ? RED : A;
  const mark = b === 'plus' ? <path d="M12.2 10.3v3.8M10.3 12.2h3.8" stroke={c} strokeWidth={1.04} />
    : b === 'x' ? <path d="M10.9 10.9l2.6 2.6M13.5 10.9l-2.6 2.6" stroke={c} strokeWidth={1.04} />
      : b === 'pen' ? <path d="M10.6 13.8l.3-1.3 2.3-2.3 1 1-2.3 2.3z" fill={c} />
        : b === 'arrow' ? <path d="M10.4 12.2h3.4M12.6 10.9l1.3 1.3-1.3 1.3" stroke={c} strokeWidth={0.96} strokeLinecap="round" strokeLinejoin="round" />
          : <circle cx={12.2} cy={12.2} r={1.3} stroke={c} strokeWidth={1.04} />;
  return <>{bg}{mark}</>;
};

/* ---------- Viền (như menu Borders của Word) ---------- */
/** t/b/l/r: cạnh; h/v: viền trong ngang/dọc; d/u: chéo xuống/lên */
export const bd = (s: string) => S(<>
  <rect x={2.5} y={2.5} width={11} height={11} stroke={LG} strokeWidth={0.64} strokeDasharray="1 1" />
  <path d="M8 2.5v11M2.5 8h11" stroke={LG} strokeWidth={0.64} strokeDasharray="1 1" />
  {s.includes('t') && ln(2, 2.5, 14, 2.5, D, 1.28)}
  {s.includes('b') && ln(2, 13.5, 14, 13.5, D, 1.28)}
  {s.includes('l') && ln(2.5, 2, 2.5, 14, D, 1.28)}
  {s.includes('r') && ln(13.5, 2, 13.5, 14, D, 1.28)}
  {s.includes('h') && ln(2.5, 8, 13.5, 8, D, 1.12)}
  {s.includes('v') && ln(8, 2.5, 8, 13.5, D, 1.12)}
  {s.includes('d') && ln(2.5, 2.5, 13.5, 13.5, D, 0.96)}
  {s.includes('u') && ln(2.5, 13.5, 13.5, 2.5, D, 0.96)}
  {s.includes('2') && <rect x={4} y={4} width={8} height={8} stroke={D} strokeWidth={0.72} />}
</>);
/** đường kẻ ngang (Horizontal Line) */
export const hrIcon = S(<>{ln(3, 2.5, 13, 2.5)}{ln(3, 5, 10, 5)}{ln(1.5, 8, 14.5, 8, D, 1.6)}{ln(3, 11, 13, 11)}{ln(3, 13.5, 9, 13.5)}</>);
/** viền trang: trang có khung đôi */
export const pageBorderIcon = (b?: Badge) => S(<>{page()}<rect x={4} y={2.5} width={8} height={11} stroke={A} strokeWidth={0.72} /><rect x={5.2} y={3.7} width={5.6} height={8.6} stroke={A} strokeWidth={0.6} />{badge(b)}</>);
/** ô bảng tô màu – Viền và tô nền */
export const shadingIcon = S(<><rect x={2.5} y={2.5} width={11} height={11} fill="#dbeafe" stroke={D} strokeWidth={0.8} /><path d="M8 2.5v11M2.5 8h11" stroke={D} strokeWidth={0.64} /><path d="M10.5 9.5l3-3 1.5 1.5-3 3z" fill={A} /></>);

/* ---------- Trang: lề, hướng, khổ, cột ---------- */
const mk = (m: number) => 0.8 + m * 0.85;
/** lề trang (cm) – vùng chữ tô nhạt, khoảng lề phóng đại để thấy khác nhau */
export const marginsIcon = (t: number, b: number, l: number, r: number, gutter = 0, bg?: Badge) => {
  const x0 = 2.5, y0 = 1, w = 11, h = 14, it = mk(t) * 0.8, ib = mk(b) * 0.8, il = mk(l) * 0.75 + gutter * 0.9, ir = mk(r) * 0.75;
  return S(<>
    {page(x0, y0, w, h)}
    {gutter > 0 && <rect x={x0 + 0.5} y={y0 + 0.5} width={gutter * 0.9} height={h - 1} fill="#e5e7eb" />}
    <rect x={x0 + il} y={y0 + it} width={w - il - ir} height={h - it - ib} fill={A} fillOpacity={0.15} stroke={A} strokeWidth={0.7} strokeDasharray="1.2 0.8" />
    {badge(bg)}
  </>);
};
/** hướng trang */
export const orientIcon = (land: boolean) => land
  ? S(<>{page(1, 3.5, 14, 9)}{lines(3, 13, 5.5, 10.5, 2.5)}</>)
  : S(<>{page(3.5, 1, 9, 14)}{lines(5.5, 10.5, 3.5, 12.5, 2.2)}</>);
/** khổ giấy (mm) theo tỉ lệ thật: A3 to nhất, A5 nhỏ nhất */
export const paperIcon = (wmm: number, hmm: number, bg?: Badge) => {
  const k = 14.5 / 420, w = wmm * k, h = hmm * k, x = 8 - w / 2, y = 15.2 - h;
  return S(<>{page(x, y, w, h)}{h > 8 && lines(x + 1.5, x + w - 1.5, y + 2, y + h - 2, 2)}{badge(bg)}</>);
};
/** cột: n cột chữ, có/không đường phân cách */
export const colsIcon = (n: number, sep = false, bg?: Badge) => {
  const x1 = 3.8, x2 = 12.2, gap = 1.2, cw = (x2 - x1 - (n - 1) * gap) / n;
  return S(<>
    {page(1.8, 1, 12.4, 14)}
    {Array.from({ length: n }, (_, i) => <g key={i}>{lines(x1 + i * (cw + gap), x1 + i * (cw + gap) + cw, 3.2, 12.8, 1.6)}</g>)}
    {sep && Array.from({ length: n - 1 }, (_, i) => <line key={'s' + i} x1={x1 + (i + 1) * (cw + gap) - gap / 2} x2={x1 + (i + 1) * (cw + gap) - gap / 2} y1={2.8} y2={13.2} stroke={D} strokeWidth={0.64} />)}
    {badge(bg)}
  </>);
};
/** số dòng ở lề trái */
export const lineNumIcon = (kind: 'none' | 'continuous' | 'page' | 'section') => {
  const nums = kind === 'continuous' ? ['1', '2', '3', '4'] : kind === 'none' ? [] : ['1', '2', '1', '2'];
  return S(<>
    {[3, 6.3, 10.3, 13.6].map((y, i) => <g key={i}>{ln(6.5, y, i % 2 ? 12 : 14.5, y)}{nums[i] && tx(nums[i], 3.2, y + 1.9, 5, A, 700)}</g>)}
    {(kind === 'page' || kind === 'section') && <line x1={1} x2={15} y1={8.3} y2={8.3} stroke={D} strokeWidth={0.64} strokeDasharray={kind === 'section' ? '0.8 0.8' : '2 1'} />}
    {kind === 'none' && ln(1.5, 14.5, 5, 1.5, LG, 0.64)}
  </>);
};
/** gạch nối cuối dòng */
export const hyphenIcon = (on: boolean) => S(<>
  {ln(1.5, 3, on ? 12 : 13.5, 3)}{ln(1.5, 6.3, on ? 12 : 10, 6.3)}{ln(1.5, 9.7, on ? 12 : 14, 9.7)}{ln(1.5, 13, 8, 13)}
  {on && <>{ln(13, 3, 14.6, 3, A, 1.12)}{ln(13, 9.7, 14.6, 9.7, A, 1.12)}</>}
</>);

/* ---------- Giãn dòng, giãn đoạn ---------- */
/** giãn dòng v (1,0 … 3,0): khoảng cách giữa các dòng tăng theo v */
export const lineSpIcon = (v: number) => {
  const g = 1.4 + 1.85 * v, y0 = 8 - g;
  return S(<>
    {[0, 1, 2].map((i) => ln(6, y0 + i * g, i === 2 ? 11.5 : 14.5, y0 + i * g, D, 0.88))}
    <path d={`M2.8 ${y0 + 0.3}v${2 * g - 0.6}M1.4 ${y0 + 1.6}l1.4-1.4 1.4 1.4M1.4 ${y0 + 2 * g - 1.6}l1.4 1.4 1.4-1.4`} stroke={A} strokeWidth={0.8} strokeLinecap="round" strokeLinejoin="round" />
  </>);
};
/** thêm khoảng trước đoạn / bỏ khoảng sau đoạn */
export const paraSpIcon = (kind: 'before' | 'noAfter') => kind === 'before'
  ? S(<>{ln(6, 1.5, 14.5, 1.5, LG)}<path d="M3 2.5v5M1.6 4l1.4-1.5L4.4 4M1.6 6l1.4 1.5L4.4 6" stroke={A} strokeWidth={0.8} strokeLinecap="round" strokeLinejoin="round" />{ln(6, 9, 14.5, 9, D)}{ln(6, 11.5, 14.5, 11.5, D)}{ln(6, 14, 11, 14, D)}</>)
  : S(<>{ln(6, 2, 14.5, 2, D)}{ln(6, 4.5, 14.5, 4.5, D)}{ln(6, 7, 11, 7, D)}<path d="M3 8.5v2M1.6 9.8l1.4 1.4 1.4-1.4M3 15v-2M1.6 13.7l1.4-1.4 1.4 1.4" stroke={RED} strokeWidth={0.8} strokeLinecap="round" strokeLinejoin="round" />{ln(6, 12.5, 14.5, 12.5, LG)}</>);
/** giãn đoạn theo bộ thiết lập: trước/sau (pt), giãn dòng */
export const paraSetIcon = (before: number, after: number, lh: number) => {
  const g = 1.2 + lh * 1.25, pg = 0.8 + (before + after) * 0.17;
  const p1 = 1.5, p2 = p1 + g + pg + 0.6;
  return S(<>
    {ln(2, p1, 14, p1, D)}{ln(2, p1 + g, 10, p1 + g, D)}
    <rect x={1} y={p1 + g + 0.9} width={14} height={Math.max(0.6, pg - 0.6)} fill={A} fillOpacity={0.25} />
    {ln(2, p2 + 0.6, 14, p2 + 0.6, D)}{p2 + g + 0.6 < 15.5 && ln(2, p2 + g + 0.6, 11, p2 + g + 0.6, D)}
  </>);
};

/* ---------- Chữ ---------- */
export const caseIcon = (t: string) => S(tx(t, 8, 11.3, 8.2, D, 600));
/** đề mục H1…H9 */
export const headIcon = (n: number | string) => S(<>{tx('H', 5.4, 12.2, 10, A, 700)}{tx(String(n), 12.4, 13.5, 7.5, D, 700)}</>);
/** "Aa" theo phông (bộ phông của chủ đề) */
export const fontPairIcon = (head: string, body: string) => <span className="mi-font"><b style={{ fontFamily: head }}>A</b><i style={{ fontFamily: body }}>a</i></span>;
/** không màu: ô trắng có gạch chéo đỏ */
export const noColorIcon = S(<><rect x={2.5} y={2.5} width={11} height={11} fill="#fff" stroke={D} strokeWidth={0.8} />{ln(3, 13, 13, 3, RED, 1.04)}</>);
/** tự động (màu đen) */
export const autoColorIcon = S(<><rect x={2.5} y={2.5} width={11} height={11} rx={1} fill="#111827" /></>);
/** màu khác: bánh xe màu */
export const moreColorIcon = S(<>
  <path d="M8 8V2a6 6 0 0 1 6 6z" fill="#ef4444" /><path d="M8 8h6a6 6 0 0 1-6 6z" fill="#22c55e" />
  <path d="M8 8v6a6 6 0 0 1-6-6z" fill="#3b82f6" /><path d="M8 8H2a6 6 0 0 1 6-6z" fill="#facc15" />
  <circle cx={8} cy={8} r={2.2} fill="#fff" />
</>);

/* ---------- Danh sách, đánh số ---------- */
const bulletsG = (num: boolean) => <>{[3, 8, 13].map((y, i) => <g key={i}>{num ? tx(String(i + 1), 2.6, y + 2, 5, A, 700) : <circle cx={2.6} cy={y} r={1.2} fill={A} />}{ln(5.5, y, i === 2 ? 11 : 14.5, y, D)}</g>)}</>;
export const bulletDefIcon = S(<>{bulletsG(false)}{badge('pen')}</>);
export const numFmtIcon = S(<>{bulletsG(true)}{badge('pen')}</>);
export const numValueIcon = S(<>{tx('1', 3.2, 6.8, 6, G, 700)}<path d="M6 4.4h3.5M8.3 3l1.4 1.4-1.4 1.4" stroke={A} strokeWidth={0.8} strokeLinecap="round" strokeLinejoin="round" />{tx('5', 12.6, 6.8, 6, A, 700)}{ln(1.5, 10.5, 14.5, 10.5, D)}{ln(1.5, 13.5, 11, 13.5, D)}</>);
const multiG = <>{tx('1.', 1, 4.8, 4.8, A, 700, 'start')}{ln(6, 3.2, 14.5, 3.2, D)}{tx('1.1', 3, 9.3, 4.4, A, 700, 'start')}{ln(9, 7.7, 14.5, 7.7, D)}{tx('1.1.1', 5, 13.8, 3.8, A, 700, 'start')}{ln(12, 12.2, 14.5, 12.2, D)}</>;
export const multiIcon = (bg?: Badge) => S(<>{multiG}{badge(bg)}</>);
/** đánh số cột STT trong bảng */
export const tableNumIcon = S(<>
  <rect x={1.5} y={2} width={13} height={12} stroke={D} strokeWidth={0.8} /><path d="M5.5 2v12M1.5 6h13M1.5 10h13" stroke={D} strokeWidth={0.64} />
  {tx('1', 3.5, 9.4, 4, A, 700)}{tx('2', 3.5, 13.3, 4, A, 700)}{ln(7, 8, 13, 8)}{ln(7, 12, 12, 12)}
</>);

/* ---------- Bảng ---------- */
type TblMark = 'head' | 'row' | 'col' | 'all' | 'cell' | 'delRow' | 'delCol' | 'del' | 'draw' | 'dist' | 'fit' | 'gear' | 'caption';
/** bảng c cột × r hàng, có thể tô hàng/cột/ô và thêm dấu */
export const tableIcon = (c = 3, r = 3, mark?: TblMark) => {
  const x0 = 1.5, y0 = mark === 'caption' ? 1.5 : 2, W = 13, H = mark === 'caption' ? 9 : 12, cw = W / c, rh = H / r;
  const fill: ReactNode[] = [];
  const hi = (x: number, y: number, w: number, h: number, col = A, op = 0.35) => fill.push(<rect key={fill.length} x={x} y={y} width={w} height={h} fill={col} fillOpacity={op} />);
  if (mark === 'head') hi(x0, y0, W, rh, A, 0.6);
  if (mark === 'row' || mark === 'delRow') hi(x0, y0 + rh, W, rh, mark === 'delRow' ? RED : A, mark === 'delRow' ? 0.25 : 0.4);
  if (mark === 'col' || mark === 'delCol') hi(x0 + cw, y0, cw, H, mark === 'delCol' ? RED : A, mark === 'delCol' ? 0.25 : 0.4);
  if (mark === 'all') hi(x0, y0, W, H, A, 0.35);
  if (mark === 'cell') hi(x0 + cw, y0 + rh, cw, rh, A, 0.5);
  const grid: ReactNode[] = [];
  for (let i = 1; i < c; i++) grid.push(<line key={'c' + i} x1={x0 + i * cw} x2={x0 + i * cw} y1={y0} y2={y0 + H} stroke={D} strokeWidth={0.7} />);
  for (let i = 1; i < r; i++) grid.push(<line key={'r' + i} y1={y0 + i * rh} y2={y0 + i * rh} x1={x0} x2={x0 + W} stroke={D} strokeWidth={0.7} />);
  return S(<>
    {fill}{grid}<rect x={x0} y={y0} width={W} height={H} stroke={D} strokeWidth={0.8} />
    {mark === 'del' && <path d="M5 5.5l6 5M11 5.5l-6 5" stroke={RED} strokeWidth={1.2} strokeLinecap="round" />}
    {mark === 'delRow' && <path d="M6.5 6.8l3 2.4M9.5 6.8l-3 2.4" stroke={RED} strokeWidth={1.04} strokeLinecap="round" />}
    {mark === 'delCol' && <path d="M5.8 6.6l2.8 2.8M8.6 6.6l-2.8 2.8" stroke={RED} strokeWidth={1.04} strokeLinecap="round" />}
    {mark === 'dist' && <path d="M2.8 8h10.4M4.3 6.6L2.8 8l1.5 1.4M11.7 6.6L13.2 8l-1.5 1.4" stroke={A} strokeWidth={0.88} strokeLinecap="round" strokeLinejoin="round" />}
    {mark === 'fit' && <path d="M2.5 8h3.5M4.6 6.6L6 8 4.6 9.4M13.5 8H10M11.4 6.6L10 8l1.4 1.4" stroke={A} strokeWidth={0.88} strokeLinecap="round" strokeLinejoin="round" />}
    {mark === 'caption' && <>{ln(3, 13.2, 13, 13.2, A, 1.04)}{ln(4.5, 15, 11.5, 15, G, 0.72)}</>}
    {mark === 'draw' && badge('pen')}
    {mark === 'gear' && badge('gear')}
  </>);
};
/** chuyển văn bản thành bảng */
export const textToTableIcon = S(<>{ln(1, 3, 5.5, 3)}{ln(1, 6, 5.5, 6)}{ln(1, 9, 4.5, 9)}<path d="M6.5 6h2.4M8 4.8L9.2 6 8 7.2" stroke={A} strokeWidth={0.8} strokeLinecap="round" strokeLinejoin="round" /><rect x={10} y={2} width={5} height={9} stroke={D} strokeWidth={0.72} /><path d="M12.5 2v9M10 5h5M10 8h5" stroke={D} strokeWidth={0.6} /></>);

/* ---------- Ngắt trang, ngắt section ---------- */
export const breakIcon = (kind: 'page' | 'column' | 'wrap' | 'next' | 'continuous' | 'even' | 'odd') => {
  const brk = (y: number, dbl: boolean) => dbl
    ? <>{<line x1={0.8} x2={15.2} y1={y - 0.8} y2={y - 0.8} stroke={A} strokeWidth={0.64} strokeDasharray="1.2 0.8" />}{<line x1={0.8} x2={15.2} y1={y + 0.8} y2={y + 0.8} stroke={A} strokeWidth={0.64} strokeDasharray="1.2 0.8" />}</>
    : <line x1={0.8} x2={15.2} y1={y} y2={y} stroke={A} strokeWidth={0.8} strokeDasharray="1.6 1" />;
  switch (kind) {
    case 'page': case 'next':
      return S(<><path d="M3 6V1h10v5" fill="#fff" stroke={D} strokeWidth={0.8} />{lines(4.8, 11.2, 2.8, 4.8, 2)}{brk(8, kind === 'next')}<path d="M3 10v5h10v-5" fill="#fff" stroke={D} strokeWidth={0.8} />{lines(4.8, 11.2, 11.6, 13.2, 1.6)}</>);
    case 'column':
      return S(<>{lines(1.5, 6.8, 2.5, 6.5, 2, D)}{brk(8.3, false)}{lines(9.2, 14.5, 2.5, 13.5, 2.2, D)}<path d="M5 10.5c0 3 4 3 4.2-6.5M7.9 5.3l1.3-1.3 1.2 1.4" stroke={A} strokeWidth={0.72} strokeLinecap="round" strokeLinejoin="round" /></>);
    case 'wrap':
      return S(<><rect x={1.5} y={1.5} width={5.5} height={6} fill={A} fillOpacity={0.35} stroke={A} strokeWidth={0.64} />{ln(8.5, 2.5, 14.5, 2.5, D)}{ln(8.5, 5, 13, 5, D)}<path d="M13.6 5v2.5H9.5M10.7 6.3L9.5 7.5l1.2 1.2" stroke={A} strokeWidth={0.72} strokeLinecap="round" strokeLinejoin="round" />{ln(1.5, 11, 14.5, 11, D)}{ln(1.5, 13.8, 11, 13.8, D)}</>);
    case 'continuous':
      return S(<>{page(2.5, 1, 11, 14)}{lines(4.3, 11.7, 3, 5.6, 1.3)}{brk(8, true)}{lines(4.3, 11.7, 10.4, 13, 1.3)}</>);
    default:
      return S(<>{page(2.5, 1, 11, 14)}{brk(3, true)}{tx(kind === 'even' ? '2' : '1', 8, 12.6, 8, A, 700)}</>);
  }
};

/* ---------- Đầu trang, chân trang, số trang ---------- */
type HfKind = 'blank' | 'three' | 'right-rule' | 'center' | 'two' | 'band' | 'num' | 'xy' | 'title-num' | 'edit' | 'remove';
export const hfIcon = (part: 'hdr' | 'ftr', kind: HfKind) => {
  const top = part === 'hdr', y = top ? 3.2 : 12.8, ry = top ? 2 : 10.6;
  const body = top ? lines(4.3, 11.7, 7.5, 12.5, 2.2) : lines(4.3, 11.7, 3.2, 8.2, 2.2);
  const rule = (yy: number) => ln(3.5, yy, 12.5, yy, D, 0.64);
  let el: ReactNode = null;
  switch (kind) {
    case 'blank': el = <rect x={3.5} y={ry} width={9} height={3.2} stroke={A} strokeWidth={0.7} strokeDasharray="1 0.8" />; break;
    case 'three': el = <>{[3.5, 6.6, 9.7].map((x) => <rect key={x} x={x} y={ry + 0.4} width={2.8} height={2.4} stroke={A} strokeWidth={0.7} strokeDasharray="0.9 0.6" />)}</>; break;
    case 'right-rule': el = <>{ln(8, y, 12.5, y, A, 1.04)}{rule(top ? y + 1.6 : y - 1.6)}</>; break;
    case 'center': el = ln(5.5, y, 10.5, y, A, 1.04); break;
    case 'two': el = <>{ln(3.5, y, 6.5, y, A, 1.04)}{ln(9.5, y, 12.5, y, A, 1.04)}</>; break;
    case 'band': el = <rect x={2.5} y={top ? 1 : 11.6} width={11} height={3.4} fill={A} />; break;
    case 'num': el = <rect x={6.9} y={y - 1.1} width={2.2} height={2.2} fill={A} />; break;
    case 'xy': el = tx('1/2', 8, y + 1.6, 4.4, A, 700); break;
    case 'title-num': el = <>{ln(3.5, y, 8, y, A, 1.04)}<rect x={10.6} y={y - 1} width={1.9} height={2} fill={A} />{rule(top ? y + 1.6 : y - 1.6)}</>; break;
    case 'edit': case 'remove': el = <rect x={2.5} y={top ? 1 : 11.6} width={11} height={3.4} fill={A} fillOpacity={0.3} />; break;
  }
  return S(<>{page()}{body}{el}{kind === 'edit' && badge('pen')}{kind === 'remove' && badge('x')}</>);
};
/** vị trí số trang trên trang: t/b + l/c/r */
export const pageNumIcon = (pos: string, bg?: Badge) => {
  const y = pos[0] === 't' ? 2.2 : 11.6, x = pos[1] === 'l' ? 3.6 : pos[1] === 'r' ? 10.2 : 6.9;
  return S(<>{page()}{lines(4.3, 11.7, pos[0] === 't' ? 6 : 3.5, pos[0] === 't' ? 12.5 : 9.5, 2.2)}{pos.length > 1 && <rect x={x} y={y} width={2.2} height={2.2} fill={A} />}{pos === 'fmt' && tx('1', 8, 11, 7, A, 700)}{badge(bg)}</>);
};

/** Vị trí số trang tùy chỉnh: hai trang đối diện, số ở mép ngoài (in hai mặt, đóng quyển) */
export const pnPosIcon = S(<>
  <path d="M1 3.2h6.2v10.6H1zM8.8 3.2H15v10.6H8.8z" stroke={D} strokeWidth={0.72} strokeLinejoin="round" />
  <line x1={8} x2={8} y1={2.2} y2={14.8} stroke={A} strokeWidth={0.72} strokeDasharray="1 0.9" />
  <rect x={1.8} y={11.4} width={1.9} height={1.7} fill={A} /><rect x={12.3} y={11.4} width={1.9} height={1.7} fill={A} />
</>);

/* ---------- Mục lục, chú thích ---------- */
export const tocIcon = (levels: number, bg?: Badge) => {
  const lv = levels >= 3 ? [1, 2, 3, 1] : levels === 2 ? [1, 2, 2, 1] : [1, 1, 1, 1];
  return S(<>{lv.map((l, i) => { const y = 2.5 + i * 3.6, x = 1.5 + (l - 1) * 2.4; return <g key={i}>{ln(x, y, x + (l === 1 ? 6 : 4.5), y, l === 1 ? D : '#4b5563', l === 1 ? 1.3 : 1)}<line x1={x + (l === 1 ? 7 : 5.5)} x2={12.6} y1={y} y2={y} stroke={G} strokeWidth={0.64} strokeDasharray="0.4 1" />{ln(13.5, y, 14.6, y, D, 0.88)}</g>; })}{badge(bg)}</>);
};
export const imageCaptionIcon = S(<><rect x={2} y={1.5} width={12} height={9} rx={1} stroke={D} strokeWidth={0.8} /><circle cx={5.5} cy={4.6} r={1.2} fill={A} /><path d="M3 9.5l3.5-3 2 2 2-1.6 2.5 2.6" stroke={A} strokeWidth={0.72} strokeLinejoin="round" />{ln(3, 13.2, 13, 13.2, A, 1.04)}{ln(4.5, 15, 11.5, 15, G, 0.72)}</>);
export const listOfIcon = (what: 'table' | 'image') => S(<>
  {[3, 8, 13].map((y, i) => <g key={i}>{what === 'table' ? <><rect x={1.5} y={y - 1.6} width={3.6} height={3.2} stroke={A} strokeWidth={0.64} /><line x1={1.5} x2={5.1} y1={y} y2={y} stroke={A} strokeWidth={0.6} /></> : <rect x={1.5} y={y - 1.6} width={3.6} height={3.2} fill={A} fillOpacity={0.45} stroke={A} strokeWidth={0.6} />}{ln(6.5, y, 11.5, y, D)}{ln(13.2, y, 14.6, y, D)}</g>)}
</>);

/* ---------- Ngắt chữ quanh đối tượng ---------- */
type WrapKind = 'inline' | 'square' | 'tight' | 'through' | 'topBottom' | 'behind' | 'front' | 'right' | 'left' | 'more';
export const wrapIcon = (k: WrapKind) => {
  const img = (x: number, y: number, w: number, h: number, op = 0.45) => <rect x={x} y={y} width={w} height={h} fill={A} fillOpacity={op} stroke={A} strokeWidth={0.64} />;
  const full = (ys: number[], c = G) => ys.map((y) => <line key={y} x1={1} x2={15} y1={y} y2={y} stroke={c} strokeWidth={0.8} strokeLinecap="round" />);
  switch (k) {
    case 'inline': return S(<>{full([2.5, 14])}{ln(1, 10.5, 4.5, 10.5)}{img(5.3, 5.5, 5.4, 5)}{ln(11.5, 10.5, 15, 10.5)}</>);
    case 'square': return S(<>{full([2, 14])}{img(5.2, 4.8, 5.6, 6.4)}{[5.5, 8, 10.5].map((y) => <g key={y}>{ln(1, y, 4, y)}{ln(12, y, 15, y)}</g>)}</>);
    case 'tight': return S(<>{full([2, 14])}<path d="M8 4.6l3.4 3.4L8 11.4 4.6 8z" fill={A} fillOpacity={0.45} stroke={A} strokeWidth={0.64} />{ln(1, 5.5, 5.6, 5.5)}{ln(10.4, 5.5, 15, 5.5)}{ln(1, 8, 3.8, 8)}{ln(12.2, 8, 15, 8)}{ln(1, 10.5, 5.6, 10.5)}{ln(10.4, 10.5, 15, 10.5)}</>);
    case 'through': return S(<>{full([2, 14])}<path d="M8 4.6l3.4 6.8H4.6z" fill={A} fillOpacity={0.45} stroke={A} strokeWidth={0.64} />{ln(1, 6, 6.8, 6)}{ln(9.2, 6, 15, 6)}{ln(1, 9, 5.5, 9)}{ln(10.5, 9, 15, 9)}</>);
    case 'topBottom': return S(<>{full([1.8, 4])}{img(4.5, 5.6, 7, 4.8)}{full([12, 14.2])}</>);
    case 'behind': return S(<>{img(3.5, 3, 9, 10, 0.3)}{full([3.5, 6, 8.5, 11, 13.5], D)}</>);
    case 'front': return S(<>{full([3.5, 6, 8.5, 11, 13.5])}{img(3.5, 3, 9, 10, 0.85)}</>);
    case 'right': return S(<>{img(9.5, 3, 5.5, 7)}{[3.5, 6, 8.5].map((y) => ln(1, y, 8, y))}{full([11.5, 14])}</>);
    case 'left': return S(<>{img(1, 3, 5.5, 7)}{[3.5, 6, 8.5].map((y) => ln(8, y, 15, y))}{full([11.5, 14])}</>);
    default: return L(Settings2);
  }
};
/** đưa lên/xuống một lớp */
export const layerIcon = (up: boolean) => {
  const back = <rect x={1.5} y={1.5} width={8.5} height={8.5} rx={0.8} fill="#fff" stroke={G} strokeWidth={0.8} />;
  const front = <rect x={6} y={6} width={8.5} height={8.5} rx={0.8} fill={A} fillOpacity={up ? 0.85 : 0.35} stroke={A} strokeWidth={0.8} />;
  return S(up ? <>{back}{front}</> : <>{front}{back}</>);
};
/** căn theo trang / lề / các đối tượng đã chọn */
export const alignToIcon = (to: 'page' | 'margin' | 'selected') => to === 'selected'
  ? S(<><rect x={1.5} y={2} width={6} height={5} fill={A} fillOpacity={0.4} stroke={A} strokeWidth={0.64} /><rect x={7} y={9} width={7.5} height={5} fill={A} fillOpacity={0.4} stroke={A} strokeWidth={0.64} /><rect x={0.8} y={1.3} width={14.4} height={13.4} stroke={D} strokeWidth={0.7} strokeDasharray="1 1" /></>)
  : S(<>{page()}{to === 'margin' && <rect x={4.3} y={2.8} width={7.4} height={10.4} stroke={A} strokeWidth={0.7} strokeDasharray="1 0.8" />}<rect x={5.5} y={6} width={5} height={4} fill={A} fillOpacity={0.6} /></>);

/* ---------- Xem: đường lưới, ranh giới ---------- */
export const gridIcon = (kind: 'lines' | 'grid' | 'text' | 'fine' | 'coarse') => {
  if (kind === 'lines') return S(<>{page()}{[4, 6.5, 9, 11.5].map((y) => <line key={y} x1={2.5} x2={13.5} y1={y} y2={y} stroke={A} strokeWidth={0.7} />)}</>);
  if (kind === 'text') return S(<>{page()}{[4.5, 8, 11.5].map((y) => <g key={y}>{ln(4, y - 1, 10.5, y - 1, D, 0.96)}<line x1={2.5} x2={13.5} y1={y} y2={y} stroke={A} strokeWidth={0.7} /></g>)}</>);
  const n = kind === 'fine' ? 6 : kind === 'coarse' ? 3 : 4, st = 11 / n, out: ReactNode[] = [];
  for (let i = 1; i < n; i++) out.push(<line key={'h' + i} x1={2.5} x2={13.5} y1={2.5 + i * st} y2={2.5 + i * st} stroke={A} strokeWidth={0.6} />, <line key={'v' + i} y1={2.5} y2={13.5} x1={2.5 + i * st} x2={2.5 + i * st} stroke={A} strokeWidth={0.6} />);
  return S(<><rect x={2.5} y={2.5} width={11} height={11} fill="#fff" stroke={D} strokeWidth={0.8} />{out}</>);
};
export const boundsIcon = (kind: 'page' | 'para') => kind === 'page'
  ? S(<>{page()}<rect x={4.2} y={2.8} width={7.6} height={10.4} stroke={A} strokeWidth={0.64} strokeDasharray="1.2 0.8" />{lines(5.2, 10.8, 4.3, 11.8, 2.5)}</>)
  : S(<>{page()}<rect x={4} y={2.6} width={8} height={4.6} stroke={A} strokeWidth={0.64} strokeDasharray="1.2 0.8" />{lines(5, 11, 3.8, 6, 2.2)}<rect x={4} y={8.6} width={8} height={4.8} stroke={A} strokeWidth={0.64} strokeDasharray="1.2 0.8" />{lines(5, 11, 9.8, 12.2, 2.4)}</>);

/* ---------- Trang bìa, hình mờ ---------- */
export const coverIcon = (bg?: Badge) => S(<>{page()}<rect x={2.5} y={4} width={11} height={3.6} fill={A} fillOpacity={0.8} />{ln(4.5, 10.5, 11.5, 10.5)}{ln(5.5, 12.5, 10.5, 12.5)}{badge(bg)}</>);
export const watermarkIcon = (bg?: Badge) => S(<>{page()}{lines(4.3, 11.7, 3.5, 12.5, 2.2)}<path d="M4 12L12 4" stroke={A} strokeOpacity={0.6} strokeWidth={1.76} strokeLinecap="round" />{badge(bg)}</>);

/* ---------- Theo dõi thay đổi ---------- */
/** chấp nhận (dấu tích xanh) / từ chối (dấu nhân đỏ) + ý nghĩa phụ */
export const reviewIcon = (ok: boolean, extra: 'next' | 'one' | 'shown' | 'all' | 'stop') => {
  const c = ok ? GREEN : RED;
  const base = ok ? <path d="M1.8 7.2l2.6 2.6 5-5.2" stroke={c} strokeWidth={1.44} strokeLinecap="round" strokeLinejoin="round" />
    : <path d="M2.3 3.3l5.4 5.4M7.7 3.3L2.3 8.7" stroke={c} strokeWidth={1.44} strokeLinecap="round" />;
  const ex = extra === 'next' ? <path d="M9.5 12.5h5M12.8 10.8l1.7 1.7-1.7 1.7" stroke={D} strokeWidth={0.96} strokeLinecap="round" strokeLinejoin="round" />
    : extra === 'shown' ? <><path d="M8.8 12.5c1.6-2.4 4.6-2.4 6.2 0-1.6 2.4-4.6 2.4-6.2 0z" stroke={D} strokeWidth={0.72} /><circle cx={11.9} cy={12.5} r={0.9} fill={D} /></>
      : extra === 'all' ? <>{ok ? <path d="M7 12.2l2.2 2.2 5-5" stroke={c} strokeWidth={1.2} strokeLinecap="round" strokeLinejoin="round" /> : <path d="M9.6 9.6l4.6 4.6M14.2 9.6l-4.6 4.6" stroke={c} strokeWidth={1.2} strokeLinecap="round" />}</>
        : extra === 'stop' ? <rect x={10} y={10} width={4.5} height={4.5} rx={0.6} fill={D} /> : null;
  return S(<>{base}{ex}</>);
};
/** chèn và xóa (đánh dấu sửa đổi) */
export const insDelIcon = S(<>{tx('ab', 5, 7.5, 7, '#2563eb', 700)}{ln(1.5, 9, 8.5, 9, '#2563eb', 0.8)}{tx('cd', 11.5, 14, 7, RED, 700)}{ln(8.2, 11.6, 14.8, 11.6, RED, 0.8)}</>);
/** người rà soát với màu riêng */
export const reviewerIcon = (color: string) => <UserRound size={16} strokeWidth={1.6} color={color} />;

/* ---------- Trang chiếu ---------- */
type SlideKind = 'title' | 'content' | 'section' | 'two' | 'compare' | 'titleOnly' | 'blank' | 'caption' | 'picture' | 'vertical' | 'vtitle' | string;
/** hình thu nhỏ bố cục trang chiếu */
export const slideLayoutIcon = (k: SlideKind) => {
  const fr = <rect x={0.8} y={2.5} width={14.4} height={11} rx={0.8} fill="#fff" stroke={D} strokeWidth={0.72} />;
  const bar = (x: number, y: number, w: number, h: number, c = A, op = 0.85) => <rect x={x} y={y} width={w} height={h} fill={c} fillOpacity={op} />;
  const box = (x: number, y: number, w: number, h: number) => <rect x={x} y={y} width={w} height={h} stroke={G} strokeWidth={0.7} strokeDasharray="1 0.7" />;
  let el: ReactNode = null;
  switch (k) {
    case 'title': el = <>{bar(3, 5.6, 10, 2)}{bar(4.5, 9, 7, 1.2, G, 0.8)}</>; break;
    case 'section': el = <>{bar(2.5, 8, 11, 2)}{ln(2.5, 11.4, 9, 11.4, G, 0.72)}</>; break;
    case 'titleOnly': el = bar(2.2, 3.8, 11.6, 1.6); break;
    case 'blank': el = null; break;
    case 'two': el = <>{bar(2.2, 3.8, 11.6, 1.6)}{box(2.2, 6.4, 5.4, 5.8)}{box(8.4, 6.4, 5.4, 5.8)}</>; break;
    case 'compare': el = <>{bar(2.2, 3.8, 11.6, 1.4)}{bar(2.2, 6, 5.4, 0.9, G, 0.9)}{bar(8.4, 6, 5.4, 0.9, G, 0.9)}{box(2.2, 7.4, 5.4, 4.9)}{box(8.4, 7.4, 5.4, 4.9)}</>; break;
    case 'caption': el = <>{bar(2.2, 4, 4.5, 1.4)}{ln(2.2, 7, 6.7, 7, G, 0.64)}{ln(2.2, 8.6, 6.2, 8.6, G, 0.64)}{box(7.6, 4, 6.2, 8.2)}</>; break;
    case 'picture': el = <>{<rect x={2.4} y={3.8} width={11.2} height={5.8} fill={A} fillOpacity={0.3} />}{bar(2.4, 10.2, 7, 1.2)}{ln(2.4, 12, 11, 12, G, 0.64)}</>; break;
    case 'vertical': el = <>{bar(2.2, 3.8, 11.6, 1.6)}{[4, 6, 8, 10, 12].map((x) => ln(x, 6.6, x, 12.2, G, 0.72))}</>; break;
    case 'vtitle': el = <>{bar(11.6, 3.8, 1.8, 8.4)}{[3, 5, 7, 9].map((x) => ln(x, 4.2, x, 12, G, 0.72))}</>; break;
    default: el = <>{bar(2.2, 3.8, 11.6, 1.6)}{box(2.2, 6.4, 11.6, 5.8)}</>;
  }
  return S(<>{fr}{el}</>);
};
/** kích thước trang chiếu theo tỉ lệ */
export const ratioIcon = (w: number, h: number, bg?: Badge) => {
  const k = Math.min(14.5 / w, 11 / h), W = w * k, H = h * k;
  return S(<><rect x={8 - W / 2} y={8 - H / 2} width={W} height={H} rx={0.8} fill="#fff" stroke={D} strokeWidth={0.8} /><rect x={8 - W / 2 + 1.5} y={8 - H / 2 + 1.3} width={W - 3} height={1.4} fill={A} fillOpacity={0.8} />{badge(bg)}</>);
};
export const newSlideIcon = S(<><rect x={0.8} y={2.5} width={12} height={9} rx={0.8} fill="#fff" stroke={D} strokeWidth={0.72} /><rect x={2.4} y={4} width={8.8} height={1.4} fill={A} fillOpacity={0.85} />{badge('plus')}</>);
export const fxStar = (color: string) => <Star size={16} strokeWidth={1.12} color={color} fill={color} />;
export const byParaIcon = (byPara: boolean) => byPara
  ? S(<>{[3, 8, 13].map((y, i) => <g key={y}>{tx(String(i + 1), 2.5, y + 1.8, 5, A, 700)}{ln(5.5, y, 14.5, y, D)}</g>)}</>)
  : S(<><rect x={1.5} y={1.5} width={13} height={13} rx={1} stroke={A} strokeWidth={0.8} strokeDasharray="1.4 0.8" />{[4.5, 8, 11.5].map((y) => <g key={y}>{ln(3.5, y, 12.5, y, D)}</g>)}</>);

/* ---------- Hình mẫu cho ô chọn trong hộp thoại (VisualSelect) ---------- */
/** kiểu gạch chân */
export const ulIcon = (k: string) => {
  const u = (d: ReactNode) => S(<>{tx('ab', 8, 9.5, 9, D, 600)}{d}</>);
  switch (k) {
    case 'none': return S(tx('ab', 8, 10.5, 9, D, 600));
    case 'words': return S(<>{tx('a', 4, 9.5, 8.5, D, 600)}{tx('b', 12, 9.5, 8.5, D, 600)}{ln(1.5, 12.5, 6.5, 12.5, D, 0.8)}{ln(9.5, 12.5, 14.5, 12.5, D, 0.8)}</>);
    case 'double': return u(<>{ln(1.5, 11.8, 14.5, 11.8, D, 0.64)}{ln(1.5, 13.8, 14.5, 13.8, D, 0.64)}</>);
    case 'thick': return u(ln(1.5, 12.8, 14.5, 12.8, D, 1.6));
    case 'dotted': return u(<line x1={1.5} x2={14.5} y1={12.8} y2={12.8} stroke={D} strokeWidth={0.96} strokeDasharray="0.1 2" strokeLinecap="round" />);
    case 'dashed': return u(<line x1={1.5} x2={14.5} y1={12.8} y2={12.8} stroke={D} strokeWidth={0.8} strokeDasharray="2.5 1.5" />);
    case 'wavy': return u(<path d="M1.5 12.8q1.6-2 3.2 0t3.2 0 3.2 0 3.2 0" stroke={D} strokeWidth={0.72} />);
    default: return u(ln(1.5, 12.8, 14.5, 12.8, D, 0.8));
  }
};
/** thụt dòng đặc biệt: không / dòng đầu / treo */
export const specialIcon = (k: 'none' | 'first' | 'hanging') => S(<>
  {k === 'first' ? ln(5.5, 3, 14.5, 3, D) : ln(1.5, 3, 14.5, 3, D)}
  {[6.3, 9.6, 12.9].map((y, i) => ln(k === 'hanging' ? 5.5 : 1.5, y, i === 2 ? 10 : 14.5, y, D))}
  {k !== 'none' && <path d={k === 'first' ? 'M1.2 1.6l2.6 1.4-2.6 1.4z' : 'M1.2 8l2.6 1.4-2.6 1.4z'} fill={A} />}
</>);
/** dấu dẫn của tab (mục lục, tab) */
export const leaderIcon = (k: string) => S(<>
  {ln(1, 8, 4.5, 8, D, 0.96)}
  {k === 'dots' && <line x1={6} x2={12} y1={9} y2={9} stroke={D} strokeWidth={0.8} strokeDasharray="0.1 1.8" strokeLinecap="round" />}
  {k === 'dash' && <line x1={6} x2={12} y1={8.5} y2={8.5} stroke={D} strokeWidth={0.72} strokeDasharray="1.4 1" />}
  {k === 'line' && ln(6, 9.5, 12.2, 9.5, D, 0.64)}
  {tx('1', 14, 10.5, 6.5, A, 700)}
</>);
/** căn tab: trái / giữa / phải / thập phân */
export const tabAlignIcon = (k: string) => S(<>
  <path d={k === 'center' ? 'M8 2v5M5 7h6' : k === 'right' ? 'M11 2v5H5' : 'M5 2v5h6'} stroke={A} strokeWidth={1.12} />
  {k === 'center' ? ln(3.5, 11, 12.5, 11, D) : k === 'right' ? ln(3, 11, 11, 11, D) : ln(5, 11, 13, 11, D)}
  {ln(k === 'right' ? 6 : k === 'center' ? 5.5 : 5, 13.8, k === 'right' ? 11 : k === 'center' ? 10.5 : 10, 13.8, D)}
</>);
/** căn dọc trang: trên / giữa / đều / dưới */
export const vAlignIcon = (k: string) => {
  const ys = k === 'center' ? [6, 8, 10] : k === 'bottom' ? [9.5, 11.5, 13.5] : k === 'justify' ? [3, 8, 13] : [2.8, 4.8, 6.8];
  return S(<>{page()}{ys.map((y, i) => ln(4.5, y, i === 2 ? 9.5 : 11.5, y, D, 0.88))}</>);
};
/** nhiều trang: bình thường / lề đối xứng / 2 trang mỗi tờ / gấp sách */
export const multiPageIcon = (k: string) => {
  if (k === 'two') return S(<>{page(3.5, 0.8, 9, 14.4)}<line x1={3.5} x2={12.5} y1={8} y2={8} stroke={A} strokeWidth={0.7} strokeDasharray="1 0.8" />{lines(5, 11, 2.6, 6, 1.6)}{lines(5, 11, 10, 13.4, 1.6)}</>);
  if (k === 'book') return S(<>{page(0.8, 3, 14.4, 10)}<line x1={8} x2={8} y1={3} y2={13} stroke={A} strokeWidth={0.64} strokeDasharray="1 0.8" />{lines(2.3, 6.8, 5, 11, 2)}{lines(9.2, 13.7, 5, 11, 2)}</>);
  const half = (x: number, inner: 'l' | 'r' | null) => <>{page(x, 2, 7, 12)}{inner && <rect x={inner === 'l' ? x + 0.5 : x + 5} y={2.5} width={1.5} height={11} fill={A} fillOpacity={0.35} />}{lines(x + (inner === 'l' ? 2.4 : 1.2), x + (inner === 'r' ? 4.6 : 5.8), 4, 11.5, 2.5)}</>;
  return k === 'mirror' ? S(<>{half(0.6, 'r')}{half(8.4, 'l')}</>) : S(<>{half(0.6, 'l')}{half(8.4, 'l')}</>);
};
/** vị trí gáy: trái / trên */
export const gutterIcon = (top: boolean) => S(<>{page()}{top ? <rect x={3} y={1.5} width={10} height={2.2} fill={A} fillOpacity={0.4} /> : <rect x={3} y={1.5} width={2.2} height={13} fill={A} fillOpacity={0.4} />}{lines(top ? 4.5 : 6.5, 11.5, top ? 6 : 4, 12.5, 2.2)}</>);
/** chữ bao quanh đối tượng ở: hai bên / trái / phải / bên rộng hơn */
export const wrapSideIcon = (k: string) => S(<>
  <rect x={6} y={4.5} width={4} height={7} fill={A} fillOpacity={0.45} stroke={A} strokeWidth={0.7} />
  {[3.5, 6.5, 9.5, 12.5].map((y) => <g key={y}>{(k === 'both' || k === 'left' || k === 'largest') && ln(1, y, 5, y)}{(k === 'both' || k === 'right') && ln(11, y, 15, y)}</g>)}
</>);
/** giãn dòng trong hộp thoại Đoạn văn */
export const lsOptIcon = (k: string) => k === 'single' ? lineSpIcon(1) : k === '1.5' ? lineSpIcon(1.5) : k === 'double' ? lineSpIcon(2)
  : S(<>{[3.5, 8, 12.5].map((y, i) => ln(6, y, i === 2 ? 11.5 : 14.5, y, D, 0.88))}{tx(k === 'atleast' ? '≥' : k === 'exact' ? '=' : '×', 2.8, 10.5, 8, A, 700)}</>);

/** mẫu nét kẻ (liền/đôi/đứt/chấm) và độ dày */
export const lineStyleIcon = (k: string, w = 1.2) => S(k === 'double'
  ? <>{ln(1, 6.5, 15, 6.5, D, 1)}{ln(1, 9.5, 15, 9.5, D, 1)}</>
  : <line x1={1} x2={15} y1={8} y2={8} stroke={D} strokeWidth={w} strokeDasharray={k === 'dashed' ? '3 1.6' : k === 'dotted' ? '0.1 2' : undefined} strokeLinecap={k === 'dotted' ? 'round' : 'butt'} />);
export const lineWidthIcon = (pt: number) => S(<line x1={1} x2={15} y1={8} y2={8} stroke={D} strokeWidth={Math.max(0.6, Math.min(7, pt * 1.333))} />);

/* ---------- Bảng tra theo nhãn ---------- */
const EXACT: Record<string, ReactNode> = {
  // chung
  'Cắt': L(Scissors), 'Sao chép': L(Copy), 'Dán': L(ClipboardPaste), 'Giữ kiểu gốc': L(ClipboardPen), 'Theo kiểu của tài liệu này': L(ClipboardCheck), 'Chỉ dán chữ': L(ClipboardType),
  'Dán: giữ kiểu gốc': L(ClipboardPen), 'Dán: theo kiểu của tài liệu này': L(ClipboardCheck), 'Dán: chỉ dán chữ': L(ClipboardType),
  'Tùy chỉnh giãn đoạn…': L(Pilcrow), 'Định dạng': L(Palette), 'Văn bản thay thế…': L(Tag), 'Áp dụng cho tất cả trang': L(Images), 'Bỏ nền riêng của trang': L(Eraser), 'Phông chữ…': L(Type), 'Đoạn văn…': L(Pilcrow),
  'Nhận xét mới': L(MessageSquarePlus), 'Liên kết…': L(Link), 'Bỏ liên kết': L(Unlink), 'Bỏ liên kết khỏi chữ đang chọn': L(Unlink), 'Mở liên kết': L(ExternalLink),
  'Xóa chú thích cuối trang': L(Trash2), 'Xóa ngắt trang': breakIcon('page'), 'Xóa ngắt cột': breakIcon('column'), 'Xóa ngắt section': breakIcon('next'), 'Xóa đường kẻ ngang': L(Eraser),
  'Xóa danh mục bảng': listOfIcon('table'), 'Xóa danh mục hình': listOfIcon('image'), 'Xóa danh mục hình, bảng': listOfIcon('image'),
  'Không màu': noColorIcon, 'Không tô': noColorIcon,
  'Tự động (đen)': autoColorIcon, 'Màu khác… (tự chọn bất kỳ màu nào)': moreColorIcon,
  // viền
  'Viền dưới': bd('b'), 'Viền trên': bd('t'), 'Viền trái': bd('l'), 'Viền phải': bd('r'), 'Không viền': bd(''), 'Tất cả viền': bd('tblrhv'),
  'Viền ngoài': bd('tblr'), 'Viền ngoài – nét đôi': bd('tblr2'), 'Viền trong': bd('hv'), 'Viền trong ngang': bd('h'), 'Viền trong dọc': bd('v'),
  'Viền chéo xuống': bd('d'), 'Viền chéo lên': bd('u'), 'Đường kẻ ngang': hrIcon, 'Viền trang…': pageBorderIcon(), 'Viền và tô nền…': shadingIcon,
  'Xem đường lưới bảng': L(Grid3x3),
  // chữ hoa / thường
  'Viết hoa đầu câu.': caseIcon('Aa.'), 'chữ thường': caseIcon('ab'), 'CHỮ HOA': caseIcon('AB'), 'Viết Hoa Mỗi Từ': caseIcon('Ab'),
  'đẢO hOA/tHƯỜNG': caseIcon('aB'), 'Xoay vòng kiểu chữ': L(RefreshCw),
  // danh sách
  'Định nghĩa dấu đầu dòng mới / đặt dấu theo cấp…': bulletDefIcon, 'Tăng cấp danh sách (Tab)': L(IndentIncrease), 'Vị trí dấu và chữ…': L(IndentIncrease),
  'Giảm cấp danh sách (Shift+Tab)': L(IndentDecrease), 'Tăng cấp danh sách (Tab ở đầu đoạn)': L(IndentIncrease),
  'Đánh số lại từ đầu': L(ListRestart), 'Đánh số lại từ 1': L(ListRestart), 'Tiếp tục đánh số từ danh sách phía trên': L(ListEnd), 'Tiếp tục đánh số': L(ListEnd),
  'Vị trí số và chữ…': L(IndentIncrease), 'Tăng thụt lề': L(IndentIncrease), 'Giảm thụt lề': L(IndentDecrease), 'Đánh số và dấu đầu dòng…': numFmtIcon, 'Bắt đầu từ số…': numValueIcon, 'Viền và tô bóng…': shadingIcon, 'Thuộc tính bảng…': tableIcon(3, 2), 'Định dạng số mới…': numFmtIcon, 'Đặt giá trị đánh số…': numValueIcon,
  'Đánh số cột STT trong bảng (chọn các ô rồi bấm)': tableNumIcon, 'Tự định nghĩa kiểu đánh số đề mục…': multiIcon('pen'),
  'Tắt đánh số đề mục': multiIcon('x'), '1. – 1.1. – 1.1.1. (Tab để xuống cấp)': multiIcon(),
  // giãn dòng
  'Thêm khoảng trước đoạn': paraSpIcon('before'), 'Bỏ khoảng sau đoạn': paraSpIcon('noAfter'), 'Tùy chọn giãn dòng…': lineSpIcon(1.5),
  // đề mục
  'Tạo đề mục mới (đặt tên, chọn cấp, định dạng)…': headIcon('+'), 'Hiện Heading 4–6 trong bộ sưu tập Kiểu': L(Eye),
  // trang bìa, ngắt
  'Đi tới trang bìa': coverIcon('arrow'), 'Xóa nội dung trang bìa': coverIcon('x'), 'Thêm trang bìa trống': coverIcon('plus'),
  'Trang — sang trang mới': breakIcon('page'), 'Cột — sang cột kế tiếp': breakIcon('column'), 'Ngắt dòng bao quanh — xuống dưới ảnh/hình': breakIcon('wrap'),
  'Trang kế tiếp — section mới ở trang sau': breakIcon('next'), 'Liên tục — section mới ngay trên trang này': breakIcon('continuous'),
  'Trang chẵn — section mới ở trang chẵn kế tiếp': breakIcon('even'), 'Trang lẻ — section mới ở trang lẻ kế tiếp': breakIcon('odd'),
  // bảng
  'Chèn bảng…': L(Table), 'Bảng nhanh: Dự toán (STT, Nội dung, ĐVT, SL, Đơn giá, Thành tiền)': tableIcon(4, 4, 'head'), 'Bảng nhanh: Lịch tháng': L(Calendar),
  'Vẽ bảng': tableIcon(3, 3, 'draw'), 'Chuyển văn bản thành bảng…': textToTableIcon,
  'Chèn cột bên trái': L(BetweenVerticalStart), 'Chèn cột bên phải': L(BetweenVerticalEnd), 'Chèn hàng phía trên': L(BetweenHorizontalStart), 'Chèn hàng phía dưới': L(BetweenHorizontalEnd), 'Thêm hàng bên dưới': L(BetweenHorizontalEnd), 'Thêm cột bên phải': L(BetweenVerticalEnd),
  'Xóa hàng': tableIcon(3, 3, 'delRow'), 'Xóa cột': tableIcon(3, 3, 'delCol'), 'Xóa nội dung ô': L(Eraser), 'Xóa bảng': tableIcon(3, 3, 'del'),
  'Chọn ô': tableIcon(3, 3, 'cell'), 'Chọn hàng': tableIcon(3, 3, 'row'), 'Chọn cột': tableIcon(3, 3, 'col'), 'Chọn bảng': tableIcon(3, 3, 'all'),
  'Gộp ô': L(TableCellsMerge), 'Tách ô': L(TableCellsSplit), 'Tách ô…': L(TableCellsSplit), 'Phân phối đều các cột': tableIcon(3, 2, 'dist'), 'Tự vừa nội dung': tableIcon(3, 2, 'fit'),
  // ảnh
  'Từ thiết bị…': L(FolderOpen), 'Ảnh mẫu có sẵn…': L(Images),
  // đầu/chân trang
  'Sửa đầu trang': hfIcon('hdr', 'edit'), 'Xóa đầu trang': hfIcon('hdr', 'remove'), 'Sửa chân trang': hfIcon('ftr', 'edit'), 'Xóa chân trang': hfIcon('ftr', 'remove'),
  'Định dạng số trang…': pageNumIcon('fmt', 'pen'), 'Xóa số trang': pageNumIcon('fmt', 'x'),
  // thiết kế
  'Đặt lại chủ đề mẫu': L(RotateCcw), 'Hình mờ tùy chỉnh…': watermarkIcon('pen'), 'Xóa hình mờ': watermarkIcon('x'),
  'Bỏ viền phần nội dung': pageBorderIcon('x'), 'Bỏ toàn bộ viền trang': pageBorderIcon('x'),
  // bố cục
  'Lề tùy chỉnh…': marginsIcon(2, 2, 2, 2, 0, 'pen'), 'Khổ giấy tùy chỉnh…': paperIcon(210, 297, 'pen'),
  'Hai cột có đường phân cách': colsIcon(2, true), 'Ba cột có đường phân cách': colsIcon(3, true),
  'Cùng dòng với văn bản': wrapIcon('inline'), 'Hình vuông': wrapIcon('square'), 'Khít': wrapIcon('tight'), 'Xuyên qua': wrapIcon('through'),
  'Trên và dưới': wrapIcon('topBottom'), 'Sau văn bản': wrapIcon('behind'), 'Trước văn bản': wrapIcon('front'),
  'Ảnh cùng dòng với chữ': wrapIcon('inline'), 'Chữ bao quanh ảnh (hình vuông)': wrapIcon('square'), 'Chữ bao khít theo ảnh': wrapIcon('tight'), 'Chữ xuyên qua ảnh': wrapIcon('through'),
  'Chữ ở trên và dưới ảnh': wrapIcon('topBottom'), 'Ảnh nằm sau chữ': wrapIcon('behind'), 'Ảnh nằm trước chữ (che chữ)': wrapIcon('front'),
  'Đối tượng nằm bên phải (chữ bao bên trái)': wrapIcon('right'), 'Đối tượng nằm bên trái (chữ bao bên phải)': wrapIcon('left'),
  'Ảnh nằm bên phải, chữ bao bên trái': wrapIcon('right'), 'Ảnh nằm bên trái, chữ bao bên phải': wrapIcon('left'),
  'Tùy chọn bố trí khác…': L(Settings2), 'Bố trí và kích thước…': L(Scaling),
  'Đưa lên một lớp': layerIcon(true), 'Đưa lên trên cùng': L(BringToFront), 'Đưa lên trước văn bản': wrapIcon('front'),
  'Đưa xuống một lớp': layerIcon(false), 'Đưa xuống dưới cùng': L(SendToBack), 'Đưa ra sau văn bản': wrapIcon('behind'), 'Xóa đối tượng': L(Trash2),
  'Căn trái': L(AlignStartVertical), 'Căn giữa': L(AlignCenterVertical), 'Căn phải': L(AlignEndVertical), 'Căn trên': L(AlignStartHorizontal),
  'Căn giữa theo chiều dọc': L(AlignCenterHorizontal), 'Căn dưới': L(AlignEndHorizontal), 'Dàn đều theo chiều ngang': L(AlignHorizontalDistributeCenter),
  'Dàn đều theo chiều dọc': L(AlignVerticalDistributeCenter), 'Căn theo trang': alignToIcon('page'), 'Căn theo lề': alignToIcon('margin'), 'Căn các đối tượng đã chọn': alignToIcon('selected'),
  'Nhóm': L(Group), 'Bỏ nhóm': L(Ungroup), 'Nhóm…': L(Group), 'Nhóm trường…': L(Group), 'Bỏ nhóm…': L(Ungroup), 'Tự động phân cấp': L(ListTree), 'Xóa phân cấp': L(Eraser), 'Xoay phải 90°': L(RotateCw), 'Xoay trái 90°': L(RotateCcw), 'Lật dọc': L(FlipVertical2), 'Lật ngang': L(FlipHorizontal2), 'Tùy chọn xoay khác…': L(Settings2),
  // tham chiếu
  'Tùy chỉnh mục lục…': tocIcon(3, 'pen'), 'Mục lục tự động – 3 cấp': tocIcon(3), 'Mục lục tự động – 2 cấp': tocIcon(2), 'Mục lục tự động – chỉ cấp 1': tocIcon(1),
  'Xóa mục lục': tocIcon(3, 'x'), 'Cập nhật mục lục': tocIcon(3, 'arrow'),
  'Sửa mục lục (bỏ bớt dòng)': L(PencilLine), 'Xong sửa mục lục': L(ListCheck), 'Bỏ dòng này khỏi mục lục': L(ListMinus), 'Khôi phục dòng này vào mục lục': L(ListPlus),
  'Khôi phục mọi dòng đã bỏ': L(ListRestart), 'Đi tới đề mục này': L(Crosshair),
  'Đánh số chú thích…': L(ListOrdered), 'Chú thích bảng': tableIcon(3, 2, 'caption'), 'Chú thích hình': imageCaptionIcon, 'Danh mục bảng': listOfIcon('table'), 'Danh mục hình': listOfIcon('image'), 'Cập nhật danh mục': L(RefreshCw),
  // xem lại
  'Xóa nhận xét đang chọn': L(MessageSquareX), 'Xóa tất cả nhận xét đang hiển thị': L(MessageSquareDashed), 'Xóa tất cả nhận xét trong tài liệu': L(MessagesSquare, RED),
  'Cho mọi người': L(Users), 'Chỉ của tôi': L(UserRound), 'Khóa theo dõi (không cho tắt)': L(Lock),
  'Chèn và xóa': insDelIcon, 'Nhận xét': L(MessageSquare), 'Tất cả người rà soát': L(Users),
  'Chấp nhận và chuyển tới thay đổi tiếp': reviewIcon(true, 'next'), 'Chấp nhận thay đổi này': reviewIcon(true, 'one'), 'Chấp nhận tất cả thay đổi đang hiển thị': reviewIcon(true, 'shown'),
  'Chấp nhận tất cả thay đổi': reviewIcon(true, 'all'), 'Chấp nhận tất cả và dừng theo dõi': reviewIcon(true, 'stop'),
  'Từ chối và chuyển tới thay đổi tiếp': reviewIcon(false, 'next'), 'Từ chối thay đổi này': reviewIcon(false, 'one'), 'Từ chối tất cả thay đổi đang hiển thị': reviewIcon(false, 'shown'),
  'Từ chối tất cả thay đổi': reviewIcon(false, 'all'), 'Từ chối tất cả và dừng theo dõi': reviewIcon(false, 'stop'),
  'So sánh hai phiên bản…': L(FileDiff), 'Kết hợp bản rà soát của nhiều người…': L(GitMerge),
  'Không hạn chế': L(LockOpen), 'Chỉ đọc': L(Eye), 'Chỉ nhận xét': L(MessageSquare), 'Chỉ sửa có theo dõi thay đổi': L(PencilLine),
  // xem
  'Kẻ dòng ngang (như giấy kẻ)': gridIcon('lines'), 'Lưới ô vuông (ngang + dọc)': gridIcon('grid'), 'Theo dòng chữ': gridIcon('text'), '5 mm': gridIcon('fine'), '1 cm': gridIcon('coarse'),
  'Khung vùng soạn thảo của trang': boundsIcon('page'), 'Khung từng đoạn văn': boundsIcon('para'),
  // trang chiếu
  'Trang mới': newSlideIcon, 'Nhân bản trang chiếu': L(CopyPlus), 'Xóa trang chiếu': L(Trash2), 'Ẩn trang chiếu': L(EyeOff), 'Hiện trang chiếu': L(Eye),
  'Lưới': L(Grid3x3), 'Đường căn': L(Crosshair), 'Thêm phần': L(FolderPlus), 'Đổi tên phần': L(FolderPen), 'Xóa phần (giữ trang chiếu)': L(FolderMinus),
  'Xóa phần và trang chiếu': L(FolderX), 'Di chuyển phần lên': L(FolderUp), 'Di chuyển phần xuống': L(FolderDown), 'Thu gọn tất cả': L(ChevronsDownUp), 'Mở rộng tất cả': L(ChevronsUpDown),
  'Từ phải': L(ArrowLeftFromLine), 'Từ trái': L(ArrowRightFromLine), 'Từ dưới': L(ArrowUpFromLine), 'Từ trên': L(ArrowDownFromLine),
  'Cả khối': byParaIcon(false), 'Theo từng đoạn': byParaIcon(true),
  'Màn hình rộng (16:9)': ratioIcon(16, 9), 'Chuẩn (4:3)': ratioIcon(4, 3), 'Màn hình rộng (16:10)': ratioIcon(16, 10), 'Khổ A4 ngang': ratioIcon(297, 210), 'Kích thước tùy chỉnh…': ratioIcon(16, 9, 'pen'),
  'Chèn bảng (slide)': L(Table),
};
const num = (s: string) => parseFloat(s.replace(',', '.'));
const RULES: [RegExp, (m: RegExpMatchArray) => ReactNode][] = [
  [/^Heading ([1-9])$/, (m) => headIcon(m[1])],
  [/^(\d),(\d+)$/, (m) => lineSpIcon(num(m[0]))],
  [/^Bảng (\d+) cột × (\d+) hàng$/, (m) => tableIcon(+m[1], +m[2])],
  [/^Bảng (\d+) × (\d+)$/, (m) => tableIcon(+m[1], +m[2])],
  [/Trên ([\d,]+) · Dưới ([\d,]+) · Trái ([\d,]+) · Phải ([\d,]+) cm/, (m) => marginsIcon(num(m[1]), num(m[2]), num(m[3]), num(m[4]))],
  [/^Đóng gáy/, () => marginsIcon(2.54, 2.54, 2.54, 2.54, 1.27)],
  [/^\w+ — ([\d,]+) × ([\d,]+) mm$/, (m) => paperIcon(num(m[1]), num(m[2]))],
  [/^Mẹo:/, () => L(Lightbulb, '#ca8a04')],
  [/^Mục lục tự cập nhật/, () => L(Info)],
  [/^(\d+)%$/, (m) => L(+m[1] > 100 ? ZoomIn : +m[1] < 100 ? ZoomOut : Search)],
  [/^Chèn bảng/, () => L(Table)],
];
/** biểu tượng mặc định cho một nhãn menu (undefined nếu không có) */
export function autoIcon(label?: string): ReactNode | undefined {
  if (!label) return undefined;
  const e = EXACT[label];
  if (e !== undefined) return e;
  for (const [re, f] of RULES) { const m = label.match(re); if (m) return f(m); }
  return undefined;
}
export { L as lucideMenuIcon, Tag as TagIcon, Palette as PaletteIcon };
