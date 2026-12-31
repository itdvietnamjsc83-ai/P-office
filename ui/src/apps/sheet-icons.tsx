import type { ReactNode } from 'react';
import {
  ClipboardPaste, Paintbrush, ArrowRightLeft, ClipboardList, FilePlus, FileMinus, Palette, Settings2, Sigma, Hash, ChevronsUp, ChevronsDown,
  ArrowDownToLine, ArrowRightToLine, ArrowUpToLine, ArrowLeftToLine, Eraser, Brush, Type, StickyNote, ArrowDownAZ, ArrowUpZA, Filter, FunnelX, Search, Replace, Locate,
  ListChecks, Calculator, Square, SquareDashed, RefreshCw, Hand, Target, Layers, Table2, Tag, Scissors, Copy, Trash2, Link2, Unlink,
  MessageSquare, Settings, Lock, LockOpen, LockKeyhole, EyeOff, Eye, Pencil, CopyPlus, Printer, CheckSquare, Ungroup, Snowflake, Divide, Equal, RotateCcw, ChartColumn,
  CalendarDays, FilePlus2, SlidersHorizontal, Ellipsis, Combine, MousePointer2, PanelRight, Pi,
  type LucideIcon,
} from 'lucide-react';

/** Biểu tượng mẫu chữ/số nhỏ trong khung (menu định dạng số: 1.000, ₫, $…) */
function TxtIco(p: { t: string; big?: boolean; muted?: boolean }) {
  const fs = p.big ? 11 : p.t.length >= 5 ? 5.6 : p.t.length >= 4 ? 6.4 : 8;
  return (
    <svg width={16} height={16} viewBox="0 0 16 16" aria-hidden>
      <rect x={0.6} y={1.6} width={14.8} height={12.8} rx={2} fill="none" stroke={p.muted ? '#9aa3ad' : 'var(--acc)'} strokeWidth={0.7} />
      <text x={8} y={p.big ? 12.2 : 10.6} fontSize={fs} fontFamily="Arial, sans-serif" fontWeight={600} textAnchor="middle" fill={p.muted ? '#6b7280' : 'currentColor'}>{p.t}</text>
    </svg>
  );
}
/** Icon lucide cỡ menu */
const L = (C: LucideIcon) => <C size={16} strokeWidth={1.44} />;

/* ---------- Biểu tượng lưới vẽ tay (phong cách Excel) ---------- */
const S = 16; // kích thước icon dòng menu
const ACC = 'var(--acc)';
const GRAY = '#8b95a1';
const DARK = '#1f2937';

/** Lưới n×n, tô các ô được chọn, tùy chọn ẩn một số đường kẻ trong */
function Grid(p: { rows?: number; cols?: number; on?: (r: number, c: number) => boolean; mergeRows?: number[]; mergeAll?: boolean; size?: number; children?: ReactNode }) {
  const n = p.size ?? S, R = p.rows ?? 3, C = p.cols ?? 3, w = (n - 2) / C, h = (n - 2) / R;
  const cells: ReactNode[] = [];
  for (let r = 0; r < R; r++) for (let c = 0; c < C; c++) if (p.on?.(r, c)) cells.push(<rect key={`${r}${c}`} x={1 + c * w} y={1 + r * h} width={w} height={h} fill={ACC} opacity={0.8} />);
  const lines: ReactNode[] = [];
  if (!p.mergeAll) {
    for (let r = 1; r < R; r++) lines.push(<line key={'h' + r} x1={1} y1={1 + r * h} x2={n - 1} y2={1 + r * h} stroke={GRAY} strokeWidth={0.64} />);
    for (let c = 1; c < C; c++) for (let r = 0; r < R; r++) if (!p.mergeRows?.includes(r)) lines.push(<line key={`v${c}${r}`} x1={1 + c * w} y1={1 + r * h} x2={1 + c * w} y2={1 + (r + 1) * h} stroke={GRAY} strokeWidth={0.64} />);
  }
  return (
    <svg width={n} height={n} viewBox={`0 0 ${n} ${n}`} aria-hidden>
      {cells}{lines}
      <rect x={1} y={1} width={n - 2} height={n - 2} fill="none" stroke={DARK} strokeWidth={0.8} />
      {p.children}
    </svg>
  );
}
/** Ô vuông có viền theo cạnh (menu Viền ô) */
function Border(p: { t?: boolean; b?: boolean; l?: boolean; r?: boolean; inner?: boolean; thick?: boolean; dbl?: boolean; /** chỉ cạnh dưới đậm */ tkB?: boolean; /** ô lưới vẽ (Vẽ lưới viền) */ grid?: boolean }) {
  const n = S, a = 2, z = n - 2, m = n / 2, sw = p.thick ? 2.4 : 1.6;
  const dash = { stroke: '#c3c9d1', strokeWidth: 0.64, strokeDasharray: '1.5 1.5' } as const;
  return (
    <svg width={n} height={n} viewBox={`0 0 ${n} ${n}`} aria-hidden>
      <rect x={a} y={a} width={z - a} height={z - a} fill="none" {...dash} />
      <line x1={m} y1={a} x2={m} y2={z} {...(p.inner ? { stroke: DARK, strokeWidth: 1.12 } : dash)} />
      <line x1={a} y1={m} x2={z} y2={m} {...(p.inner ? { stroke: DARK, strokeWidth: 1.12 } : dash)} />
      {p.t && <line x1={a} y1={a} x2={z} y2={a} stroke={DARK} strokeWidth={sw} />}
      {p.b && <line x1={a} y1={z} x2={z} y2={z} stroke={DARK} strokeWidth={p.tkB ? 2.4 : sw} />}
      {p.dbl && <line x1={a} y1={z - 2.5} x2={z} y2={z - 2.5} stroke={DARK} strokeWidth={0.96} />}
      {p.l && <line x1={a} y1={a} x2={a} y2={z} stroke={DARK} strokeWidth={sw} />}
      {p.r && <line x1={z} y1={a} x2={z} y2={z} stroke={DARK} strokeWidth={sw} />}
    </svg>
  );
}
const Txt = (t: string, x = 8, y = 11.5, size = 7, bold = true) => <text x={x} y={y} fontSize={size} fontWeight={bold ? 700 : 400} textAnchor="middle" fill={DARK} fontFamily="Arial">{t}</text>;
const HLine = (x1: number, x2: number, y: number, w = 1.6, color = DARK) => <line x1={x1} x2={x2} y1={y} y2={y} stroke={color} strokeWidth={w} strokeLinecap="round" />;
const Arrow = (d: string, color = DARK) => <path d={d} fill="none" stroke={color} strokeWidth={1.12} strokeLinecap="round" strokeLinejoin="round" />;

/** Biểu tượng lớn cho menu Cố định ngăn */
export function FreezeIcon(p: { rows?: number; cols?: number; off?: boolean }) {
  const N = 4, Z = 32, c = Z / N;
  const rows = p.rows ?? 0, cols = p.cols ?? 0;
  const cells: ReactNode[] = [];
  for (let r = 0; r < N; r++)
    for (let k = 0; k < N; k++) {
      const frozen = !p.off && (r < rows || k < cols);
      cells.push(<rect key={r * N + k} x={k * c + 0.5} y={r * c + 0.5} width={c - 1} height={c - 1} fill={frozen ? ACC : '#fff'} opacity={frozen ? 0.85 : 1} stroke="#9aa5b1" strokeWidth={0.6} />);
    }
  return (
    <svg width={Z} height={Z} viewBox={`0 0 ${Z} ${Z}`} aria-hidden>
      <rect x={0.5} y={0.5} width={Z - 1} height={Z - 1} fill="#fff" stroke="#6b7280" />
      {cells}
      {!p.off && rows > 0 && <line x1={0} y1={rows * c} x2={Z} y2={rows * c} stroke={DARK} strokeWidth={1.28} />}
      {!p.off && cols > 0 && <line x1={cols * c} y1={0} x2={cols * c} y2={Z} stroke={DARK} strokeWidth={1.28} />}
      {p.off && <line x1={6} y1={6} x2={Z - 6} y2={Z - 6} stroke="#dc2626" strokeWidth={1.6} />}
    </svg>
  );
}

/** Trang in có đường ngắt nét đứt (ngang/dọc), kèm dấu + hoặc × */
function PageBreakSvg(p: { dir: 'h' | 'v' | 'both'; mark?: '+' | 'x' }) {
  return (
    <svg width={S} height={S} viewBox="0 0 16 16" aria-hidden fill="none">
      <rect x={1.5} y={1.5} width={11} height={13} rx={1} stroke={GRAY} strokeWidth={0.8} />
      {p.dir !== 'v' && <path d="M1.5 8h11" stroke={ACC} strokeWidth={1.1} strokeDasharray="2 1.4" />}
      {p.dir !== 'h' && <path d="M7 1.5v13" stroke={ACC} strokeWidth={1.1} strokeDasharray="2 1.4" />}
      {p.mark === '+' && <path d="M13.2 1.4v4.4M11 3.6h4.4" stroke={DARK} strokeWidth={0.8} />}
      {p.mark === 'x' && <path d="M11.4 1.8l3.6 3.6M15 1.8l-3.6 3.6" stroke="#dc2626" strokeWidth={0.8} />}
    </svg>
  );
}
/** Vùng in: khung nét đứt quanh lưới ô; clear = thêm dấu × */
function PrintAreaSvg(p: { clear?: boolean }) {
  return (
    <svg width={S} height={S} viewBox="0 0 16 16" aria-hidden fill="none">
      <path d="M4 6h8M4 9h8M7 4v8M10 4v8" stroke={GRAY} strokeWidth={0.6} />
      <rect x={2} y={2.5} width={11} height={11} stroke={ACC} strokeWidth={0.8} strokeDasharray="2 1.2" />
      {p.clear && <path d="M11.4 10.4l3.6 3.6M15 10.4l-3.6 3.6" stroke="#dc2626" strokeWidth={0.8} />}
    </svg>
  );
}

/** Bộ biểu tượng dùng trong các menu thả xuống / menu chuột phải của Sheet */
export const MI: Record<string, ReactNode> = {
  // Gộp ô
  mergeCenter: <MergeCenterSvg />,
  mergeAcross: <Grid mergeRows={[0, 1, 2]}>{HLine(4, 12, 3.4, 1.2)}{HLine(4, 12, 8, 1.2)}{HLine(4, 12, 12.6, 1.2)}</Grid>,
  merge: <Grid mergeAll on={() => true}>{HLine(4.5, 11.5, 8, 1.4, '#fff')}</Grid>,
  unmerge: <Grid rows={2} cols={2}>{Arrow('M8 4.5v7M4.5 8h7', ACC)}</Grid>,
  centerAcross: <Grid rows={1} cols={3}>{HLine(4, 12, 8, 1.6, ACC)}</Grid>,
  // Viền
  bBottom: <Border b />, bTop: <Border t />, bLeft: <Border l />, bRight: <Border r />, bNone: <Border />,
  bAll: <Border t b l r inner />, bOutside: <Border t b l r />, bThick: <Border t b l r thick />, bDBottom: <Border b dbl />,
  bThickBottom: <Border b tkB />, bTopBottom: <Border t b />, bTopThickBottom: <Border t b tkB />, bTopDblBottom: <Border t b dbl />,
  bDraw: L(Pencil), bDrawGrid: <Border t b l r inner />, bErase: L(Eraser), bLineColor: L(Palette),
  bLineStyle: <svg width={S} height={S} viewBox="0 0 16 16" aria-hidden><path d="M2 3.5h12" stroke={DARK} strokeWidth={0.8} /><path d="M2 7h12" stroke={DARK} strokeWidth={0.8} strokeDasharray="2 1.2" /><path d="M2 10.5h12" stroke={DARK} strokeWidth={1.6} /><path d="M2 13.2h12M2 14.8h12" stroke={DARK} strokeWidth={0.6} /></svg>,
  // Dán
  paste: L(ClipboardPaste), pasteValues: <svg width={S} height={S} viewBox="0 0 16 16"><rect x={2} y={2} width={12} height={12} rx={1.5} fill="none" stroke={DARK} />{Txt('123', 8, 10.8, 6.2)}</svg>,
  pasteFormulas: <svg width={S} height={S} viewBox="0 0 16 16"><rect x={2} y={2} width={12} height={12} rx={1.5} fill="none" stroke={DARK} />{Txt('fx', 8, 11.3, 7.5)}</svg>,
  pasteFNum: <svg width={S} height={S} viewBox="0 0 16 16"><rect x={2} y={2} width={12} height={12} rx={1.5} fill="none" stroke={DARK} />{Txt('fx%', 8, 10.6, 5.4)}</svg>, pasteVNum: <svg width={S} height={S} viewBox="0 0 16 16"><rect x={2} y={2} width={12} height={12} rx={1.5} fill="none" stroke={DARK} />{Txt('12%', 8, 10.6, 5.4)}</svg>,
  pasteVFmt: <svg width={S} height={S} viewBox="0 0 16 16"><rect x={2} y={2} width={12} height={12} rx={1.5} fill="none" stroke={DARK} />{Txt('12', 8, 9.4, 6)}{HLine(4.5, 11.5, 12, 1.6, ACC)}</svg>,
  pasteNoBorder: <svg width={S} height={S} viewBox="0 0 16 16"><rect x={2} y={2} width={12} height={12} rx={1} fill="none" stroke={DARK} strokeWidth={0.8} strokeDasharray="1.5 1.5" />{HLine(5, 11, 6.5, 1)}{HLine(5, 11, 9.5, 1)}</svg>,
  pasteFormats: L(Paintbrush), transpose: L(ArrowRightLeft), pasteSpecial: L(ClipboardList),
  // Chèn / xóa
  insRow: <Grid on={(r) => r === 1} />, insCol: <Grid on={(_, c) => c === 1} />, insSheet: L(FilePlus), delSheet: L(FileMinus),
  insRowBelow: <Grid on={(r) => r === 2} />, insColRight: <Grid on={(_, c) => c === 2} />,
  delRow: <Grid on={(r) => r === 1}>{Arrow('M3.5 5.5l9 5M12.5 5.5l-9 5', '#dc2626')}</Grid>,
  delCol: <Grid on={(_, c) => c === 1}>{Arrow('M5.5 3.5l5 9M10.5 3.5l-5 9', '#dc2626')}</Grid>,
  insCells: <Grid on={(r, c) => r === 1 && c === 1} />, delCells: <Grid on={(r, c) => r === 1 && c === 1}>{Arrow('M6 6l4 4M10 6l-4 4', '#dc2626')}</Grid>,
  // Kích thước
  rowH: <Grid rows={3} cols={1}>{Arrow('M13 3v10M11 5l2-2 2 2M11 11l2 2 2-2')}</Grid>,
  rowFit: <Grid rows={3} cols={1} on={(r) => r === 1}>{Arrow('M13 3v10M11 5l2-2 2 2M11 11l2 2 2-2', ACC)}</Grid>,
  colW: <Grid rows={1} cols={3}>{Arrow('M3 13h10M5 11l-2 2 2 2M11 11l2 2-2 2')}</Grid>,
  colFit: <Grid rows={1} cols={3} on={(_, c) => c === 1}>{Arrow('M3 13h10M5 11l-2 2 2 2M11 11l2 2-2 2', ACC)}</Grid>,
  colDefault: <Grid rows={1} cols={3} />, autoFit: <Grid rows={2} cols={2} on={() => true}>{Arrow('M4 4l-2-2M12 4l2-2M4 12l-2 2M12 12l2 2', DARK)}</Grid>,
  tabColor: L(Palette), formatCells: L(Settings2),
  thou0: <TxtIco t="1.000" />, thou2: <TxtIco t=",00" />, thou1: <TxtIco t=",0" />, thouM: <TxtIco t="tr" />, thouNone: <TxtIco t="1000" muted />,
  tot0: <TxtIco t="–" muted />, tot101: <TxtIco t="x̄" big />, tot103: <TxtIco t="#" big />, tot102: <TxtIco t="#1" />, tot104: <TxtIco t="max" />, tot105: <TxtIco t="min" />, tot109: <TxtIco t="Σ" big />, tot107: <TxtIco t="σ" big />, tot110: <TxtIco t="σ²" />,
  curVnd: <TxtIco t="₫" big />, curUsd: <TxtIco t="$" big />, curEur: <TxtIco t="€" big />, curYen: <TxtIco t="¥" big />, curGbp: <TxtIco t="£" big />,
  // Tự tính
  sum: L(Sigma), avg: L(Divide), count: L(Hash), max: L(ChevronsUp), min: L(ChevronsDown),
  fillDown: L(ArrowDownToLine), fillRight: L(ArrowRightToLine), fillUp: L(ArrowUpToLine), fillLeft: L(ArrowLeftToLine),
  fillSeries: <Grid rows={3} cols={1} on={(r) => r > 0}>{Arrow('M8 5.5v6.5M5.8 10l2.2 2.2L10.2 10', DARK)}</Grid>,
  clearAll: L(Eraser), clearFormat: L(Brush), clearContent: L(Type), clearNotes: L(StickyNote),
  // Sắp xếp & lọc & tìm
  az: L(ArrowDownAZ), za: L(ArrowUpZA), filter: L(Filter), filterOff: L(FunnelX), filterValue: <Grid on={(r, c) => r === 1 && c === 1}>{Arrow('M11 10.5l4 0-1.5 2v2.5l-1 0v-2.5z', DARK)}</Grid>,
  filterColor: <svg width={S} height={S} viewBox="0 0 16 16"><rect x={2} y={2} width={12} height={12} rx={1} fill="#fde68a" stroke={DARK} /><path d="M4 5h8l-3 4v3l-2 0v-3z" fill={DARK} /></svg>,
  sortColor: <svg width={S} height={S} viewBox="0 0 16 16"><rect x={2} y={2} width={6} height={5} fill="#fde68a" stroke={DARK} strokeWidth={0.64} /><rect x={2} y={9} width={6} height={5} fill="#fff" stroke={DARK} strokeWidth={0.64} />{Arrow('M12 3v10M10 11l2 2 2-2')}</svg>,
  sortCustom: L(Settings), find: L(Search), replace: L(Replace), goTo: L(Locate), special: L(ListChecks), fx: L(Calculator), blank: L(Square), note: L(StickyNote), region: L(SquareDashed),
  // Định dạng có điều kiện
  cfGt: <Grid on={(r, c) => r + c >= 3}>{Txt('>', 8, 11.6, 9)}</Grid>, cfLt: <Grid on={(r, c) => r + c <= 1}>{Txt('<', 8, 11.6, 9)}</Grid>,
  cfBar: <svg width={S} height={S} viewBox="0 0 16 16"><rect x={1} y={1} width={14} height={14} fill="none" stroke={DARK} /><rect x={2} y={2.5} width={10} height={3} fill="#60a5fa" /><rect x={2} y={6.5} width={5} height={3} fill="#60a5fa" /><rect x={2} y={10.5} width={8} height={3} fill="#60a5fa" /></svg>,
  cfScale: <svg width={S} height={S} viewBox="0 0 16 16"><rect x={1} y={1} width={14} height={4.6} fill="#ef4444" /><rect x={1} y={5.7} width={14} height={4.6} fill="#facc15" /><rect x={1} y={10.4} width={14} height={4.6} fill="#22c55e" /><rect x={1} y={1} width={14} height={14} fill="none" stroke={DARK} /></svg>,
  cfDup: <Grid rows={3} cols={1} on={(r) => r !== 1}>{Txt('=', 8, 11.8, 9)}</Grid>,
  cfIcons: <svg width={S} height={S} viewBox="0 0 16 16"><path d="M3 11l2.5-6L8 11z" fill="#22c55e" /><path d="M8.5 6l3 2.5-3 2.5z" fill="#facc15" /><path d="M11 5l2.5 6L16 5z" fill="#ef4444" transform="translate(-2.5 0)" /></svg>,
  cfClear: L(Eraser),
  cfBetween: <Grid on={(r) => r === 1}>{Txt('↔', 8, 11.4, 8)}</Grid>, cfEq: <Grid on={(r, c) => r === 1 && c === 1}>{Txt('=', 8, 11.8, 9)}</Grid>,
  cfText: <Grid on={(r, c) => r === 1 && c > 0}>{Txt('ab', 8, 11, 7)}</Grid>, cfDate: L(CalendarDays),
  cfTop10: <Grid rows={3} cols={1} on={(r) => r === 0}>{Txt('10', 8, 13.6, 5.6)}</Grid>, cfTopPct: <Grid rows={3} cols={1} on={(r) => r === 0}>{Txt('%', 8, 13.6, 6)}</Grid>,
  cfBot10: <Grid rows={3} cols={1} on={(r) => r === 2}>{Txt('10', 8, 6.6, 5.6)}</Grid>, cfBotPct: <Grid rows={3} cols={1} on={(r) => r === 2}>{Txt('%', 8, 6.6, 6)}</Grid>,
  cfAbove: <svg width={S} height={S} viewBox="0 0 16 16"><rect x={2} y={3} width={3} height={11} fill={ACC} opacity={0.8} /><rect x={6.5} y={9} width={3} height={5} fill={GRAY} /><rect x={11} y={5} width={3} height={9} fill={ACC} opacity={0.8} /><path d="M1 7.5h14" stroke={DARK} strokeWidth={0.7} strokeDasharray="1.6 1" /></svg>,
  cfBelow: <svg width={S} height={S} viewBox="0 0 16 16"><rect x={2} y={10} width={3} height={4} fill={ACC} opacity={0.8} /><rect x={6.5} y={4} width={3} height={10} fill={GRAY} /><rect x={11} y={11} width={3} height={3} fill={ACC} opacity={0.8} /><path d="M1 7.5h14" stroke={DARK} strokeWidth={0.7} strokeDasharray="1.6 1" /></svg>,
  cfTopBottom: <Grid rows={3} cols={1} on={(r) => r !== 1} />, cfNew: L(FilePlus2), cfManage: L(SlidersHorizontal), cfMore: L(Ellipsis),
  // Khác
  calcAuto: L(RefreshCw), calcManual: L(Hand), goal: L(Target), scenario: L(Layers), dataTable: L(Table2), name: L(Tag),
  cut: L(Scissors), copy: L(Copy), del: L(Trash2), link: L(Link2), unlink: L(Unlink), comment: L(MessageSquare), pick: L(ListChecks),
  protect: L(Lock), unprotect: L(LockOpen), lockCell: L(LockKeyhole),
  selObjects: L(MousePointer2), selPane: L(PanelRight), constants: L(Pi),
  cellStyle: <CellStylesSvg />, newStyle: L(FilePlus2), mergeStyles: L(Combine), modify: L(Pencil), duplicate: L(CopyPlus), applyStyle: L(Paintbrush), applyClean: L(Brush),
  hideRow: <Grid on={(r) => r === 1}>{Arrow('M3 8h10', '#dc2626')}</Grid>, hideCol: <Grid on={(_, c) => c === 1}>{Arrow('M8 3v10', '#dc2626')}</Grid>,
  showRow: <Grid on={(r) => r === 1}>{Arrow('M8 5.5v5M6 7.5l2-2 2 2', ACC)}</Grid>, showCol: <Grid on={(_, c) => c === 1}>{Arrow('M5.5 8h5M7.5 6l-2 2 2 2', ACC)}</Grid>, hide: L(EyeOff), show: L(Eye), rename: L(Pencil), move: L(CopyPlus), setup: L(Printer), selectAll: L(CheckSquare), ungroup: L(Ungroup), freeze: L(Snowflake), eq: L(Equal),
  // Trang in (Xem ngắt trang)
  brkIns: <PageBreakSvg dir="both" mark="+" />, brkInsRow: <PageBreakSvg dir="h" mark="+" />, brkInsCol: <PageBreakSvg dir="v" mark="+" />, brkDel: <PageBreakSvg dir="both" mark="x" />,
  brkReset: L(RotateCcw), areaSet: <PrintAreaSvg />, areaClear: <PrintAreaSvg clear />,
  table: L(Table2), tableConvert: L(ArrowRightLeft), selCol: <Grid on={(r, c) => c === 1 && r > 0} />, selRow: <Grid on={(r) => r === 1} />,
  tableResize: <Grid on={(r, c) => r === 0 || c === 0}>{Arrow('M10 10l4.2 4.2M14.2 11v3.2H11')}</Grid>,
   checkbox: L(CheckSquare), chart: L(ChartColumn),
};

/** Nút "Phân cách hàng nghìn" (như nút dấu phẩy của Excel): dấu phân cách lớn + 000 */
export const ThousandsIcon = ((p: { size?: number }) => {
  const n = p.size ?? 16;
  return (
    <svg width={n} height={n} viewBox="0 0 24 24" aria-hidden fill="currentColor">
      <path d="M5.2 13.2c1.5 0 2.5 1.1 2.5 2.6 0 2.4-1.6 4.6-4 5.6l-.5-.9c1.3-.8 2.1-1.8 2.3-2.9-1.2-.1-2.1-1-2.1-2.2 0-1.3 1-2.2 1.8-2.2z" />
      <text x="15.6" y="18.6" fontSize="8.6" fontFamily="Arial, sans-serif" fontWeight="600" textAnchor="middle">000</text>
    </svg>
  );
}) as unknown as LucideIcon;

/** Nút "Gộp & căn giữa" (Ribbon): hàng trên/dưới là hai ô riêng, hàng giữa là một ô đã gộp với mũi tên hai chiều căn giữa */
function MergeCenterSvg(p: { size?: number }) {
  const n = p.size ?? 16;
  return (
    <svg width={n} height={n} viewBox="0 0 24 24" aria-hidden fill="none" strokeLinecap="round" strokeLinejoin="round">
      <rect x="2.5" y="2.5" width="19" height="19" rx="1.6" stroke="currentColor" strokeWidth="1.3" />
      <path d="M2.5 8h19M2.5 16h19M12 2.5V8M12 16v5.5" stroke="currentColor" strokeWidth="1.1" opacity="0.75" />
      <rect x="3.2" y="8.6" width="17.6" height="6.8" fill="var(--acc)" opacity="0.14" stroke="none" />
      <path d="M6.2 12h11.6M8.4 9.9 6.2 12l2.2 2.1M15.6 9.9l2.2 2.1-2.2 2.1" stroke="var(--acc)" strokeWidth="1.35" />
    </svg>
  );
}
export const MergeCenterIcon = MergeCenterSvg as unknown as LucideIcon;
/** Kiểu ô (Trang đầu › Kiểu): ba ô mẫu tô màu khác nhau như biểu tượng Cell Styles */
function CellStylesSvg(p: { size?: number }) {
  const n = p.size ?? 16;
  return (
    <svg width={n} height={n} viewBox="0 0 24 24" aria-hidden fill="none" strokeLinecap="round" strokeLinejoin="round">
      <rect x="2.5" y="3" width="19" height="5.2" rx="1" fill="#C6EFCE" stroke="currentColor" strokeWidth="1.1" />
      <rect x="2.5" y="9.4" width="19" height="5.2" rx="1" fill="#FFC7CE" stroke="currentColor" strokeWidth="1.1" />
      <rect x="2.5" y="15.8" width="19" height="5.2" rx="1" fill="#FFEB9C" stroke="currentColor" strokeWidth="1.1" />
      <path d="M5.5 5.6h7M5.5 12h5M5.5 18.4h8" stroke="currentColor" strokeWidth="1.2" opacity="0.8" />
    </svg>
  );
}
export const CellStylesIcon = CellStylesSvg as unknown as LucideIcon;

/** Sparkline Thắng/Thua: các thanh đều nhau trên và dưới trục */
export const WinLossIcon = ((p: { size?: number; strokeWidth?: number }) => {
  const n = p.size ?? 16;
  return (
    <svg width={n} height={n} viewBox="0 0 24 24" aria-hidden fill="none" stroke="currentColor" strokeWidth={p.strokeWidth ?? 1.5}>
      <path d="M2 12h20" strokeWidth={1} />
      <rect x="3.5" y="5" width="3" height="6" /><rect x="8.5" y="5" width="3" height="6" /><rect x="13.5" y="13" width="3" height="6" /><rect x="18.5" y="5" width="3" height="6" />
    </svg>
  );
}) as unknown as LucideIcon;
/** Căn chữ theo chiều cao hàng (Trang đầu › Căn chỉnh): các dòng chữ nằm sát mép trên, ở giữa hoặc sát mép dưới */
const vLines = (y0: number, d: string) => ((p: { size?: number; strokeWidth?: number }) => (
  <svg width={p.size ?? 16} height={p.size ?? 16} viewBox="0 0 24 24" aria-hidden fill="none" stroke="currentColor" strokeWidth={p.strokeWidth ?? 1.5} strokeLinecap="round" data-va={d}>
    <path d={`M3 ${y0}h18M6.5 ${y0 + 4.5}h11M3 ${y0 + 9}h18`} />
  </svg>
)) as unknown as LucideIcon;
export const VTopIcon = vLines(3, 'top'), VMidIcon = vLines(7.5, 'middle'), VBotIcon = vLines(12, 'bottom');
/** Hướng chữ: chữ ab xoay theo góc, mũi tên chỉ hướng; 255 = xếp dọc */
const rotSvg = (deg: number) => (p: { size?: number; strokeWidth?: number }) => (
  <svg width={p.size ?? 16} height={p.size ?? 16} viewBox="0 0 24 24" aria-hidden fill="none" stroke="currentColor" strokeWidth={p.strokeWidth ?? 1.5} strokeLinecap="round" strokeLinejoin="round">
    {deg === 255 ? <><text x="8" y="10.5" fontSize="11" textAnchor="middle" fill="currentColor" stroke="none">a</text><text x="8" y="21.5" fontSize="11" textAnchor="middle" fill="currentColor" stroke="none">b</text><path d="M18 3v17M15 17l3 3 3-3" /></>
      : <g transform={`rotate(${-deg} 12 12)`}><text x="12" y="11.5" fontSize="12" textAnchor="middle" fill="currentColor" stroke="none">ab</text><path d="M3 17.5h17M17 14.5l3 3-3 3" /></g>}
  </svg>
);
export const TextRotIcon = rotSvg(45) as unknown as LucideIcon;
export const rotIcon = (deg: number): ReactNode => { const I = rotSvg(deg); return <I size={16} />; };
