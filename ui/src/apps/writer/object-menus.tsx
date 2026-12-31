/* Các bảng lệnh chuột phải theo đối tượng (duyệt 31/12/2026): đề mục, đoạn văn, chú thích, ảnh, ô bảng, đường kẻ bảng, đầu và chân trang. Chỉ dựng danh sách lệnh; Writer.tsx làm việc. */
import {
  AlignCenter, AlignLeft, AlignRight, ArrowDownFromLine, ArrowDownToLine, ArrowUpFromLine, ArrowUpToLine, BookOpen, CalendarDays, Captions, Columns3, Contrast, Crop, FileText, Files, Grid2x2, Grid2x2X, Hash, Heading, Image, Layers, Link2, List, ListOrdered, ListX,
  Minus, MoveHorizontal, MoveVertical, Palette, PanelTop, Pencil, PenLine, Pilcrow, Plus, RefreshCw, Replace, Rows3, SeparatorVertical, Square, SquareDashed, Table, TextSelect, Trash2, Type, X,
} from 'lucide-react';
import type { MenuItem } from '../../shell/Menu';
import { colorItems } from '../../shell/colors';
import { lineStyleIcon, lineWidthIcon, lucideMenuIcon as ic } from '../../shell/menu-icons';
import { raw } from '../../i18n/raw';
import { numLabel, type NumFmt } from './textfmt';
import { MARK_NUMS, MARK_SYMS } from './mark-menu';
import type { CssLine, Line } from './obj-borders';
import type { TLineScope } from './tline';
import type { PicLine } from './pic-ops';
import { HF_LINES, HF_WIDTHS, lineDemo } from './hf-design';
import type { HfDeco } from './docx-common';
import { CAP_FMTS } from './xref';

const vn = (n: number) => String(Math.round(n * 100) / 100).replace('.', ',');
const cell = (t: string) => <span className="bu-prev">{raw(t)}</span>;
const LINES: [CssLine, string][] = [['solid', 'Nét liền'], ['dashed', 'Nét đứt'], ['dotted', 'Nét chấm'], ['double', 'Nét đôi']];
const WIDTHS = [0.25, 0.5, 0.75, 1, 1.5, 2.25, 3, 4.5, 6];
export const symItems = (on: (s: string) => void, now?: string): MenuItem[] => MARK_SYMS.map((s) => ({ label: s, preview: cell(s), compact: true, checked: now === s, onClick: () => on(s) }));
export const numItems = (on: (f: NumFmt) => void): MenuItem[] => MARK_NUMS().map((x) => ({ label: numLabel(x, 1), preview: cell(numLabel(x, 1)), compact: true, onClick: () => on(x) }));

export function headingMenu(a: { level: number; to: (l: number) => void; plain: () => void; num: MenuItem[] | (() => MenuItem[]); editStyle?: () => void; same: () => void; clip: MenuItem[]; font: MenuItem; para: MenuItem; extra: MenuItem[] }): MenuItem[] {
  const l = a.level;
  return [
    { header: true, label: `Đề mục · Heading ${l}` },
    { label: l > 1 ? `Lên Heading ${l - 1}` : 'Lên một cấp', icon: ic(ArrowUpFromLine), shortcut: 'Alt+Shift+←', disabled: l <= 1, onClick: () => a.to(l - 1) },
    { label: `Xuống Heading ${l + 1}`, icon: ic(ArrowDownFromLine), shortcut: 'Alt+Shift+→', disabled: l >= 9, onClick: () => a.to(l + 1) },
    { label: 'Chuyển tới', icon: ic(Layers), sub: [...Array.from({ length: 6 }, (_, i): MenuItem => ({ label: `Heading ${i + 1}`, icon: ic(Heading), checked: l === i + 1, onClick: () => a.to(i + 1) })), { sep: true }, { label: 'Đoạn văn thường', icon: ic(Pilcrow), onClick: a.plain }] },
    { label: 'Số của đề mục', icon: ic(ListOrdered), sub: a.num },
    { sep: true },
    ...(a.editStyle ? [{ label: `Sửa kiểu Heading ${l}…`, icon: ic(Pencil), onClick: a.editStyle }] : []),
    { label: 'Chọn mọi đề mục cùng cấp', icon: ic(TextSelect), onClick: a.same },
    { sep: true }, ...a.clip, { sep: true }, a.font, a.para, { sep: true }, ...a.extra,
  ];
}
export const paraKinds = (a: { bullet: (s: string) => void; num: (f: NumFmt) => void; head: (l: number) => void }): MenuItem[] => [
  { label: 'Thêm ký tự đầu dòng', icon: ic(List), subCols: 3, sub: () => symItems(a.bullet) },
  { label: 'Đánh số', icon: ic(ListOrdered), subCols: 3, sub: () => numItems(a.num) },
  { label: 'Đặt làm đề mục', icon: ic(Heading), sub: [1, 2, 3, 4].map((l) => ({ label: `Heading ${l}`, icon: ic(Heading), onClick: () => a.head(l) })) },
];
export function captionMenu(a: { label: string; labels: string[]; fmt: string; above: boolean | null; setLabel: (l: string) => void; setFmt: (f: string) => void; fmtDlg: () => void; place: (above: boolean) => void; update: () => void; del: () => void; clip: MenuItem[]; font: MenuItem; para: MenuItem }): MenuItem[] {
  const w = a.label === 'Bảng' ? 'bảng' : 'hình';
  return [
    { header: true, label: `Chú thích ${w}` },
    { label: 'Đổi nhãn', icon: ic(Captions), sub: a.labels.map((l) => ({ label: l, icon: ic(Type), checked: l === a.label, onClick: () => a.setLabel(l) })) },
    { label: 'Kiểu số', icon: ic(ListOrdered), sub: [...CAP_FMTS.map(([f, l]) => ({ label: l, icon: ic(Hash), checked: a.fmt === f, onClick: () => a.setFmt(f) })), { sep: true }, { label: 'Đánh số chú thích…', icon: ic(ListOrdered), onClick: a.fmtDlg }] },
    { label: 'Vị trí', icon: ic(MoveVertical), disabled: a.above === null, sub: [{ label: `Trên ${w}`, icon: ic(ArrowUpToLine), checked: a.above === true, onClick: () => a.place(true) }, { label: `Dưới ${w}`, icon: ic(ArrowDownToLine), checked: a.above === false, onClick: () => a.place(false) }] },
    { label: 'Cập nhật số', icon: ic(RefreshCw), shortcut: 'F9', onClick: a.update },
    { sep: true }, ...a.clip, { sep: true }, a.font, a.para, { sep: true }, { label: 'Xóa chú thích', icon: ic(Trash2), onClick: a.del },
  ];
}
/** nét, độ dày, màu: dùng cho đường kẻ bảng và viền ảnh */
const penItems = (now: { s?: string; w?: number; c?: string }, set: (d: { style?: CssLine; width?: number; color?: string }) => void): MenuItem[] => [
  { label: 'Kiểu nét', icon: ic(Minus), sub: LINES.map(([s, l]) => ({ label: l, icon: lineStyleIcon(s, 1.4), checked: now.s === s, onClick: () => set({ style: s }) })) },
  { label: 'Độ dày', icon: ic(Rows3), sub: WIDTHS.map((w) => ({ label: vn(w) + ' pt', icon: lineWidthIcon(w), checked: now.w !== undefined && Math.abs(now.w - w) < 0.06, onClick: () => set({ width: w }) })) },
  { label: 'Màu', icon: ic(Palette), subCols: 10, sub: () => colorItems((c) => set({ color: c || '#000000' }), { none: 'Đen', current: now.c }) },
];
export function tableLineMenu(a: { axis: 'h' | 'v'; now: Line | null; scope: TLineScope; setScope: (s: TLineScope) => void; set: (d: Partial<Line>) => void; drop: () => void; dialog: () => void }): MenuItem[] {
  return [
    { header: true, label: a.axis === 'h' ? 'Đường kẻ ngang của bảng' : 'Đường kẻ dọc của bảng' },
    ...penItems({ s: a.now?.style, w: a.now?.width, c: a.now?.color }, a.set),
    { sep: true },
    { label: 'Áp dụng cho', icon: ic(Layers), sub: ([['seg', 'Chỉ cạnh của ô này'], ['line', 'Cả đường này'], ['axis', a.axis === 'h' ? 'Mọi đường ngang' : 'Mọi đường dọc'], ['all', 'Mọi đường của bảng']] as [TLineScope, string][]).map(([s, l]) => ({ label: l, icon: ic(s === 'seg' ? Square : s === 'line' ? (a.axis === 'h' ? Minus : SeparatorVertical) : s === 'axis' ? (a.axis === 'h' ? Rows3 : Columns3) : Grid2x2), checked: a.scope === s, onClick: () => a.setScope(s) })) },
    { label: a.scope === 'seg' || a.scope === 'line' ? 'Bỏ đường này' : 'Bỏ các đường này', icon: ic(X), disabled: !a.now, onClick: a.drop },
    { sep: true }, { label: 'Viền và tô nền…', onClick: a.dialog },
  ];
}
export function cellLook(a: { shade: (c: string) => void; shadeNow?: string; align: (v: 'top' | 'middle' | 'bottom', h: 'left' | 'center' | 'right') => void; alignNow?: string; border: (k: 'all' | 'outside' | 'inside' | 'none') => void; repeat: () => void; repeatOn: boolean }): MenuItem[] {
  const V = [['top', 'trên', '18%'], ['middle', 'giữa', '50%'], ['bottom', 'dưới', '82%']] as const, HZ = [['left', 'trái'], ['center', 'giữa'], ['right', 'phải']] as const;
  return [
    { label: 'Màu nền ô', icon: ic(Palette), subCols: 10, sub: () => colorItems(a.shade, { none: 'Không màu', current: a.shadeNow }) },
    { label: 'Căn chữ trong ô', icon: ic(AlignCenter), subCols: 3, sub: () => V.flatMap(([v, vl, y]) => HZ.map(([h, hl]) => ({ label: `Căn ${vl}, ${hl}`, compact: true, checked: a.alignNow === `${v}-${h}`, preview: <span className="ca-prev" style={{ alignItems: v === 'top' ? 'flex-start' : v === 'middle' ? 'center' : 'flex-end', justifyContent: h === 'left' ? 'flex-start' : h === 'center' ? 'center' : 'flex-end' }} data-y={y}><i /></span>, onClick: () => a.align(v, h) }))) },
    { label: 'Viền ô', icon: ic(Grid2x2), sub: [{ label: 'Mọi đường', icon: ic(Grid2x2), onClick: () => a.border('all') }, { label: 'Viền ngoài', icon: ic(Square), onClick: () => a.border('outside') }, { label: 'Viền trong', icon: ic(Plus), onClick: () => a.border('inside') }, { label: 'Bỏ viền', icon: ic(Grid2x2X), onClick: () => a.border('none') }] },
    { label: 'Lặp hàng tiêu đề ở mỗi trang', icon: ic(PanelTop), checked: a.repeatOn, onClick: a.repeat },
  ];
}
export function picMenu(a: { crop?: () => void; cropped: boolean; uncrop: () => void; swap?: () => void; caption: () => void; align: (h: 'l' | 'c' | 'r') => void; alignNow?: string; line: PicLine | null; setLine: (d: Partial<PicLine> | null) => void; fade: MenuItem[] }): { top: MenuItem[]; look: MenuItem[] } {
  return {
    top: [
      ...(a.crop ? [{ label: 'Cắt xén', icon: ic(Crop), onClick: a.crop }] : []), ...(a.cropped ? [{ label: 'Bỏ phần đã cắt', icon: ic(SquareDashed), onClick: a.uncrop }] : []),
      ...(a.swap ? [{ label: 'Đổi ảnh khác…', icon: ic(Replace), onClick: a.swap }] : []), { label: 'Thêm chú thích…', icon: ic(Captions), onClick: a.caption }, { sep: true },
    ],
    look: [
      { label: 'Căn vị trí', icon: ic(AlignCenter), sub: ([['l', 'Trái', AlignLeft], ['c', 'Giữa', AlignCenter], ['r', 'Phải', AlignRight]] as const).map(([k, l, I]) => ({ label: l, icon: ic(I), checked: a.alignNow === k, onClick: () => a.align(k) })) },
      { label: 'Đường viền ảnh', icon: ic(PenLine), sub: () => [...penItems({ s: a.line?.s, w: a.line?.w, c: a.line?.c }, (d) => a.setLine({ ...(d.style ? { s: d.style as PicLine['s'] } : {}), ...(d.width ? { w: d.width } : {}), ...(d.color ? { c: d.color } : {}) })), { sep: true }, { label: 'Bỏ viền', icon: ic(X), disabled: !a.line, onClick: () => a.setLine(null) }] },
      { label: 'Độ đậm nhạt', icon: ic(Contrast), sub: a.fade },
    ],
  };
}
export type HfMenuApi = {
  hdr: boolean; sec: string; x: HfDeco; line: (d: Partial<NonNullable<HfDeco['ln']>> | null) => void; font: () => void; align: (i: 0 | 1 | 2) => void; at?: 0 | 1 | 2;
  indent: (d: 1 | -1) => void; bullet: (s: string) => void; num: () => void; unlist: () => void;
  fmts: { v: string; label: string; on: boolean; set: () => void }[]; start: () => void; place: (i: 0 | 1 | 2) => void; place2: () => void; noPage: () => void;
  field: (f: 'PAGE' | 'PAGES' | 'DATE' | 'TITLE') => void; pic: () => void; table: (r: number, c: number) => void; hasTable: boolean;
  dist: number; setDist: (v: number) => void; askDist: () => void; askWidth: (cur: number, ok: (w: number) => void) => void;
  first: boolean; setFirst: () => void; oe: boolean; setOe: () => void; link: boolean | null; setLink: () => void;
  clear: () => void; close: () => void; clip: MenuItem[]; look: MenuItem[];
};
export function hfPartMenu(a: HfMenuApi): MenuItem[] {
  const n = a.hdr ? 'đầu trang' : 'chân trang', N = a.hdr ? 'Đầu trang' : 'Chân trang', ln = a.x.ln, c = ln?.c ?? '#000000';
  return [
    { header: true, label: `${N} · ${a.sec}` }, ...a.clip, { sep: true },
    { label: 'Căn chữ', icon: ic(AlignCenter), sub: ([[0, 'Trái', AlignLeft], [1, 'Giữa', AlignCenter], [2, 'Phải', AlignRight]] as const).map(([i, l, I]) => ({ label: l, icon: ic(I), checked: a.at === i, onClick: () => a.align(i) })) },
    { label: 'Phông chữ…', shortcut: 'Ctrl+D', onClick: a.font }, ...a.look,
    { label: 'Đầu dòng và cấp', icon: ic(List), sub: [
      { label: 'Lên một cấp', icon: ic(ArrowUpFromLine), onClick: () => a.indent(-1) }, { label: 'Xuống một cấp', icon: ic(ArrowDownFromLine), onClick: () => a.indent(1) }, { sep: true },
      { label: 'Thêm ký tự đầu dòng', icon: ic(List), subCols: 3, sub: () => symItems(a.bullet) }, { label: 'Đánh số', icon: ic(ListOrdered), onClick: a.num }, { label: 'Bỏ ký tự, số đầu dòng', icon: ic(ListX), onClick: a.unlist },
    ] },
    { sep: true },
    { label: 'Số trang', icon: ic(Hash), sub: [
      { label: 'Kiểu số', icon: ic(ListOrdered), sub: a.fmts.map((f) => ({ label: f.label, icon: ic(Hash), checked: f.on, onClick: f.set })) }, { label: 'Bắt đầu từ…', icon: ic(Hash), onClick: a.start },
      { label: 'Vị trí', icon: ic(MoveHorizontal), sub: [...(['Trái', 'Giữa', 'Phải'] as const).map((l, i) => ({ label: l, icon: ic([AlignLeft, AlignCenter, AlignRight][i]), onClick: () => a.place(i as 0 | 1 | 2) })), { label: 'Vị trí số trang…', icon: ic(MoveHorizontal), onClick: a.place2 }] },
      { label: 'Xóa số trang', icon: ic(Trash2), onClick: a.noPage },
    ] },
    { label: 'Chèn tại đây', icon: ic(Plus), sub: [
      { label: 'Số trang', icon: ic(Hash), onClick: () => a.field('PAGE') }, { label: 'Tổng số trang', icon: ic(Files), onClick: () => a.field('PAGES') }, { label: 'Ngày', icon: ic(CalendarDays), onClick: () => a.field('DATE') }, { label: 'Tên tài liệu', icon: ic(FileText), onClick: () => a.field('TITLE') },
      { label: 'Ảnh, logo…', icon: ic(Image), onClick: a.pic },
      ...(a.hasTable ? [] : [{ label: 'Bảng', icon: ic(Table), sub: [[1, 2], [1, 3], [2, 2], [2, 3], [3, 3]].map(([r, k]) => ({ label: `${k} cột × ${r} hàng`, icon: ic(Table), onClick: () => a.table(r, k) })) }]),
    ] },
    { label: a.hdr ? 'Đường kẻ dưới' : 'Đường kẻ trên', icon: ic(Minus), sub: [
      { label: 'Kiểu nét', icon: ic(Minus), sub: HF_LINES.map(([s, l]) => ({ label: l, icon: lineDemo(s, 1, c), checked: ln?.s === s, onClick: () => a.line({ s }) })) },
      { label: 'Độ dày', icon: ic(Rows3), sub: [...HF_WIDTHS.map((w) => ({ label: vn(w) + ' pt', icon: lineDemo('single', w, c), checked: ln?.w === w, onClick: () => a.line({ w }) })), { sep: true }, { label: 'Nhập số khác…', icon: ic(Pencil), onClick: () => a.askWidth(ln?.w ?? 1, (w) => a.line({ w })) }] },
      { label: 'Màu', icon: ic(Palette), subCols: 10, sub: () => colorItems((v) => a.line({ c: v || '#000000' }), { none: 'Đen', current: ln?.c }) }, { sep: true }, { label: 'Bỏ đường kẻ', icon: ic(X), disabled: !ln, onClick: () => a.line(null) },
    ] },
    { label: 'Cách mép giấy', icon: ic(MoveVertical), sub: [
      { header: true, label: `Đang cách ${vn(a.dist)} mm` }, { label: 'Gần mép hơn 1 mm', icon: ic(ArrowUpToLine), disabled: a.dist < 1, onClick: () => a.setDist(Math.max(0, a.dist - 1)) }, { label: 'Xa mép hơn 1 mm', icon: ic(ArrowDownToLine), onClick: () => a.setDist(a.dist + 1) }, { label: 'Nhập số đo…', icon: ic(Pencil), onClick: a.askDist },
    ] },
    { sep: true },
    { label: 'Trang đầu khác', icon: ic(FileText), checked: a.first, onClick: a.setFirst }, { label: 'Trang chẵn, lẻ khác nhau', icon: ic(BookOpen), checked: a.oe, onClick: a.setOe },
    { label: 'Giống section trước', icon: ic(Link2), checked: !!a.link, disabled: a.link === null, onClick: a.setLink },
    { sep: true }, { label: `Xóa ${n}`, icon: ic(Trash2), onClick: a.clear }, { label: 'Đóng đầu trang, chân trang', icon: ic(X), onClick: a.close },
  ];
}
