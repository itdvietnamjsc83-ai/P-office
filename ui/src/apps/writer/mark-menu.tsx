/* Menu chuột phải của số và ký tự đầu dòng (duyệt 31/12/2026): mọi lệnh làm ngay tại chỗ, không phải lên Ribbon. */
import { ArrowDownFromLine, ArrowUpFromLine, CaseSensitive, Hash, Image, Minus, Rows3, ListOrdered, ListRestart, List, ListEnd, ListX, Layers, MoveHorizontal, Palette, Pencil, RemoveFormatting, Space, WrapText } from 'lucide-react';
import type { MenuItem } from '../../shell/Menu';
import { colorItems } from '../../shell/colors';
import { lucideMenuIcon as ic } from '../../shell/menu-icons';
import { raw } from '../../i18n/raw';
import { NUM_LIB, numLabel, type NumFmt } from './textfmt';
import { liSuff, markFmt, markText, type Mark, type MarkFmt } from './mark';

export type MarkScope = 'all' | 'one';
export type MarkKindChange = { pic: string } | { sym: string } | { f: NumFmt } | { multi: true };
export type MarkApi = {
  scope: MarkScope; setScope: (s: MarkScope) => void;
  /** số mục cùng cấp sẽ đổi theo */
  count: number;
  /** cấp cao nhất, thấp nhất mục có thể chuyển tới */
  maxLevel: number;
  level: (to: number) => void;
  kind: (k: MarkKindChange) => void;
  /** đổi được kiểu số/ký tự với phạm vi đang chọn */
  canKind: boolean;
  fmt: (f: MarkFmt) => void;
  suff: (s: 'tab' | 'space' | 'nothing') => void; suffNow?: 'tab' | 'space' | 'nothing'; canSuff: boolean;
  restart?: () => void; go?: () => void; setValue?: () => void;
  custom: (what: 'num' | 'bullet' | 'image') => void;
  pos?: () => void;
  drop: (scope: MarkScope) => void;
};
export const MARK_SYMS = ['•', '◦', '▪', '–', '+', '➢', '✓', '❖', '★'];
/** thứ tự như bản giao diện: 1. 1) (1) a) a. A. i. I. */
export const PAREN: NumFmt = { id: 'n11', style: 'decimal', before: '(', after: ')', bold: false, color: '', align: 'left' };
export const MARK_NUMS = (): NumFmt[] => [...['n1', 'n2'].map((id) => NUM_LIB.find((f) => f.id === id)!), NUM_LIB.find((f) => f.id === 'n11') ?? PAREN, ...['n5', 'n6', 'n4', 'n7', 'n3'].map((id) => NUM_LIB.find((f) => f.id === id)!)];
const cell = (t: string) => <span className="bu-prev">{raw(t)}</span>;

export function markMenu(m: Mark, a: MarkApi): MenuItem[] {
  const f = markFmt(m.el), now = markText(m.el).trim(), num = !m.bullet, head = m.kind === 'hn';
  const what = num ? 'số' : 'ký tự';
  const nums = (): MenuItem[] => [
    ...MARK_NUMS().map((x) => ({ label: numLabel(x, 1), preview: cell(numLabel(x, 1)), compact: true, onClick: () => a.kind({ f: x }) })),
    { label: '1.1.', preview: cell('1.1'), compact: true, checked: num && /^\d+(\.\d+)+\.?$/.test(now), onClick: () => a.kind({ multi: true }) },
  ];
  const syms = (): MenuItem[] => MARK_SYMS.map((s) => ({ label: s, preview: cell(s), compact: true, checked: !num && now === s, onClick: () => a.kind({ sym: s }) }));
  const up: MenuItem = { label: m.level > 1 ? `Lên cấp ${m.level - 1}` : 'Lên một cấp', icon: ic(ArrowUpFromLine), shortcut: 'Shift+Tab', disabled: m.level <= 1, onClick: () => a.level(m.level - 1) };
  const down: MenuItem = { label: `Xuống cấp ${m.level + 1}`, icon: ic(ArrowDownFromLine), shortcut: 'Tab', disabled: m.level >= a.maxLevel, onClick: () => a.level(m.level + 1) };
  return [
    { header: true, label: `${head ? 'Số đề mục' : num ? 'Số thứ tự' : 'Ký tự đầu dòng'} · Cấp ${m.level}` },
    { bar: [
      { label: 'Đậm', glyph: <b>B</b>, on: f.b, onClick: () => a.fmt({ b: !f.b }) }, { label: 'Nghiêng', glyph: <i>I</i>, on: f.i, onClick: () => a.fmt({ i: !f.i }) },
      { label: 'Nhỏ hơn', glyph: 'A−', onClick: () => a.fmt({ z: Math.max(1, Math.ceil(f.z) - 1) }) }, { label: 'Lớn hơn', glyph: 'A+', onClick: () => a.fmt({ z: Math.min(400, Math.floor(f.z) + 1) }) },
    ] },
    { sep: true }, up, down,
    { label: 'Chuyển tới cấp', icon: ic(Layers), sub: Array.from({ length: Math.min(6, a.maxLevel) }, (_, i) => ({ label: `Cấp ${i + 1}`, checked: m.level === i + 1, onClick: () => a.level(i + 1) })) },
    { sep: true },
    { label: num ? 'Đổi kiểu số' : 'Đổi thành số', icon: ic(ListOrdered), disabled: !a.canKind, subCols: 3, sub: nums },
    { label: num ? 'Đổi thành ký tự' : 'Đổi ký tự', icon: ic(List), disabled: !a.canKind, subCols: 3, sub: syms },
    ...(a.canKind ? [{ label: 'Tự đặt kiểu số…', icon: ic(Pencil), onClick: () => a.custom('num') }, ...(head ? [] : [{ label: 'Ký tự khác…', icon: ic(CaseSensitive), onClick: () => a.custom('bullet') }])] : []),
    ...(m.kind === 'li' ? [{ label: 'Dùng ảnh làm ký tự…', icon: ic(Image), onClick: () => a.custom('image') }] : []),
    { label: 'Màu', icon: ic(Palette), subCols: 10, sub: () => colorItems((c) => a.fmt({ c }), { none: 'Theo màu chữ', current: f.c }) },
    ...(a.restart || a.go || a.setValue ? [{ sep: true as const },
      ...(a.restart ? [{ label: 'Đánh lại từ đầu', icon: ic(ListRestart), onClick: a.restart }] : []),
      ...(a.go ? [{ label: 'Tiếp tục số phía trước', icon: ic(ListEnd), onClick: a.go }] : []),
      ...(a.setValue ? [{ label: 'Đặt số bắt đầu…', icon: ic(Hash), onClick: a.setValue }] : [])] : []),
    { sep: true },
    { label: 'Áp dụng cho', icon: ic(Layers), sub: [
      { label: `Mọi mục cùng cấp (${a.count})`,  icon: ic(Rows3), checked: a.scope === 'all', onClick: () => a.setScope('all') }, { label: 'Chỉ mục này', icon: ic(Minus), checked: a.scope === 'one', onClick: () => a.setScope('one') },
    ] },
    { label: num ? 'Sau số là' : 'Sau ký tự là', icon: ic(MoveHorizontal), disabled: !a.canSuff, sub: () => { const s = a.suffNow ?? liSuff(m.el); return [
      { label: 'Khoảng tab', icon: ic(MoveHorizontal), checked: s === 'tab', onClick: () => a.suff('tab') }, { label: 'Dấu cách', icon: ic(Space), checked: s === 'space', onClick: () => a.suff('space') }, { label: 'Không có gì', icon: ic(RemoveFormatting), checked: s === 'nothing', onClick: () => a.suff('nothing') },
    ]; } },
    ...(a.pos ? [{ label: `Vị trí ${what} và chữ…`, icon: ic(WrapText), onClick: a.pos }] : []),
    { sep: true },
    { label: `Bỏ ${what} của mục này`, icon: ic(ListX), onClick: () => a.drop('one') },
    ...(a.count > 1 ? [{ label: `Bỏ ${what} mọi mục cùng cấp`, icon: ic(ListX), onClick: () => a.drop('all') }] : []),
  ];
}
