/* Menu chuột phải của mục lục và danh mục hình, bảng (duyệt 31/12/2026): sửa chữ, đổi cấp, chèn, xóa dòng ngay trong mục lục; nội dung bên dưới giữ nguyên. */
import { ArrowDownFromLine, ArrowDownToLine, ArrowUpFromLine, ArrowUpToLine, BetweenHorizontalStart, CornerDownRight, Ellipsis, EyeOff, FileDigit, FileText, TableOfContents, Hash, Layers, ListChecks, Minus, MousePointerClick, Palette, Pencil, RefreshCw, RotateCcw, Settings2, SquareDashedMousePointer, Trash2, Type, Undo2, X } from 'lucide-react';
import type { MenuItem } from '../../shell/Menu';
import { colorItems } from '../../shell/colors';
import { lucideMenuIcon as ic } from '../../shell/menu-icons';
import type { TocCfg } from './textfmt';

export type TocApi = {
  /** Hình, Bảng: danh mục theo chú thích, không có cấp */
  tof?: string;
  row?: { level: number; edited: boolean; added: boolean; hasHead: boolean };
  cfg: TocCfg; anyEdit: boolean; skipped: number; both: boolean; setBoth: (b: boolean) => void;
  type: () => void; page: () => void; level: (l: number) => void; insert: (w: 'above' | 'below') => void; pick: () => void; del: () => void;
  reset: () => void; resetAll: () => void; update: () => void; go: () => void;
  font?: () => void; color?: (c: string) => void; colorNow?: string;
  levels: (n: number) => void; leader: (v: TocCfg['leader']) => void; pages: (on: boolean) => void;
  many: () => void; restore: () => void; custom: () => void; drop: () => void;
};
export function tocMenu(a: TocApi): MenuItem[] {
  const r = a.row, what = a.tof ? (a.tof === 'Bảng' ? 'danh mục bảng' : 'danh mục hình') : 'mục lục', Cap = what[0].toUpperCase() + what.slice(1), l = r?.level ?? 1;
  const lead = (v: TocCfg['leader'], label: string, icon: MenuItem['icon']): MenuItem => ({ label, icon, checked: a.cfg.leader === v, disabled: !a.cfg.pages || !a.cfg.rightPages, onClick: () => a.leader(v) });
  return [
    { header: true, label: !r ? Cap : a.tof ? `${Cap}${r.edited ? ' · đã sửa tay' : ''}` : `${Cap} · dòng cấp ${l}${r.edited ? ' · đã sửa tay' : ''}` },
    ...(r ? [
      { label: 'Sửa chữ dòng này', icon: ic(Pencil), shortcut: 'Bấm vào chữ', onClick: a.type },
      ...(a.tof ? [] : [
        { label: l > 1 ? `Lên cấp ${l - 1}` : 'Lên một cấp', icon: ic(ArrowUpFromLine), shortcut: 'Shift+Tab', disabled: l <= 1, onClick: () => a.level(l - 1) },
        { label: `Xuống cấp ${l + 1}`, icon: ic(ArrowDownFromLine), shortcut: 'Tab', disabled: l >= 9, onClick: () => a.level(l + 1) },
      ]),
      { label: 'Chèn dòng', icon: ic(BetweenHorizontalStart), sub: [
        { label: 'Phía trên', icon: ic(ArrowUpToLine), onClick: () => a.insert('above') }, { label: 'Phía dưới', icon: ic(ArrowDownToLine), shortcut: 'Enter', onClick: () => a.insert('below') },
        ...(a.tof ? [] : [{ label: 'Chọn đoạn trong văn bản để thêm…', icon: ic(SquareDashedMousePointer), onClick: a.pick }]),
      ] },
      ...(a.cfg.pages ? [{ label: 'Sửa số trang…', icon: ic(FileDigit), onClick: a.page }] : []),
      { label: 'Xóa dòng này', icon: ic(X), onClick: a.del },
      ...(r.hasHead ? [{ label: 'Thay đổi áp dụng cho', icon: ic(Layers), sub: [
        { label: a.tof ? 'Chỉ danh mục' : 'Chỉ mục lục', icon: ic(TableOfContents), checked: !a.both, onClick: () => a.setBoth(false) }, { label: a.tof ? 'Cả chú thích bên dưới' : 'Cả đề mục bên dưới', icon: ic(FileText), checked: a.both, onClick: () => a.setBoth(true) },
      ] }] : []),
      { sep: true as const },
      { label: 'Trả dòng này về như nội dung', icon: ic(Undo2), disabled: !r.edited || r.added, onClick: a.reset },
    ] : []),
    { label: 'Bỏ mọi chỗ đã sửa tay', icon: ic(RotateCcw), disabled: !a.anyEdit, onClick: a.resetAll },
    { label: a.tof ? 'Cập nhật danh mục' : 'Cập nhật mục lục', icon: ic(RefreshCw), shortcut: 'F9', onClick: a.update },
    { sep: true },
    ...(r ? [{ label: a.tof ? 'Đi tới chú thích này' : 'Đi tới đề mục này', icon: ic(CornerDownRight), disabled: !r.hasHead, onClick: a.go }] : []),
    ...(r && (a.font || a.color) ? [{ label: a.tof ? 'Định dạng mọi dòng' : `Định dạng mọi dòng cấp ${l}`, icon: ic(Type), sub: [
      ...(a.font ? [{ label: 'Phông chữ, thụt lề…', icon: ic(Type), onClick: a.font }] : []),
      ...(a.color ? [{ label: 'Màu', icon: ic(Palette), subCols: 10, sub: () => colorItems((c) => a.color!(c), { none: 'Tự động', current: a.colorNow }) }] : []),
    ] }] : []),
    ...(a.tof ? [] : [{ label: 'Số cấp hiện trong mục lục', icon: ic(ListChecks), sub: Array.from({ length: 9 }, (_, i) => ({ label: `${i + 1} cấp`, checked: a.cfg.levels === i + 1, onClick: () => a.levels(i + 1) })) }]),
    { label: 'Nối tới số trang', icon: ic(Ellipsis), sub: [
      lead('dots', 'Dấu chấm', ic(Ellipsis)), lead('line', 'Gạch liền', ic(Minus)), lead('dash', 'Gạch đứt', ic(Minus)), lead('none', 'Không nối', ic(EyeOff)), { sep: true },
      { label: 'Hiện số trang', icon: ic(Hash), checked: a.cfg.pages, onClick: () => a.pages(!a.cfg.pages) },
    ] },
    ...(a.tof ? [] : [
      { label: 'Sửa mục lục (bỏ bớt dòng)', icon: ic(MousePointerClick), onClick: a.many },
      ...(a.skipped ? [{ label: 'Khôi phục mọi dòng đã bỏ', icon: ic(RotateCcw), onClick: a.restore }] : []),
      { label: 'Tùy chỉnh mục lục…', icon: ic(Settings2), onClick: a.custom },
    ]),
    { label: a.tof ? `Xóa ${what}` : 'Xóa cả mục lục', icon: ic(Trash2), onClick: a.drop },
  ];
}
