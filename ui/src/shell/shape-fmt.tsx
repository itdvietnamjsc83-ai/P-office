/* Thẻ "Định dạng hình" và bảng lệnh chuột phải của hình vẽ, dùng chung cho Writer, Sheet, Slide.
   Mỗi phần mềm đưa vào một ShapeHost: trạng thái của hình đang chọn và các hàm sửa. */
import { AlignCenterHorizontal, AlignHorizontalJustifyStart, Anchor, Baseline, BringToFront, Copy, CopyCheck, Droplet, Frame, Group, Image as ImageIcon, Layers, MoveRight, PaintBucket, Palette, PenLine, RemoveFormatting, RotateCw, Scaling, Scissors, SendToBack, Shapes, Square, SquareStack, Repeat2, TextCursor, Trash2, Type, Workflow, type LucideIcon } from 'lucide-react';
import { colorItems } from './colors';
import type { MenuItem } from './Menu';
import { big, sm, stack, type Tab } from './types';
import type { Fill, Line } from '../apps/slide/dml';
import { TEXT_BOX } from '../apps/slide/new-shape';
import { fxStyle, wordArts } from '../apps/slide/text-fx';
import { SHAPE_LIB, recentShapes, shapeThumb, type LibShape } from '../apps/slide/shape-lib';
import { DASHES, SHADOWS, baseColor, fillAlpha, fillNow, fillWith, gradPresets, gradWith, lineNow, lineWith, patchFill, patchLine, patchPrst, shadowOfPreset, transparency } from '../apps/slide/shape-style';
import { gradImage } from '../apps/sheet/gradient';
import { useState } from 'react';
import { Dialog, askChoice, notify } from './ui';
import type { Rich, Shape } from '../apps/slide/model';

export type PlaceKind = 'two' | 'one' | 'abs';
export interface ShapeHost {
  name: string;
  /** đường kẻ: không có tô, chữ; nhóm hình: chỉ sắp xếp, cỡ */
  line: boolean; group: boolean;
  fill?: Fill; ln: Line | null; shadow?: string; prst?: string;
  text: { has: boolean; va?: 't' | 'ctr' | 'b'; ha?: string; color?: string };
  many: boolean; /** nhóm hình là sơ đồ SmartArt: mở hộp sửa sơ đồ */ smart?: () => void; /** đang chọn cả nhóm hình */ grp?: boolean; /** nhóm hình hay ô trong nhóm: chế độ chọn nhiều ô */ parts?: { on: boolean; toggle: () => void }; /** nơi chưa chép được nhiều đối tượng một lần */ noClip?: boolean; theme?: string[];
  setFill(f: (cur: Fill | undefined) => Fill): void; setLine(p: Partial<Line> | null): void; setShadow(s: string | undefined): void; setPrst(it: LibShape): void;
  editText(): void; dropText(): void; textColor(c: string): void; textV(v: 't' | 'ctr' | 'b'): void; textH(a: 'left' | 'center' | 'right' | 'justify'): void;
  insert(it: LibShape): void; textBox(): void;
  order(how: 'front' | 'fwd' | 'bwd' | 'back'): void; list(): void; align(): MenuItem[]; groups(): MenuItem[]; rot(): MenuItem[];
  /** cỡ (cm) đang hiện và cách đổi */ w: string; h: string; setCm(d: 'w' | 'h', v: string): void; sizeDlg(): void;
  del(): void; cut(): void; copy(): void;
  place?: { cur: PlaceKind; set(p: PlaceKind): void };
  /** hộp nhập phần trăm, hộp chọn hai màu, chọn tệp ảnh để tô */
  askPct(cur: number, ok: (v: number) => void): void; gradDlg(): void; pickImage(): void;
}
const I = (X: LucideIcon) => <X size={16} strokeWidth={1.5} />;

/** bảng Hình khối (chèn mới hoặc đổi hình) */
export const shapeGallery = (go: (it: LibShape) => void, noLine = false, cur?: string): MenuItem[] => [...(noLine ? [] : [{ name: 'Đã dùng gần đây', items: recentShapes() }]), ...SHAPE_LIB].flatMap((g) => {
  const l = noLine ? g.items.filter((it) => it.kind !== 'line' && !it.free && !it.text) : g.items;
  return l.length ? [{ header: true, label: g.name }, ...l.map((it) => ({ label: it.name, compact: true, checked: cur !== undefined && cur === it.prst || undefined, preview: <span className="shape-ic" dangerouslySetInnerHTML={{ __html: shapeThumb(it) }} />, onClick: () => go(it) }))] : [];
});
/** 20 kiểu chữ nghệ thuật, 5 kiểu một hàng */
export const wordArtMenu = (go: (i: number) => void, accents?: string[]) => (): MenuItem[] => wordArts(accents).map((w, i) => ({ label: w.name, compact: true, preview: <span className="wa-a" style={{ color: w.fx.c, ...fxStyle(w.fx, 0.75) }}>A</span>, onClick: () => go(i) }));
/** nút Hộp văn bản (ngang, dọc) */
export const textBoxMenu = (go: (it: LibShape) => void): MenuItem[] => [
  { label: 'Hộp văn bản ngang', icon: I(Type), onClick: () => go(TEXT_BOX) }, { label: 'Hộp văn bản dọc (chữ xoay 90°)', icon: <TypeV />, onClick: () => go({ ...TEXT_BOX, name: 'Hộp văn bản dọc', w: 60, h: 200, text: 'v' }) },
];
const TypeV = () => <span style={{ display: 'inline-flex', transform: 'rotate(90deg)' }}>{I(Type)}</span>;
const fillM = (h: ShapeHost) => (): MenuItem[] => colorItems((c) => h.setFill((f) => fillWith(f, c)), { none: 'Không tô màu', theme: h.theme, current: h.fill?.kind === 'none' ? '' : baseColor(h.fill) });
const gradM = (h: ShapeHost) => (): MenuItem[] => [
  ...gradPresets(baseColor(h.fill)).map(([label, g]) => ({ label, icon: <i className="shp-grad" style={{ backgroundImage: gradImage(g) }} />, onClick: () => h.setFill((f) => gradWith(f, g)) })),
  { sep: true }, { label: 'Chọn hai màu và kiểu tô…', onClick: h.gradDlg },
];
const imgM = (h: ShapeHost) => (): MenuItem[] => [
  { label: h.fill?.kind === 'img' ? 'Đổi ảnh khác…' : 'Chọn ảnh từ máy…', icon: I(ImageIcon), onClick: h.pickImage },
  { label: 'Bỏ ảnh tô', icon: I(Square), disabled: h.fill?.kind !== 'img', onClick: () => h.setFill(() => ({ kind: 'none' })) },
];
const alphaM = (h: ShapeHost) => (): MenuItem[] => {
  const cur = transparency(h.fill), none = h.fill?.kind !== 'solid' && h.fill?.kind !== 'grad', set = (v: number) => h.setFill((f) => fillAlpha(f, v) ?? { kind: 'none' });
  return [
    ...[0, 15, 25, 40, 50, 65, 80, 100].map((v) => ({ label: v === 0 ? '0 % (đặc)' : v === 100 ? '100 % (nhìn xuyên hẳn)' : `${v} %`, disabled: none, checked: !none && cur === v, onClick: () => set(v) })),
    { sep: true }, { label: 'Mức khác…', disabled: none, onClick: () => h.askPct(cur, set) },
  ];
};
const lineM = (h: ShapeHost) => (): MenuItem[] => [
  ...colorItems((c) => h.setLine(c ? { c } : null), { none: 'Không viền', theme: h.theme, current: h.ln?.c ?? '' }),
  { label: 'Độ dày nét', sub: () => [0.25, 0.5, 0.75, 1, 1.5, 2.25, 3, 4.5, 6].map((pt) => ({ label: `${String(pt).replace('.', ',')} pt`, preview: <span style={{ display: 'inline-block', width: 60, borderTop: `${Math.max(1, (pt * 4) / 3)}px solid #000`, verticalAlign: 'middle' }} />, onClick: () => h.setLine({ w: +((pt * 4) / 3).toFixed(2) }) })) },
  { label: 'Nét đứt', sub: () => DASHES.map(([pd, label]) => ({ label, checked: (h.ln?.pd ?? 'solid') === pd, onClick: () => h.setLine({ pd }) })) },
];
const shadowM = (h: ShapeHost) => (): MenuItem[] => [
  { label: 'Không có bóng', checked: !h.shadow, onClick: () => h.setShadow(undefined) }, { sep: true },
  ...SHADOWS.map((s) => { const v = shadowOfPreset(s); return { label: s[0], checked: h.shadow === v, icon: <i className="shp-shadow" style={{ filter: v }} />, onClick: () => h.setShadow(v) }; }),
];
const arrowM = (h: ShapeHost) => (): MenuItem[] => ([['', '', 'Không có mũi tên'], ['', 'triangle', 'Mũi tên ở cuối'], ['triangle', '', 'Mũi tên ở đầu'], ['triangle', 'triangle', 'Mũi tên hai đầu'], ['', 'stealth', 'Mũi tên nhọn ở cuối'], ['', 'oval', 'Chấm tròn ở cuối']] as const)
  .map(([head, tail, label]) => ({ label, checked: (h.ln?.head ?? '') === head && (h.ln?.tail ?? '') === tail, onClick: () => h.setLine({ head: head || undefined, tail: tail || undefined }) }));
const colorM = (h: ShapeHost) => (): MenuItem[] => colorItems((c) => h.textColor(c || '#000000'), { none: 'Tự động (đen)', theme: h.theme, current: h.text.color });
const posM = (h: ShapeHost) => (): MenuItem[] => [
  ...([['t', 'Trên cùng'], ['ctr', 'Giữa hình'], ['b', 'Dưới cùng']] as const).map(([k, label]) => ({ label, checked: h.text.va === k, onClick: () => h.textV(k) })),
  { sep: true as const },
  ...([['left', 'Căn trái'], ['center', 'Căn giữa'], ['right', 'Căn phải'], ['justify', 'Căn đều hai bên']] as const).map(([k, label]) => ({ label, checked: h.text.ha === k, onClick: () => h.textH(k) })),
];
const placeM = (h: ShapeHost) => (): MenuItem[] => ([['two', 'Dời và co giãn theo ô'], ['one', 'Dời theo ô, giữ nguyên cỡ'], ['abs', 'Đứng yên, không theo ô']] as const).map(([k, label]) => ({ label, checked: h.place!.cur === k, onClick: () => h.place!.set(k) }));
const frontM = (h: ShapeHost) => (): MenuItem[] => [{ label: 'Đưa lên trên cùng', onClick: () => h.order('front') }, { label: 'Đưa lên một lớp', onClick: () => h.order('fwd') }];
const backM = (h: ShapeHost) => (): MenuItem[] => [{ label: 'Đưa xuống dưới cùng', onClick: () => h.order('back') }, { label: 'Đưa xuống một lớp', onClick: () => h.order('bwd') }];

export function shapeTab(h: ShapeHost, o: { arrangeHead?: Tab['groups'][number]['items'] } = {}): Tab {
  const body = !h.line && !h.group, sized = body || h.group;
  return { id: 'shapefmt', label: 'Định dạng hình', keytip: 'JD', contextual: true, groups: [
    { id: 'sins', label: 'Chèn hình', items: [
      big({ id: 'sshape', label: 'Hình khối', icon: Shapes, tip: 'Chèn thêm một hình có sẵn: hình cơ bản, mũi tên, sơ đồ, chú thích, đường nối', menu: () => shapeGallery(h.insert), menuCols: 8 }),
      stack([sm({ id: 'stbox', label: 'Hộp văn bản', icon: Type, tip: 'Chèn một hộp để gõ chữ, đặt được ở bất kỳ chỗ nào', onClick: h.textBox })], ...(h.smart ? [[sm({ id: 'ssmart', label: 'Sửa sơ đồ', icon: Workflow, tip: 'Sửa nội dung, bố cục và màu của sơ đồ SmartArt đang chọn', onClick: h.smart })]] : []), [sm({ id: 'schange', label: 'Đổi hình', icon: Repeat2, disabled: !body, tip: 'Đổi hình đang chọn sang dạng khác, giữ nguyên chỗ, cỡ, màu và chữ', menu: () => shapeGallery(h.setPrst, true, h.prst), menuCols: 8 })]),
      ...(h.parts ? [stack([sm({ id: 'sparts', label: 'Chọn nhiều ô', icon: CopyCheck, active: h.parts.on, tip: 'Chạm hoặc bấm vào từng ô trong sơ đồ, nhóm hình để chọn nhiều ô rồi sửa cùng lúc. Trên máy tính có thể giữ Ctrl rồi bấm từng ô', onClick: h.parts.toggle })])] : []),
    ] },
    ...(h.group ? [] : [{ id: 'sstyle', label: 'Kiểu hình', items: [
      ...(body ? [big({ id: 'sfill', label: 'Tô màu hình', icon: PaintBucket, swatch: baseColor(h.fill) || undefined, tip: 'Màu tô bên trong hình đang chọn, hoặc không tô màu', menu: fillM(h), menuCols: 10 }),
        stack([sm({ id: 'sgrad', label: 'Tô chuyển màu', icon: Palette, tip: 'Tô hình bằng hai màu chuyển dần', menu: gradM(h) })], [sm({ id: 'simg', label: 'Tô bằng ảnh', icon: ImageIcon, tip: 'Lấy một ảnh trong máy phủ kín bên trong hình', menu: imgM(h) })], [sm({ id: 'salpha', label: 'Độ trong suốt', icon: Droplet, tip: 'Cho nhìn xuyên qua màu tô của hình', menu: alphaM(h) })])] : []),
      stack([sm({ id: 'sline', label: 'Đường viền', icon: PenLine, swatch: h.ln?.c, tip: 'Màu, độ dày, nét đứt của đường viền hoặc đường kẻ', menu: lineM(h), menuCols: 10 })], [sm({ id: 'sshadow', label: 'Bóng đổ', icon: SquareStack, tip: 'Thêm hoặc bỏ bóng phía sau hình', menu: shadowM(h) })],
        [sm({ id: 'sarrow', label: 'Mũi tên', icon: MoveRight, disabled: !h.line, tip: 'Thêm hoặc bỏ mũi tên ở đầu, cuối đường kẻ đang chọn', menu: arrowM(h) })]),
    ] }]),
    ...(body ? [{ id: 'stext', label: 'Chữ trong hình', items: [stack(
      [sm({ id: 'sedit', label: 'Thêm, sửa chữ', icon: TextCursor, disabled: h.many, tip: 'Đặt con trỏ vào trong hình để gõ hoặc sửa chữ', onClick: h.editText })],
      [sm({ id: 'stclr', label: 'Màu chữ', icon: Baseline, swatch: h.text.color, disabled: !h.text.has, tip: 'Màu của chữ trong hình', menu: colorM(h), menuCols: 10 })],
      [sm({ id: 'stpos', label: 'Vị trí chữ', icon: AlignCenterHorizontal, disabled: !h.text.has, tip: 'Đặt chữ ở trên, giữa, dưới; căn trái, giữa, phải trong hình', menu: posM(h) })],
    )] }] : []),
    { id: 'sarr', label: 'Sắp xếp', items: [
      ...(o.arrangeHead ?? []),
      stack([sm({ id: 'sfront', label: 'Đưa lên trước', icon: BringToFront, tip: 'Đưa hình lên trên các hình khác', onClick: () => h.order('fwd'), menu: frontM(h) })], [sm({ id: 'sback', label: 'Đưa ra sau', icon: SendToBack, tip: 'Đưa hình xuống dưới các hình khác', onClick: () => h.order('bwd'), menu: backM(h) })], [sm({ id: 'slist', label: 'Danh sách hình', icon: Layers, tip: 'Mở ngăn liệt kê mọi hình để chọn, đổi tên, ẩn, hiện', onClick: h.list })]),
      stack([sm({ id: 'salign', label: 'Căn hình', icon: AlignHorizontalJustifyStart, tip: 'Căn các hình thẳng hàng hoặc cách đều nhau', menu: h.align })], [sm({ id: 'sgroup', label: 'Nhóm hình', icon: Group, tip: 'Gộp nhiều hình thành một nhóm hoặc tách nhóm', menu: h.groups })], [sm({ id: 'srot', label: 'Xoay, lật', icon: RotateCw, tip: 'Xoay hoặc lật hình đang chọn', menu: h.rot })]),
    ] },
    { id: 'size', label: 'Kích thước', items: [
      stack([{ id: 'h', label: 'Cao', size: 'input', width: 58, value: h.h, disabled: !sized && !h.line, tip: 'Chiều cao (cm)', onChange: (v) => h.setCm('h', v) }], [{ id: 'w', label: 'Rộng', size: 'input', width: 58, value: h.w, tip: 'Chiều rộng (cm)', onChange: (v) => h.setCm('w', v) }],
        ...(h.place ? [[sm({ id: 'splace', label: 'Bám theo ô', icon: Anchor, tip: 'Chọn cách hình đi theo khi chèn, xóa hoặc đổi cỡ hàng, cột', menu: placeM(h) })]] : [])),
      big({ id: 'sdel', label: 'Xóa', icon: Trash2, shortcut: 'Delete', tip: 'Xóa hình đang chọn', onClick: h.del }),
    ] },
  ] };
}

/** các mục sửa kiểu, chữ của hình trong bảng chuột phải (không gồm Cắt, Sao chép, lớp, xoay, xóa) */
export function shapeStyleItems(h: ShapeHost): MenuItem[] {
  if (h.group) return [];
  const body = !h.line;
  return [
    ...(body ? [
      ...(h.many ? [] : [{ label: h.text.has ? 'Sửa chữ trong hình' : 'Thêm chữ vào hình', icon: I(TextCursor), shortcut: 'Enter', onClick: h.editText }]),
      ...(h.text.has ? [
        { label: 'Màu chữ', icon: I(Baseline), subCols: 10, sub: colorM(h) }, { label: 'Vị trí chữ', icon: I(AlignCenterHorizontal), sub: posM(h) },
        { label: 'Xóa chữ trong hình', icon: I(RemoveFormatting), onClick: h.dropText },
      ] : []),
      ...(h.many && !h.text.has ? [] : [{ sep: true as const }]),
      { label: 'Tô màu hình', icon: I(PaintBucket), subCols: 10, sub: fillM(h) }, { label: 'Tô chuyển màu', icon: I(Palette), sub: gradM(h) },
      { label: 'Tô bằng ảnh…', icon: I(ImageIcon), onClick: h.pickImage }, { label: 'Độ trong suốt', icon: I(Droplet), sub: alphaM(h) },
      { label: 'Bỏ màu nền', icon: I(Square), disabled: h.fill?.kind === 'none', onClick: () => h.setFill(() => ({ kind: 'none' })) },
    ] : []),
    { label: h.line ? 'Màu và kiểu đường' : 'Đường viền hình', icon: I(body ? Frame : PenLine), subCols: 10, sub: lineM(h) },
    ...(h.line ? [{ label: 'Mũi tên', icon: I(MoveRight), sub: arrowM(h) }] : []),
    { label: 'Bóng đổ', icon: I(SquareStack), sub: shadowM(h) },
    ...(body ? [{ sep: true as const }, { label: 'Đổi hình', icon: I(Repeat2), subCols: 8, sub: () => shapeGallery(h.setPrst, true, h.prst) }] : []),
  ];
}
/** bảng chuột phải đầy đủ của hình vẽ */
export function shapeCtx(h: ShapeHost, extra: MenuItem[] = []): MenuItem[] {
  const st = shapeStyleItems(h);
  return [
    { header: true, label: h.smart ? 'Sơ đồ SmartArt' : h.name }, ...(h.parts ? [{ label: 'Chọn nhiều ô', icon: I(CopyCheck), checked: h.parts.on, onClick: h.parts.toggle }] : []), ...(h.smart ? [{ label: 'Sửa sơ đồ…', icon: I(Workflow), onClick: h.smart }, { sep: true as const }] : []), ...st, ...(st.length && h.line ? [{ sep: true as const }] : []),
    ...(h.noClip ? [] : [{ label: 'Cắt', icon: I(Scissors), shortcut: 'Ctrl+X', onClick: h.cut }, { label: 'Sao chép', icon: I(Copy), shortcut: 'Ctrl+C', onClick: h.copy }]),
    { sep: true },
    { label: 'Thứ tự lớp', icon: I(Layers), sub: () => [...frontM(h)(), ...backM(h)()] },
    { label: 'Xoay, lật', icon: I(RotateCw), sub: h.rot },
    ...(h.many || h.group ? [{ label: 'Nhóm hình', icon: I(Group), sub: h.groups }, ...(h.many ? [{ label: 'Căn hình', icon: I(AlignHorizontalJustifyStart), sub: h.align }] : [])] : []),
    ...(h.place ? [{ label: 'Bám theo ô', icon: I(Anchor), sub: placeM(h) }] : []),
    ...extra,
    { label: 'Kích thước…', icon: I(Scaling), onClick: h.sizeDlg },
    { label: h.grp && h.name === 'Nhóm hình' ? 'Xóa nhóm hình' : 'Xóa hình', icon: I(Trash2), shortcut: 'Delete', onClick: h.del },
  ];
}

/* ---------- dựng ShapeHost từ mô hình Shape (Sheet, Slide) ---------- */
type Computed = 'name' | 'grp' | 'line' | 'group' | 'fill' | 'ln' | 'shadow' | 'prst' | 'text' | 'many' | 'setFill' | 'setLine' | 'setShadow' | 'setPrst';
/** list: hình đang chọn (hình đầu đại diện); upd: vá từng hình; richOf: chữ đang hiện của hình. Nhóm hình: tô, viền, bóng áp cho mọi hình trong nhóm. */
export function hostOf(list: Shape[], upd: (fn: (sh: Shape) => Partial<Shape> | null) => void, richOf: (sh: Shape) => Rich | undefined, x: Omit<ShapeHost, Computed>): ShapeHost {
  const isLn = (s: Shape) => s.kind === 'line', bodyOf = (s: Shape) => !s.kids && !['line', 'image', 'table', 'chart', 'keep'].includes(s.kind) && !s.media;
  const flat = (l: Shape[]): Shape[] => l.flatMap((s) => (s.kids ? flat(s.kids) : bodyOf(s) || isLn(s) ? [s] : [])), all = flat(list), grp = list.some((s) => s.kids);
  type Fn = (s: Shape) => Partial<Shape> | null;
  const deep = (fn: Fn): Fn => (s) => (s.kids ? { kids: s.kids.map((k) => { const p = deep(fn)(k); return p ? { ...k, ...p } : k; }) } : fn(s));
  const put = (fn: Fn) => upd(deep(fn));
  const a = all.find(bodyOf) ?? all[0] ?? list[0], tx = list.find((s) => bodyOf(s) && s.text), r = tx && richOf(tx), run = r?.paras.flatMap((p) => p.runs)[0], al = r?.paras[0]?.algn;
  return {
    ...x, grp, many: list.length > 1 || grp, line: all.length > 0 && all.every(isLn) && !grp, group: !all.length, name: list.length === 1 ? shapeName(list[0]) : 'Các hình đang chọn', prst: a.path ? undefined : a.prst, fill: fillNow(a), ln: lineNow(a), shadow: a.shadow,
    text: { has: !!tx, va: r?.anchor, ha: al === 'ctr' ? 'center' : al === 'r' ? 'right' : al === 'just' ? 'justify' : r ? 'left' : undefined, color: run?.color },
    setFill: (f) => put((s) => (bodyOf(s) ? patchFill(f(fillNow(s))) : null)),
    setLine: (p) => put((s) => (!bodyOf(s) && !isLn(s) ? null : p === null ? patchLine(null) : 'head' in p || 'tail' in p ? (isLn(s) ? patchLine(lineWith(lineNow(s), p)) : null) : patchLine(lineWith(lineNow(s), p)))),
    setShadow: (v) => put((s) => (bodyOf(s) || isLn(s) ? { shadow: v } : null)),
    setPrst: (it) => put((s) => (bodyOf(s) ? { ...patchPrst(it), ...(s.kind === 'text' ? { fillX: fillNow(s) } : {}) } : null)),
  };
}
const KIND_NAMES: Partial<Record<Shape['kind'], string>> = { ellipse: 'Hình elip', arrow: 'Mũi tên', star: 'Ngôi sao', triangle: 'Tam giác', table: 'Bảng', chart: 'Biểu đồ' };
const LIB_NAMES = new Map(SHAPE_LIB.flatMap((g) => g.items.map((i): [string, string] => [i.prst, i.name])));
/** tên loại hình cho đầu bảng lệnh */
export const shapeName = (s: Shape): string => (s.kids ? 'Nhóm hình' : s.kind === 'image' ? 'Ảnh' : s.kind === 'line' ? (s.prst && s.prst !== 'line' && !s.prst.startsWith('straight') ? 'Đường nối' : 'Đường kẻ') : s.kind === 'text' ? 'Hộp văn bản' : (!s.path && (LIB_NAMES.get(s.prst ?? '') ?? KIND_NAMES[s.kind] ?? (s.prst ? '' : LIB_NAMES.get('rect')))) || 'Hình vẽ');

/** hộp nhập một số */
export async function askNumber(title: string, unit: string, val: number, max: number, ok: (v: number) => void) {
  let t = String(val).replace('.', ',');
  const r = await askChoice(<label className="field">{title} ({unit})<input defaultValue={t} autoFocus inputMode="decimal" onChange={(e) => (t = e.target.value)} style={{ width: 120 }} /></label>, [{ id: 'ok', label: 'Đồng ý', primary: true }, { id: 'cancel', label: 'Hủy' }], title);
  if (r !== 'ok') return;
  const n = parseFloat(t.replace(',', '.'));
  if (!Number.isFinite(n) || n < 0 || n > max) return notify(`Nhập một số từ 0 đến ${max}.`);
  ok(Math.round(n * 100) / 100);
}
const num = (v: string) => { const n = parseFloat(v.replace(/[^\d,.-]/g, '').replace(',', '.')); return Number.isFinite(n) ? n : NaN; };
/** Kích thước: cao, rộng (cm), góc xoay, giữ tỉ lệ */
export function ShapeSizeDialog(p: { w: string; h: string; rot: number; onClose: () => void; onOk: (w: number, h: number, rot: number) => void }) {
  const [w, setW] = useState(p.w), [h, setH] = useState(p.h), [r, setR] = useState(String(Math.round(p.rot * 10) / 10).replace('.', ',')), [keep, setKeep] = useState(false);
  const k = num(p.w) / num(p.h), show = (v: number) => (Number.isFinite(v) ? v.toFixed(2).replace('.', ',') : '');
  const go = () => { const a = num(w), b = num(h), c = num(r); if (!(a >= 0 && a <= 200 && b >= 0 && b <= 200)) return notify('Nhập số đo từ 0 đến 200 cm.'); if (!Number.isFinite(c)) return notify('Nhập góc xoay bằng độ.'); p.onOk(a, b, ((c % 360) + 360) % 360); };
  return (
    <Dialog title="Kích thước hình" onClose={p.onClose} footer={<><button className="btn primary" onClick={go}>Đồng ý</button><button className="btn" onClick={p.onClose}>Hủy</button></>}>
      <div className="shp-size">
        <label className="field">Cao (cm)<input value={h} inputMode="decimal" autoFocus onChange={(e) => { setH(e.target.value); if (keep) setW(show(num(e.target.value) * k)); }} onKeyDown={(e) => e.key === 'Enter' && go()} /></label>
        <label className="field">Rộng (cm)<input value={w} inputMode="decimal" onChange={(e) => { setW(e.target.value); if (keep) setH(show(num(e.target.value) / k)); }} onKeyDown={(e) => e.key === 'Enter' && go()} /></label>
        <label className="field">Góc xoay (độ)<input value={r} inputMode="decimal" onChange={(e) => setR(e.target.value)} onKeyDown={(e) => e.key === 'Enter' && go()} /></label>
      </div>
      <label className="chk"><input type="checkbox" checked={keep} onChange={(e) => setKeep(e.target.checked)} /> Giữ tỉ lệ cao, rộng</label>
    </Dialog>
  );
}
/** tệp ảnh → data URL để tô hình */
export const readImage = (f: File): Promise<string> => new Promise((ok, no) => { const r = new FileReader(); r.onload = () => ok(String(r.result)); r.onerror = () => no(r.error); r.readAsDataURL(f); });
