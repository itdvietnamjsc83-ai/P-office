/* Thẻ Đầu trang & Chân trang: các nhóm Mẫu, Đường kẻ và khung, Dải màu, Vẽ hình, Bảng, Bố trí (W169). Chỉ dựng lệnh và menu;
   dữ liệu sửa qua p.edit (thiết kế của phần đang sửa) và p.editShapes (hình vẽ). */
import {
  AlignCenter, AlignLeft, AlignRight, ArrowRight, Baseline, Circle, Columns2, Grid2x2Plus, LayoutTemplate, Minus, MousePointer2, MoveVertical, PaintBucket, Palette, PanelBottom, PanelTop, PenLine, Pencil, RectangleHorizontal, SeparatorHorizontal, SquareDashed,
  SendToBack, SquareRoundCorner, Star, TableProperties, Trash2,
} from 'lucide-react';
import { Contrast } from 'lucide-react';
import type { MenuItem } from '../../shell/Menu';
import { big, sm, stack, type Group } from '../../shell/types';
import { HF_DESIGNS, HF_LINES, HF_POS, HF_WIDTHS, hfFrame, inkFor, lineDemo, padOf, sidesOf, type HfCell, type HfPartKey, type HfPen, type HfPos, type HfShape, type HfTool } from './hf-design';
import type { HfDeco } from './docx-common';

export type HfRibbon = {
  part: HfPartKey; x: HfDeco; accent: string; tool: HfTool; pen: HfPen; shape?: HfShape; cell: [number, number] | null;
  setTool: (t: HfTool) => void; setPen: (p: Partial<HfPen>) => void; edit: (f: (x: HfDeco) => void) => void; editShape: (f: (s: HfShape) => void) => void; delShape: () => void;
  setCols: (n: 0 | 1 | 2 | 3) => void; apply: (x: HfDeco) => void; save: () => void; mine: MenuItem[]; pickMm: (title: string, unit: string, val: number, max: number, ok: (v: number) => void) => void;
  color: (apply: (c: string) => void, none?: string, current?: string) => MenuItem[]; dist: number; setDist: (v: number) => void;
};
const vn = (n: number) => String(n).replace('.', ',');
const glyph = (d: string, c = '#000', dash?: string) => <svg className="hf-demo" viewBox="0 0 34 18" width={34} height={18}><path d={d} stroke={c} strokeDasharray={dash} fill="none" /></svg>;
const posIcon = (p: HfPos, hdr: boolean) => { const s = sidesOf(p, hdr); return <svg className="hf-demo" viewBox="0 0 34 18" width={34} height={18}><path d="M9 7h16M9 11h16" stroke="#94a3b8" fill="none" /><path d={`${s.t ? 'M3 3H31' : ''}${s.b ? 'M3 15H31' : ''}${s.l ? 'M3 3V15' : ''}${s.r ? 'M31 3V15' : ''}`} stroke="#000" strokeWidth={1.5} fill="none" /></svg>; };
const FADES = [1, 0.85, 0.7, 0.5, 0.35, 0.2, 0.1];
const fadeIcon = (a: number) => <svg viewBox="0 0 26 14" width={26} height={14}><rect x={0.5} y={0.5} width={25} height={13} fill="#fff" stroke="#94a3b8" /><rect x={3} y={3} width={20} height={8} fill="#1e3a8a" fillOpacity={a} /></svg>;
/** các mức đậm nhạt; pick mở ô nhập số */
export const fadeMenu = (cur: number | undefined, set: (a: number) => void, pick: (ok: (v: number) => void, now: number) => void): MenuItem[] => {
  const now = cur === undefined ? undefined : Math.round(cur * 100);
  return [...FADES.map((a) => ({ label: `${Math.round(a * 100)}%${a === 1 ? ' (đậm đủ)' : ''}`, icon: fadeIcon(a), checked: now === Math.round(a * 100), onClick: () => set(a) })), { sep: true }, { label: 'Nhập số khác…', icon: null, onClick: () => pick((v) => set(Math.max(1, Math.min(100, v)) / 100), now ?? 100) }];
};
/** nút Đậm nhạt của thẻ: mỗi thứ đang có trong phần một mục con */
export type FadeRow = { label: string; cur?: number; set: (a: number) => void; off?: boolean };
export const fadeGroup = (rows: () => FadeRow[], pick: Parameters<typeof fadeMenu>[2]): Group => ({ id: 'hfopg', label: 'Độ đậm nhạt', items: [big({ id: 'hfop', label: 'Đậm nhạt', tip: 'Làm đậm hoặc nhạt chữ, ảnh, hình vẽ, dải màu, đường kẻ, bảng', icon: Contrast, menu: () => rows().map((r) => ({ label: r.label, icon: fadeIcon(r.cur ?? 1), disabled: r.off, sub: () => fadeMenu(r.cur, r.set, pick) })) })] });
/** hình thu nhỏ của một thiết kế */
export const designThumb = (x: HfDeco, part: HfPartKey) => { const f = hfFrame(x, part === 'hdr', 12, 12); return <span className="hf-thumb"><span style={{ ...f.css }}>{f.dec}<i>Aa</i><i>1</i></span></span>; };

export function hfDesignGroups(p: HfRibbon): Group[] {
  const { x, part, tool, shape } = p, ln = x.ln, hdr = part === 'hdr', name = hdr ? 'đầu trang' : 'chân trang', base = ln ?? { s: 'single' as const, w: 1, c: '#000000', p: 'near' as const };
  const pen: HfPen = shape ? { s: shape.s, lw: shape.lw, c: shape.c, f: shape.f ?? '' } : p.pen, flat = !!shape && (shape.k === 'line' || shape.k === 'arrow') || !shape && (tool === 'line' || tool === 'arrow');
  const put = (d: Partial<HfPen>) => { p.setPen(d); if (shape) p.editShape((s) => { if (d.s) s.s = d.s; if (d.lw) s.lw = d.lw; if (d.c) s.c = d.c; if (d.f !== undefined) { if (d.f) { if (!s.f && !x.fill) s.b = 1; s.f = d.f; } else { delete s.f; delete s.b; } } }); };
  const T = (k: HfTool, label: string, icon: typeof Pencil, tip: string) => sm({ id: 'hft-' + k, label, icon, tip, active: tool === k, onClick: () => p.setTool(k) });
  const tb = x.tb, at = (): [number, number] => { const [r, c] = p.cell ?? [tb!.t.length - 1, tb!.t[0].length - 1]; return [Math.min(r, tb!.t.length - 1), Math.min(c, tb!.t[0].length - 1)]; };
  const cellEd = (f: (q: HfCell) => void) => () => { const [r, c] = at(); p.edit((d) => { if (d.tb?.t[r]?.[c]) f(d.tb.t[r][c]); }); };
  const cell = tb ? tb.t[at()[0]][at()[1]] : undefined, cols = x.cols ?? 3;
  const lineMenu = (cur: string | undefined, c: string, set: (s: typeof base.s) => void, some = HF_LINES): MenuItem[] => some.map(([s, label]) => ({ label, icon: lineDemo(s, 1, c), checked: cur === s, onClick: () => set(s) }));
  const widthMenu = (cur: number | undefined, c: string, set: (w: number) => void): MenuItem[] => [...HF_WIDTHS.map((w) => ({ label: vn(w) + ' pt', icon: lineDemo('single', w, c), checked: cur === w, onClick: () => set(w) })), { sep: true }, { label: 'Nhập số khác…', icon: <Pencil size={15} />, onClick: () => p.pickMm('Độ dày nét', 'pt', cur ?? 1, 12, set) }];
  const newCell = (): HfCell => ({ t: '' });
  const grid = (): MenuItem[] => {
    const mark = (r: number, c: number, on: boolean) => document.querySelectorAll<HTMLElement>('.hf-pick').forEach((e) => e.classList.toggle('on', on && +e.dataset.r! <= r && +e.dataset.c! <= c));
    return [{ header: true, label: 'Chọn số cột, số hàng' }, ...Array.from({ length: 40 }, (_, i): MenuItem => { const c = i % 8, r = i >> 3; return { label: `${c + 1} cột × ${r + 1} hàng`, compact: true, preview: <span className="hf-pick" data-r={r} data-c={c} />, hover: (on) => mark(r, c, on),
      onClick: () => p.edit((d) => { d.tb = { t: Array.from({ length: r + 1 }, () => Array.from({ length: c + 1 }, newCell)), ws: Array(c + 1).fill(1), ln: { s: 'single', w: 0.5, c: '#000000' } }; }) }; }),
      ...(tb ? [{ sep: true }, { label: 'Bỏ bảng', icon: <Trash2 size={15} />, onClick: () => p.edit((d) => { delete d.tb; if (d.cols === 0) delete d.cols; }) }] as MenuItem[] : [])];
  };
  const tableMenu = (): MenuItem[] => {
    if (!tb) return [];
    const [r, c] = at(), wide = (k: number) => () => p.edit((d) => { const w = d.tb!.ws, S = w.reduce((a, b) => a + b, 0), n = w.map((v) => v / S); if (w.length > 1) { n[c] = Math.max(0.04, Math.min(0.9, n[c] * k)); } d.tb!.ws = n.map((v) => Math.round(v * 10000) / 10000); });
    const I = (d: string) => <svg viewBox="0 0 18 14" width={18} height={14}><rect x={1} y={1} width={16} height={12} fill="none" stroke="#000" /><path d={d} stroke="#c00000" fill="none" /></svg>;
    return [
      { header: true, label: `Ô hàng ${r + 1}, cột ${c + 1}` },
      { label: 'Thêm hàng bên dưới', onClick: () => p.edit((d) => { d.tb!.t.splice(r + 1, 0, d.tb!.t[0].map(newCell)); }) },
      { label: 'Thêm cột bên phải', onClick: () => p.edit((d) => { d.tb!.t.forEach((q) => q.splice(c + 1, 0, newCell())); d.tb!.ws.splice(c + 1, 0, d.tb!.ws[c]); }) },
      { label: 'Xóa hàng', onClick: () => p.edit((d) => { if (d.tb!.t.length > 1) d.tb!.t.splice(r, 1); else { delete d.tb; if (d.cols === 0) delete d.cols; } }) },
      { label: 'Xóa cột', onClick: () => p.edit((d) => { if (d.tb!.t[0].length > 1) { d.tb!.t.forEach((q) => q.splice(c, 1)); d.tb!.ws.splice(c, 1); } else { delete d.tb; if (d.cols === 0) delete d.cols; } }) },
      { label: 'Cột rộng hơn', icon: I('M9 1V13M5 7H1M13 7H17'), disabled: tb.ws.length < 2, onClick: wide(1.25) }, { label: 'Cột hẹp hơn', icon: I('M6 1V13M12 1V13'), disabled: tb.ws.length < 2, onClick: wide(0.8) },
      { sep: true },
      { label: 'Kẻ chéo ô xuống', icon: I('M1 1L17 13'), checked: !!((cell?.d ?? 0) & 1), onClick: cellEd((q) => { q.d = (q.d ?? 0) ^ 1; if (!q.d) delete q.d; }) },
      { label: 'Kẻ chéo ô lên', icon: I('M1 13L17 1'), checked: !!((cell?.d ?? 0) & 2), onClick: cellEd((q) => { q.d = (q.d ?? 0) ^ 2; if (!q.d) delete q.d; }) },
      { label: 'Bỏ kẻ chéo', icon: I(''), disabled: !cell?.d, onClick: cellEd((q) => { delete q.d; }) },
      { label: 'Căn chữ trong ô', icon: <AlignCenter size={15} />, sub: ([['', 'Căn trái', AlignLeft], ['c', 'Căn giữa', AlignCenter], ['r', 'Căn phải', AlignRight]] as const).map(([a, l, Ic]) => ({ label: l, icon: <Ic size={15} />, checked: (cell?.a ?? '') === a, onClick: cellEd((q) => { if (a) q.a = a; else delete q.a; }) })) },
      { label: 'Tô nền ô', icon: <PaintBucket size={15} />, sub: () => p.color((v) => cellEd((q) => { if (v) q.f = v; else delete q.f; })(), 'Không tô nền', cell?.f ?? ''), subCols: 10 },
      { sep: true },
      { label: 'Kiểu viền bảng', icon: <Grid2x2Plus size={15} />, sub: () => [{ label: 'Không kẻ', icon: glyph('M3 3h28v12H3z', '#94a3b8', '2 2'), checked: tb.ln.s === 'none', onClick: () => p.edit((d) => { d.tb!.ln.s = 'none'; }) }, ...lineMenu(tb.ln.s, '#000000', (s) => p.edit((d) => { d.tb!.ln.s = s; }), HF_LINES.filter(([s]) => ['single', 'double', 'dash', 'dot'].includes(s)))] },
      { label: 'Độ dày viền bảng', icon: <Minus size={15} />, sub: () => widthMenu(tb.ln.w, '#000000', (w) => p.edit((d) => { d.tb!.ln.w = w; })) },
      { label: 'Màu viền bảng', icon: <Palette size={15} />, sub: () => p.color((v) => p.edit((d) => { d.tb!.ln.c = v || '#000000'; }), undefined, tb.ln.c), subCols: 10 },
    ];
  };
  const line = (d: Partial<typeof base>) => p.edit((q) => { q.ln = { ...(q.ln ?? base), ...d }; });
  return [
    { id: 'hftplg', label: 'Mẫu', items: [stack(
      [sm({ id: 'hftpl', label: 'Mẫu có sẵn', tip: `Chọn đường kẻ, khung, dải màu dựng sẵn cho ${name}; chữ đang có giữ nguyên`, icon: LayoutTemplate, menu: () => [...HF_DESIGNS.map((d) => { const q = d.f(p.accent); return { label: d.name, icon: designThumb(q, part), onClick: () => p.apply(q) }; }), { label: 'Trống', icon: designThumb({}, part), onClick: () => p.apply({}) }, ...p.mine] })],
      [sm({ id: 'hfsave', label: 'Lưu mẫu', tip: `Lưu chữ, đường kẻ, dải màu, hình vẽ và bảng của ${name} thành mẫu của tôi`, icon: Star, onClick: p.save })],
    )] },
    { id: 'hflines', label: 'Đường kẻ và khung', items: [stack(
      [sm({ id: 'hfline', label: 'Kiểu nét', tip: 'Kiểu đường kẻ, khung: đơn, đôi, ba, đứt, chấm, dày – mảnh, lượn sóng', icon: SeparatorHorizontal, active: !!ln, menu: () => [{ label: 'Không kẻ', icon: glyph('M3 3h28v12H3z', '#94a3b8', '2 2'), checked: !ln, onClick: () => p.edit((q) => { delete q.ln; }) }, ...lineMenu(ln?.s, base.c, (s) => line({ s }))] }),
        sm({ id: 'hflw', label: 'Độ dày', tip: 'Độ dày của đường kẻ, khung', icon: Minus, menu: () => widthMenu(ln?.w, base.c, (w) => line({ w })) })],
      [sm({ id: 'hflc', label: 'Màu nét', tip: 'Màu của đường kẻ, khung', icon: PenLine, swatch: base.c, menuCols: 10, menu: () => p.color((c) => line({ c: c || '#000000' }), undefined, base.c) }),
        sm({ id: 'hflp', label: 'Vị trí', tip: 'Đặt đường kẻ ở trên, dưới, hai bên hoặc đóng khung', icon: SquareDashed, menu: () => HF_POS.map(([k, label]) => ({ label, icon: posIcon(k, hdr), checked: ln?.p === k, onClick: () => line({ p: k }) })) })],
    )] },
    { id: 'hfband', label: 'Dải màu', items: [stack(
      [sm({ id: 'hfbc', label: 'Màu dải', tip: 'Tô dải màu sau chữ', icon: PaintBucket, swatch: x.fill ?? '#FFFFFF', menuCols: 10, menu: () => p.color((c) => p.edit((q) => { if (c) { q.fill = c; q.ink = inkFor(c); } else { delete q.fill; delete q.ink; delete q.wide; } }), 'Không có dải màu', x.fill ?? '') })],
      [sm({ id: 'hfbi', label: 'Màu chữ', tip: `Màu chữ chung của ${name}; chữ đã đặt màu riêng thì giữ nguyên`, icon: Baseline, swatch: x.ink ?? '#000000', menuCols: 10, menu: () => p.color((c) => p.edit((q) => { if (c) q.ink = c; else delete q.ink; }), 'Tự động', x.ink ?? '') })],
      [sm({ id: 'hfbp', label: 'Cỡ dải', tip: 'Chừa thêm trên, dưới chữ và bề ngang của dải màu, khung', icon: MoveVertical, menu: () => [
        { header: true, label: 'Chừa thêm trên và dưới chữ' }, ...[0, 2, 4, 6, 9, 14, 20].map((v) => ({ label: v + ' pt', icon: glyph(`M8 ${7 - v / 4}h18v${4 + v / 2}H8zM12 9h10`), checked: !!(ln || x.fill) && padOf(x) === v, onClick: () => p.edit((q) => { q.pad = v; }) })), { label: 'Nhập số khác…', icon: <Pencil size={15} />, onClick: () => p.pickMm('Chừa thêm trên và dưới chữ', 'pt', padOf(x), 30, (v) => p.edit((q) => { q.pad = v; })) },
        { sep: true }, { label: 'Rộng bằng vùng chữ', icon: glyph('M4 2h26v14H4zM8 6h18v4H8z'), checked: !x.wide, disabled: !x.fill, onClick: () => p.edit((q) => { delete q.wide; }) }, { label: 'Hết bề ngang trang giấy', icon: glyph('M4 2h26v14H4zM4 6h26v4H4z'), checked: !!x.wide, disabled: !x.fill, onClick: () => p.edit((q) => { q.wide = 1; }) },
      ] })],
    )] },
    { id: 'hfdraw', label: 'Vẽ hình', items: [
      stack([T('sel', 'Chọn', MousePointer2, 'Gõ chữ, bấm vào hình để chọn, kéo để dời')], [T('pen', 'Bút', Pencil, 'Kéo trên trang để vẽ tự do. Bấm Chọn hoặc Esc khi vẽ xong')], [T('line', 'Đường thẳng', Minus, 'Kéo để kẻ đường thẳng, đường chéo; gần ngang hoặc gần đứng tự nắn thẳng')]),
      stack([T('arrow', 'Mũi tên', ArrowRight, 'Kéo để vẽ mũi tên')], [T('rect', 'Chữ nhật', RectangleHorizontal, 'Kéo để vẽ hình chữ nhật; giữ Shift để vẽ hình vuông')], [T('round', 'Bo góc', SquareRoundCorner, 'Kéo để vẽ khung bo góc')]),
      stack([T('oval', 'Elip', Circle, 'Kéo để vẽ elip; giữ Shift để vẽ hình tròn')],
        [sm({ id: 'hfdf', label: 'Tô nền', tip: 'Màu nền của hình đang chọn và hình vẽ tiếp theo', icon: PaintBucket, swatch: pen.f || '#FFFFFF', disabled: flat, menuCols: 10, menu: () => [...p.color((c) => put({ f: c }), 'Không tô nền', pen.f), ...(shape?.f ? [{ sep: true }, { label: 'Nằm sau chữ', icon: <SendToBack size={15} />, checked: !!shape.b, onClick: () => p.editShape((s) => { if (s.b) delete s.b; else s.b = 1; }) }] as MenuItem[] : [])] })],
        [sm({ id: 'hfdx', label: 'Xóa hình', tip: 'Xóa hình đang chọn (Delete)', icon: Trash2, disabled: !shape, onClick: p.delShape })]),
      stack([sm({ id: 'hfds', label: 'Nét vẽ', tip: 'Kiểu nét của hình đang chọn và hình vẽ tiếp theo', icon: SeparatorHorizontal, menu: () => lineMenu(pen.s, pen.c, (s) => put({ s }), HF_LINES.filter(([s]) => s !== 'wave' && (shape?.k ?? tool) !== 'pen' || ['single', 'dash', 'dot', 'dashdot'].includes(s))) })],
        [sm({ id: 'hfdw', label: 'Độ dày nét', tip: 'Độ dày nét của hình đang chọn và hình vẽ tiếp theo', icon: Minus, menu: () => widthMenu(pen.lw, pen.c, (lw) => put({ lw })) })],
        [sm({ id: 'hfdc', label: 'Màu nét vẽ', tip: 'Màu nét của hình đang chọn và hình vẽ tiếp theo', icon: PenLine, swatch: pen.c, menuCols: 10, menu: () => p.color((c) => put({ c: c || '#000000' }), undefined, pen.c) })]),
    ] },
    { id: 'hftbl', label: 'Bảng', items: [big({ id: 'hftb', label: 'Kẻ bảng', tip: `Kẻ bảng dưới dòng chữ của ${name}`, icon: Grid2x2Plus, menuCols: 8, menu: grid }), big({ id: 'hfte', label: 'Sửa bảng', tip: 'Bấm vào một ô rồi chọn: thêm, xóa hàng cột, kẻ chéo, tô nền, viền', icon: TableProperties, disabled: !tb, menu: tableMenu })] },
    { id: 'hflay', label: 'Bố trí', items: [stack(
      [sm({ id: 'hfco', label: 'Chia cột', tip: 'Số cột chữ', icon: Columns2, menu: () => ([[1, 'Một cột, căn giữa'], [2, 'Hai cột: trái, phải'], [3, 'Ba cột: trái, giữa, phải'], ...(tb ? [[0, 'Chỉ có bảng, bỏ dòng chữ']] as const : [])] as const).map(([n, label]) => ({ label, icon: <svg className="hf-demo" viewBox="0 0 34 14" width={34} height={14}><path d={{ 1: 'M9 7h16', 2: 'M2 7h11M21 7h11', 3: 'M2 7h7M13 7h8M25 7h7', 0: 'M3 2h28v10H3zM17 2v10M3 7h28' }[n]} stroke="#000" fill="none" /></svg>, checked: cols === n, onClick: () => p.setCols(n) })) })],
      [sm({ id: 'hfdi', label: 'Cách mép', tip: hdr ? 'Khoảng cách từ mép trên của giấy tới đầu trang' : 'Khoảng cách từ mép dưới của giấy tới chân trang', icon: hdr ? PanelTop : PanelBottom, menu: () => [{ header: true, label: hdr ? 'Đầu trang cách mép trên' : 'Chân trang cách mép dưới' }, ...[5, 8, 10, 12.5, 15, 20].map((v) => ({ label: vn(v) + ' mm', icon: glyph(hdr ? `M7 17V1h20v16M11 ${4 + v / 2}h12` : `M7 1v16h20V1M11 ${14 - v / 2}h12`), checked: p.dist === v, onClick: () => p.setDist(v) })), { sep: true }, { label: 'Nhập số khác…', icon: <Pencil size={15} />, onClick: () => p.pickMm(hdr ? 'Đầu trang cách mép trên' : 'Chân trang cách mép dưới', 'mm', p.dist, 60, p.setDist) }] })],
    )] },
  ];
}
