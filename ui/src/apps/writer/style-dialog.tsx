/* Hộp thoại Tạo kiểu mới / Sửa kiểu: tính năng tương đương "Create New Style from Formatting" + menu Format của Word
   (Phông chữ, Đoạn văn, Tab, Viền, Ngôn ngữ, Đánh số, Phím tắt, Hiệu ứng chữ, Tự động cập nhật, Mẫu cho tài liệu mới)
   nhưng trình bày gọn hơn: một hộp thoại, các thẻ rõ ràng, xem trước ngay bên cạnh. */
import { t as t18 } from '../../i18n/core';
import { raw, rawA } from '../../i18n/raw';
import { useMemo, useRef, useState, type CSSProperties, type ReactNode } from 'react';
import { ColorField } from '../../shell/colors';
import { AlignCenter, AlignJustify, AlignLeft, AlignRight, Bold, ChevronDown, Italic, Plus, SearchCheck, Settings2, Strikethrough, Underline, X } from 'lucide-react';
import { Dialog, VisualSelect } from '../../shell/ui';
import { leaderIcon, lineStyleIcon, lineWidthIcon, tabAlignIcon } from '../../shell/menu-icons';
import { DEF_FRAME, type StyleFrame } from './frame';
import { BULLETS, type TabStop } from './textfmt';
import {
  BASE_LOOK, describeStyle, effective, headingLevel, keyCombo, kindOf, mergeDef, numLevels, numSample, rootOf, styleMarker,
  type NumLv, type StyleBorder, type StyleDef, type StyleFont, type StyleKind, type StyleNum, type StylePara,
  parentOf,
  autoLive,
} from './styles';

type Tab = 'font' | 'para' | 'tabs' | 'border' | 'num' | 'more';
const TABS: [Tab, string][] = [['font', 'Chữ'], ['para', 'Đoạn văn'], ['tabs', 'Tab'], ['border', 'Viền & nền'], ['num', 'Đánh số'], ['more', 'Khác']];
const SIZES = [8, 9, 10, 10.5, 11, 12, 13, 14, 15, 16, 18, 20, 22, 24, 26, 28, 32, 36, 48, 72];
const NUM_FMTS: [string, string][] = [['decimal', '1, 2, 3'], ['decimal-leading-zero', '01, 02, 03'], ['lower-alpha', 'a, b, c'], ['upper-alpha', 'A, B, C'], ['lower-roman', 'i, ii, iii'], ['upper-roman', 'I, II, III']];
const LS_BTNS: [number, string][] = [[1, '1'], [1.15, '1,15'], [1.3, '1,3'], [1.5, '1,5'], [2, '2']];
const SIDES: [StyleBorder['sides'] | 'none', string, CSSProperties][] = [
  ['none', 'Không viền', { border: '1px dashed #cbd5e1' }], ['box', 'Khung', { border: '2px solid #000000' }], ['top', 'Trên', { borderTop: '2px solid #000000' }],
  ['bottom', 'Dưới', { borderBottom: '2px solid #000000' }], ['topbottom', 'Trên và dưới', { borderTop: '2px solid #000000', borderBottom: '2px solid #000000' }], ['left', 'Trái', { borderLeft: '3px solid #000000' }],
];
/** Phím tắt Writer đã dùng – không cho gán trùng */
const RESERVED: Record<string, string> = {
  'Ctrl+B': 'In đậm', 'Ctrl+I': 'In nghiêng', 'Ctrl+U': 'Gạch chân', 'Ctrl+S': 'Lưu', 'Ctrl+O': 'Mở', 'Ctrl+N': 'Mới', 'Ctrl+P': 'In', 'Ctrl+Z': 'Hoàn tác', 'Ctrl+Y': 'Làm lại',
  'Ctrl+F': 'Tìm', 'Ctrl+H': 'Thay thế', 'Ctrl+A': 'Chọn tất cả', 'Ctrl+C': 'Sao chép', 'Ctrl+V': 'Dán', 'Ctrl+X': 'Cắt', 'Ctrl+K': 'Liên kết', 'Ctrl+D': 'Phông chữ',
  'Ctrl+E': 'Căn giữa', 'Ctrl+L': 'Căn trái', 'Ctrl+R': 'Căn phải', 'Ctrl+J': 'Căn đều', 'Ctrl+Alt+1': 'Heading 1', 'Ctrl+Alt+2': 'Heading 2', 'Ctrl+Alt+3': 'Heading 3',
  'Ctrl+Shift+N': 'Normal', 'Ctrl+Shift+C': 'Chép định dạng', 'Ctrl+Shift+V': 'Dán định dạng', F7: 'Chính tả',
};
const num = (v: string) => (v.trim() === '' ? undefined : +v.replace(',', '.'));
const vn = (v: number | undefined) => (v === undefined ? '' : String(v).replace('.', ','));

export type StyleSaveOpts = { template: boolean };
export type StyleDlgTab = Tab;
/** Mẫu số một cấp (%1.%2.) ↔ chữ trước, chữ sau, kèm số các cấp trên */
const parseLv = (t: string, k: number) => {
  const i = t.indexOf('%' + (k + 1));
  const head = i < 0 ? '' : t.slice(0, i), after = i < 0 ? t.replace(/%\d/g, '') : t.slice(i + 2);
  const j = head.search(/%\d/);
  return { before: j < 0 ? head : head.slice(0, j), after, upper: j >= 0 };
};
const buildLv = (before: string, after: string, upper: boolean, k: number) =>
  before.replace(/%/g, '') + (upper ? Array.from({ length: k }, (_, j) => `%${j + 1}.`).join('') : '') + `%${k + 1}` + after.replace(/%/g, '');
/** Chữ của số tại cấp k khi các cấp trên đều là số thứ nhất (xem trước) */
const lvSample = (lv: ReturnType<typeof numLevels>, k: number, i = 1) =>
  lv[k].fmt === 'bullet' ? lv[k].sym ?? '•' : lv[k].text.replace(/%(\d)/g, (_, d: string) => { const j = +d - 1; return numSample({ kind: 'number', fmt: lv[j]?.fmt, before: '', after: '', start: (lv[j]?.start ?? 1) + (j === k ? i - 1 : 0) }, 1); });
/** Khung cho kiểu đoạn: bề rộng, chiều cao, vị trí trên trang và chữ chạy quanh */
export function FrameDialog(p: { init?: StyleFrame; onClose: () => void; onApply: (f: StyleFrame | null) => void }) {
  const [f, setF] = useState<StyleFrame>(() => ({ ...DEF_FRAME, ...p.init, ...(p.init ? { w: p.init.w } : {}) }));
  const [xt, setXt] = useState(typeof f.x === 'number' ? vn(f.x) : '0'), [yt, setYt] = useState(typeof f.y === 'number' ? vn(f.y) : '0');
  const [wt, setWt] = useState(vn(f.w ?? 5)), [ht, setHt] = useState(vn(f.h));
  const v = (s: string) => { const x = num(s); return x !== undefined && Number.isFinite(x) ? x : undefined; };
  const bad = (f.w !== undefined && !(v(wt)! > 0.2 && v(wt)! <= 55)) || (ht.trim() !== '' && !(v(ht)! > 0 && v(ht)! <= 55)) || (typeof f.x === 'number' && v(xt) === undefined) || (typeof f.y === 'number' && v(yt) === undefined);
  const ok = () => p.onApply({ ...f, w: f.w === undefined ? undefined : v(wt), h: v(ht), exact: ht.trim() && f.exact ? true : undefined, x: typeof f.x === 'number' ? v(xt)! : f.x, y: typeof f.y === 'number' ? v(yt)! : f.y });
  const cm = (l: string, t: string, set: (s: string) => void, dis = false) => <label className="field">{l}<input inputMode="decimal" value={t} disabled={dis} onChange={(e) => set(e.target.value)} /></label>;
  return (
    <Dialog title="Khung" onClose={p.onClose} width={520} footer={<>
      <button className="btn" disabled={!p.init} onClick={() => p.onApply(null)}>Bỏ khung</button><span style={{ flex: 1 }} />
      <button className="btn" onClick={p.onClose}>Hủy</button><button className="btn primary" disabled={bad} onClick={ok}>OK</button></>}>
      <div className="frm-dlg">
        <label className="field">Chữ chạy quanh<select value={f.wrap ? '1' : '0'} onChange={(e) => setF({ ...f, wrap: e.target.value === '1' })}><option value="1">Có</option><option value="0">Không</option></select></label>
        <label className="field">Chiều rộng<select value={f.w === undefined ? 'auto' : 'w'} onChange={(e) => setF({ ...f, w: e.target.value === 'w' ? 5 : undefined })}><option value="w">Đúng bằng</option><option value="auto">Tự động</option></select></label>
        {cm('Rộng (cm)', wt, setWt, f.w === undefined)}{cm(f.exact ? 'Cao đúng bằng (cm)' : 'Cao tối thiểu (cm)', ht, setHt)}
        <b>Vị trí ngang</b>
        <label className="field">Vị trí<select value={typeof f.x === 'number' ? 'n' : f.x} onChange={(e) => setF({ ...f, x: e.target.value === 'n' ? 0 : e.target.value as 'left' })}><option value="left">Trái</option><option value="center">Giữa</option><option value="right">Phải</option><option value="n">Cách một khoảng</option></select></label>
        <label className="field">So với<select value={f.hRef} onChange={(e) => setF({ ...f, hRef: e.target.value as 'text' })}><option value="text">Cột</option><option value="margin">Lề</option><option value="page">Trang</option></select></label>
        {typeof f.x === 'number' && cm('Khoảng cách ngang (cm)', xt, setXt)}
        <b>Vị trí dọc</b>
        <label className="field">Vị trí<select value={typeof f.y === 'number' ? 'n' : f.y} onChange={(e) => { const y = e.target.value; setF({ ...f, y: y === 'n' ? 0 : y as 'top', vRef: y !== 'n' && f.vRef === 'text' ? 'margin' : f.vRef }); }}><option value="n">Cách một khoảng</option><option value="top">Trên cùng</option><option value="center">Giữa</option><option value="bottom">Dưới cùng</option></select></label>
        <label className="field">So với<select value={f.vRef} onChange={(e) => { const r = e.target.value as 'text'; setF({ ...f, vRef: r, y: r === 'text' ? (typeof f.y === 'number' ? f.y : 0) : f.y }); }}><option value="text">Đoạn</option><option value="margin">Lề</option><option value="page">Trang</option></select></label>
        {typeof f.y === 'number' && cm('Khoảng cách dọc (cm)', yt, setYt)}
        <b />
        <label className="chk"><input type="checkbox" checked={f.vRef === 'text'} onChange={(e) => setF({ ...f, vRef: e.target.checked ? 'text' : 'page', y: e.target.checked && typeof f.y !== 'number' ? 0 : f.y })} /> Di chuyển cùng chữ</label>
        <label className="chk"><input type="checkbox" checked={!!f.lock} onChange={(e) => setF({ ...f, lock: e.target.checked || undefined })} /> Khóa neo</label>
      </div>
    </Dialog>
  );
}

export function StyleDialog(p: {
  init: StyleDef; isNew: boolean; all: StyleDef[]; fonts: string[]; doc: { family: string; size: number }; accent: string;
  /** mở sẵn thẻ (vd. Đánh số từ chuột phải › Đánh số và dấu đầu dòng…) và cấp đang sửa */
  tab?: Tab; lvl?: number;
  onClose: () => void; onSave: (s: StyleDef, o: StyleSaveOpts) => void;
}) {
  const [s, setS] = useState<StyleDef>(() => structuredClone(p.init));
  const [tab, setTab] = useState<Tab>(p.tab ?? 'font');
  const [lvSel, setLvSel] = useState<number>(p.lvl ?? p.init.para.num?.lvl ?? 0);
  const [template, setTemplate] = useState(false), [frameDlg, setFrameDlg] = useState(false);
  const kind: StyleKind = kindOf(s);
  const isChar = kind === 'char';
  const setF = (x: Partial<StyleFont>) => setS((o) => ({ ...o, font: { ...o.font, ...x } }));
  const setP = (x: Partial<StylePara>) => setS((o) => ({ ...o, para: { ...o.para, ...x } }));
  const sid = s.id || '__new__';
  const tmpAll = useMemo(() => [...p.all.filter((x) => x.id !== s.id), { ...s, id: sid }], [p.all, s, sid]);
  // giá trị thừa hưởng (theo kiểu gốc) để hiện trạng thái nút và chữ mờ trong ô nhập
  const root = isChar ? 'Normal' : rootOf(sid, tmpAll);
  const baseEff = s.base ? effective(s.base, tmpAll) : undefined;
  const inhFont: StyleFont = mergeDef(mergeDef({ family: p.doc.family, size: p.doc.size } as StyleFont, isChar ? {} : BASE_LOOK[root] ?? {}), baseEff?.font ?? {});
  const inhPara: StylePara = isChar ? {} : baseEff?.para ?? {};
  const f = mergeDef(inhFont, s.font), pa = mergeDef(inhPara, s.para);
  const own = s.font, op = s.para;
  const nameTaken = p.all.some((x) => x.id !== s.id && x.name.toLowerCase() === s.name.trim().toLowerCase());
  // "Dựa trên": cùng loại, không phải chính nó hay kiểu dựa trên nó (tránh vòng lặp)
  const descOf = (id: string): boolean => { const seen = new Set<string>(); for (let x = p.all.find((y) => y.id === id); x && !seen.has(x.id); x = p.all.find((y) => y.id === parentOf(x!))) { seen.add(x.id); if (x.id === s.id) return true; } return false; };
  const bases = p.all.filter((x) => x.id !== s.id && !(s.id && descOf(x.id)) && (isChar ? kindOf(x) === 'char' : kindOf(x) !== 'char'));
  const paraStyles = p.all.filter((x) => kindOf(x) !== 'char' && x.id !== s.id);
  const label = (x: StyleDef) => `${kindOf(x) === 'char' ? 'a' : '¶'}  ${x.name}`;

  /* ---- xem trước ---- */
  const scale = 0.55;
  const cm = (v?: number) => (v ?? 0) * 37.8 * scale;
  const prevStyle: CSSProperties = {
    fontFamily: f.family, fontSize: Math.min(26, (f.size ?? 13) * 1.333 * 0.85), fontWeight: f.bold ? 700 : 400, fontStyle: f.italic ? 'italic' : 'normal',
    textDecoration: [f.underline && 'underline', f.strike && 'line-through'].filter(Boolean).join(' ') || 'none', color: f.color ?? (root === 'Heading1' || root === 'Title' ? p.accent : undefined),
    textTransform: f.caps ? 'uppercase' : undefined, fontVariantCaps: f.smallCaps ? 'small-caps' : undefined, textShadow: f.shadow ? '1px 1px 2px rgba(0,0,0,.35)' : undefined, letterSpacing: f.spacing ? f.spacing * 1.333 + 'px' : undefined,
    ...(isChar ? {} : {
      textAlign: (pa.align as CSSProperties['textAlign']) ?? 'justify', marginLeft: cm(pa.left), marginRight: cm(pa.right), textIndent: cm(pa.first),
      marginTop: (pa.before ?? 0) * 0.9, marginBottom: (pa.after ?? 6) * 0.9, lineHeight: pa.exact ? pa.exact * 1.333 * 0.85 + 'px' : 1.2 * (pa.ls ?? 1),
      background: pa.shade ?? undefined,
      ...(pa.border ? (() => { const b = pa.border, v = `${Math.max(1, b.width * 1.333)}px ${b.style} ${b.color}`; const o: CSSProperties = { padding: '2px 4px' }; if (b.sides === 'box') o.border = v; if (b.sides === 'top' || b.sides === 'topbottom') o.borderTop = v; if (b.sides === 'bottom' || b.sides === 'topbottom') o.borderBottom = v; if (b.sides === 'left') o.borderLeft = v; return o; })() : {}),
    }),
  };
  const sample = 'Mẫu chữ của kiểu – Bộ Khoa học và Công nghệ, Ủy ban nhân dân tỉnh. Đoạn văn mẫu để xem phông chữ, thụt lề, giãn cách và khoảng cách dòng.';
  const numPrefix = (i: number) => (pa.num ? <span style={{ display: 'inline-block', boxSizing: 'border-box', minWidth: pa.first && pa.first < 0 ? cm(-pa.first) : undefined, paddingRight: pa.first && pa.first < 0 ? 2 : 0, marginRight: pa.first && pa.first < 0 ? 0 : 6, textIndent: 0 }}>{numSample(pa.num, i)}</span> : null);

  /* ---- phần tử nhập dùng chung ---- */
  const numIn = (lbl: string, v: number | undefined, inh: number | undefined, set: (v: number | undefined) => void, unit: string, o: { step?: number; min?: number; disabled?: boolean } = {}) => (
    <label className="sd-f">{lbl}<span className="sd-u"><input type="number" step={o.step ?? 0.1} min={o.min} disabled={o.disabled} value={v ?? ''} placeholder={inh === undefined ? 'theo gốc' : vn(inh)} onChange={(e) => set(num(e.target.value))} />{unit}</span></label>
  );
  const tgl = (on: boolean, title: string, icon: ReactNode, onClick: () => void, dis = false) => <button type="button" className={'sd-tgl' + (on ? ' on' : '')} title={title} aria-pressed={on} disabled={dis} onClick={onClick}>{icon}</button>;
  const special = pa.first === undefined || pa.first === 0 ? 'none' : pa.first < 0 ? 'hanging' : 'first';
  // Như hộp thoại Word: "Thụt lề trái" là vị trí dòng đầu khi thụt treo; lưu (và ghi DOCX) lề trái = vị trí chữ các dòng sau
  const hang = pa.first !== undefined && pa.first < 0 ? -pa.first : 0;
  const shownLeft = r2((pa.left ?? 0) - hang);

  /* ---- phím tắt ---- */
  const [keyMsg, setKeyMsg] = useState('');
  const keyRef = useRef<HTMLInputElement>(null);
  const onKey = (e: React.KeyboardEvent) => {
    if (e.key === 'Tab') return;
    e.preventDefault(); e.stopPropagation();
    if (e.key === 'Backspace' || e.key === 'Delete') { setS({ ...s, key: undefined }); setKeyMsg(''); return; }
    const k = keyCombo(e.nativeEvent);
    if (!k) { setKeyMsg('Dùng tổ hợp có Ctrl hoặc Alt, ví dụ Ctrl+Alt+K.'); return; }
    if (RESERVED[k]) { setKeyMsg(`${k} đang dùng cho lệnh “${t18(RESERVED[k])}”. Hãy chọn tổ hợp khác.`); return; }
    const other = p.all.find((x) => x.key === k && x.id !== s.id);
    setS({ ...s, key: k });
    setKeyMsg(other ? `${k} đang gán cho kiểu “${other.name}” – sẽ chuyển sang kiểu này.` : `Đã gán ${k}.`);
  };

  const setNum = (n: StyleNum | null | undefined) => {
    // bật đánh số lần đầu → thụt treo 0,63 cm như Word (nếu chưa đặt thụt lề)
    const x: Partial<StylePara> = { num: n };
    if (n && !inhPara.num && !op.num && op.first === undefined && op.left === undefined) { x.left = 0.63; x.first = -0.63; }
    setP(x);
  };
  // cấp đánh số: cấp của kiểu (base) sửa ngay trên kiểu; cấp khác ghi vào lv[k]
  const base = pa.num?.lvl ?? 0;
  const levels = pa.num ? numLevels(pa.num, pa) : [];
  const setLv = (k: number, x: Partial<NumLv>) => {
    if (!pa.num) return;
    const lv = Array.from({ length: 9 }, (_, i) => pa.num!.lv?.[i]);
    lv[k] = { fmt: levels[k].fmt, start: levels[k].start, ...(pa.num.kind === 'bullet' ? { sym: levels[k].sym } : { text: levels[k].text }), left: levels[k].left, hang: levels[k].hang, ...lv[k], ...x };
    setP({ num: { ...pa.num, lv } });
  };
  // kiểu nối danh sách Word có mẫu số riêng (text) → đổi chữ trước/sau thì dựng lại mẫu, giữ phần số cấp trên
  const setBaseNum = (x: Partial<StyleNum>) => {
    const n = { ...pa.num!, ...x };
    if (n.text !== undefined) n.text = buildLv(n.before ?? '', n.after ?? '', parseLv(n.text, base).upper, base);
    setP({ num: n });
  };
  const curSym = pa.num?.kind === 'bullet' ? (lvSel === base ? pa.num.sym ?? '•' : levels[lvSel]?.sym ?? '') : '';
  const setSym = (b: string) => (lvSel === base ? setP({ num: { ...pa.num!, kind: 'bullet', sym: b } }) : setLv(lvSel, { sym: b }));
  const exLines: [number, number][] = pa.num ? (lvSel === base ? [[base, 1], [Math.min(8, base + 1), 1], [Math.min(8, base + 1), 2], [base, 2]] : [[base, 1], [lvSel, 1], [lvSel, 2], [base, 2]]) : [];
  const body: Record<Tab, ReactNode> = {
    font: (
      <div className="sd-grid">
        <label className="sd-f wide">Phông chữ<select value={own.family ?? ''} onChange={(e) => setF({ family: e.target.value || undefined })}><option value="">Theo kiểu gốc ({inhFont.family})</option>{Array.from(new Set([...p.fonts, ...(own.family ? [own.family] : [])])).map((x) => <option key={x} value={x} style={{ fontFamily: x }}>{x}</option>)}</select></label>
        <label className="sd-f">Cỡ chữ<span className="sd-u"><input list="sd-sizes" type="number" min={4} max={400} step={0.5} value={own.size ?? ''} placeholder={vn(inhFont.size)} onChange={(e) => setF({ size: num(e.target.value) })} />pt</span><datalist id="sd-sizes">{SIZES.map((x) => <option key={x} value={x} />)}</datalist></label>
        <div className="sd-f wide">Kiểu chữ
          <div className="sd-row">
            {tgl(!!f.bold, 'Đậm', <Bold size={15} />, () => setF({ bold: !f.bold }))}
            {tgl(!!f.italic, 'Nghiêng', <Italic size={15} />, () => setF({ italic: !f.italic }))}
            {tgl(!!f.underline, 'Gạch chân', <Underline size={15} />, () => setF({ underline: !f.underline }))}
            {tgl(!!f.strike, 'Gạch ngang', <Strikethrough size={15} />, () => setF({ strike: !f.strike }))}
            <label className="sd-color"><ColorField label="Màu chữ" value={f.color ?? '#000000'} onChange={(c) => setF({ color: c })} />Màu chữ</label>
            {own.color && <button type="button" className="link-btn" onClick={() => setF({ color: undefined })}>Màu theo gốc</button>}
          </div>
        </div>
        <div className="sd-f wide">Hiệu ứng
          <div className="sd-row">
            <label className="chk"><input type="checkbox" checked={!!f.caps} onChange={(e) => setF({ caps: e.target.checked, ...(e.target.checked ? { smallCaps: false } : {}) })} /> CHỮ IN HOA</label>
            <label className="chk"><input type="checkbox" checked={!!f.smallCaps} onChange={(e) => setF({ smallCaps: e.target.checked, ...(e.target.checked ? { caps: false } : {}) })} /> <span style={{ fontVariantCaps: 'small-caps' }}>Chữ Hoa Nhỏ</span></label>
            <label className="chk"><input type="checkbox" checked={!!f.shadow} onChange={(e) => setF({ shadow: e.target.checked })} /> <span style={{ textShadow: '1px 1px 2px rgba(0,0,0,.35)' }}>Đổ bóng</span></label>
          </div>
        </div>
        {numIn('Giãn chữ', own.spacing, inhFont.spacing ?? 0, (v) => setF({ spacing: v }), 'pt')}
      </div>
    ),
    para: (
      <div className="sd-grid">
        <div className="sd-f wide">Căn lề
          <div className="sd-row">
            {tgl(pa.align === 'left', 'Căn trái', <AlignLeft size={15} />, () => setP({ align: 'left' }))}
            {tgl(pa.align === 'center', 'Căn giữa', <AlignCenter size={15} />, () => setP({ align: 'center' }))}
            {tgl(pa.align === 'right', 'Căn phải', <AlignRight size={15} />, () => setP({ align: 'right' }))}
            {tgl(pa.align === 'justify' || !pa.align, 'Căn đều hai bên', <AlignJustify size={15} />, () => setP({ align: 'justify' }))}
          </div>
        </div>
        {numIn('Thụt lề trái', op.left !== undefined ? r2(op.left - hang) : undefined, r2((inhPara.left ?? 0) - hang), (v) => setP({ left: v === undefined ? undefined : r2(v + hang) }), 'cm', { min: -5 })}
        {numIn('Thụt lề phải', op.right, inhPara.right ?? 0, (v) => setP({ right: v }), 'cm', { min: -5 })}
        <label className="sd-f">Dòng đầu tiên<select value={special} onChange={(e) => { const v = e.target.value; const by = Math.abs(pa.first || 1.27); setP({ first: v === 'none' ? 0 : v === 'first' ? by : -by, left: r2(shownLeft + (v === 'hanging' ? by : 0)) }); }}>
          <option value="none">Không thụt</option><option value="first">Thụt vào</option><option value="hanging">Thụt treo (lùi ra)</option></select></label>
        {numIn('Bằng', pa.first ? Math.abs(pa.first) : undefined, undefined, (v) => setP((pa.first ?? 0) < 0 ? { first: -(v ?? 0), left: r2(shownLeft + (v ?? 0)) } : { first: v ?? 0 }), 'cm', { min: 0, disabled: special === 'none' })}
        {numIn('Cách đoạn trên', op.before, inhPara.before, (v) => setP({ before: v }), 'pt', { step: 1, min: 0 })}
        {numIn('Cách đoạn dưới', op.after, inhPara.after, (v) => setP({ after: v }), 'pt', { step: 1, min: 0 })}
        <div className="sd-f wide">Khoảng cách dòng
          <div className="sd-row">
            {LS_BTNS.map(([v, t]) => <button type="button" key={v} className={'sd-chip' + (!pa.exact && (pa.ls ?? 1) === v ? ' on' : '')} onClick={() => setP({ ls: v, exact: undefined })}>{t}</button>)}
            <button type="button" className={'sd-chip' + (pa.exact ? ' on' : '')} onClick={() => setP({ exact: pa.exact ?? Math.round((f.size ?? 13) * 1.3), ls: undefined })}>Cố định</button>
            {pa.exact ? <span className="sd-u"><input type="number" min={4} step={0.5} value={pa.exact} onChange={(e) => setP({ exact: num(e.target.value) })} style={{ width: 64 }} />pt</span> : null}
          </div>
        </div>
        <label className="sd-f">Cấp đề mục<select value={headingLevel(s.id) ?? pa.outline ?? 0} disabled={s.builtin} onChange={(e) => { const v = +e.target.value; setP({ outline: v || (inhPara.outline ? 0 : undefined), ...(v && pa.keepNext === undefined ? { keepNext: true } : {}) }); }}>
          <option value={0}>Văn bản thường</option>{[1, 2, 3, 4, 5, 6, 7, 8, 9].map((n) => <option key={n} value={n}>Cấp {n} (như Heading {n})</option>)}</select>
          <small className="muted">Đề mục vào mục lục, ngăn Dẫn hướng và đánh số đề mục tự động.</small></label>
        <span />
        <label className="chk wide"><input type="checkbox" checked={!!pa.keepNext} onChange={(e) => setP({ keepNext: e.target.checked })} /> Giữ cùng trang với đoạn sau (dùng cho đề mục)</label>
      </div>
    ),
    tabs: (
      <div>
        <p className="sd-hint">Điểm dừng tab giúp căn chữ thẳng cột, ví dụ “Họ và tên: ……”. Nhấn Tab trong đoạn để nhảy tới điểm dừng kế tiếp.</p>
        {(pa.tabs ?? []).map((t, i) => (
          <div key={i} className="sd-row" style={{ marginBottom: 4 }}>
            <span className="sd-u"><input type="number" step={0.25} min={0} value={Math.round(t.pos * 100) / 100} onChange={(e) => setP({ tabs: (pa.tabs ?? []).map((x, k) => (k === i ? { ...x, pos: num(e.target.value) ?? 0 } : x)) })} style={{ width: 70 }} />cm</span>
            <VisualSelect value={t.align} onChange={(v) => setP({ tabs: (pa.tabs ?? []).map((x, k) => (k === i ? { ...x, align: v } : x)) })} options={([['left', 'Căn trái'], ['center', 'Căn giữa'], ['right', 'Căn phải']] as [TabStop['align'], string][]).map(([v, l]) => ({ value: v, label: l, icon: tabAlignIcon(v) }))} />
            <VisualSelect value={t.leader} onChange={(v) => setP({ tabs: (pa.tabs ?? []).map((x, k) => (k === i ? { ...x, leader: v } : x)) })} options={([['none', 'Để trống'], ['dots', 'Dẫn chấm'], ['dash', 'Dẫn gạch'], ['line', 'Gạch liền']] as [TabStop['leader'], string][]).map(([v, l]) => ({ value: v, label: l, icon: leaderIcon(v) }))} />
            <button type="button" className="icon-btn" onClick={() => setP({ tabs: (pa.tabs ?? []).filter((_, k) => k !== i) })} title="Xóa điểm dừng"><X size={13} /></button>
          </div>
        ))}
        <div className="sd-row">
          <button type="button" className="btn" onClick={() => setP({ tabs: [...(pa.tabs ?? []), { pos: pa.tabs?.length ? Math.max(...pa.tabs.map((x) => x.pos)) + 2 : 8, align: 'left', leader: 'none' }] })}>+ Thêm điểm dừng</button>
          <button type="button" className="btn" onClick={() => setP({ tabs: [...(pa.tabs ?? []), { pos: 16, align: 'right', leader: 'dots' }] })}>+ Dẫn chấm tới lề phải</button>
          {op.tabs !== undefined && <button type="button" className="link-btn" onClick={() => setP({ tabs: undefined })}>Theo kiểu gốc</button>}
        </div>
      </div>
    ),
    border: (
      <div className="sd-grid">
        <div className="sd-f wide">Viền đoạn
          <div className="sd-row">
            {SIDES.map(([v, t, css]) => <button type="button" key={v} title={t} className={'sd-side' + (((pa.border?.sides ?? 'none') === v) ? ' on' : '')} onClick={() => setP({ border: v === 'none' ? (inhPara.border ? null : undefined) : { style: 'solid', width: 0.75, color: '#000000', ...(pa.border ?? {}), sides: v } })}><i style={css} /><small>{t}</small></button>)}
          </div>
        </div>
        {pa.border && <>
          <label className="sd-f">Kiểu nét<VisualSelect value={pa.border.style} onChange={(v) => setP({ border: { ...pa.border!, style: v } })} options={([['solid', 'Nét liền'], ['double', 'Nét đôi'], ['dashed', 'Nét đứt'], ['dotted', 'Chấm chấm']] as [StyleBorder['style'], string][]).map(([v, l]) => ({ value: v, label: l, icon: lineStyleIcon(v) }))} /></label>
          <label className="sd-f">Độ dày<VisualSelect value={pa.border.width} onChange={(v) => setP({ border: { ...pa.border!, width: v } })} options={[0.5, 0.75, 1, 1.5, 2.25, 3, 4.5].map((w) => ({ value: w, label: `${vn(w)} pt`, icon: lineWidthIcon(w) }))} /></label>
          <label className="sd-f">Màu viền<ColorField label="Màu viền" value={pa.border.color} onChange={(c) => setP({ border: { ...pa.border!, color: c } })} /></label>
        </>}
        <div className="sd-f wide">Tô nền đoạn
          <div className="sd-row">
            {['#FFF2CC', '#E2EFDA', '#DDEBF7', '#FCE4D6', '#EDEDED', '#D9D9D9'].map((c) => <button type="button" key={c} className={'sd-sw' + (pa.shade === c ? ' on' : '')} style={{ background: c }} title={c} onClick={() => setP({ shade: c })} />)}
            <label className="sd-color"><ColorField label="Màu nền đoạn" value={pa.shade ?? '#FFFFFF'} onChange={(c) => setP({ shade: c })} />Màu nền</label>
            <button type="button" className="link-btn" onClick={() => setP({ shade: inhPara.shade ? null : undefined })}>Không tô</button>
          </div>
        </div>
      </div>
    ),
    num: (
      <div className="sd-grid">
        <div className="sd-f wide">Kiểu đánh số
          <div className="sd-row">
            <button type="button" className={'sd-chip' + (!pa.num ? ' on' : '')} onClick={() => setNum(inhPara.num ? null : undefined)}>Không</button>
            <button type="button" className={'sd-chip' + (pa.num?.kind === 'bullet' ? ' on' : '')} onClick={() => setNum({ kind: 'bullet', sym: pa.num?.sym && pa.num.kind === 'bullet' ? pa.num.sym : '•' })}>Dấu đầu dòng</button>
            <button type="button" className={'sd-chip' + (pa.num?.kind === 'number' ? ' on' : '')} onClick={() => setNum({ kind: 'number', fmt: 'decimal', after: '.', start: 1 })}>Đánh số</button>
          </div>
        </div>
        {pa.num && <div className="sd-f wide">Cấp
          <div className="sd-row sd-lvls" role="tablist" aria-label="Cấp đánh số">
            {Array.from({ length: 9 }, (_, k) => <button type="button" key={k} role="tab" aria-selected={lvSel === k} className={'sd-chip' + (lvSel === k ? ' on' : '')} title={k === base ? `Cấp ${k + 1}: cấp của chính kiểu này` : `Cấp ${k + 1}: đoạn lùi vào bằng Tăng thụt lề hoặc Tab ở đầu đoạn`} onClick={() => setLvSel(k)}>{k + 1}{k === base ? ' ●' : ''}</button>)}
          </div>
        </div>}
        {pa.num && lvSel !== base && <p className="sd-hint wide">Cấp {lvSel + 1} dùng cho đoạn cùng kiểu được lùi vào (chuột phải › Tăng thụt lề, hoặc Tab ở đầu đoạn). Số cấp này không vào mục lục.</p>}
        {pa.num?.kind === 'bullet' && <div className="sd-f wide">Ký hiệu
          <div className="sd-bullets">
            {BULLETS.map((b) => <button type="button" key={b} className={curSym === b ? 'on' : ''} onClick={() => setSym(b)}>{b}</button>)}
            <input maxLength={3} placeholder="tự gõ" value={BULLETS.includes(curSym) ? '' : curSym} onChange={(e) => e.target.value && setSym(e.target.value)} />
          </div>
        </div>}
        {pa.num?.kind === 'number' && lvSel === base && <>
          <label className="sd-f">Dạng số<select value={pa.num.fmt ?? 'decimal'} onChange={(e) => setBaseNum({ fmt: e.target.value })}>{NUM_FMTS.map(([v, t]) => <option key={v} value={v}>{t}</option>)}</select></label>
          <label className="sd-f">Chữ trước số<input value={pa.num.before ?? ''} placeholder="vd: Điều " onChange={(e) => setBaseNum({ before: e.target.value })} /></label>
          <label className="sd-f">Chữ sau số<input value={pa.num.after ?? ''} placeholder="vd: . hoặc )" onChange={(e) => setBaseNum({ after: e.target.value })} /></label>
          <label className="sd-f">Bắt đầu từ<input type="number" min={0} value={pa.num.start ?? 1} onChange={(e) => setP({ num: { ...pa.num!, start: Math.max(0, Math.round(num(e.target.value) ?? 1)) } })} /></label>
        </>}
        {pa.num?.kind === 'number' && lvSel !== base && (() => { const pl = parseLv(levels[lvSel].text, lvSel); return <>
          <label className="sd-f">Dạng số<select value={levels[lvSel].fmt} onChange={(e) => setLv(lvSel, { fmt: e.target.value })}>{NUM_FMTS.map(([v, t]) => <option key={v} value={v}>{t}</option>)}</select></label>
          <label className="sd-f">Chữ trước số<input value={pl.before} onChange={(e) => setLv(lvSel, { text: buildLv(e.target.value, pl.after, pl.upper, lvSel) })} /></label>
          <label className="sd-f">Chữ sau số<input value={pl.after} placeholder="vd: . hoặc )" onChange={(e) => setLv(lvSel, { text: buildLv(pl.before, e.target.value, pl.upper, lvSel) })} /></label>
          <label className="sd-f">Bắt đầu từ<input type="number" min={0} value={levels[lvSel].start} onChange={(e) => setLv(lvSel, { start: Math.max(0, Math.round(num(e.target.value) ?? 1)) })} /></label>
          {lvSel > 0 && <label className="chk wide"><input type="checkbox" checked={pl.upper} onChange={(e) => setLv(lvSel, { text: buildLv(pl.before, pl.after, e.target.checked, lvSel), ...(e.target.checked ? { fmt: 'decimal' } : {}) })} /> Kèm số các cấp trên (vd. 1.1., 1.1.1. như đề mục)</label>}
        </>; })()}
        {pa.num && <div className="sd-f wide">Ví dụ<div className="sd-numex sd-lvex">{exLines.map(([k, i], j) => <span key={j} style={{ paddingLeft: Math.max(0, k - Math.min(base, lvSel)) * 14 }}>{lvSample(levels, k, i)} <i>{k === base ? 'đoạn cùng kiểu' : `cấp ${k + 1}`}</i></span>)}</div></div>}
        {pa.num && (lvSel === base
          ? <NumPosFields preset="Mức lùi" marker={numSample(pa.num, 1)} left={pa.left ?? 0} first={pa.first ?? 0} onChange={(left, first) => setP({ left, first })} />
          : <NumPosFields preset="Mức lùi" marker={lvSample(levels, lvSel)} left={levels[lvSel].left} first={-levels[lvSel].hang} onChange={(left, first) => setLv(lvSel, { left, hang: Math.max(0, -first) })} />)}
        {pa.num && lvSel === base && <p className="sd-hint wide">Mọi đoạn dùng kiểu này tự đánh số liên tục trong tài liệu. Muốn một đoạn làm dòng con (cấp 2, 3…): chuột phải vào đoạn › Tăng thụt lề, hoặc nhấn Tab ở đầu đoạn; chọn Cấp ở trên để đặt dạng số của từng cấp.</p>}
      </div>
    ),
    more: (
      <div className="sd-grid">
        <label className="sd-f">Ngôn ngữ soát chính tả<select value={s.lang ?? ''} onChange={(e) => setS({ ...s, lang: e.target.value || undefined })}><option value="">Theo kiểu gốc</option><option value="vi-VN">Tiếng Việt</option><option value="en-US">Tiếng Anh</option><option value="none">Không soát chính tả</option></select></label>
        <label className="sd-f">Phím tắt áp dụng kiểu<span className="sd-u"><input ref={keyRef} readOnly value={s.key ?? ''} placeholder="Bấm vào đây rồi nhấn phím…" onKeyDown={onKey} style={{ width: 170 }} />{s.key && <button type="button" className="icon-btn" title="Bỏ phím tắt" onClick={() => { setS({ ...s, key: undefined }); setKeyMsg(''); }}><X size={13} /></button>}</span>{keyMsg && <small className={/đang dùng cho|Dùng tổ hợp/.test(keyMsg) ? 'err' : 'muted'}>{keyMsg}</small>}</label>
        <label className="chk wide"><input type="checkbox" checked={autoLive(s)} disabled={isChar} onChange={(e) => setS({ ...s, auto: e.target.checked, autoOn: e.target.checked || undefined })} /> Tự động cập nhật: khi sửa định dạng một đoạn dùng kiểu này, kiểu và mọi đoạn khác cùng thay đổi</label>
        <div className="sd-f wide">Khung chứa đoạn<div className="sd-row"><button type="button" className="btn" disabled={isChar || s.id === 'Normal'} onClick={() => setFrameDlg(true)}>Khung…</button><span className="muted">{pa.frame ? <>Rộng {pa.frame.w ? `${vn(pa.frame.w)} cm` : 'tự động'}{pa.frame.wrap ? ', chữ chạy quanh' : ', đứng riêng'}</> : 'Không có khung'}</span></div></div>
        {frameDlg && <FrameDialog init={pa.frame ?? undefined} onClose={() => setFrameDlg(false)} onApply={(f) => { setP({ frame: f ?? (inhPara.frame ? null : undefined) }); setFrameDlg(false); }} />}
      </div>
    ),
  };
  const charTabs: Tab[] = ['font', 'more'];
  const shownTab = isChar && !charTabs.includes(tab) ? 'font' : tab;
  return (
    <Dialog title={p.isNew ? 'Tạo kiểu mới' : `Sửa kiểu: ${p.init.name}`} onClose={p.onClose} width={760}
      footer={<>
        <label className="chk"><input type="checkbox" checked={!!s.quick} onChange={(e) => setS({ ...s, quick: e.target.checked })} /> Hiện trong bộ sưu tập Kiểu</label>
        <label className="chk" title="Lưu kiểu này để mọi tài liệu mới đều có"><input type="checkbox" checked={template} onChange={(e) => setTemplate(e.target.checked)} /> Dùng cho cả tài liệu mới</label>
        <span style={{ flex: 1 }} />
        <button className="btn" onClick={p.onClose}>Hủy</button>
        <button className="btn primary" disabled={!s.name.trim() || nameTaken} onClick={() => p.onSave({ ...s, name: s.name.trim() }, { template })}>Đồng ý</button>
      </>}>
      <div className="sd">
        <div className="sd-top">
          <label className="sd-f">Tên kiểu<input autoFocus={p.isNew} value={s.name} disabled={s.builtin} onChange={(e) => setS({ ...s, name: e.target.value })} />{nameTaken && <small className="err">Tên này đã có</small>}</label>
          <div className="sd-f">Loại kiểu
            <div className="sd-seg">
              {([['para', 'Đoạn văn', 'Áp cho cả đoạn: phông chữ và bố cục đoạn'], ['char', 'Ký tự', 'Chỉ áp cho chữ đang bôi đen'], ['linked', 'Cả hai', 'Bôi đen chữ thì áp cho chữ, đặt con trỏ thì áp cho cả đoạn']] as [StyleKind, string, string][]).map(([v, t, tip]) => (
                <button type="button" key={v} title={tip} disabled={s.builtin || (!p.isNew && (v === 'char') !== isChar)} className={kind === v ? 'on' : ''} onClick={() => setS({ ...s, type: v, base: v === 'char' ? undefined : s.base ?? 'Normal', next: v === 'char' ? undefined : s.next })}>{t}</button>
              ))}
            </div>
          </div>
          <label className="sd-f">Dựa trên kiểu<select value={parentOf(s) ?? ''} disabled={s.id === 'Normal'} onChange={(e) => setS({ ...s, base: e.target.value || undefined, up: undefined, own: undefined })}>{(isChar || s.id === 'Normal') && <option value="">{isChar ? '(Phông của đoạn)' : '(không)'}</option>}{bases.map((b) => <option key={b.id} value={b.id}>{label(b)}</option>)}</select></label>
          {!isChar && <label className="sd-f">Đoạn tiếp theo dùng kiểu<select value={s.next ?? (s.builtin && s.id !== 'Normal' ? 'Normal' : '')} onChange={(e) => setS({ ...s, next: e.target.value || undefined })}><option value="">{`¶  ${s.name || 'Kiểu này'} (chính nó)`}</option>{paraStyles.map((b) => <option key={b.id} value={b.id}>{label(b)}</option>)}</select></label>}
        </div>
        <div className="sd-main">
          <div className="sd-left">
            <div className="sd-tabs" role="tablist">
              {TABS.map(([t, txt]) => <button type="button" key={t} role="tab" aria-selected={shownTab === t} className={shownTab === t ? 'on' : ''} disabled={isChar && !charTabs.includes(t)} onClick={() => setTab(t)}>{txt}</button>)}
            </div>
            <div className="sd-body">{body[shownTab]}</div>
          </div>
          <div className="sd-right">
            <div className="sd-prev">
              <div className="sd-ghost">Đoạn văn phía trước. Đoạn văn phía trước. Đoạn văn phía trước.</div>
              {isChar
                ? <div style={{ textAlign: 'justify' }}>Đoạn văn thường có <span style={prevStyle}>chữ dùng kiểu {raw(s.name) || 'mới'}</span> ở giữa câu để thấy khác biệt.</div>
                : <><div style={prevStyle}>{numPrefix(1)}{raw(sample)}</div>{pa.num && <div style={prevStyle}>{numPrefix(2)}Đoạn thứ hai cùng kiểu.</div>}</>}
              <div className="sd-ghost">Đoạn văn phía sau. Đoạn văn phía sau. Đoạn văn phía sau.</div>
            </div>
            <div className="sd-desc">{describeStyle(s, tmpAll)}</div>
          </div>
        </div>
      </div>
    </Dialog>
  );
}

/* ---------- ngăn Kiểu (như ngăn Styles của Word) ---------- */
export function StylesPane(p: {
  all: StyleDef[]; cur: string; count: (id: string) => number; pal: string;
  onApply: (id: string) => void; onEdit: (id: string) => void; onNew: () => void; onDelete: (id: string) => void;
  onSelectAll: (id: string) => void; onToggleQuick: (id: string) => void; onClearDirect: () => void; onInspect: () => string; onManage: () => void; onClose: () => void;
}) {
  const [preview, setPreview] = useState(true);
  const [menu, setMenu] = useState<string | null>(null);
  const [inspect, setInspect] = useState<string | null>(null);
  const sorted = useMemo(() => [...p.all].sort((a, b) => (a.builtin === b.builtin ? a.name.localeCompare(b.name, 'vi') : a.builtin ? -1 : 1)), [p.all]);
  const look = (s: StyleDef): CSSProperties => {
    if (!preview) return {};
    const base = s.id === 'Heading1' ? { fontSize: 15, fontWeight: 700, color: p.pal } : s.id === 'Heading2' ? { fontSize: 14, fontWeight: 700 } : s.id === 'Heading3' ? { fontSize: 13, fontWeight: 700, fontStyle: 'italic' as const } : s.id === 'Title' ? { fontSize: 17, fontWeight: 700 } : s.id === 'Caption' ? { fontStyle: 'italic' as const, fontSize: 11.5 } : {};
    const f = s.font;
    return { ...base, fontFamily: f.family, fontSize: f.size ? Math.min(18, f.size) : base.fontSize, fontWeight: f.bold === undefined ? base.fontWeight : f.bold ? 700 : 400, fontStyle: f.italic === undefined ? base.fontStyle : f.italic ? 'italic' : 'normal', color: f.color ?? base.color, textDecoration: f.underline ? 'underline' : undefined, textTransform: f.caps ? 'uppercase' : undefined };
  };
  return (
    <aside className="pane right styles-pane">
      <div className="pane-h">Kiểu <button className="icon-btn" onClick={p.onClose} title="Đóng"><X size={14} /></button></div>
      <div className="st-list">
        {sorted.map((s) => (
          <div key={s.id} className={'st-item2' + (p.cur === s.id ? ' on' : '')}>
            <button className="st-name" style={look(s)} onMouseDown={(e) => e.preventDefault()} onClick={() => p.onApply(s.id)} title={rawA(`${s.name}${parentOf(s) ? ` (${t18('dựa trên')} ${p.all.find((x) => x.id === parentOf(s))?.name ?? parentOf(s)})` : ''} – ${t18(`${p.count(s.id)} chỗ dùng`)}`)}>{preview && styleMarker(s.id, p.all) && <span className="gal-num">{styleMarker(s.id, p.all)}</span>}{raw(s.name)}</button>
            <span className="st-kind muted" title={kindOf(s) === 'char' ? 'Kiểu ký tự' : kindOf(s) === 'linked' ? 'Kiểu liên kết (đoạn và ký tự)' : 'Kiểu đoạn'}>{kindOf(s) === 'char' ? 'a' : kindOf(s) === 'linked' ? '¶a' : '¶'}</span>
            <button className="st-more" onMouseDown={(e) => e.preventDefault()} onClick={() => setMenu(menu === s.id ? null : s.id)} title="Tùy chọn kiểu"><ChevronDown size={12} /></button>
            {menu === s.id && (
              <div className="st-menu" onMouseLeave={() => setMenu(null)}>
                <button onClick={() => { setMenu(null); p.onEdit(s.id); }}>Sửa kiểu…</button>
                <button onClick={() => { setMenu(null); p.onSelectAll(s.id); }}>Chọn tất cả {p.count(s.id)} chỗ dùng kiểu này</button>
                <button onClick={() => { setMenu(null); p.onToggleQuick(s.id); }}>{s.quick ? 'Bỏ khỏi bộ sưu tập Kiểu' : 'Thêm vào bộ sưu tập Kiểu'}</button>
                {!s.builtin && <button onClick={() => { setMenu(null); p.onDelete(s.id); }}>Xóa kiểu “{raw(s.name)}”…</button>}
              </div>
            )}
          </div>
        ))}
      </div>
      <label className="chk" style={{ marginTop: 6 }}><input type="checkbox" checked={preview} onChange={(e) => setPreview(e.target.checked)} /> Hiện xem trước</label>
      {inspect && <div className="st-inspect"><b>Kiểm tra kiểu</b><div>{inspect}</div><button className="link-btn" onClick={() => { p.onClearDirect(); setInspect(p.onInspect()); }}>Xóa định dạng trực tiếp của đoạn</button></div>}
      <div className="st-btns">
        <button className="icon-btn" title="Kiểu mới… (tạo từ đoạn đang chọn)" onClick={p.onNew}><Plus size={15} /></button>
        <button className="icon-btn" title="Kiểm tra kiểu của đoạn đang chọn" onClick={() => setInspect(inspect ? null : p.onInspect())}><SearchCheck size={15} /></button>
        <button className="icon-btn" title="Quản lý kiểu…" onClick={p.onManage}><Settings2 size={15} /></button>
      </div>
    </aside>
  );
}

/** Hộp thoại Quản lý kiểu: danh sách, số đoạn dùng, sửa, xóa, tạo mới */
export function ManageStylesDialog(p: { all: StyleDef[]; count: (id: string) => number; onEdit: (id: string) => void; onDelete: (id: string) => void; onNew: () => void; onClose: () => void }) {
  return (
    <Dialog title="Quản lý kiểu" onClose={p.onClose} width={640} footer={<><button className="btn" onClick={p.onNew}>Kiểu mới…</button><button className="btn primary" onClick={p.onClose}>Đóng</button></>}>
      <table className="sty-table">
        <thead><tr><th>Kiểu</th><th>Loại</th><th>Dựa trên</th><th>Số chỗ dùng</th><th>Phím tắt</th><th /></tr></thead>
        <tbody>
          {p.all.map((s) => (
            <tr key={s.id}>
              <td>{raw(s.name)}{s.builtin && <small className="muted"> (dựng sẵn)</small>}</td>
              <td>{kindOf(s) === 'char' ? 'Ký tự' : kindOf(s) === 'linked' ? 'Liên kết' : 'Đoạn văn'}</td>
              <td>{parentOf(s) ? p.all.find((x) => x.id === parentOf(s))?.name ?? raw(parentOf(s)) : '—'}</td>
              <td>{p.count(s.id)}</td>
              <td>{s.key ?? ''}</td>
              <td><button className="link-btn" onClick={() => p.onEdit(s.id)}>Sửa</button>{!s.builtin && <button className="link-btn" onClick={() => p.onDelete(s.id)}>Xóa</button>}</td>
            </tr>
          ))}
        </tbody>
      </table>
    </Dialog>
  );
}

/* ---------- Vị trí dấu đầu dòng/số và chữ (như "Điều chỉnh thụt lề danh sách" của Word) ----------
   Theo Word: lề trái của đoạn = vị trí chữ; thụt treo = khoảng từ dấu tới chữ (dấu nằm ở lề trái − thụt treo). */
/** Cấp dòng: vị trí dấu cách lề (cm); khoảng từ dấu đến chữ giữ nguyên như đang đặt */
export const NUM_LEVELS: [string, number][] = [['Cấp 1', 0], ['Cấp 2', 0.63], ['Cấp 3', 1.27], ['Cấp 4', 1.9]];
const r2 = (v: number) => Math.round(v * 100) / 100;
/** Biểu tượng cấp: dấu gạch lùi dần, nét mảnh */
const levelIcon = (k: number) => (
  <svg width="26" height="16" viewBox="0 0 26 16" fill="none" stroke="currentColor" strokeWidth="0.8" aria-hidden="true">
    <line x1="1.5" y1="1" x2="1.5" y2="15" strokeDasharray="1.5 1.5" />
    <line x1={3 + k * 4} y1="8" x2={6 + k * 4} y2="8" strokeWidth="1.4" />
    <line x1={9 + k * 4} y1="8" x2="25" y2="8" />
  </svg>
);
export function NumPosFields(p: { marker: string; left: number; first: number; onChange: (left: number, first: number) => void; preset?: string }) {
  const markAt = r2(p.left + Math.min(0, p.first)), gap = r2(p.left - markAt);
  const set = (m: number, g: number) => { const t = r2(Math.max(0, m) + Math.max(0, g)); p.onChange(t, r2(Math.max(0, m) - t)); };
  const X = (cm: number) => 14 + cm * 44; // sơ đồ: 44 px mỗi cm
  const inp = (lbl: string, v: number, on: (v: number) => void) => (
    <label className="sd-f">{lbl}<span className="sd-u"><input type="number" step={0.1} min={0} value={v} onChange={(e) => { const x = parseFloat(e.target.value.replace(',', '.')); if (!Number.isNaN(x)) on(x); }} />cm</span></label>
  );
  return (
    <>
      <div className="sd-f wide">Vị trí dấu và chữ
        <div className="sd-row">
          {NUM_LEVELS.map(([l0, m], k) => { const l = p.preset ? l0.replace('Cấp', p.preset) : l0; return (
            <button type="button" key={l} className={'sd-chip np-lvl' + (markAt === m ? ' on' : '')} title={`${l}: dấu cách lề ${vn(m)} cm, chữ cách dấu ${vn(gap || 0.63)} cm`} onClick={() => set(m, gap || 0.63)}>{levelIcon(k)}{l}</button>
          ); })}
        </div>
      </div>
      {inp('Từ lề đến dấu', markAt, (v) => set(v, gap))}
      {inp('Từ dấu đến chữ', gap, (v) => set(markAt, v))}
      <div className="sd-f wide">
        <div className="np-map" aria-label={`Dấu cách lề ${vn(markAt)} cm, chữ cách dấu ${vn(gap)} cm`}>
          <span className="np-margin" style={{ left: X(0) }} />
          <span className="np-mark" style={{ left: X(markAt) }}>{p.marker}</span>
          <span className="np-text" style={{ left: X(markAt + gap) }}>Nội dung dòng thứ nhất…<br />dòng thứ hai thẳng hàng với chữ</span>
          {markAt > 0 && <span className="np-dim" style={{ left: X(0), width: X(markAt) - X(0) }}>{vn(markAt)}</span>}
          {gap > 0 && <span className="np-dim b" style={{ left: X(markAt), width: X(markAt + gap) - X(markAt) }}>{vn(gap)}</span>}
        </div>
      </div>
    </>
  );
}
