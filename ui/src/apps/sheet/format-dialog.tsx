/* =====================================================================
   Hộp thoại Định dạng ô (Ctrl+1) như Excel trên Windows: 6 thẻ Số, Căn chỉnh, Phông, Viền, Tô màu, Bảo vệ.
   Chỉ những gì người dùng ĐỔI mới được áp lên vùng chọn (như Excel: các ô khác định dạng vẫn giữ phần không đổi).
   Dùng chung cho: ô (Ctrl+1, nút mở hộp thoại các nhóm Phông chữ/Căn chỉnh/Số, Thêm viền…), Kiểu ô (nút Định dạng…),
   Tìm và Thay thế (Định dạng…).
   ===================================================================== */
import { useMemo, useRef, useState, type ReactNode } from 'react';
import { Dialog } from '../../shell/ui';
import { PopupMenu, type MenuItem } from '../../shell/Menu';
import { colorItems, pickCustomColor } from '../../shell/colors';
import { useFontList } from '../../shell/fonts';
import { formatNumber, formatTextCode } from '../numfmt';
import { BORDER_KS, type BorderK, type PatternK, type Style } from './model';
import { BORDER_DASH, PATTERNS, cellBgImage, patternImage, textDeco } from './style-css';
import { codeFromFmt, fmtFromCode } from './xlsx';
import { CUSTOM_BUILTIN, DATE_TYPES, FRACTION_TYPES, NEG_STYLES, NUM_CATS, NUM_DESC, SPECIAL_TYPES, SYMBOLS, TIME_TYPES, codeOf, currencyCode, detectNum, numberCode, type NumState } from './numcats';

export type FmtTab = 'num' | 'align' | 'font' | 'border' | 'fill' | 'prot';
export type BorderPos = 'top' | 'bottom' | 'left' | 'right' | 'insideH' | 'insideV' | 'diagUp' | 'diagDown';
/** một đường viền (null = không viền) */
export type Line = { k: BorderK; c?: string } | null;
export type BorderInit = Partial<Record<BorderPos, Line | 'mixed'>>;
export interface FormatResult {
  /** định dạng đầy đủ sau khi sửa (dùng cho Kiểu ô, Tìm định dạng) */
  style: Style;
  /** các thuộc tính đã đổi (áp lên vùng chọn) */
  dirty: (keyof Style)[];
  /** các vị trí viền đã đổi (ngoài/trong/chéo của cả vùng) */
  borders: Partial<Record<BorderPos, Line>>;
  /** gộp ô: true/false = đã đổi, undefined = giữ nguyên */
  merge?: boolean;
}
export interface FormatCellsProps {
  value: Style;
  tab?: FmtTab;
  /** 'cells': áp lên vùng chọn (có Gộp ô, viền Bên trong); 'style': định dạng một kiểu (Kiểu ô, Tìm định dạng) */
  mode?: 'cells' | 'style';
  /** vùng chọn có nhiều hàng / nhiều cột (bật nút viền Bên trong) */
  rows?: boolean; cols?: boolean;
  borders?: BorderInit; merged?: boolean;
  /** giá trị ô hiện hành (ô Mẫu của thẻ Số) */
  sample?: number | string | boolean;
  /** mã định dạng đang dùng trong sổ (danh sách Tùy chỉnh) */
  usedCodes?: string[];
  theme?: string[];
  /** phông của kiểu Normal (hộp kiểm Phông thường) */
  defFont: { name: string; size: number };
  title?: string;
  onDeleteCode?: (code: string) => void;
  /** đổi thẻ (để lần mở sau bằng Ctrl+1 mở lại đúng thẻ dùng gần nhất như Excel) */
  onTab?: (t: FmtTab) => void;
  onClose: () => void;
  onApply: (r: FormatResult) => void;
}

const TABS: [FmtTab, string][] = [['num', 'Số'], ['align', 'Căn chỉnh'], ['font', 'Phông'], ['border', 'Viền'], ['fill', 'Tô màu'], ['prot', 'Bảo vệ']];
const H_ALIGN: [string, string][] = [['', 'Chung'], ['left', 'Trái (Thụt lề)'], ['center', 'Giữa'], ['right', 'Phải (Thụt lề)'], ['fill', 'Lặp đầy'], ['justify', 'Căn đều'], ['ca', 'Giữa qua vùng chọn'], ['dist', 'Phân bố (Thụt lề)']];
const V_ALIGN: [string, string][] = [['top', 'Trên'], ['middle', 'Giữa'], ['bottom', 'Dưới'], ['justify', 'Căn đều'], ['dist', 'Phân bố']];
const SIZES = [8, 9, 10, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72];
const FONT_STYLES: [string, string][] = [['r', 'Thường'], ['i', 'Nghiêng'], ['b', 'Đậm'], ['bi', 'Đậm Nghiêng']];
const UNDERLINES: [string, string][] = [['none', 'Không'], ['single', 'Đơn'], ['double', 'Kép'], ['acc', 'Đơn kế toán'], ['dacc', 'Kép kế toán']];
/** ngày mẫu cho danh sách kiểu Ngày/Giờ: 14/03/2012 13:30:55 */
const SAMPLE_DATE = 40982.56313657407;
const SIDE_KEYS: Record<'top' | 'bottom' | 'left' | 'right', [keyof Style, keyof Style]> = { top: ['bt', 'btC'], bottom: ['bb', 'bbC'], left: ['bl', 'blC'], right: ['br', 'brC'] };

function sampleOf(code: string, v: FormatCellsProps['sample']): { text: string; color?: string } {
  if (v === undefined || v === '') return { text: '' };
  if (typeof v === 'boolean') return { text: v ? 'TRUE' : 'FALSE' };
  if (typeof v === 'number') return code === '@' ? { text: String(v).replace('.', ',') } : formatNumber(v, code);
  return formatTextCode(v, code);
}

/** nút chọn màu thả xuống (Tự động + bảng màu dùng chung) */
function ColorDrop(p: { value?: string; auto: string; theme?: string[]; onChange: (c: string | undefined) => void; label: string; disabled?: boolean }) {
  const [m, setM] = useState<{ x: number; y: number } | null>(null);
  const items: MenuItem[] = [{ label: p.auto, onClick: () => p.onChange(undefined), checked: !p.value }, { sep: true }, ...colorItems((c) => p.onChange(c || undefined), { theme: p.theme, current: p.value })];
  return (
    <>
      <button type="button" className="fc-color" aria-label={p.label} disabled={p.disabled} onClick={(e) => { const r = e.currentTarget.getBoundingClientRect(); setM({ x: r.left, y: r.bottom + 2 }); }}>
        <span className="fc-sw" style={{ background: p.value ?? '#000000' }} /><span className="fc-cl">{p.value ? p.value.toUpperCase() : p.auto}</span><span className="fc-dd">▾</span>
      </button>
      {m && <PopupMenu x={m.x} y={m.y} cols={10} items={items} onClose={() => setM(null)} />}
    </>
  );
}

/** danh sách chọn một (listbox như hộp thoại Excel) */
function ListBox<T extends string | number>(p: { items: [T, ReactNode][]; value: T; onChange: (v: T) => void; label: string; height?: number; onDouble?: () => void }) {
  return (
    <div className="fc-list" role="listbox" aria-label={p.label} style={{ height: p.height ?? 120 }} tabIndex={0}
      onKeyDown={(e) => {
        const i = p.items.findIndex(([k]) => k === p.value);
        if (e.key === 'ArrowDown' && i < p.items.length - 1) { e.preventDefault(); p.onChange(p.items[i + 1][0]); }
        if (e.key === 'ArrowUp' && i > 0) { e.preventDefault(); p.onChange(p.items[i - 1][0]); }
      }}>
      {p.items.map(([k, l]) => <div key={String(k)} role="option" aria-selected={k === p.value} className={k === p.value ? 'on' : ''} onMouseDown={() => p.onChange(k)} onDoubleClick={p.onDouble}>{l}</div>)}
    </div>
  );
}

/* ---------------- thẻ Số ---------------- */
function NumTab(p: { st: NumState; set: (s: NumState) => void; sample: FormatCellsProps['sample']; used: string[]; onDelete?: (c: string) => void; onOk: () => void }) {
  const { st, set } = p;
  const code = codeOf(st);
  const smp = sampleOf(code, p.sample);
  const [extra, setExtra] = useState<string[]>([]);
  const [gone, setGone] = useState<string[]>([]);
  const customList = useMemo(() => Array.from(new Set([...CUSTOM_BUILTIN, ...p.used, ...extra])).filter((c) => !gone.includes(c)), [p.used, extra, gone]);
  const dec = (max = 30) => <label className="field inline">Số chữ số thập phân:<input type="number" min={0} max={max} value={st.dec} aria-label="Số chữ số thập phân" onChange={(e) => set({ ...st, dec: Math.max(0, Math.min(max, Math.round(+e.target.value || 0))) })} style={{ width: 60 }} /></label>;
  const negList = (mk: (neg: number) => string) => (
    <div className="fc-sub"><div className="fc-lbl">Số âm:</div>
      <ListBox label="Số âm" height={84} value={st.neg} onChange={(neg) => set({ ...st, neg })} items={NEG_STYLES.map((_, i): [number, ReactNode] => { const o = formatNumber(-1234.1, mk(i)); return [i, <span style={{ color: o.color }}>{o.text.replace(/ /g, ' ')}</span>]; })} />
    </div>
  );
  const sym = <label className="field inline">Ký hiệu:<select value={st.sym} aria-label="Ký hiệu" onChange={(e) => set({ ...st, sym: +e.target.value })}>{SYMBOLS.map(([l], i) => <option key={i} value={i}>{l}</option>)}</select></label>;
  const typeList = (list: [string, string][], dateLike: boolean) => (
    <div className="fc-sub"><div className="fc-lbl">Kiểu:</div>
      <ListBox label="Kiểu" height={150} value={st.type || list[0][0]} onChange={(type) => set({ ...st, type })} onDouble={p.onOk}
        items={list.map(([c, l]): [string, ReactNode] => [c, dateLike ? (l.startsWith('*') ? '*' : '') + formatNumber(SAMPLE_DATE, c).text : l])} />
      {dateLike && <label className="field inline">Vùng (vị trí):<select aria-label="Vùng" defaultValue="vi"><option value="vi">Tiếng Việt (Việt Nam)</option></select></label>}
    </div>
  );
  return (
    <div className="fc-num">
      <div><div className="fc-lbl">Nhóm:</div>
        <ListBox label="Nhóm" height={290} value={st.cat} onChange={(cat) => {
          // chuyển nhóm: số lẻ mặc định như Excel (Số/Tiền tệ/Kế toán/Khoa học 2, Phần trăm 2)
          const nx: NumState = { ...st, cat };
          if (cat !== st.cat && ['number', 'currency', 'accounting', 'percent', 'scientific'].includes(cat) && !['number', 'currency', 'accounting', 'percent', 'scientific'].includes(st.cat)) nx.dec = 2;
          if (cat === 'date' && st.cat !== 'date') nx.type = DATE_TYPES[0][0];
          if (cat === 'time' && st.cat !== 'time') nx.type = TIME_TYPES[0][0];
          if (cat === 'fraction' && st.cat !== 'fraction') nx.type = FRACTION_TYPES[0][0];
          if (cat === 'special' && st.cat !== 'special') nx.type = SPECIAL_TYPES[0][0];
          if (cat === 'custom') nx.code = code;
          set(nx);
        }} items={NUM_CATS.map(([k, l]): [NumState['cat'], ReactNode] => [k, l])} />
      </div>
      <div className="fc-numr">
        <fieldset className="fc-sample"><legend>Mẫu</legend><div aria-label="Mẫu" style={{ color: smp.color }}>{smp.text.replace(/ /g, ' ') || ' '}</div></fieldset>
        {st.cat === 'number' && <>{dec()}<label className="check"><input type="checkbox" checked={st.sep} onChange={(e) => set({ ...st, sep: e.target.checked })} /> Dùng dấu phân cách hàng nghìn (.)</label>{negList((n) => numberCode(st.dec, st.sep, n))}</>}
        {st.cat === 'currency' && <>{dec()}{sym}{negList((n) => currencyCode(st.dec, st.sym, n))}</>}
        {st.cat === 'accounting' && <>{dec()}{sym}</>}
        {(st.cat === 'percent' || st.cat === 'scientific') && dec()}
        {st.cat === 'date' && typeList(DATE_TYPES, true)}
        {st.cat === 'time' && typeList(TIME_TYPES, true)}
        {st.cat === 'fraction' && typeList(FRACTION_TYPES, false)}
        {st.cat === 'special' && typeList(SPECIAL_TYPES, false)}
        {st.cat === 'custom' && (
          <div className="fc-sub">
            <label className="field">Kiểu:<input aria-label="Mã định dạng" value={st.code} onChange={(e) => set({ ...st, code: e.target.value })} spellCheck={false} /></label>
            <ListBox label="Mã có sẵn" height={140} value={st.code} onChange={(c) => set({ ...st, code: c })} onDouble={p.onOk} items={customList.map((c): [string, ReactNode] => [c, c])} />
            <div className="fc-row"><span className="muted small">Ký hiệu: 0 # ? chữ số · , nghìn · % · "chữ" · [Đỏ] màu · ; tách dương;âm;không;chữ</span>
              <button type="button" className="btn sm" disabled={CUSTOM_BUILTIN.includes(st.code)} onClick={() => { p.onDelete?.(st.code); setGone((g) => [...g, st.code]); setExtra((x) => x.filter((c) => c !== st.code)); set({ ...st, code: 'General' }); }}>Xóa</button>
            </div>
          </div>
        )}
        <div className="fc-desc">{NUM_DESC[st.cat]}</div>
      </div>
    </div>
  );
}

/* ---------------- thẻ Căn chỉnh: núm xoay hướng chữ ---------------- */
function OrientDial(p: { rot: number; onChange: (v: number) => void }) {
  const ref = useRef<SVGSVGElement>(null);
  const stacked = p.rot === 255;
  const deg = stacked ? 0 : p.rot;
  const cx = 12, cy = 80, R = 66;
  const at = (e: { clientX: number; clientY: number }) => {
    const r = ref.current!.getBoundingClientRect();
    const a = Math.atan2(cy - (e.clientY - r.top), e.clientX - r.left - cx) * 180 / Math.PI;
    p.onChange(Math.max(-90, Math.min(90, Math.round(a))));
  };
  const rad = (deg * Math.PI) / 180;
  return (
    <svg ref={ref} className="fc-dial" width={96} height={160} role="slider" aria-label="Hướng chữ" aria-valuenow={deg}
      onMouseDown={(e) => { at(e); const mm = (ev: MouseEvent) => at(ev); const up = () => { window.removeEventListener('mousemove', mm); window.removeEventListener('mouseup', up); }; window.addEventListener('mousemove', mm); window.addEventListener('mouseup', up); }}>
      <path d={`M${cx} ${cy - R} A${R} ${R} 0 0 1 ${cx} ${cy + R}`} fill="none" stroke="#999" />
      {Array.from({ length: 13 }, (_, i) => { const a = ((90 - i * 15) * Math.PI) / 180; return <circle key={i} cx={cx + R * Math.cos(a)} cy={cy - R * Math.sin(a)} r={i % 6 === 0 ? 2.5 : 1.6} fill={!stacked && 90 - i * 15 === deg ? '#c00' : '#333'} />; })}
      <g transform={`rotate(${-deg} ${cx} ${cy})`} opacity={stacked ? 0.3 : 1}>
        <text x={cx + 8} y={cy + 4} fontSize="11">Văn bản</text>
        <line x1={cx + 52} y1={cy} x2={cx + R - 4} y2={cy} stroke="#c00" strokeWidth={1.5} />
      </g>
      <circle cx={cx + R * Math.cos(rad)} cy={cy - R * Math.sin(rad)} r={3.5} fill={stacked ? '#999' : '#c00'} />
    </svg>
  );
}

/* ---------------- thẻ Viền ---------------- */
function LineSample({ k, w = 54 }: { k: BorderK | null; w?: number }) {
  if (!k) return <span className="fc-ls-none">Không</span>;
  const [sw, dash] = BORDER_DASH[k];
  return (
    <svg width={w} height={10} aria-hidden>
      {k === 'double' ? <><line x1={2} y1={3} x2={w - 2} y2={3} stroke="#000" strokeWidth={1} /><line x1={2} y1={7} x2={w - 2} y2={7} stroke="#000" strokeWidth={1} /></>
        : <line x1={2} y1={5} x2={w - 2} y2={5} stroke="#000" strokeWidth={sw} strokeDasharray={dash || undefined} />}
    </svg>
  );
}
const sameLine = (a: Line | 'mixed' | undefined, b: Line) => a !== 'mixed' && !!a && !!b && a.k === b.k && (a.c ?? '') === (b.c ?? '');
function BorderPreview(p: { bd: Record<BorderPos, Line | 'mixed'>; rows: boolean; cols: boolean; onToggle: (pos: BorderPos) => void }) {
  const W = 170, H = 120, x0 = 12, y0 = 10, x1 = W - 12, y1 = H - 10, mx = (x0 + x1) / 2, my = (y0 + y1) / 2;
  const line = (pos: BorderPos, xa: number, ya: number, xb: number, yb: number) => {
    const v = p.bd[pos];
    if (!v) return null;
    if (v === 'mixed') return <line key={pos + xa + ya} x1={xa} y1={ya} x2={xb} y2={yb} stroke="#aaa" strokeWidth={2} />;
    const [sw, dash] = BORDER_DASH[v.k];
    if (v.k === 'double') {
      const dx = ya === yb ? 0 : 1.5, dy = ya === yb ? 1.5 : 0;
      return <g key={pos + xa + ya}><line x1={xa - dx} y1={ya - dy} x2={xb - dx} y2={yb - dy} stroke={v.c ?? '#000'} /><line x1={xa + dx} y1={ya + dy} x2={xb + dx} y2={yb + dy} stroke={v.c ?? '#000'} /></g>;
    }
    return <line key={pos + xa + ya} x1={xa} y1={ya} x2={xb} y2={yb} stroke={v.c ?? '#000'} strokeWidth={sw} strokeDasharray={dash || undefined} />;
  };
  const cellsX = p.cols ? [[x0, mx], [mx, x1]] : [[x0, x1]], cellsY = p.rows ? [[y0, my], [my, y1]] : [[y0, y1]];
  const click = (e: React.MouseEvent<SVGSVGElement>) => {
    const r = e.currentTarget.getBoundingClientRect(), x = e.clientX - r.left, y = e.clientY - r.top;
    const cand: [BorderPos, number][] = [['top', Math.abs(y - y0)], ['bottom', Math.abs(y - y1)], ['left', Math.abs(x - x0)], ['right', Math.abs(x - x1)]];
    if (p.rows) cand.push(['insideH', Math.abs(y - my)]);
    if (p.cols) cand.push(['insideV', Math.abs(x - mx)]);
    const best = cand.sort((a, b) => a[1] - b[1])[0];
    if (best[1] <= 8) return p.onToggle(best[0]);
    // bấm giữa ô: đường chéo theo nửa ô bấm vào
    const cw = p.cols ? (x1 - x0) / 2 : x1 - x0, ch = p.rows ? (y1 - y0) / 2 : y1 - y0;
    const fx = ((x - x0) % cw) / cw, fy = ((y - y0) % ch) / ch;
    p.onToggle(Math.abs(fx - fy) < Math.abs(fx - (1 - fy)) ? 'diagDown' : 'diagUp');
  };
  return (
    <svg className="fc-bprev" width={W} height={H} onClick={click} role="img" aria-label="Xem trước viền">
      {[[x0, y0 - 6, x0, y0], [x1, y0 - 6, x1, y0], [x0 - 6, y0, x0, y0], [x0 - 6, y1, x0, y1], [x1, y1, x1, y1 + 6], [x0, y1, x0, y1 + 6], [x1, y0, x1 + 6, y0], [x1, y1, x1 + 6, y1]].map(([a, b, c, d], i) => <line key={i} x1={a} y1={b} x2={c} y2={d} stroke="#999" />)}
      {cellsY.map(([ya, yb]) => cellsX.map(([xa, xb]) => <text key={`${xa}-${ya}`} x={(xa + xb) / 2} y={(ya + yb) / 2 + 4} fontSize={11} textAnchor="middle" fill="#444">Văn bản</text>))}
      {cellsY.flatMap(([ya, yb]) => cellsX.flatMap(([xa, xb]) => [line('diagDown', xa, ya, xb, yb), line('diagUp', xa, yb, xb, ya)]))}
      {line('top', x0, y0, x1, y0)}{line('bottom', x0, y1, x1, y1)}{line('left', x0, y0, x0, y1)}{line('right', x1, y0, x1, y1)}
      {p.rows && line('insideH', x0, my, x1, my)}{p.cols && line('insideV', mx, y0, mx, y1)}
    </svg>
  );
}
const BTN_ICON: Record<BorderPos, string> = {
  top: 'M2 3h16', insideH: 'M2 10h16', bottom: 'M2 17h16', left: 'M3 2v16', insideV: 'M10 2v16', right: 'M17 2v16', diagUp: 'M3 17L17 3', diagDown: 'M3 3l14 14',
};
const POS_LABEL: Record<BorderPos, string> = { top: 'Viền trên', insideH: 'Viền ngang bên trong', bottom: 'Viền dưới', left: 'Viền trái', insideV: 'Viền dọc bên trong', right: 'Viền phải', diagUp: 'Đường chéo lên', diagDown: 'Đường chéo xuống' };

/* ---------------- hộp thoại ---------------- */
export function FormatCellsDialog(p: FormatCellsProps) {
  const cellsMode = (p.mode ?? 'cells') === 'cells';
  const v0 = p.value;
  const [tab, setTab] = useState<FmtTab>(p.tab ?? 'num');
  const [s, setS] = useState<Style>({ ...v0 });
  const [dirty, setDirty] = useState<Set<keyof Style>>(new Set());
  const set = (patch: Partial<Style>) => {
    setS((o) => { const n: Style = { ...o }; for (const [k, v] of Object.entries(patch)) { if (v === undefined || v === false) delete (n as Record<string, unknown>)[k]; else (n as Record<string, unknown>)[k] = v; } return n; });
    setDirty((d) => { const n = new Set(d); Object.keys(patch).forEach((k) => n.add(k as keyof Style)); return n; });
  };
  // ----- Số -----
  const [num, setNumSt] = useState<NumState>(() => detectNum(codeFromFmt(v0.fmt === 'checkbox' ? undefined : v0.fmt)));
  const setNum = (st: NumState) => { setNumSt(st); const c = codeOf(st); set({ fmt: fmtFromCode(c) }); };
  // ----- Viền -----
  const initBd = (): Record<BorderPos, Line | 'mixed'> => {
    const o = {} as Record<BorderPos, Line | 'mixed'>;
    const fromStyle = (k?: BorderK, c?: string): Line => (k ? { k, ...(c ? { c } : {}) } : null);
    (['top', 'bottom', 'left', 'right'] as const).forEach((pos) => { const [k, c] = SIDE_KEYS[pos]; o[pos] = p.borders?.[pos] !== undefined ? p.borders[pos]! : fromStyle(v0[k] as BorderK | undefined, v0[c] as string | undefined); });
    o.insideH = p.borders?.insideH ?? null; o.insideV = p.borders?.insideV ?? null;
    o.diagUp = p.borders?.diagUp !== undefined ? p.borders.diagUp : fromStyle(v0.dgU, v0.dgC);
    o.diagDown = p.borders?.diagDown !== undefined ? p.borders.diagDown : fromStyle(v0.dgD, v0.dgC);
    return o;
  };
  const [bd, setBd] = useState(initBd);
  const [bdDirty, setBdDirty] = useState<Set<BorderPos>>(new Set());
  const [lineK, setLineK] = useState<BorderK>('thin');
  const [lineC, setLineC] = useState<string | undefined>(undefined);
  const cur: Line = { k: lineK, ...(lineC ? { c: lineC } : {}) };
  const setPos = (pos: BorderPos, v: Line) => { setBd((o) => ({ ...o, [pos]: v })); setBdDirty((d) => new Set(d).add(pos)); };
  const togglePos = (pos: BorderPos) => setPos(pos, sameLine(bd[pos], cur) ? null : cur);
  const preset = (k: 'none' | 'outline' | 'inside') => {
    if (k === 'none') (Object.keys(bd) as BorderPos[]).forEach((pos) => setPos(pos, null));
    else if (k === 'outline') (['top', 'bottom', 'left', 'right'] as const).forEach((pos) => setPos(pos, cur));
    else { if (p.rows) setPos('insideH', cur); if (p.cols) setPos('insideV', cur); }
  };
  // ----- Gộp ô -----
  const [merge, setMerge] = useState<boolean | undefined>(undefined);
  const merged = merge ?? !!p.merged;
  // ----- Phông -----
  const fontList = useFontList([s.font ?? p.defFont.name]);
  const fontName = s.font ?? p.defFont.name, fontSize = s.size ?? p.defFont.size;
  const [fontQ, setFontQ] = useState<string | null>(null), [sizeQ, setSizeQ] = useState<string | null>(null);
  const isNormalFont = !s.font && !s.size && !s.b && !s.i && !s.u && !s.color && !s.strike && !s.va;
  const ulKey = !s.u ? 'none' : s.ul ?? 'single';
  const fstyle = s.b && s.i ? 'bi' : s.b ? 'b' : s.i ? 'i' : 'r';

  const ok = () => {
    // thẻ Viền ở chế độ Kiểu: các cạnh ghi thẳng vào định dạng
    const style: Style = { ...s };
    const dirtyKeys = new Set(dirty);
    const borders: Partial<Record<BorderPos, Line>> = {};
    bdDirty.forEach((pos) => {
      const v = bd[pos]; if (v === 'mixed') return;
      borders[pos] = v;
      if (pos === 'top' || pos === 'bottom' || pos === 'left' || pos === 'right') {
        const [k, c] = SIDE_KEYS[pos];
        if (v) { (style as Record<string, unknown>)[k] = v.k; if (v.c) (style as Record<string, unknown>)[c] = v.c; else delete style[c]; } else { delete style[k]; delete style[c]; }
        if (!cellsMode) { dirtyKeys.add(k); dirtyKeys.add(c); }
      }
      if (pos === 'diagUp' || pos === 'diagDown') {
        const k = pos === 'diagUp' ? 'dgU' : 'dgD';
        if (v) { style[k] = v.k; if (v.c) style.dgC = v.c; } else delete style[k];
        if (!style.dgU && !style.dgD) delete style.dgC;
        if (!cellsMode) { dirtyKeys.add(k); dirtyKeys.add('dgC'); }
      }
    });
    p.onApply({ style, dirty: Array.from(dirtyKeys), borders: cellsMode ? borders : {}, ...(cellsMode && merge !== undefined && merge !== !!p.merged ? { merge } : {}) });
  };

  const previewStyle: React.CSSProperties = { fontFamily: fontName, fontSize: `${Math.min(28, fontSize)}pt`, fontWeight: s.b ? 700 : 400, fontStyle: s.i ? 'italic' : undefined, color: s.color, ...textDeco(s) };

  return (
    <Dialog title={p.title ?? 'Định dạng ô'} onClose={p.onClose} width={640}
      footer={<><button className="btn primary" onClick={ok}>OK</button><button className="btn" onClick={p.onClose}>Hủy</button></>}>
      <div className="seg fc-tabs" role="tablist">
        {TABS.map(([k, l]) => <button key={k} role="tab" aria-selected={tab === k} className={tab === k ? 'on' : ''} onClick={() => { setTab(k); p.onTab?.(k); }}>{l}</button>)}
      </div>
      <div className="fc-body">
        {tab === 'num' && <NumTab st={num} set={setNum} sample={p.sample} used={p.usedCodes ?? []} onDelete={p.onDeleteCode} onOk={ok} />}

        {tab === 'align' && (
          <div className="fc-align">
            <div className="fc-col">
              <fieldset><legend>Căn chỉnh văn bản</legend>
                <div className="fc-row">
                  <label className="field">Ngang:<select aria-label="Căn ngang" value={s.align ?? ''} onChange={(e) => { const a = (e.target.value || undefined) as Style['align']; set({ align: a, ...(a && ['left', 'right', 'dist'].includes(a) ? {} : { indent: undefined }) }); }}>{H_ALIGN.map(([k, l]) => <option key={k} value={k}>{l}</option>)}</select></label>
                  <label className="field">Thụt lề:<input type="number" aria-label="Thụt lề" min={0} max={250} style={{ width: 60 }} value={s.indent ?? 0}
                    disabled={!!s.align && !['left', 'right', 'dist'].includes(s.align)}
                    onChange={(e) => { const n = Math.max(0, Math.min(250, Math.round(+e.target.value || 0))); set({ indent: n || undefined, ...(n && !s.align ? { align: 'left' as const } : {}) }); }} /></label>
                </div>
                <label className="field">Dọc:<select aria-label="Căn dọc" value={s.valign ?? 'bottom'} onChange={(e) => set({ valign: e.target.value === 'bottom' ? undefined : e.target.value as Style['valign'] })}>{V_ALIGN.map(([k, l]) => <option key={k} value={k}>{l}</option>)}</select></label>
              </fieldset>
              <fieldset><legend>Điều khiển văn bản</legend>
                <label className="check"><input type="checkbox" checked={!!s.wrap} onChange={(e) => set({ wrap: e.target.checked, ...(e.target.checked ? { shrink: undefined } : {}) })} /> Xuống dòng trong ô</label>
                <label className={'check' + (s.wrap ? ' dis' : '')}><input type="checkbox" disabled={!!s.wrap} checked={!!s.shrink} onChange={(e) => set({ shrink: e.target.checked })} /> Co cho vừa ô</label>
                {cellsMode && <label className="check"><input type="checkbox" checked={merged} onChange={(e) => setMerge(e.target.checked)} /> Gộp ô</label>}
              </fieldset>
              <fieldset><legend>Phải sang trái</legend>
                <label className="field">Hướng văn bản:<select aria-label="Hướng văn bản" value={s.dir ?? ''} onChange={(e) => set({ dir: (e.target.value || undefined) as Style['dir'] })}><option value="">Theo ngữ cảnh</option><option value="ltr">Trái sang phải</option><option value="rtl">Phải sang trái</option></select></label>
              </fieldset>
            </div>
            <fieldset className="fc-orient"><legend>Hướng</legend>
              <div className="fc-orient-row">
                <button type="button" className={'fc-stack' + (s.rot === 255 ? ' on' : '')} aria-label="Chữ xếp dọc" aria-pressed={s.rot === 255} onClick={() => set({ rot: s.rot === 255 ? undefined : 255 })}>{'VănBản'.split('').map((ch, i) => <span key={i}>{ch}</span>)}</button>
                <OrientDial rot={s.rot ?? 0} onChange={(v) => set({ rot: v || undefined })} />
              </div>
              <label className="field inline"><input type="number" aria-label="Độ" min={-90} max={90} style={{ width: 60 }} value={s.rot === 255 ? 0 : s.rot ?? 0} onChange={(e) => { const n = Math.max(-90, Math.min(90, Math.round(+e.target.value || 0))); set({ rot: n || undefined }); }} /> Độ</label>
            </fieldset>
          </div>
        )}

        {tab === 'font' && (
          <div className="fc-font">
            <div className="fc-font-top">
              <div className="fc-fcol wide"><div className="fc-lbl">Phông chữ:</div>
                <input aria-label="Phông chữ" value={fontQ ?? fontName} onChange={(e) => { setFontQ(e.target.value); const hit = fontList.find((f) => f.toLowerCase() === e.target.value.toLowerCase()); if (hit) set({ font: hit === p.defFont.name ? undefined : hit }); }} onBlur={() => { if (fontQ && !fontList.some((f) => f.toLowerCase() === fontQ.toLowerCase())) set({ font: fontQ }); setFontQ(null); }} />
                <ListBox label="Danh sách phông" height={110} value={fontName} onChange={(f) => { setFontQ(null); set({ font: f === p.defFont.name ? undefined : f }); }} items={fontList.map((f): [string, ReactNode] => [f, <span style={{ fontFamily: f }}>{f}</span>])} />
              </div>
              <div className="fc-fcol"><div className="fc-lbl">Kiểu phông:</div>
                <input aria-label="Kiểu phông" readOnly value={FONT_STYLES.find(([k]) => k === fstyle)![1]} />
                <ListBox label="Danh sách kiểu phông" height={110} value={fstyle} onChange={(k) => set({ b: k === 'b' || k === 'bi', i: k === 'i' || k === 'bi' })} items={FONT_STYLES.map(([k, l]): [string, ReactNode] => [k, <span style={{ fontWeight: k.includes('b') ? 700 : 400, fontStyle: k.includes('i') ? 'italic' : undefined }}>{l}</span>])} />
              </div>
              <div className="fc-fcol narrow"><div className="fc-lbl">Cỡ:</div>
                <input aria-label="Cỡ chữ" value={sizeQ ?? String(fontSize)} onChange={(e) => { setSizeQ(e.target.value); const n = parseFloat(e.target.value.replace(',', '.')); if (n >= 1 && n <= 409) set({ size: n === p.defFont.size ? undefined : Math.round(n * 2) / 2 }); }} onBlur={() => setSizeQ(null)} />
                <ListBox label="Danh sách cỡ chữ" height={110} value={fontSize} onChange={(n) => { setSizeQ(null); set({ size: n === p.defFont.size ? undefined : n }); }} items={SIZES.map((n): [number, ReactNode] => [n, String(n)])} />
              </div>
            </div>
            <div className="fc-font-mid">
              <label className="field">Gạch chân:<select aria-label="Gạch chân" value={ulKey} onChange={(e) => { const v = e.target.value; set({ u: v !== 'none', ul: v === 'double' || v === 'acc' || v === 'dacc' ? v : undefined }); }}>{UNDERLINES.map(([k, l]) => <option key={k} value={k}>{l}</option>)}</select></label>
              <div className="field">Màu:<ColorDrop label="Màu chữ" value={s.color} auto="Tự động" theme={p.theme} onChange={(c) => set({ color: c })} /></div>
              <label className="check fc-normal"><input type="checkbox" checked={isNormalFont} onChange={(e) => { if (e.target.checked) set({ font: undefined, size: undefined, b: undefined, i: undefined, u: undefined, ul: undefined, color: undefined, strike: undefined, va: undefined }); }} /> Phông thường</label>
            </div>
            <div className="fc-font-bot">
              <fieldset><legend>Hiệu ứng</legend>
                <label className="check"><input type="checkbox" checked={!!s.strike} onChange={(e) => set({ strike: e.target.checked })} /> Gạch ngang</label>
                <label className="check"><input type="checkbox" checked={s.va === 'sup'} onChange={(e) => set({ va: e.target.checked ? 'sup' : undefined })} /> Chỉ số trên</label>
                <label className="check"><input type="checkbox" checked={s.va === 'sub'} onChange={(e) => set({ va: e.target.checked ? 'sub' : undefined })} /> Chỉ số dưới</label>
              </fieldset>
              <fieldset className="fc-fprev"><legend>Xem trước</legend>
                <div className="fc-fprev-box"><span style={previewStyle}>{s.va ? <>Aa<span style={{ verticalAlign: s.va === 'sup' ? 'super' : 'sub', fontSize: '0.7em' }}>BbCc</span>YyZz</> : 'AaBbCcYyZz'}</span></div>
              </fieldset>
            </div>
            <div className="muted small">Đây là phông TrueType. Phông giống nhau được dùng cho cả máy in và màn hình.</div>
          </div>
        )}

        {tab === 'border' && (
          <div className="fc-border">
            <fieldset className="fc-line"><legend>Đường</legend>
              <div className="fc-lbl">Kiểu:</div>
              <div className="fc-lines" role="listbox" aria-label="Kiểu đường">
                {[null, ...BORDER_KS].map((k) => (
                  <button type="button" key={k ?? 'none'} role="option" aria-selected={k ? lineK === k : false} aria-label={k ?? 'Không'} className={k && lineK === k ? 'on' : ''}
                    onClick={() => { if (k) setLineK(k); }}><LineSample k={k} /></button>
                ))}
              </div>
              <div className="fc-lbl">Màu:</div>
              <ColorDrop label="Màu đường viền" value={lineC} auto="Tự động" theme={p.theme} onChange={setLineC} />
            </fieldset>
            <div className="fc-bright">
              <div className="fc-lbl">Có sẵn</div>
              <div className="fc-presets">
                <button type="button" aria-label="Không viền" onClick={() => preset('none')}><svg width={34} height={34}><rect x={5} y={5} width={24} height={24} fill="none" stroke="#bbb" strokeDasharray="2 2" /></svg><span>Không</span></button>
                <button type="button" aria-label="Viền ngoài" onClick={() => preset('outline')}><svg width={34} height={34}><rect x={5} y={5} width={24} height={24} fill="none" stroke="#000" strokeWidth={1.5} /></svg><span>Viền ngoài</span></button>
                <button type="button" aria-label="Viền bên trong" disabled={!p.rows && !p.cols} onClick={() => preset('inside')}><svg width={34} height={34}><rect x={5} y={5} width={24} height={24} fill="none" stroke="#bbb" strokeDasharray="2 2" /><path d="M17 5v24M5 17h24" stroke="#000" strokeWidth={1.5} /></svg><span>Bên trong</span></button>
              </div>
              <div className="fc-lbl">Viền</div>
              <div className="fc-bgrid">
                <div className="fc-bcol">
                  {(['top', 'insideH', 'bottom'] as const).map((pos) => <button type="button" key={pos} aria-label={POS_LABEL[pos]} title={POS_LABEL[pos]} aria-pressed={!!bd[pos] && bd[pos] !== 'mixed'} className={bd[pos] ? 'on' : ''} disabled={pos === 'insideH' && !p.rows} onClick={() => togglePos(pos)}><svg width={20} height={20}><rect x={2} y={2} width={16} height={16} fill="none" stroke="#ccc" strokeDasharray="1 1" /><path d={BTN_ICON[pos]} stroke="#000" strokeWidth={1.4} /></svg></button>)}
                </div>
                <BorderPreview bd={bd} rows={!!p.rows} cols={!!p.cols} onToggle={togglePos} />
                <div />
                <div className="fc-brow">
                  {(['diagUp', 'left', 'insideV', 'right', 'diagDown'] as const).map((pos) => <button type="button" key={pos} aria-label={POS_LABEL[pos]} title={POS_LABEL[pos]} aria-pressed={!!bd[pos] && bd[pos] !== 'mixed'} className={bd[pos] ? 'on' : ''} disabled={pos === 'insideV' && !p.cols} onClick={() => togglePos(pos)}><svg width={20} height={20}><rect x={2} y={2} width={16} height={16} fill="none" stroke="#ccc" strokeDasharray="1 1" /><path d={BTN_ICON[pos]} stroke="#000" strokeWidth={1.4} /></svg></button>)}
                </div>
              </div>
            </div>
            <div className="fc-note muted small">Chọn kiểu đường và màu, rồi bấm nút Có sẵn, sơ đồ xem trước hoặc các nút ở trên để áp dụng viền.</div>
          </div>
        )}

        {tab === 'fill' && (
          <div className="fc-fill">
            <div className="fc-col">
              <div className="fc-lbl">Màu nền:</div>
              <button type="button" className="btn sm" aria-pressed={!s.fill} onClick={() => set({ fill: undefined, pat: undefined, patC: undefined })}>Không màu</button>
              <div className="fc-pal" role="listbox" aria-label="Màu nền">
                {colorItems((c) => set({ fill: c || undefined }), { theme: p.theme, current: s.fill }).filter((it) => it.header || it.swatch).map((it, i) => it.header
                  ? <div key={i} className="fc-pal-h">{it.label}</div>
                  : <button type="button" key={i} role="option" aria-selected={!!it.checked} title={it.label} className={it.checked ? 'on' : ''} style={{ background: it.swatch }} onClick={it.onClick} />)}
              </div>
              <div className="fc-row">
                <button type="button" className="btn sm" disabled title="Hiệu ứng tô chuyển màu (P2)">Hiệu ứng tô… (P2)</button>
                <button type="button" className="btn sm" onClick={() => pickCustomColor((c) => set({ fill: c.toUpperCase() }), s.fill ?? '#FFFFFF')}>Màu khác…</button>
              </div>
            </div>
            <div className="fc-col">
              <div className="fc-lbl">Màu mẫu:</div>
              <ColorDrop label="Màu mẫu" value={s.patC} auto="Tự động" theme={p.theme} onChange={(c) => set({ patC: c })} />
              <div className="fc-lbl">Kiểu mẫu:</div>
              <PatternDrop value={s.pat} color={s.patC} onChange={(pat) => set({ pat })} />
              <fieldset className="fc-fsample"><legend>Mẫu</legend><div aria-label="Mẫu tô" style={{ backgroundColor: s.fill ?? '#fff', backgroundImage: cellBgImage({ pat: s.pat, patC: s.patC }) }} /></fieldset>
            </div>
          </div>
        )}

        {tab === 'prot' && (
          <div className="fc-prot">
            <label className="check"><input type="checkbox" checked={!s.unlocked} onChange={(e) => set({ unlocked: !e.target.checked })} /> Khóa</label>
            <label className="check"><input type="checkbox" checked={!!s.fhide} onChange={(e) => set({ fhide: e.target.checked })} /> Ẩn</label>
            <div className="muted small">Khóa ô hoặc ẩn công thức chỉ có tác dụng khi trang tính được bảo vệ (thẻ Xem lại, nút Bảo vệ trang tính).</div>
          </div>
        )}
      </div>
    </Dialog>
  );
}

/** ô chọn Kiểu mẫu tô (lưới 6 cột như Excel) */
function PatternDrop(p: { value?: PatternK; color?: string; onChange: (v: PatternK | undefined) => void }) {
  const [open, setOpen] = useState<{ x: number; y: number } | null>(null);
  const tile = (k: PatternK | undefined) => ({ backgroundColor: '#fff', backgroundImage: k ? patternImage(k, p.color ?? '#000000') : undefined, ...(k ? {} : { background: p.color ?? '#000' }) });
  const items: MenuItem[] = [{ label: 'Đặc (không mẫu)', preview: <span className="fc-pt" style={tile(undefined)} />, compact: true, checked: !p.value, onClick: () => p.onChange(undefined) },
    ...PATTERNS.map(([k, l]): MenuItem => ({ label: l, preview: <span className="fc-pt" style={tile(k)} />, compact: true, checked: p.value === k, onClick: () => p.onChange(k) }))];
  return (
    <>
      <button type="button" className="fc-color" aria-label="Kiểu mẫu" onClick={(e) => { const r = e.currentTarget.getBoundingClientRect(); setOpen({ x: r.left, y: r.bottom + 2 }); }}>
        <span className="fc-pt" style={tile(p.value)} /><span className="fc-cl">{p.value ? PATTERNS.find(([k]) => k === p.value)?.[1] : 'Không'}</span><span className="fc-dd">▾</span>
      </button>
      {open && <PopupMenu x={open.x} y={open.y} cols={6} items={items} onClose={() => setOpen(null)} />}
    </>
  );
}
