/* Kiểu bảng mới…, Kiểu PivotTable mới…, Sửa…, Nhân bản…: chọn thành phần, đặt định dạng, xem trước ngay */
import { useState } from 'react';
import { raw } from '../../i18n/raw';
import { Dialog } from '../../shell/ui';
import type { Style, TsDef } from './model';
import { FormatCellsDialog } from './format-dialog';
import { borderCss, textDeco } from './style-css';
import { tableCellStyle, tsCssText } from './table-style';
import { PIVOT_ELS, TABLE_ELS, dxfDesc, dxfFrom, dxfToStyle, hasFmt, isStripe, pivotElStyle, type PvGeo, type PvLine } from './ts-custom';

const T_ROWS = [['Mục', 'Quý 1', 'Quý 2'], ['A', '120', '98'], ['B', '85', '110'], ['C', '64', '72'], ['Tổng', '269', '280']];
const P_ROWS = [['Khu vực', '(Tất cả)', '', ''], ['', '', '', ''], ['Nhãn hàng', 'Quý 1', 'Quý 2', 'Tổng'], ['Miền Bắc', '205', '208', '413'], ['  A', '120', '98', '218'], ['  B', '85', '110', '195'], ['Tổng Bắc', '205', '208', '413'], ['Tổng cuối', '205', '208', '413']];
const P_LINES: PvLine[] = ['head', 'item', 'item', 'sub', 'grand'];
export const PREVIEW_GEO: PvGeo = { top: 2, c0: 0, heads: 1, lines: P_LINES, lc: 1, cols: 4, grand: (k) => k === 2, bandRows: true };
const css = (s: Style): React.CSSProperties => ({ background: s.fill, color: s.color, fontWeight: s.b ? 700 : undefined, fontStyle: s.i ? 'italic' : undefined, ...textDeco(s), borderTop: borderCss(s.bt, s.btC), borderBottom: borderCss(s.bb, s.bbC), borderLeft: borderCss(s.bl, s.blC), borderRight: borderCss(s.br, s.brC) });
const parse = (t: string): React.CSSProperties => Object.fromEntries(t.split(';').filter(Boolean).map((x) => { const i = x.indexOf(':'); return [x.slice(0, i).replace(/-(\w)/g, (_, c: string) => c.toUpperCase()), x.slice(i + 1)]; }));

export function StylePreview(p: { def: TsDef; pivot: boolean; theme?: string[] }) {
  const rows = p.pivot ? P_ROWS : T_ROWS;
  const st = (r: number, c: number): React.CSSProperties => (p.pivot ? (r < 2 && (r === 1 || c > 1) ? {} : css(pivotElStyle(p.def.el, r === 0 ? { ...PREVIEW_GEO, top: 1 } : PREVIEW_GEO, r, c, p.theme)))
    : parse(tsCssText(tableCellStyle({ name: 'x', r0: 0, c0: 0, r1: rows.length - 1, c1: 2, total: true, firstCol: true, lastCol: true, bandCols: !!(p.def.el.firstColumnStripe || p.def.el.secondColumnStripe), style: p.def.name }, r, c, p.theme, undefined, [p.def]))));
  return <table className="tsd-prev" aria-label="Xem trước">{<tbody>{rows.map((row, r) => <tr key={r}>{row.map((t, c) => <td key={c} style={st(r, c)}>{t || '\u00a0'}</td>)}</tr>)}</tbody>}</table>;
}

export function TableStyleDialog(p: {
  mode: 'new' | 'edit'; pivot: boolean; init: TsDef; isDef: boolean; theme?: string[]; defFont: { name: string; size: number };
  nameError: (n: string) => string; onClose: () => void; onApply: (d: TsDef, asDef: boolean) => void;
}) {
  const [name, setName] = useState(p.init.name), [el, setEl] = useState(p.init.el), [at, setAt] = useState('wholeTable'), [asDef, setAsDef] = useState(p.isDef), [err, setErr] = useState(''), [fmt, setFmt] = useState(false);
  const els = p.pivot ? PIVOT_ELS : TABLE_ELS, cur = el[at], def: TsDef = { name: name.trim() || '?', kind: p.init.kind, el };
  const put = (v: TsDef['el'][string] | undefined) => setEl((o) => { const n = { ...o }; if (v && Object.keys(v).length) n[at] = v; else delete n[at]; return n; });
  const ok = () => { const e = p.nameError(name.trim()); if (e) return setErr(e); p.onApply({ ...def, name: name.trim() }, asDef); };
  const title = p.mode === 'edit' ? (p.pivot ? 'Sửa kiểu PivotTable' : 'Sửa kiểu bảng') : p.pivot ? 'Kiểu PivotTable mới' : 'Kiểu bảng mới';
  const f = dxfToStyle(cur, p.theme);
  return (
    <Dialog title={title} width={560} onClose={p.onClose} footer={<><button className="btn primary" onClick={ok}>OK</button><button className="btn" onClick={p.onClose}>Hủy</button></>}>
      <div className="tsd">
        <label className="field">Tên<input aria-label="Tên" autoFocus value={name} onChange={(e) => { setName(e.target.value); setErr(''); }} onKeyDown={(e) => { if (e.key === 'Enter') ok(); }} /></label>
        {err && <div className="err-text" role="alert">{err}</div>}
        <div className="tsd-2">
          <div className="tsd-l"><div>Thành phần của bảng</div>
            <div className="pick-list" role="listbox" aria-label="Thành phần của bảng" style={{ height: 196 }}>{els.map(([k, l]) => <div key={k} role="option" aria-selected={k === at} className={k === at ? 'on' : ''} style={{ fontWeight: hasFmt(el[k]) ? 700 : undefined }} onClick={() => setAt(k)} onDoubleClick={() => { setAt(k); setFmt(true); }}>{l}</div>)}</div>
          </div>
          <div className="tsd-r"><div>Xem trước</div><StylePreview def={def} pivot={p.pivot} theme={p.theme} />
            {isStripe(at) && <label className="field"><span>Độ rộng sọc</span><select aria-label="Độ rộng sọc" value={cur?.n ?? 1} onChange={(e) => { const n = +e.target.value, { n: _n, ...rest } = cur ?? {}; put(n > 1 ? { ...rest, n } : rest); }}>{Array.from({ length: 9 }, (_, i) => <option key={i} value={i + 1}>{at.includes('Row') ? `${i + 1} hàng` : `${i + 1} cột`}</option>)}</select></label>}
          </div>
        </div>
        <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap' }}><button className="btn" onClick={() => setFmt(true)}>Định dạng…</button><button className="btn" disabled={!cur} onClick={() => put(undefined)}>Xóa định dạng</button></div>
        <div className="small">{dxfDesc(cur, p.theme)}</div>
        <p className="muted small">Thành phần đã đặt định dạng hiện chữ đậm.</p>
        <label className="check"><input type="checkbox" checked={asDef} onChange={(e) => setAsDef(e.target.checked)} /> {p.pivot ? 'Đặt làm kiểu PivotTable mặc định của tệp này' : 'Đặt làm kiểu bảng mặc định của tệp này'}</label>
      </div>
      {fmt && <FormatCellsDialog value={f.s} borders={f.borders} rows cols tabs={['font', 'border', 'fill']} noFont theme={p.theme} defFont={p.defFont} title="Định dạng ô" onClose={() => setFmt(false)} onApply={(r) => { put(dxfFrom(cur, r)); setFmt(false); }} />}
    </Dialog>
  );
}

/** hình thu nhỏ của kiểu PivotTable tự tạo trong thư viện */
export function PivotThumb(p: { def: TsDef; theme?: string[] }) {
  const g = { ...PREVIEW_GEO, top: 0 }, w = 50 / 4, h = 38 / 6;
  return (
    <svg width={52} height={40} viewBox="0 0 52 40" aria-hidden><rect x="0.5" y="0.5" width="51" height="39" fill="#fff" stroke="#d0d0d0" />
      {Array.from({ length: 24 }, (_, i) => { const r = Math.floor(i / 4), c = i % 4, s = pivotElStyle(p.def.el, g, r, c, p.theme), x = 1 + c * w, y = 1 + r * h; return <g key={i}>{s.fill && <rect x={x} y={y} width={w + 0.05} height={h + 0.05} fill={s.fill} />}<line x1={x + 2} x2={x + w - 2} y1={y + h / 2} y2={y + h / 2} stroke={s.color ?? '#3a3a3a'} strokeWidth={s.b ? 1.5 : 0.9} />{s.bt && <line x1={x} x2={x + w} y1={y} y2={y} stroke={s.btC ?? '#000'} strokeWidth={0.8} />}{s.bb && <line x1={x} x2={x + w} y1={y + h} y2={y + h} stroke={s.bbC ?? '#000'} strokeWidth={0.8} />}</g>; })}
    </svg>
  );
}
