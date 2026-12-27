import { useMemo, useState } from 'react';
import { Dialog } from '../../shell/ui';
import { cssLenPt } from './docx-common';
import { colCount, colEdges, rowsOf, cellAt, colIndex } from './TableTools';

/* =====================================================================
   Thuộc tính bảng như Word (Table Properties): thẻ Bảng, Hàng, Cột, Ô, Văn bản thay thế.
   Bảng: độ rộng ưu tiên (cm/%), căn trái/giữa/phải, thụt trái, chữ bao quanh (Không/Xung quanh + Vị trí…),
         Viền và tô bóng…, Tùy chọn… (lề ô mặc định, khoảng cách giữa các ô, tự đổi kích thước theo nội dung).
   Hàng: chiều cao (Ít nhất/Chính xác), cho phép hàng ngắt qua trang, lặp lại hàng tiêu đề; Hàng trước/Hàng sau.
   Cột: độ rộng ưu tiên; Cột trước/Cột sau.  Ô: độ rộng, căn dọc trên/giữa/dưới, Tùy chọn… (lề ô riêng, ngắt dòng).
   Văn bản thay thế: tiêu đề, mô tả (w:tblCaption / w:tblDescription).
   Hộp thoại sửa trên bản nháp, chỉ áp vào bảng khi bấm OK (một bước Hoàn tác).
   ===================================================================== */

export type TPTab = 'table' | 'row' | 'col' | 'cell' | 'alt';
const PX_CM = 96 / 2.54;
const PT_CM = 72 / 2.54;
const r2 = (v: number) => Math.round(v * 100) / 100;
const fmt = (v: number) => String(r2(v)).replace('.', ',');
const num = (s: string) => { const v = parseFloat(s.replace(',', '.')); return isFinite(v) ? v : 0; };
const twToCm = (tw: number) => tw / 20 / PT_CM;
const cmToTw = (cm: number) => Math.round(cm * PT_CM * 20);

type Align = 'left' | 'center' | 'right';
type Marg = { t: number; b: number; l: number; r: number };
type RowV = { hOn: boolean; h: number; exact: boolean; split: boolean; hdr: boolean };
type ColV = { wOn: boolean; w: number };
type TblV = { wOn: boolean; w: number; pct: boolean; align: Align; ind: number; around: boolean; pos: Align; dist: Marg; cm: Marg; spOn: boolean; sp: number; autofit: boolean };
type CellV = { wOn: boolean; w: number; va: 'top' | 'middle' | 'bottom'; same: boolean; m: Marg; wrap: boolean };

/** lề trong ô mặc định của bảng (cm): data-cm (twip: trên, trái, dưới, phải) hoặc lề thật của ô đầu */
function tableMargins(t: HTMLTableElement): Marg {
  const v = (t.dataset.cm ?? '').split(',').map(Number);
  if (v.length === 4 && v.every((x) => isFinite(x))) return { t: twToCm(v[0]), l: twToCm(v[1]), b: twToCm(v[2]), r: twToCm(v[3]) };
  const c = t.querySelector('td, th'); const s = c ? getComputedStyle(c) : null;
  const px = (k: string) => r2((parseFloat(s?.getPropertyValue('padding-' + k) ?? '0') || 0) / PX_CM);
  return { t: px('top'), b: px('bottom'), l: px('left'), r: px('right') };
}
/** độ rộng thật các cột (px bố cục, không theo mức thu phóng) */
function colWidthsPx(t: HTMLTableElement): number[] {
  const zf = t.getBoundingClientRect().width / (t.offsetWidth || 1) || 1;
  const xs = colEdges(t);
  return xs.slice(1).map((x, k) => (x - xs[k]) / zf);
}
function readRow(r: HTMLTableRowElement): RowV {
  const cells = Array.from(r.cells).filter((c) => (c.rowSpan || 1) === 1);
  const h = Math.max(0, ...[r, ...cells].map((x) => cssLenPt(x.style.height) ?? 0));
  return { hOn: h > 0, h: r2(h / PT_CM), exact: r.dataset.hrule === 'exact', split: r.dataset.nosplit !== '1', hdr: Array.from(r.cells).some((c) => c.dataset.hdr === '1') || r.parentElement?.tagName === 'THEAD' };
}
function readTable(t: HTMLTableElement): TblV {
  const st = t.style;
  const pct = st.width.endsWith('%');
  const wPt = cssLenPt(st.width);
  const align: Align = st.marginLeft === 'auto' ? (st.marginRight === 'auto' ? 'center' : 'right') : 'left';
  const ind = align === 'left' ? (cssLenPt(st.marginLeft) ?? 0) / PT_CM : 0;
  const d = (t.dataset.fd ?? '').split(',').map(Number);
  const dist = d.length === 4 && d.every((x) => isFinite(x)) ? { l: twToCm(d[0]), r: twToCm(d[1]), t: twToCm(d[2]), b: twToCm(d[3]) } : { l: 0.32, r: 0.32, t: 0, b: 0 };
  const sp = cssLenPt(st.borderSpacing?.split(' ')[0]);
  return {
    wOn: pct || !!wPt, w: pct ? parseFloat(st.width) : r2((wPt ?? t.offsetWidth * 0.75) / PT_CM), pct, align, ind: r2(ind),
    around: t.dataset.float === '1', pos: (t.dataset.fx as Align) || (st.float === 'right' ? 'right' : 'left'), dist,
    cm: tableMargins(t), spOn: st.borderCollapse === 'separate' && !!sp, sp: sp ? r2(sp / PT_CM) : 0.05, autofit: !t.hasAttribute('data-fixed'),
  };
}
function readCell(c: HTMLTableCellElement, t: HTMLTableElement, colW: number[]): CellV {
  const s = c.style;
  const own = !!s.paddingTop || !!s.paddingLeft;
  const cs = getComputedStyle(c);
  const px = (k: string) => r2((parseFloat(cs.getPropertyValue('padding-' + k)) || 0) / PX_CM);
  const ci = colIndex(c);
  const w = colW.slice(ci, ci + (c.colSpan || 1)).reduce((a, b) => a + b, 0);
  const va = (s.verticalAlign || cs.verticalAlign) as string;
  return { wOn: !!s.width || !!t.querySelector(':scope > colgroup'), w: r2(w / PX_CM), va: va === 'middle' ? 'middle' : va === 'bottom' ? 'bottom' : 'top', same: !own, m: own ? { t: px('top'), b: px('bottom'), l: px('left'), r: px('right') } : tableMargins(t), wrap: s.whiteSpace !== 'nowrap' && !c.hasAttribute('data-nw') };
}

/** đặt lại độ rộng các cột (px) bằng colgroup – như khi kéo đường kẻ cột */
function setColWidths(t: HTMLTableElement, ws: number[]) {
  t.querySelector(':scope > colgroup')?.remove();
  const cg = document.createElement('colgroup');
  ws.forEach((w) => { const c = document.createElement('col'); c.style.width = r2(w) + 'px'; cg.appendChild(c); });
  t.prepend(cg);
  t.style.tableLayout = 'fixed';
  t.style.width = r2(ws.reduce((a, b) => a + b, 0)) + 'px';
  // ô một cột mang độ rộng riêng (tcW) → theo cột mới
  rowsOf(t).forEach((r) => Array.from(r.cells).forEach((c) => { if (c.style.width) { const i = colIndex(c); c.style.width = r2(ws.slice(i, i + (c.colSpan || 1)).reduce((a, b) => a + b, 0)) + 'px'; } }));
}

const AlignIcon = ({ a, around }: { a: Align; around?: boolean }) => {
  const x = a === 'left' ? 6 : a === 'center' ? 15 : 24;
  return (
    <svg width="44" height="40" viewBox="0 0 44 40" aria-hidden="true">
      {[4, 8, 30, 34].map((y) => <line key={y} x1="6" x2="38" y1={y} y2={y} stroke="#94a3b8" strokeWidth="1.5" />)}
      {around && [14, 18, 22, 26].map((y) => <line key={y} x1={a === 'right' ? 6 : 28} x2={a === 'right' ? 16 : 38} y1={y} y2={y} stroke="#94a3b8" strokeWidth="1.5" />)}
      <rect x={around && a !== 'right' ? 6 : around ? 18 : x} y="12" width="14" height="15" fill="#fff" stroke="#1e293b" />
      <line x1={(around && a !== 'right' ? 6 : around ? 18 : x)} x2={(around && a !== 'right' ? 20 : around ? 32 : x + 14)} y1="19.5" y2="19.5" stroke="#1e293b" />
      <line x1={(around && a !== 'right' ? 13 : around ? 25 : x + 7)} x2={(around && a !== 'right' ? 13 : around ? 25 : x + 7)} y1="12" y2="27" stroke="#1e293b" />
    </svg>
  );
};
const VaIcon = ({ v }: { v: 'top' | 'middle' | 'bottom' }) => {
  const y0 = v === 'top' ? 7 : v === 'middle' ? 15 : 23;
  return (<svg width="36" height="36" viewBox="0 0 36 36" aria-hidden="true"><rect x="4" y="3" width="28" height="30" fill="#fff" stroke="#1e293b" />{[0, 3, 6].map((d) => <line key={d} x1="9" x2="27" y1={y0 + d} y2={y0 + d} stroke="#64748b" strokeWidth="1.3" />)}</svg>);
};
function Pick<T extends string>(p: { value: T; opts: { v: T; label: string; icon: JSX.Element }[]; onChange: (v: T) => void; disabled?: boolean }) {
  return (
    <div className="tp-pick" role="radiogroup">
      {p.opts.map((o) => (
        <button key={o.v} type="button" role="radio" aria-checked={p.value === o.v} disabled={p.disabled} className={p.value === o.v ? 'on' : ''} onClick={() => p.onChange(o.v)}>
          {o.icon}<span>{o.label}</span>
        </button>
      ))}
    </div>
  );
}
const Num = (p: { label: string; value: number; onChange: (v: number) => void; disabled?: boolean; step?: number; unit?: string; min?: number }) => (
  <label className="tp-num">{p.label}
    <span><input type="number" step={p.step ?? 0.05} min={p.min ?? 0} value={r2(p.value)} disabled={p.disabled} onChange={(e) => p.onChange(num(e.target.value))} /> {p.unit ?? 'cm'}</span>
  </label>
);
const MargFields = (p: { m: Marg; set: (m: Marg) => void; disabled?: boolean }) => (
  <div className="tp-marg">
    <Num label="Trên" value={p.m.t} disabled={p.disabled} onChange={(v) => p.set({ ...p.m, t: v })} />
    <Num label="Trái" value={p.m.l} disabled={p.disabled} onChange={(v) => p.set({ ...p.m, l: v })} />
    <Num label="Dưới" value={p.m.b} disabled={p.disabled} onChange={(v) => p.set({ ...p.m, b: v })} />
    <Num label="Phải" value={p.m.r} disabled={p.disabled} onChange={(v) => p.set({ ...p.m, r: v })} />
  </div>
);

export type BorderSetting = 'none' | 'box' | 'all' | 'grid';
export type BorderSpec = { setting: BorderSetting; style: 'solid' | 'dashed' | 'dotted' | 'double'; color: string; width: number; scope: 'table' | 'cell'; fill: string | null };

export function TablePropsDialog(p: {
  table: HTMLTableElement; cells: HTMLTableCellElement[]; tab?: TPTab;
  onClose: () => void; onDone: () => void; onBorders: () => void;
}) {
  const t = p.table;
  const rows = useMemo(() => rowsOf(t), [t]);
  const nCol = useMemo(() => colCount(t), [t]);
  const colW0 = useMemo(() => colWidthsPx(t), [t]);
  const [tab, setTab] = useState<TPTab>(p.tab ?? 'table');
  const [tv0] = useState<TblV>(() => readTable(t));
  const [tv, setTv] = useState<TblV>(tv0);
  const rows0 = useMemo(() => rows.map(readRow), [rows]);
  const [rv, setRv] = useState<RowV[]>(rows0);
  const cols0 = useMemo<ColV[]>(() => colW0.map((w) => ({ wOn: !!t.querySelector(':scope > colgroup') || rows.some((r) => !!r.cells[0]?.style.width), w: r2(w / PX_CM) })), [colW0, t, rows]);
  const [cv, setCv] = useState<ColV[]>(cols0);
  const cells = p.cells;
  const rIdx = cells.map((c) => rows.indexOf(c.parentElement as HTMLTableRowElement)).filter((i) => i >= 0);
  const cIdx = cells.flatMap((c) => { const i = colIndex(c); return Array.from({ length: c.colSpan || 1 }, (_, k) => i + k); });
  const [rr, setRr] = useState<[number, number]>([Math.min(...rIdx), Math.max(...rIdx)]);
  const [cr, setCr] = useState<[number, number]>([Math.min(...cIdx), Math.max(...cIdx)]);
  const cell0 = useMemo(() => readCell(cells[0], t, colW0), [cells, t, colW0]);
  const [cellV, setCellV] = useState<CellV>(cell0);
  const [cellTouched, setCellTouched] = useState<Set<keyof CellV>>(new Set());
  const setCell = (o: Partial<CellV>) => { setCellV((v) => ({ ...v, ...o })); setCellTouched((s) => new Set([...s, ...(Object.keys(o) as (keyof CellV)[])])); };
  const [alt, setAlt] = useState({ title: t.dataset.altTitle ?? '', desc: t.dataset.altDesc ?? '' });
  const [sub, setSub] = useState<null | 'pos' | 'topt' | 'copt'>(null);

  const rowSel = rv.slice(rr[0], rr[1] + 1);
  const same = <K extends keyof RowV>(k: K) => rowSel.every((x) => x[k] === rowSel[0][k]);
  const setRows = (o: Partial<RowV>) => setRv((a) => a.map((x, i) => (i >= rr[0] && i <= rr[1] ? { ...x, ...o } : x)));
  const colSel = cv.slice(cr[0], cr[1] + 1);
  const setCols = (o: Partial<ColV>) => setCv((a) => a.map((x, i) => (i >= cr[0] && i <= cr[1] ? { ...x, ...o } : x)));
  const span = (a: [number, number], what: string) => (a[0] === a[1] ? `${what} ${a[0] + 1}:` : `${what} ${a[0] + 1}–${a[1] + 1}:`);

  const ok = () => {
    // ---- Bảng ----
    const st = t.style;
    if (tv.wOn) st.width = tv.pct ? `${r2(tv.w)}%` : `${r2(tv.w * PT_CM)}pt`;
    else if (!t.querySelector(':scope > colgroup')) st.width = '';
    // chỉ ghi lại vị trí khi có đổi: bấm OK mà không sửa gì thì bảng của tệp giữ nguyên (lề bảng nổi, độ lệch dọc, tblInd)
    const posOf = (v: TblV) => JSON.stringify([v.align, v.ind, v.around, v.pos, v.dist]);
    if (posOf(tv) !== posOf(tv0)) {
    st.float = '';
    if (tv.align === 'center') { st.marginLeft = 'auto'; st.marginRight = 'auto'; }
    else if (tv.align === 'right') { st.marginLeft = 'auto'; st.marginRight = ''; }
    else { st.marginLeft = tv.ind ? `${r2(tv.ind * PT_CM)}pt` : ''; st.marginRight = ''; }
    if (tv.around) {
      t.dataset.float = '1'; t.dataset.fx = tv.pos;
      t.dataset.fd = [tv.dist.l, tv.dist.r, tv.dist.t, tv.dist.b].map(cmToTw).join(',');
      st.marginTop = tv.dist.t ? `${r2(tv.dist.t * PT_CM)}pt` : ''; st.marginBottom = tv.dist.b ? `${r2(tv.dist.b * PT_CM)}pt` : '';
      if (tv.pos === 'right') { st.float = 'right'; st.marginLeft = `${r2(tv.dist.l * PT_CM)}pt`; st.marginRight = ''; }
      else if (tv.pos === 'left') { st.float = 'left'; st.marginRight = `${r2(tv.dist.r * PT_CM)}pt`; }
    } else { delete t.dataset.float; delete t.dataset.fx; delete t.dataset.fd; st.marginTop = ''; st.marginBottom = ''; }
    }
    const m0 = tableMargins(t);
    if (JSON.stringify(m0) !== JSON.stringify(tv.cm)) {
      t.dataset.cm = [tv.cm.t, tv.cm.l, tv.cm.b, tv.cm.r].map(cmToTw).join(',');
      const pt = (cm: number) => `${r2(cm * PT_CM)}pt`, lr = (cm: number, d = '') => (cm ? `max(0px, ${pt(cm)} - .5px${d})` : '0pt');
      st.removeProperty('--cme'); if (tv.cm.l || tv.cm.r) st.removeProperty('--zr'); st.setProperty('--cm', `${pt(tv.cm.t)} ${lr(tv.cm.r, ' + .03px')} ${pt(tv.cm.b)} ${lr(tv.cm.l)}`);
    }
    if (tv.spOn && tv.sp > 0) { st.borderCollapse = 'separate'; st.borderSpacing = `${r2(tv.sp * PT_CM)}pt`; }
    else { st.borderSpacing = ''; if (st.borderCollapse === 'separate') st.borderCollapse = 'collapse'; }
    if (tv.autofit !== tv0.autofit) { if (tv.autofit) { t.removeAttribute('data-fixed'); t.dataset.autofit = '1'; } else { t.dataset.fixed = '1'; delete t.dataset.autofit; } }
    // ---- Hàng ----
    rows.forEach((r, i) => {
      const a = rv[i], b = rows0[i];
      if (JSON.stringify(a) === JSON.stringify(b)) return;
      const cs = Array.from(r.cells).filter((c) => (c.rowSpan || 1) === 1);
      if (a.hOn !== b.hOn || a.h !== b.h || a.exact !== b.exact) {
        const h = a.hOn && a.h > 0 ? `${r2(a.h * PT_CM)}pt` : '';
        r.style.height = h; cs.forEach((c) => (c.style.height = h));
        if (a.hOn && a.exact) r.dataset.hrule = 'exact'; else delete r.dataset.hrule;
      }
      if (a.split) delete r.dataset.nosplit; else r.dataset.nosplit = '1';
      if (a.hdr !== b.hdr) Array.from(r.cells).forEach((c) => { if (a.hdr) c.dataset.hdr = '1'; else delete c.dataset.hdr; });
    });
    // ---- Cột / Ô: độ rộng ----
    let ws = colW0.slice();
    let wChanged = false;
    cv.forEach((c, i) => { if (c.wOn && Math.abs(c.w - cols0[i].w) > 0.005) { ws[i] = c.w * PX_CM; wChanged = true; } });
    if (cellTouched.has('w') && cellV.wOn) {
      const idx = Array.from(new Set(cells.map(colIndex)));
      idx.forEach((i) => { const c = cells.find((x) => colIndex(x) === i)!; const n = c.colSpan || 1; const cur = ws.slice(i, i + n).reduce((a, b) => a + b, 0) || 1; for (let k = 0; k < n; k++) ws[i + k] = (ws[i + k] * cellV.w * PX_CM) / cur; });
      wChanged = true;
    }
    // đổi độ rộng cả bảng: các cột co giãn theo tỉ lệ (lưới cột đang ghi rõ bề rộng nên chỉ đổi width của bảng thì màn hình không đổi)
    else if (tv.wOn && tv.w > 0 && (!tv0.wOn || tv.pct !== tv0.pct || Math.abs(tv.w - tv0.w) > 0.005)) {
      const cur = ws.reduce((a, b) => a + b, 0) || 1, box = t.parentElement ? getComputedStyle(t.parentElement) : null;
      const textW = box ? t.parentElement!.clientWidth - (parseFloat(box.paddingLeft) || 0) - (parseFloat(box.paddingRight) || 0) : cur;
      const want = tv.pct ? (textW * tv.w) / 100 : tv.w * PX_CM, w0 = st.width;
      setColWidths(t, ws.map((w) => (w * want) / cur)); st.width = w0;
    }
    if (wChanged) { ws = ws.map((w) => Math.max(8, w)); setColWidths(t, ws); if (tv.wOn && !tv.pct) st.width = r2(ws.reduce((a, b) => a + b, 0)) + 'px'; }
    // ---- Ô ----
    cells.forEach((c) => {
      if (cellTouched.has('va')) c.style.verticalAlign = cellV.va === 'top' ? 'top' : cellV.va;
      if (cellTouched.has('same') || cellTouched.has('m')) c.parentElement?.removeAttribute('data-rm'); // người dùng tự đặt lề ô: bỏ lề hàng tính từ ô tiếp nối
      if (cellTouched.has('same') || cellTouched.has('m')) c.style.padding = cellV.same ? '' : (['t', 'r', 'b', 'l'] as const).map((k) => `${r2(cellV.m[k] * PT_CM)}pt`).join(' ');
      if (cellTouched.has('wrap')) { c.style.whiteSpace = cellV.wrap ? '' : 'nowrap'; c.removeAttribute('data-nw'); }
    });
    // ---- Văn bản thay thế ----
    if (alt.title.trim()) t.dataset.altTitle = alt.title.trim(); else delete t.dataset.altTitle;
    if (alt.desc.trim()) t.dataset.altDesc = alt.desc.trim(); else delete t.dataset.altDesc;
    p.onDone();
  };

  const TABS: [TPTab, string][] = [['table', 'Bảng'], ['row', 'Hàng'], ['col', 'Cột'], ['cell', 'Ô'], ['alt', 'Văn bản thay thế']];
  return (
    <>
      <Dialog title="Thuộc tính bảng" onClose={p.onClose} width={480}
        footer={<><button className="btn" onClick={p.onClose}>Hủy</button><button className="btn primary" onClick={ok}>OK</button></>}>
        <div className="seg tp-tabs" role="tablist">
          {TABS.map(([k, l]) => <button key={k} role="tab" aria-selected={tab === k} className={tab === k ? 'on' : ''} onClick={() => setTab(k)}>{l}</button>)}
        </div>
        <div className="tp-body">
          {tab === 'table' && (<>
            <fieldset><legend>Kích thước</legend>
              <div className="tp-line">
                <label className="chk"><input type="checkbox" checked={tv.wOn} onChange={(e) => setTv({ ...tv, wOn: e.target.checked })} />Độ rộng ưu tiên:</label>
                <input type="number" className="tp-in" step={tv.pct ? 1 : 0.05} min={0} disabled={!tv.wOn} value={r2(tv.w)} onChange={(e) => setTv({ ...tv, w: num(e.target.value) })} aria-label="Độ rộng bảng" />
                <label className="tp-unit">Đo bằng:<select disabled={!tv.wOn} value={tv.pct ? 'pct' : 'cm'} onChange={(e) => { const pct = e.target.value === 'pct'; const textW = (t.parentElement?.clientWidth || t.offsetWidth) / PX_CM; setTv({ ...tv, pct, w: pct ? r2((tv.w / textW) * 100) : r2((tv.w * textW) / 100) }); }}><option value="cm">Xentimét</option><option value="pct">Phần trăm</option></select></label>
              </div>
            </fieldset>
            <fieldset><legend>Căn chỉnh</legend>
              <div className="tp-line">
                <Pick value={tv.align} onChange={(a) => setTv({ ...tv, align: a, pos: tv.around ? a : tv.pos })} opts={[{ v: 'left', label: 'Trái', icon: <AlignIcon a="left" /> }, { v: 'center', label: 'Giữa', icon: <AlignIcon a="center" /> }, { v: 'right', label: 'Phải', icon: <AlignIcon a="right" /> }]} />
                <Num label="Thụt từ trái:" value={tv.ind} min={-20} disabled={tv.align !== 'left'} onChange={(v) => setTv({ ...tv, ind: v })} />
              </div>
            </fieldset>
            <fieldset><legend>Chữ bao quanh</legend>
              <div className="tp-line">
                <Pick value={tv.around ? 'around' : 'none'} onChange={(v) => setTv({ ...tv, around: v === 'around', pos: tv.align })} opts={[{ v: 'none', label: 'Không', icon: <AlignIcon a="left" /> }, { v: 'around', label: 'Xung quanh', icon: <AlignIcon a="left" around /> }]} />
                <button className="btn tp-r" disabled={!tv.around} onClick={() => setSub('pos')}>Vị trí…</button>
              </div>
            </fieldset>
            <div className="tp-foot"><button className="btn" onClick={p.onBorders}>Viền và tô bóng…</button><button className="btn" onClick={() => setSub('topt')}>Tùy chọn…</button></div>
          </>)}
          {tab === 'row' && (<>
            <div className="tp-cap">{span(rr, 'Hàng')}</div>
            <fieldset><legend>Kích thước</legend>
              <div className="tp-line">
                <label className="chk"><input type="checkbox" checked={same('hOn') ? rowSel[0].hOn : false} onChange={(e) => setRows({ hOn: e.target.checked, h: rowSel[0].h || r2(rows[rr[0]].offsetHeight / PX_CM) })} />Chiều cao:</label>
                <input type="number" className="tp-in" step={0.05} min={0} disabled={!rowSel.every((x) => x.hOn)} value={same('h') ? r2(rowSel[0].h) : ''} onChange={(e) => setRows({ h: num(e.target.value) })} aria-label="Chiều cao hàng" /> cm
                <label className="tp-unit">Chiều cao hàng là:<select disabled={!rowSel.every((x) => x.hOn)} value={rowSel[0].exact ? 'exact' : 'least'} onChange={(e) => setRows({ exact: e.target.value === 'exact' })}><option value="least">Ít nhất</option><option value="exact">Chính xác</option></select></label>
              </div>
            </fieldset>
            <fieldset><legend>Tùy chọn</legend>
              <label className="chk"><input type="checkbox" checked={rowSel.every((x) => x.split)} onChange={(e) => setRows({ split: e.target.checked })} />Cho phép hàng ngắt qua trang</label>
              <label className="chk"><input type="checkbox" checked={rowSel.every((x) => x.hdr)} onChange={(e) => setRows({ hdr: e.target.checked })} />Lặp lại như hàng tiêu đề ở đầu mỗi trang</label>
            </fieldset>
            <div className="tp-nav"><button className="btn" disabled={rr[0] <= 0} onClick={() => setRr([rr[0] - 1, rr[0] - 1])}>▲ Hàng trước</button><button className="btn" disabled={rr[1] >= rows.length - 1} onClick={() => setRr([rr[1] + 1, rr[1] + 1])}>▼ Hàng sau</button></div>
          </>)}
          {tab === 'col' && (<>
            <div className="tp-cap">{span(cr, 'Cột')}</div>
            <fieldset><legend>Kích thước</legend>
              <div className="tp-line">
                <label className="chk"><input type="checkbox" checked={colSel.every((x) => x.wOn)} onChange={(e) => setCols({ wOn: e.target.checked })} />Độ rộng ưu tiên:</label>
                <input type="number" className="tp-in" step={0.05} min={0.2} disabled={!colSel.every((x) => x.wOn)} value={colSel.every((x) => x.w === colSel[0].w) ? r2(colSel[0].w) : ''} onChange={(e) => setCols({ w: num(e.target.value) })} aria-label="Độ rộng cột" /> cm
              </div>
            </fieldset>
            <div className="tp-nav"><button className="btn" disabled={cr[0] <= 0} onClick={() => setCr([cr[0] - 1, cr[0] - 1])}>← Cột trước</button><button className="btn" disabled={cr[1] >= nCol - 1} onClick={() => setCr([cr[1] + 1, cr[1] + 1])}>→ Cột sau</button></div>
          </>)}
          {tab === 'cell' && (<>
            <fieldset><legend>Kích thước</legend>
              <div className="tp-line">
                <label className="chk"><input type="checkbox" checked={cellV.wOn} onChange={(e) => setCell({ wOn: e.target.checked })} />Độ rộng ưu tiên:</label>
                <input type="number" className="tp-in" step={0.05} min={0.2} disabled={!cellV.wOn} value={r2(cellV.w)} onChange={(e) => setCell({ w: num(e.target.value) })} aria-label="Độ rộng ô" /> cm
              </div>
            </fieldset>
            <fieldset><legend>Căn dọc</legend>
              <Pick value={cellV.va} onChange={(v) => setCell({ va: v })} opts={[{ v: 'top', label: 'Trên', icon: <VaIcon v="top" /> }, { v: 'middle', label: 'Giữa', icon: <VaIcon v="middle" /> }, { v: 'bottom', label: 'Dưới', icon: <VaIcon v="bottom" /> }]} />
            </fieldset>
            <div className="tp-foot"><button className="btn" onClick={() => setSub('copt')}>Tùy chọn…</button></div>
          </>)}
          {tab === 'alt' && (<>
            <label className="field">Tiêu đề<input value={alt.title} onChange={(e) => setAlt({ ...alt, title: e.target.value })} /></label>
            <label className="field">Mô tả<textarea rows={6} value={alt.desc} onChange={(e) => setAlt({ ...alt, desc: e.target.value })} /></label>
            <div className="muted">Tiêu đề và mô tả giúp người khiếm thị (trình đọc màn hình) hiểu nội dung bảng. Lưu vào tệp Word.</div>
          </>)}
        </div>
      </Dialog>
      {sub === 'pos' && (() => {
        let d = { ...tv.dist }, pos = tv.pos;
        return (
          <Dialog title="Vị trí bảng" width={360} onClose={() => setSub(null)} footer={<><button className="btn" onClick={() => setSub(null)}>Hủy</button><button className="btn primary" onClick={() => { setTv((v) => ({ ...v, dist: d, pos })); setSub(null); }}>OK</button></>}>
            <SubPos init={tv} onChange={(a, b) => { pos = a; d = b; }} />
          </Dialog>
        );
      })()}
      {sub === 'topt' && (() => {
        let o = { cm: tv.cm, spOn: tv.spOn, sp: tv.sp, autofit: tv.autofit };
        return (
          <Dialog title="Tùy chọn bảng" width={380} onClose={() => setSub(null)} footer={<><button className="btn" onClick={() => setSub(null)}>Hủy</button><button className="btn primary" onClick={() => { setTv((v) => ({ ...v, ...o })); setSub(null); }}>OK</button></>}>
            <SubTblOpt init={o} onChange={(x) => (o = x)} />
          </Dialog>
        );
      })()}
      {sub === 'copt' && (() => {
        let o = { same: cellV.same, m: cellV.m, wrap: cellV.wrap };
        return (
          <Dialog title="Tùy chọn ô" width={380} onClose={() => setSub(null)} footer={<><button className="btn" onClick={() => setSub(null)}>Hủy</button><button className="btn primary" onClick={() => { setCell(o); setSub(null); }}>OK</button></>}>
            <SubCellOpt init={o} tableM={tv.cm} onChange={(x) => (o = x)} />
          </Dialog>
        );
      })()}
    </>
  );
}

function SubPos(p: { init: TblV; onChange: (pos: Align, d: Marg) => void }) {
  const [pos, setPos] = useState<Align>(p.init.pos);
  const [d, setD] = useState<Marg>(p.init.dist);
  const up = (a: Align, b: Marg) => { setPos(a); setD(b); p.onChange(a, b); };
  return (<>
    <label className="field">Vị trí ngang (so với lề)<select value={pos} onChange={(e) => up(e.target.value as Align, d)}><option value="left">Trái</option><option value="center">Giữa</option><option value="right">Phải</option></select></label>
    <fieldset><legend>Khoảng cách tới chữ xung quanh</legend><MargFields m={d} set={(m) => up(pos, m)} /></fieldset>
  </>);
}
function SubTblOpt(p: { init: { cm: Marg; spOn: boolean; sp: number; autofit: boolean }; onChange: (o: { cm: Marg; spOn: boolean; sp: number; autofit: boolean }) => void }) {
  const [o, setO] = useState(p.init);
  const up = (x: Partial<typeof o>) => { const n = { ...o, ...x }; setO(n); p.onChange(n); };
  return (<>
    <fieldset><legend>Lề ô mặc định</legend><MargFields m={o.cm} set={(m) => up({ cm: m })} /></fieldset>
    <fieldset><legend>Khoảng cách ô mặc định</legend>
      <div className="tp-line"><label className="chk"><input type="checkbox" checked={o.spOn} onChange={(e) => up({ spOn: e.target.checked })} />Cho phép khoảng cách giữa các ô</label>
        <input type="number" className="tp-in" step={0.01} min={0} disabled={!o.spOn} value={r2(o.sp)} onChange={(e) => up({ sp: num(e.target.value) })} aria-label="Khoảng cách giữa các ô" /> cm</div>
    </fieldset>
    <fieldset><legend>Tùy chọn</legend><label className="chk"><input type="checkbox" checked={o.autofit} onChange={(e) => up({ autofit: e.target.checked })} />Tự đổi kích thước cho vừa nội dung</label></fieldset>
  </>);
}
function SubCellOpt(p: { init: { same: boolean; m: Marg; wrap: boolean }; tableM: Marg; onChange: (o: { same: boolean; m: Marg; wrap: boolean }) => void }) {
  const [o, setO] = useState(p.init);
  const up = (x: Partial<typeof o>) => { const n = { ...o, ...x }; setO(n); p.onChange(n); };
  return (<>
    <fieldset><legend>Lề ô</legend>
      <label className="chk"><input type="checkbox" checked={o.same} onChange={(e) => up({ same: e.target.checked, m: e.target.checked ? p.tableM : o.m })} />Giống cả bảng</label>
      <MargFields m={o.same ? p.tableM : o.m} disabled={o.same} set={(m) => up({ m })} />
    </fieldset>
    <fieldset><legend>Tùy chọn</legend><label className="chk"><input type="checkbox" checked={o.wrap} onChange={(e) => up({ wrap: e.target.checked })} />Ngắt dòng chữ trong ô</label></fieldset>
  </>);
}

/* ---------- Viền và tô bóng (bảng/ô) ---------- */
export function TableBorderDialog(p: { hasCellSel: boolean; init?: Partial<BorderSpec>; onClose: () => void; onApply: (b: BorderSpec) => void }) {
  const [b, setB] = useState<BorderSpec>({ setting: 'all', style: 'solid', color: '#000000', width: 0.5, scope: p.hasCellSel ? 'cell' : 'table', fill: null, ...p.init });
  const set = (o: Partial<BorderSpec>) => setB((x) => ({ ...x, ...o }));
  const SET: [BorderSetting, string][] = [['none', 'Không viền'], ['box', 'Khung ngoài'], ['all', 'Tất cả'], ['grid', 'Lưới (khung đậm)']];
  return (
    <Dialog title="Viền và tô bóng" width={420} onClose={p.onClose} footer={<><button className="btn" onClick={p.onClose}>Hủy</button><button className="btn primary" onClick={() => p.onApply(b)}>OK</button></>}>
      <div className="tp-bd">
        <div className="tp-bd-set" role="radiogroup" aria-label="Thiết đặt">
          {SET.map(([k, l]) => (
            <button key={k} type="button" role="radio" aria-checked={b.setting === k} className={b.setting === k ? 'on' : ''} onClick={() => set({ setting: k })}>
              <svg width="30" height="30" viewBox="0 0 30 30" aria-hidden="true"><rect x="4" y="4" width="22" height="22" fill="#fff" stroke={k === 'none' ? '#cbd5e1' : '#1e293b'} strokeWidth={k === 'grid' ? 2.2 : 1} strokeDasharray={k === 'none' ? '2 2' : undefined} />{(k === 'all' || k === 'grid') && <path d="M15 4V26M4 15H26" stroke="#1e293b" />}{(k === 'none' || k === 'box') && <path d="M15 4V26M4 15H26" stroke="#cbd5e1" strokeDasharray="2 2" />}</svg>
              <span>{l}</span>
            </button>
          ))}
        </div>
        <div className="form-grid">
          <label className="field">Kiểu nét<select value={b.style} onChange={(e) => set({ style: e.target.value as BorderSpec['style'] })}><option value="solid">Nét liền</option><option value="dashed">Nét gạch</option><option value="dotted">Nét chấm</option><option value="double">Nét đôi</option></select></label>
          <label className="field">Độ dày<select value={b.width} onChange={(e) => set({ width: +e.target.value })}>{[0.25, 0.5, 0.75, 1, 1.5, 2.25, 3, 4.5, 6].map((w) => <option key={w} value={w}>{fmt(w)} pt</option>)}</select></label>
          <label className="field">Màu nét<input type="color" value={b.color} onChange={(e) => set({ color: e.target.value })} /></label>
          <label className="field">Áp dụng cho<select value={b.scope} onChange={(e) => set({ scope: e.target.value as 'table' | 'cell' })}><option value="table">Bảng</option><option value="cell">Ô đang chọn</option></select></label>
          <label className="field">Tô nền
            <span className="tp-line"><label className="chk"><input type="checkbox" checked={b.fill !== null} onChange={(e) => set({ fill: e.target.checked ? '#ffff00' : null })} />Có tô</label>
              <input type="color" disabled={b.fill === null} value={b.fill ?? '#ffffff'} onChange={(e) => set({ fill: e.target.value })} aria-label="Màu tô nền" /></span>
          </label>
        </div>
      </div>
    </Dialog>
  );
}

/** áp viền/tô cho bảng hoặc các ô theo hộp Viền và tô bóng */
export function applyTableBorders(t: HTMLTableElement, cellsSel: HTMLTableCellElement[], b: BorderSpec) {
  const rows = rowsOf(t);
  const all = rows.flatMap((r) => Array.from(r.cells));
  const target = b.scope === 'table' || !cellsSel.length ? all : cellsSel;
  // khung của vùng: theo lưới logic (có colSpan/rowSpan)
  const box = new Map<HTMLTableCellElement, { r0: number; r1: number; c0: number; c1: number }>();
  rows.forEach((r, ri) => Array.from(r.cells).forEach((c) => { const c0 = colIndex(c); box.set(c, { r0: ri, r1: ri + (c.rowSpan || 1) - 1, c0, c1: c0 + (c.colSpan || 1) - 1 }); }));
  const bs = target.map((c) => box.get(c)!).filter(Boolean);
  const R0 = Math.min(...bs.map((x) => x.r0)), R1 = Math.max(...bs.map((x) => x.r1)), C0 = Math.min(...bs.map((x) => x.c0)), C1 = Math.max(...bs.map((x) => x.c1));
  const w = b.style === 'double' ? Math.max(b.width, 1.5) : b.width;
  const line = `${w}pt ${b.style} ${b.color}`;
  const outer = b.setting === 'grid' ? `${Math.max(w, 1.5)}pt ${b.style} ${b.color}` : line;
  const neighbour = (c: HTMLTableCellElement, sd: 'top' | 'bottom' | 'left' | 'right') => {
    const x = box.get(c)!;
    const out: HTMLTableCellElement[] = [];
    if (sd === 'top' || sd === 'bottom') { const ri = sd === 'top' ? x.r0 - 1 : x.r1 + 1; const r = rows[ri]; if (r) for (let k = x.c0; k <= x.c1; k++) { const n = cellAt(r, k); if (n && !out.includes(n)) out.push(n); } }
    return out;
  };
  for (const c of target) {
    const x = box.get(c); if (!x) continue;
    const o = { top: x.r0 === R0, bottom: x.r1 === R1, left: x.c0 === C0, right: x.c1 === C1 };
    for (const sd of ['top', 'bottom', 'left', 'right'] as const) {
      const v = b.setting === 'none' ? 'none' : o[sd] ? outer : b.setting === 'box' ? 'none' : line;
      c.style.setProperty('border-' + sd, v);
      // bảng gộp viền: bỏ viền thì bỏ luôn cạnh đối diện của ô kề ngoài vùng (không thì nét của ô kề vẫn hiện)
      if (v === 'none' && !o[sd]) neighbour(c, sd).forEach((n) => { if (!target.includes(n)) n.style.setProperty('border-' + ({ top: 'bottom', bottom: 'top' } as const)[sd as 'top' | 'bottom'], 'none'); });
    }
    if (b.fill) c.style.backgroundColor = b.fill; else if (b.fill === null && c.style.backgroundColor && b.scope === 'table') { /* giữ nền sẵn có khi không chọn tô */ }
  }
  if (b.scope === 'table') t.removeAttribute('data-nb');
}
