/* Giao diện PivotTable và Slicer như Excel cho Windows: hộp Tạo PivotTable (cũng dùng cho Di chuyển, Đổi nguồn dữ liệu),
   ngăn Trường PivotTable (danh sách trường + bốn vùng kéo thả), Thiết đặt trường giá trị, Lọc và sắp xếp mục,
   Tùy chọn PivotTable, Chèn Slicer, khung Slicer trên trang tính. */
import { raw, rawA } from '../../i18n/raw';
import { useEffect, useMemo, useState } from 'react';
import { ArrowDownAZ, ArrowUpAZ, ChevronDown, Filter, FilterX, ListChecks, Sigma, X } from 'lucide-react';
import { Dialog } from '../../shell/ui';
import { PickBar, RefInput, refFromSel, type Pick } from './cf-dialogs';
import { PV_UNITS, autoGroup, autoRange, dmy, groupKind, groupOf, parseDmy, type PvGroup, type PvUnit } from './pivot-group';
import { BLANK, PV_FNS, PV_SHOWS, defaultFn, fieldItems, inUse, itemId, valName, type Pivot, type PvFn, type PvShow, type PvVal } from './pivot';

export type PvArea = 'filters' | 'cols' | 'rows' | 'vals';
export const AREA_LABEL: Record<PvArea, string> = { filters: 'Bộ lọc', cols: 'Cột', rows: 'Hàng', vals: 'Giá trị' };

/** Tạo PivotTable / Di chuyển PivotTable / Đổi nguồn dữ liệu */
export function PivotPlaceDialog(p: {
  mode: 'create' | 'move' | 'source'; src: string; loc: string; sel: string; err?: string; chart?: boolean;
  onClose: () => void; onOk: (src: string, where: 'new' | 'here', loc: string) => void;
}) {
  const [src, setSrc] = useState(p.src);
  const [where, setWhere] = useState<'new' | 'here'>(p.mode === 'move' ? 'here' : 'new');
  const [loc, setLoc] = useState(p.loc);
  const [pick, setPick] = useState<Pick>(null);
  useEffect(() => { if (pick && p.sel !== pick.start) (pick.field === 'src' ? setSrc : setLoc)(refFromSel(p.sel).slice(1)); }, [p.sel]); // eslint-disable-line react-hooks/exhaustive-deps
  if (pick) return <PickBar label={pick.field === 'src' ? 'Bảng/Dải ô' : 'Vị trí'} value={pick.field === 'src' ? src : loc} onChange={pick.field === 'src' ? setSrc : setLoc} onDone={() => setPick(null)} />;
  const title = p.mode === 'create' ? (p.chart ? 'Tạo PivotChart' : 'Tạo PivotTable') : p.mode === 'move' ? 'Di chuyển PivotTable' : 'Đổi nguồn dữ liệu PivotTable';
  const ok = () => p.onOk(src.replace(/^=/, ''), where, loc.replace(/^=/, ''));
  return (
    <Dialog title={title} width={420} onClose={p.onClose} footer={<><button className="btn primary" onClick={ok}>OK</button><button className="btn" onClick={p.onClose}>Hủy</button></>}>
      <div className="tbl-dlg" onKeyDown={(e) => { if (e.key === 'Enter' && (e.target as HTMLElement).tagName === 'INPUT' && (e.target as HTMLInputElement).type !== 'radio') { e.preventDefault(); ok(); } }}>
        {p.mode !== 'move' && (
          <fieldset className="radio-col">
            <legend>Chọn bảng hoặc dải ô cần phân tích</legend>
            <label className="row gap">Bảng/Dải ô:<span style={{ marginLeft: 'auto' }}><RefInput label="Bảng/Dải ô" value={src} onChange={setSrc} autoFocus width={220} onPick={() => setPick({ field: 'src', start: p.sel })} /></span></label>
          </fieldset>
        )}
        {p.mode !== 'source' && (
          <fieldset className="radio-col">
            <legend>Chọn nơi đặt báo cáo PivotTable</legend>
            <label className="chk"><input type="radio" name="pv-where" checked={where === 'new'} onChange={() => setWhere('new')} />Trang tính mới</label>
            <label className="chk"><input type="radio" name="pv-where" checked={where === 'here'} onChange={() => setWhere('here')} />Trang tính hiện có</label>
            <label className="row gap" style={{ paddingLeft: 22 }}>Vị trí:<span style={{ marginLeft: 'auto' }}><RefInput label="Vị trí" value={loc} onChange={(v) => { setLoc(v); setWhere('here'); }} width={180} onPick={() => { setWhere('here'); setPick({ field: 'loc', start: p.sel }); }} /></span></label>
          </fieldset>
        )}
        {p.err && <div className="err-text" role="alert">{p.err}</div>}
      </div>
    </Dialog>
  );
}

/** Thiết đặt trường giá trị: Tóm tắt giá trị theo / Hiện giá trị dưới dạng / Định dạng số */
export const NUM_FMTS: [string, string][] = [['', 'Chung'], ['int', 'Số (0)'], ['c:#,##0', 'Số có phân cách (#.##0)'], ['number2', 'Số 2 chữ số thập phân'], ['currency', 'Tiền tệ (₫)'], ['percent2', 'Phần trăm (0,00%)'], ['date', 'Ngày (dd/mm/yyyy)']];
export function ValueFieldDialog(p: { v: PvVal; onClose: () => void; onOk: (v: PvVal) => void }) {
  const [name, setName] = useState(valName(p.v));
  const [fn, setFn] = useState<PvFn>(p.v.fn);
  const [show, setShow] = useState<PvShow>(p.v.show ?? 'normal');
  const [fmt, setFmt] = useState(p.v.fmt ?? '');
  const [tab, setTab] = useState<'fn' | 'show'>('fn');
  const auto = (f: PvFn) => `${PV_FNS.find((x) => x[0] === f)![1]} của ${p.v.f}`;
  const pickFn = (f: PvFn) => { if (name === valName({ ...p.v, name: undefined, fn })) setName(auto(f)); setFn(f); };
  const ok = () => p.onOk({ f: p.v.f, fn, ...(name.trim() && name.trim() !== auto(fn) ? { name: name.trim() } : {}), ...(show !== 'normal' ? { show } : {}), ...(fmt ? { fmt } : {}) });
  return (
    <Dialog title="Thiết đặt trường giá trị" width={420} onClose={p.onClose} footer={<><button className="btn primary" onClick={ok}>OK</button><button className="btn" onClick={p.onClose}>Hủy</button></>}>
      <div className="tbl-dlg">
        <div>Tên nguồn: <b>{raw(p.v.f)}</b></div>
        <label className="row gap">Tên tùy chỉnh:<input aria-label="Tên tùy chỉnh" value={name} onChange={(e) => setName(e.target.value)} style={{ marginLeft: 'auto', width: 240 }} /></label>
        <div role="tablist" style={{ display: 'flex', gap: 4 }}>
          <button role="tab" aria-selected={tab === 'fn'} className={'btn' + (tab === 'fn' ? ' primary' : '')} onClick={() => setTab('fn')}>Tóm tắt giá trị theo</button>
          <button role="tab" aria-selected={tab === 'show'} className={'btn' + (tab === 'show' ? ' primary' : '')} onClick={() => setTab('show')}>Hiện giá trị dưới dạng</button>
        </div>
        {tab === 'fn' ? (
          <label className="field">Chọn kiểu phép tính để tóm tắt dữ liệu của trường đã chọn:
            <select aria-label="Tóm tắt giá trị theo" size={8} value={fn} onChange={(e) => pickFn(e.target.value as PvFn)}>{PV_FNS.map(([k, l]) => <option key={k} value={k}>{l}</option>)}</select>
          </label>
        ) : (
          <label className="field">Hiện giá trị dưới dạng:
            <select aria-label="Hiện giá trị dưới dạng" value={show} onChange={(e) => setShow(e.target.value as PvShow)}>{PV_SHOWS.map(([k, l]) => <option key={k} value={k}>{l}</option>)}</select>
          </label>
        )}
        <label className="row gap">Định dạng số:<select aria-label="Định dạng số" value={fmt} onChange={(e) => setFmt(e.target.value)} style={{ marginLeft: 'auto' }}>{NUM_FMTS.map(([k, l]) => <option key={k} value={k}>{l}</option>)}</select></label>
      </div>
    </Dialog>
  );
}

/** Lọc và sắp xếp mục của một trường (nút ▾ của trường, Bộ lọc báo cáo, Nhãn hàng/cột) */
export function ItemFilterDialog(p: { pv: Pivot; f: string; label: (v: string | number) => string; sort?: 'asc' | 'desc'; canSort: boolean; onClose: () => void; onOk: (hide: string[], sort?: 'asc' | 'desc') => void }) {
  const items = useMemo(() => fieldItems(p.pv.cache, p.f), [p.pv.cache, p.f]);
  const [hide, setHide] = useState(() => new Set(p.pv.hide?.[p.f] ?? []));
  const [sort, setSort] = useState(p.sort);
  const [q, setQ] = useState('');
  const shown = items.filter((v) => !q || (v === '' ? BLANK : p.label(v)).toLocaleLowerCase('vi').includes(q.toLocaleLowerCase('vi')));
  const allOn = items.every((v) => !hide.has(itemId(v)));
  const ok = () => { if (hide.size >= items.length) return; p.onOk([...hide], sort); };
  return (
    <Dialog title={`Lọc và sắp xếp – ${p.f}`} width={340} onClose={p.onClose}
      footer={<><button className="btn primary" disabled={hide.size >= items.length} onClick={ok}>OK</button><button className="btn" onClick={p.onClose}>Hủy</button></>}>
      <div className="tbl-dlg">
        {p.canSort && (
          <div style={{ display: 'flex', gap: 6 }}>
            <button className={'btn' + (sort !== 'desc' ? ' primary' : '')} onClick={() => setSort('asc')}><ArrowDownAZ size={14} /> Sắp xếp A → Z</button>
            <button className={'btn' + (sort === 'desc' ? ' primary' : '')} onClick={() => setSort('desc')}><ArrowUpAZ size={14} /> Sắp xếp Z → A</button>
          </div>
        )}
        <input aria-label="Tìm mục" placeholder="Tìm kiếm" value={q} onChange={(e) => setQ(e.target.value)} />
        <div role="listbox" aria-label="Các mục" style={{ border: '1px solid var(--line)', borderRadius: 4, maxHeight: 220, overflow: 'auto', padding: '4px 6px' }}>
          <label className="chk"><input type="checkbox" checked={allOn} onChange={() => setHide(allOn ? new Set(items.map(itemId)) : new Set())} />(Chọn tất cả)</label>
          {shown.map((v) => (
            <label key={itemId(v)} className="chk"><input type="checkbox" checked={!hide.has(itemId(v))} onChange={() => setHide((s) => { const n = new Set(s); if (n.has(itemId(v))) n.delete(itemId(v)); else n.add(itemId(v)); return n; })} />{v === '' ? BLANK : p.label(v)}</label>
          ))}
        </div>
        {hide.size >= items.length && <div className="err-text" role="alert">Phải chọn ít nhất một mục.</div>}
      </div>
    </Dialog>
  );
}

/** Nhóm trường: trường ngày theo Giây…Năm (chọn nhiều mức), trường số theo khoảng đều */
export function GroupDialog(p: { pv: Pivot; f: string; onClose: () => void; onOk: (g: Omit<PvGroup, 'names'>) => void }) {
  const c = p.pv.cache, cur = groupOf(c, p.f)?.g, f = cur?.f ?? p.f, date = groupKind(c, f) === 'date';
  const auto = useMemo(() => autoRange(c, f), [c, f]);
  const show = (n: number) => (date ? dmy(n) : String(+n.toPrecision(12)).replace('.', ','));
  const read = (s: string) => { if (date) return parseDmy(s); const n = Number(s.trim().replace(/\s/g, '').replace(',', '.')); return s.trim() && isFinite(n) ? n : null; };
  const [a0, setA0] = useState(cur ? !!cur.autoStart : true), [a1, setA1] = useState(cur ? !!cur.autoEnd : true);
  const [start, setStart] = useState(show(cur?.start ?? auto.start)), [end, setEnd] = useState(show(cur?.end ?? auto.end));
  const [units, setUnits] = useState<PvUnit[]>(cur?.units ?? ['months']);
  const [days, setDays] = useState(cur?.days ?? 1);
  const span = auto.end - auto.start, [by, setBy] = useState(String(cur?.by ?? (span > 0 ? 10 ** Math.max(0, Math.floor(Math.log10(span))) : 1)).replace('.', ','));
  const [err, setErr] = useState('');
  const onlyDays = units.length === 1 && units[0] === 'days';
  const ok = () => {
    const s = a0 ? auto.start : read(start), e = a1 ? auto.end : read(end);
    if (s === null || e === null) return setErr(date ? 'Hãy nhập ngày theo dạng ngày/tháng/năm, ví dụ 01/01/2026.' : 'Hãy nhập số hợp lệ.');
    if (s > e) return setErr('Mốc bắt đầu phải trước mốc kết thúc.');
    const m = { f, start: s, end: e, ...(a0 ? { autoStart: true } : {}), ...(a1 ? { autoEnd: true } : {}) };
    if (date) { if (!units.length) return setErr('Hãy chọn ít nhất một mức nhóm.'); return p.onOk({ ...m, units, ...(onlyDays && days > 1 ? { days } : {}) }); }
    const n = read(by); if (n === null || n <= 0) return setErr('Khoảng cách phải lớn hơn 0.');
    if ((e - s) / n > 30000) return setErr('Khoảng cách quá nhỏ, báo cáo sẽ có quá nhiều nhóm.');
    p.onOk({ ...m, by: n });
  };
  const edge = (label: string, on: boolean, setOn: (v: boolean) => void, v: string, setV: (v: string) => void, dv: number) => (
    <div className="row gap">
      <label className="chk"><input type="checkbox" checked={on} onChange={(e) => { setOn(e.target.checked); if (e.target.checked) setV(show(dv)); setErr(''); }} />{label}:</label>
      <input aria-label={label} value={v} onChange={(e) => { setV(e.target.value); setOn(false); setErr(''); }} style={{ marginLeft: 'auto', width: 130 }} />
    </div>
  );
  return (
    <Dialog title="Nhóm trường" width={330} onClose={p.onClose} footer={<><button className="btn primary" onClick={ok}>OK</button><button className="btn" onClick={p.onClose}>Hủy</button></>}>
      <div className="tbl-dlg" onKeyDown={(e) => { if (e.key === 'Enter' && (e.target as HTMLElement).tagName === 'INPUT') { e.preventDefault(); ok(); } }}>
        <div>Trường: <b>{raw(f)}</b></div>
        <fieldset className="radio-col"><legend>Tự động</legend>
          {edge('Bắt đầu từ', a0, setA0, start, setStart, auto.start)}
          {edge('Kết thúc ở', a1, setA1, end, setEnd, auto.end)}
        </fieldset>
        {date ? (<>
          <div>Nhóm theo (chọn được nhiều mức):</div>
          <div role="listbox" aria-label="Nhóm theo" aria-multiselectable="true" style={{ border: '1px solid var(--line)', borderRadius: 4, padding: '4px 6px' }}>
            {PV_UNITS.map(([u, l]) => <label key={u} className="chk"><input type="checkbox" checked={units.includes(u)} onChange={() => { setErr(''); setUnits((x) => (x.includes(u) ? x.filter((y) => y !== u) : [...x, u])); }} />{l}</label>)}
          </div>
          <label className="row gap">Số ngày mỗi nhóm:<input type="number" min={1} max={3660} aria-label="Số ngày mỗi nhóm" disabled={!onlyDays} value={days} onChange={(e) => setDays(Math.max(1, Math.round(+e.target.value) || 1))} style={{ marginLeft: 'auto', width: 70 }} /></label>
        </>) : <label className="row gap">Khoảng cách:<input aria-label="Khoảng cách" value={by} onChange={(e) => { setBy(e.target.value); setErr(''); }} style={{ marginLeft: 'auto', width: 130 }} /></label>}
        {err && <div className="err-text" role="alert">{err}</div>}
      </div>
    </Dialog>
  );
}

/** Tùy chọn PivotTable: tên, tổng cuối, tiêu đề trường */
export function PivotOptionsDialog(p: { pv: Pivot; taken: string[]; onClose: () => void; onOk: (x: { name: string; grandRow: boolean; grandCol: boolean; headers: boolean }) => void }) {
  const [name, setName] = useState(p.pv.name);
  const [gr, setGr] = useState(p.pv.grandRow !== false);
  const [gc, setGc] = useState(p.pv.grandCol !== false);
  const [hd, setHd] = useState(p.pv.headers !== false);
  const [err, setErr] = useState('');
  const ok = () => { const n = name.trim(); if (!n) return setErr('Hãy nhập tên PivotTable.'); if (p.taken.includes(n.toLowerCase())) return setErr('Tên PivotTable đã có. Hãy chọn tên khác.'); p.onOk({ name: n, grandRow: gr, grandCol: gc, headers: hd }); };
  return (
    <Dialog title="Tùy chọn PivotTable" width={380} onClose={p.onClose} footer={<><button className="btn primary" onClick={ok}>OK</button><button className="btn" onClick={p.onClose}>Hủy</button></>}>
      <div className="tbl-dlg">
        <label className="row gap">Tên PivotTable:<input aria-label="Tên PivotTable" value={name} onChange={(e) => { setName(e.target.value); setErr(''); }} style={{ marginLeft: 'auto', width: 200 }} /></label>
        <fieldset className="radio-col">
          <legend>Tổng và bộ lọc</legend>
          <label className="chk"><input type="checkbox" checked={gc} onChange={(e) => setGc(e.target.checked)} />Hiện tổng cuối cho hàng (cột Tổng Cuối bên phải)</label>
          <label className="chk"><input type="checkbox" checked={gr} onChange={(e) => setGr(e.target.checked)} />Hiện tổng cuối cho cột (hàng Tổng Cuối ở cuối)</label>
        </fieldset>
        <fieldset className="radio-col">
          <legend>Hiển thị</legend>
          <label className="chk"><input type="checkbox" checked={hd} onChange={(e) => setHd(e.target.checked)} />Hiện chú thích trường và nút lọc (Nhãn Hàng, Nhãn Cột)</label>
        </fieldset>
        {err && <div className="err-text" role="alert">{err}</div>}
      </div>
    </Dialog>
  );
}

/** Chèn Slicer: chọn trường cần tạo slicer */
export function InsertSlicerDialog(p: { fields: string[]; onClose: () => void; onOk: (fs: string[]) => void }) {
  const [on, setOn] = useState<string[]>([]);
  return (
    <Dialog title="Chèn Slicer" width={300} onClose={p.onClose} footer={<><button className="btn primary" disabled={!on.length} onClick={() => p.onOk(on)}>OK</button><button className="btn" onClick={p.onClose}>Hủy</button></>}>
      <div role="listbox" aria-label="Trường tạo slicer" style={{ border: '1px solid var(--line)', borderRadius: 4, maxHeight: 280, overflow: 'auto', padding: '4px 6px' }}>
        {p.fields.map((f) => <label key={f} className="chk"><input type="checkbox" checked={on.includes(f)} onChange={() => setOn((a) => (a.includes(f) ? a.filter((x) => x !== f) : [...a, f]))} />{raw(f)}</label>)}
      </div>
    </Dialog>
  );
}

/** Ngăn Trường PivotTable: danh sách trường (hộp kiểm, tìm kiếm) và bốn vùng Bộ lọc / Cột / Hàng / Giá trị (kéo thả) */
export function PivotFieldPane(p: {
  pv: Pivot;
  onEdit: (fn: (x: Pivot) => void) => void;
  onClose: () => void;
  onValueSettings: (i: number) => void;
  onItems: (f: string, area: PvArea | null) => void;
  onGroup: (f: string) => void; onUngroup: (f: string) => void;
  menu: (x: number, y: number, items: { label?: string; onClick?: () => void; sep?: boolean; disabled?: boolean; checked?: boolean }[]) => void;
}) {
  const { pv } = p;
  const [q, setQ] = useState('');
  const [over, setOver] = useState<PvArea | null>(null);
  const fields = pv.cache.fields.filter((f) => !q || f.toLocaleLowerCase('vi').includes(q.toLocaleLowerCase('vi')));
  type Drag = { f: string; from: PvArea | null; i: number };
  const read = (e: React.DragEvent): Drag | null => { try { return JSON.parse(e.dataTransfer.getData('text/x-pv') || 'null'); } catch { return null; } };
  const start = (e: React.DragEvent, d: Drag) => { e.dataTransfer.setData('text/x-pv', JSON.stringify(d)); e.dataTransfer.effectAllowed = 'move'; };
  const moveTo = (d: Drag, to: PvArea, at?: number) => p.onEdit((x) => {
    if (d.from === 'vals' && to === 'vals') { const [v] = x.vals.splice(d.i, 1); x.vals.splice(Math.min(at ?? x.vals.length, x.vals.length), 0, v); return; }
    if (d.from === 'vals') x.vals.splice(d.i, 1);
    if (to === 'vals') {
      if (d.from && d.from !== 'vals') x[d.from] = x[d.from].filter((y) => y.f !== d.f);
      x.vals.splice(at ?? x.vals.length, 0, { f: d.f, fn: defaultFn(x.cache, d.f) });
      return;
    }
    let item = { f: d.f } as { f: string; sort?: 'asc' | 'desc' };
    (['rows', 'cols', 'filters'] as const).forEach((a) => { const k = x[a].findIndex((y) => y.f === d.f); if (k >= 0) { if (a === d.from) item = x[a][k]; x[a].splice(k, 1); if (a === to && at !== undefined && k < at) at--; } });
    x[to].splice(Math.min(at ?? x[to].length, x[to].length), 0, item);
    if (to !== 'filters' && d.from !== 'rows' && d.from !== 'cols') autoGroup(x, d.f); // trường ngày mới đưa vào Hàng/Cột: tự nhóm
  });
  const remove = (area: PvArea, i: number) => p.onEdit((x) => { if (area === 'vals') x.vals.splice(i, 1); else x[area].splice(i, 1); });
  const chipMenu = (e: React.MouseEvent, area: PvArea, i: number, f: string) => {
    const n = area === 'vals' ? pv.vals.length : pv[area].length;
    const mv = (to: number) => () => moveTo({ f, from: area, i }, area, to > i ? to + 1 : to);
    const r = (e.currentTarget as HTMLElement).getBoundingClientRect();
    p.menu(r.left, r.bottom, [
      { label: 'Lên', disabled: i === 0, onClick: mv(i - 1) }, { label: 'Xuống', disabled: i >= n - 1, onClick: mv(i + 1) },
      { label: 'Lên đầu', disabled: i === 0, onClick: mv(0) }, { label: 'Xuống cuối', disabled: i >= n - 1, onClick: mv(n - 1) },
      { sep: true },
      ...(['filters', 'rows', 'cols', 'vals'] as PvArea[]).filter((a) => a !== area).map((a) => ({ label: `Chuyển tới ${AREA_LABEL[a]}`, onClick: () => moveTo({ f, from: area, i }, a) })),
      { sep: true },
      { label: 'Bỏ trường', onClick: () => remove(area, i) },
      { sep: true },
      area === 'vals' ? { label: 'Thiết đặt trường giá trị…', onClick: () => p.onValueSettings(i) } : { label: 'Lọc và sắp xếp mục…', onClick: () => p.onItems(f, area) },
    ]);
  };
  const box = (area: PvArea, Icon: typeof Filter) => {
    const list = area === 'vals' ? pv.vals.map((v) => ({ f: v.f, text: valName(v) })) : pv[area].map((x) => ({ f: x.f, text: x.f }));
    return (
      <div className={'pv-area' + (over === area ? ' over' : '')} data-area={area} aria-label={`Vùng ${AREA_LABEL[area]}`}
        onDragOver={(e) => { e.preventDefault(); setOver(area); }} onDragLeave={() => setOver(null)}
        onDrop={(e) => { e.preventDefault(); setOver(null); const d = read(e); if (!d) return; const tgt = (e.target as HTMLElement).closest('[data-i]') as HTMLElement | null; moveTo(d, area, tgt ? +tgt.dataset.i! : undefined); }}>
        <div className="pv-area-h"><Icon size={13} strokeWidth={1.5} /> {AREA_LABEL[area]}</div>
        {list.map((x, i) => (
          <div key={area + i + x.f} className="pv-chip" data-i={i} draggable onDragStart={(e) => start(e, { f: x.f, from: area, i })} onClick={(e) => chipMenu(e, area, i, x.f)} title="Bấm để xem tùy chọn, kéo để chuyển vùng">
            <span>{raw(x.text)}</span><ChevronDown size={12} />
          </div>
        ))}
        {area === 'cols' && pv.vals.length > 1 && <div className="pv-chip sigma" title="Các trường giá trị xếp thành cột"><Sigma size={12} /> Giá trị</div>}
      </div>
    );
  };
  return (
    <aside className="pane right pv-pane" aria-label="Trường PivotTable">
      <div className="pane-h fx-h">Trường PivotTable <button className="icon-btn" aria-label="Đóng danh sách trường" onClick={p.onClose}><X size={14} /></button></div>
      <div className="muted" style={{ padding: '0 10px' }}>Chọn trường để thêm vào báo cáo:</div>
      <div style={{ padding: '4px 10px' }}><input aria-label="Tìm trường" placeholder="Tìm kiếm" value={q} onChange={(e) => setQ(e.target.value)} style={{ width: '100%' }} /></div>
      <div className="pv-fields" onDragOver={(e) => e.preventDefault()} onDrop={(e) => { const d = read(e); if (d?.from) remove(d.from, d.i); }}>
        {fields.map((f) => {
          const on = inUse(pv, f), flt = !!pv.hide?.[f]?.length;
          return (
            <div key={f} className="pv-field" draggable onDragStart={(e) => start(e, { f, from: null, i: -1 })}>
              <label className="chk"><input type="checkbox" aria-label={rawA(f)} checked={on} onChange={() => p.onEdit((x) => { if (inUse(x, f)) { x.rows = x.rows.filter((y) => y.f !== f); x.cols = x.cols.filter((y) => y.f !== f); x.filters = x.filters.filter((y) => y.f !== f); x.vals = x.vals.filter((y) => y.f !== f); } else if (defaultFn(x.cache, f) === 'sum') x.vals.push({ f, fn: 'sum' }); else { x.rows.push({ f }); autoGroup(x, f); } })} />{raw(f)}</label>
              {flt && <Filter size={12} className="muted" aria-label="Đang lọc" />}
              <button className="icon-btn pv-fbtn" aria-label={`Tùy chọn trường ${f}`} onClick={(e) => {
                const r = (e.currentTarget as HTMLElement).getBoundingClientRect();
                p.menu(r.left, r.bottom, [
                  ...(['filters', 'rows', 'cols', 'vals'] as PvArea[]).map((a) => ({ label: `Thêm vào ${AREA_LABEL[a]}`, onClick: () => moveTo({ f, from: (['rows', 'cols', 'filters'] as const).find((z) => pv[z].some((y) => y.f === f)) ?? null, i: -1 }, a) })),
                  { sep: true },
                  { label: 'Lọc và sắp xếp mục…', onClick: () => p.onItems(f, (['rows', 'cols', 'filters'] as const).find((z) => pv[z].some((y) => y.f === f)) ?? null) },
                  { label: 'Nhóm trường…', disabled: !groupKind(pv.cache, f), onClick: () => p.onGroup(f) },
                  { label: 'Bỏ nhóm', disabled: !groupOf(pv.cache, f), onClick: () => p.onUngroup(f) },
                  { label: `Xóa bộ lọc khỏi “${f}”`, disabled: !flt, onClick: () => p.onEdit((x) => { if (x.hide) delete x.hide[f]; }) },
                ]);
              }}><ChevronDown size={12} /></button>
            </div>
          );
        })}
      </div>
      <div className="muted" style={{ padding: '6px 10px 2px' }}>Kéo trường vào các vùng bên dưới:</div>
      <div className="pv-areas">
        {box('filters', Filter)}{box('cols', ListChecks)}{box('rows', ListChecks)}{box('vals', Sigma)}
      </div>
    </aside>
  );
}

/** Khung Slicer trên trang tính: tiêu đề, nút Chọn nhiều, Xóa bộ lọc; mỗi mục một nút (mục không có dữ liệu mờ đi) */
export function SlicerBox(p: {
  cap: string; items: { id: string; label: string; on: boolean; has: boolean }[]; cols: number; multi: boolean; filtered: boolean; selected: boolean;
  style: { left: number; top: number; width: number; height: number }; color: string;
  onPick: (id: string, add: boolean) => void; onMulti: () => void; onClear: () => void;
  onMoveStart: (e: React.MouseEvent) => void; onSizeStart: (e: React.MouseEvent) => void; onContext: (e: React.MouseEvent) => void;
}) {
  return (
    <div className={'slicer' + (p.selected ? ' on' : '')} style={{ ...p.style, ['--sl' as string]: p.color }} role="group" aria-label={`Slicer ${p.cap}`} onContextMenu={p.onContext}>
      <div className="sl-h" onMouseDown={p.onMoveStart}>
        <span>{raw(p.cap)}</span>
        <button className={'icon-btn' + (p.multi ? ' on' : '')} aria-label="Chọn nhiều" title="Chọn nhiều (Alt+S)" aria-pressed={p.multi} onMouseDown={(e) => e.stopPropagation()} onClick={p.onMulti}><ListChecks size={14} /></button>
        <button className="icon-btn" aria-label="Xóa bộ lọc" title="Xóa bộ lọc (Alt+C)" disabled={!p.filtered} onMouseDown={(e) => e.stopPropagation()} onClick={p.onClear}><FilterX size={14} /></button>
      </div>
      <div className="sl-items" style={{ gridTemplateColumns: `repeat(${Math.max(1, p.cols)}, 1fr)` }}>
        {p.items.map((it) => (
          <button key={it.id} className={'sl-item' + (it.on ? ' on' : '') + (it.has ? '' : ' nodata')} aria-pressed={it.on} onMouseDown={(e) => e.stopPropagation()}
            onClick={(e) => p.onPick(it.id, p.multi || e.ctrlKey || e.metaKey)}>{it.label}</button>
        ))}
      </div>
      {p.selected && <i className="handle" onMouseDown={p.onSizeStart} />}
    </div>
  );
}
