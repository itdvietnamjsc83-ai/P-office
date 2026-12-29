/* Hộp thoại Trộn thư – bố cục theo Word cho Windows (Microsoft 365):
   Chọn bảng, Danh sách địa chỉ mới, Người nhận thư trộn, Lọc và sắp xếp, Chèn trường trộn, Dòng chào, Khối địa chỉ,
   Tìm mục, Trộn vào tài liệu mới / máy in. */
import { raw } from '../../i18n/raw';
import { useMemo, useState } from 'react';
import { ArrowDown, ArrowUp, ChevronLeft, ChevronRight } from 'lucide-react';
import { Dialog } from '../../shell/ui';
import {
  MM_CMPS, NEW_LIST_COLS, duplicateRows, fieldNames, valueOf, viewRows,
  type MMCmp, type MMCond, type MMData, type MMSort, type MMState,
} from './mailmerge';

const tblBox: React.CSSProperties = { border: '1px solid var(--line)', borderRadius: 4, overflow: 'auto' };
const cellSt: React.CSSProperties = { padding: '3px 6px', textAlign: 'left', whiteSpace: 'nowrap', borderBottom: '1px solid var(--line)' };

/** Chọn bảng: trang tính nào của sổ XLSX làm nguồn dữ liệu */
export function SelectTableDialog(p: { file: string; tables: { name: string; grid: string[][] }[]; onClose: () => void; onOk: (i: number, header: boolean) => void }) {
  const [cur, setCur] = useState(0);
  const [header, setHeader] = useState(true);
  const ok = () => p.onOk(cur, header);
  return (
    <Dialog title="Chọn bảng" width={420} onClose={p.onClose}
      footer={<><button className="btn primary" onClick={ok}>OK</button><button className="btn" onClick={p.onClose}>Hủy</button></>}>
      <div className="muted" style={{ marginBottom: 6 }}>{raw(p.file)}</div>
      <div style={{ ...tblBox, maxHeight: 200 }}>
        <table className="mm-tbl" role="grid" aria-label="Các trang tính" style={{ width: '100%', borderCollapse: 'collapse', fontSize: 12 }}>
          <thead><tr><th style={cellSt}>Tên</th><th style={cellSt}>Số hàng</th><th style={cellSt}>Số cột</th></tr></thead>
          <tbody>
            {p.tables.map((t, i) => (
              <tr key={i} aria-selected={i === cur} style={{ background: i === cur ? 'var(--soft)' : undefined, cursor: 'default' }} onClick={() => setCur(i)} onDoubleClick={() => p.onOk(i, header)}>
                <td style={cellSt}>{raw(t.name)}$</td><td style={cellSt}>{t.grid.length}</td><td style={cellSt}>{Math.max(0, ...t.grid.map((r) => r.length))}</td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
      <label className="chk" style={{ marginTop: 8 }}><input type="checkbox" checked={header} onChange={(e) => setHeader(e.target.checked)} />Hàng đầu tiên chứa tiêu đề cột</label>
    </Dialog>
  );
}

/** Nhập danh sách mới / Sửa nguồn dữ liệu (danh sách tự nhập) */
export function NewListDialog(p: { init?: MMData | null; onClose: () => void; onOk: (d: MMData) => void; onSaveCsv: (d: { fields: string[]; rows: string[][] }) => void }) {
  const [cols, setCols] = useState<string[]>(() => (p.init ? p.init.fields.map((f) => f.replace(/_/g, ' ')) : [...NEW_LIST_COLS]));
  const [rows, setRows] = useState<string[][]>(() => (p.init?.rows.length ? p.init.rows.map((r) => [...r]) : [NEW_LIST_COLS.map(() => '')]));
  const [cur, setCur] = useState({ r: 0, c: 0 });
  const [err, setErr] = useState('');
  const setCell = (r: number, c: number, v: string) => setRows((a) => a.map((x, i) => (i === r ? x.map((y, j) => (j === c ? v : y)) : x)));
  const addRow = () => { setRows((a) => [...a, cols.map(() => '')]); setCur({ r: rows.length, c: 0 }); };
  const build = () => ({ fields: fieldNames(cols), rows: rows.filter((r) => r.some((x) => x.trim())).map((r) => r.map((x) => x.trim())) });
  const ok = () => {
    if (!cols.some((c) => c.trim())) return setErr('Danh sách phải có ít nhất một cột.');
    const d = build();
    if (!d.rows.length) return setErr('Hãy nhập ít nhất một người nhận.');
    p.onOk({ src: p.init?.src ?? 'Danh sách mới', fields: d.fields, rows: d.rows, typed: true });
  };
  return (
    <Dialog title={p.init ? 'Sửa nguồn dữ liệu' : 'Danh sách địa chỉ mới'} width={720} onClose={p.onClose}
      footer={<><button className="btn" style={{ marginRight: 'auto' }} onClick={() => p.onSaveCsv(build())}>Lưu thành tệp CSV…</button><button className="btn primary" onClick={ok}>OK</button><button className="btn" onClick={p.onClose}>Hủy</button></>}>
      <div className="field">Nhập thông tin người nhận vào bảng. Bấm Mục mới để thêm người nhận; sửa tên cột ngay trên hàng tiêu đề.</div>
      <div style={{ ...tblBox, maxHeight: 260 }}>
        <table className="mm-tbl mm-edit" role="grid" aria-label="Danh sách người nhận" style={{ borderCollapse: 'collapse', fontSize: 12 }}>
          <thead><tr>{cols.map((c, j) => (
            <th key={j} style={{ ...cellSt, padding: 2 }}><input aria-label={`Tên cột ${j + 1}`} value={c} style={{ width: 110, fontWeight: 600 }} onFocus={() => setCur((x) => ({ ...x, c: j }))}
              onChange={(e) => setCols((a) => a.map((y, k) => (k === j ? e.target.value : y)))} /></th>
          ))}</tr></thead>
          <tbody>
            {rows.map((r, i) => (
              <tr key={i} style={{ background: i === cur.r ? 'var(--soft)' : undefined }}>
                {cols.map((_, j) => (
                  <td key={j} style={{ ...cellSt, padding: 2 }}><input aria-label={`${cols[j] || 'Cột ' + (j + 1)} hàng ${i + 1}`} value={r[j] ?? ''} style={{ width: 110 }}
                    onFocus={() => setCur({ r: i, c: j })} onChange={(e) => setCell(i, j, e.target.value)}
                    onKeyDown={(e) => { if (e.key === 'Tab' && !e.shiftKey && i === rows.length - 1 && j === cols.length - 1) { e.preventDefault(); addRow(); } }} /></td>
                ))}
              </tr>
            ))}
          </tbody>
        </table>
      </div>
      <div style={{ display: 'flex', gap: 6, marginTop: 8, flexWrap: 'wrap' }}>
        <button className="btn" onClick={addRow}>Mục mới</button>
        <button className="btn" disabled={rows.length < 2} onClick={() => { setRows((a) => a.filter((_, i) => i !== cur.r)); setCur((x) => ({ ...x, r: Math.max(0, Math.min(x.r, rows.length - 2)) })); }}>Xóa mục</button>
        <span style={{ width: 12 }} />
        <button className="btn" onClick={() => { setCols((a) => [...a, `Cột ${a.length + 1}`]); setRows((a) => a.map((r) => [...r, ''])); }}>Thêm cột</button>
        <button className="btn" disabled={cols.length < 2} onClick={() => { const j = cur.c; setCols((a) => a.filter((_, k) => k !== j)); setRows((a) => a.map((r) => r.filter((_, k) => k !== j))); setCur((x) => ({ ...x, c: 0 })); }}>Xóa cột “{raw(cols[cur.c]) ?? ''}”</button>
        <span className="muted" style={{ marginLeft: 'auto', alignSelf: 'center' }}>{rows.length} mục</span>
      </div>
      {err && <div className="err-text" role="alert">{err}</div>}
    </Dialog>
  );
}

/** Lọc và sắp xếp (thẻ Lọc bản ghi / Sắp xếp bản ghi) */
export function FilterSortDialog(p: { fields: string[]; filter: MMCond[]; sort: MMSort[]; tab: 'filter' | 'sort'; onClose: () => void; onOk: (f: MMCond[], s: MMSort[]) => void }) {
  const [tab, setTab] = useState(p.tab);
  const blankC = (): MMCond => ({ join: 'and', field: '', cmp: 'eq', value: '' });
  const [conds, setConds] = useState<MMCond[]>(() => [0, 1, 2].map((i) => p.filter[i] ?? blankC()));
  const [sorts, setSorts] = useState<MMSort[]>(() => [0, 1, 2].map((i) => p.sort[i] ?? { field: '', desc: false }));
  const setC = (i: number, x: Partial<MMCond>) => setConds((a) => a.map((c, k) => (k === i ? { ...c, ...x } : c)));
  const setS = (i: number, x: Partial<MMSort>) => setSorts((a) => a.map((c, k) => (k === i ? { ...c, ...x } : c)));
  const noVal = (c: MMCmp) => c === 'empty' || c === 'notempty';
  const ok = () => p.onOk(conds.filter((c) => c.field), sorts.filter((s) => s.field));
  return (
    <Dialog title="Lọc và sắp xếp" width={560} onClose={p.onClose}
      footer={<><button className="btn" style={{ marginRight: 'auto' }} onClick={() => { setConds([blankC(), blankC(), blankC()]); setSorts([0, 1, 2].map(() => ({ field: '', desc: false }))); }}>Xóa tất cả</button><button className="btn primary" onClick={ok}>OK</button><button className="btn" onClick={p.onClose}>Hủy</button></>}>
      <div className="tabs-row" role="tablist" style={{ display: 'flex', gap: 4, marginBottom: 8 }}>
        <button role="tab" aria-selected={tab === 'filter'} className={'btn' + (tab === 'filter' ? ' primary' : '')} onClick={() => setTab('filter')}>Lọc bản ghi</button>
        <button role="tab" aria-selected={tab === 'sort'} className={'btn' + (tab === 'sort' ? ' primary' : '')} onClick={() => setTab('sort')}>Sắp xếp bản ghi</button>
      </div>
      {tab === 'filter' ? (
        <div style={{ display: 'grid', gridTemplateColumns: '70px 1fr 1fr 1fr', gap: 6, alignItems: 'center' }}>
          <span /><b>Trường</b><b>So sánh</b><b>So với</b>
          {conds.map((c, i) => (
            <FragmentRow key={i}>
              {i === 0 ? <span /> : (
                <select aria-label={`Nối điều kiện ${i + 1}`} value={c.join} disabled={!conds[i - 1].field} onChange={(e) => setC(i, { join: e.target.value as 'and' | 'or' })}>
                  <option value="and">Và</option><option value="or">Hoặc</option>
                </select>
              )}
              <select aria-label={`Trường lọc ${i + 1}`} value={c.field} disabled={i > 0 && !conds[i - 1].field} onChange={(e) => setC(i, { field: e.target.value })}>
                <option value="">(không)</option>{p.fields.map((f) => <option key={f} value={f}>{raw(f)}</option>)}
              </select>
              <select aria-label={`So sánh ${i + 1}`} value={c.cmp} disabled={!c.field} onChange={(e) => setC(i, { cmp: e.target.value as MMCmp })}>
                {MM_CMPS.map(([k, l]) => <option key={k} value={k}>{l}</option>)}
              </select>
              <input aria-label={`Giá trị so sánh ${i + 1}`} value={c.value} disabled={!c.field || noVal(c.cmp)} onChange={(e) => setC(i, { value: e.target.value })} />
            </FragmentRow>
          ))}
        </div>
      ) : (
        <div style={{ display: 'grid', gridTemplateColumns: '110px 1fr auto auto', gap: 6, alignItems: 'center' }}>
          {sorts.map((s, i) => (
            <FragmentRow key={i}>
              <span>{i === 0 ? 'Sắp xếp theo' : 'Rồi theo'}</span>
              <select aria-label={`Sắp xếp theo ${i + 1}`} value={s.field} disabled={i > 0 && !sorts[i - 1].field} onChange={(e) => setS(i, { field: e.target.value })}>
                <option value="">(không)</option>{p.fields.map((f) => <option key={f} value={f}>{raw(f)}</option>)}
              </select>
              <label className="chk"><input type="radio" name={`mm-sort-${i}`} checked={!s.desc} disabled={!s.field} onChange={() => setS(i, { desc: false })} />Tăng dần</label>
              <label className="chk"><input type="radio" name={`mm-sort-${i}`} checked={s.desc} disabled={!s.field} onChange={() => setS(i, { desc: true })} />Giảm dần</label>
            </FragmentRow>
          ))}
        </div>
      )}
    </Dialog>
  );
}
const FragmentRow = ({ children }: { children: React.ReactNode }) => <>{children}</>;

/** Người nhận thư trộn (Sửa danh sách người nhận) */
export function RecipientsDialog(p: { st: MMState; onClose: () => void; onOk: (x: Pick<MMState, 'off' | 'filter' | 'sort'>) => void; onEditSource: () => void; onRefresh?: () => void }) {
  const d = p.st.data!;
  const [off, setOff] = useState<Set<number>>(() => new Set(p.st.off));
  const [filter, setFilter] = useState(p.st.filter);
  const [sort, setSort] = useState(p.st.sort);
  const [fs, setFs] = useState<null | 'filter' | 'sort'>(null);
  const [dupOnly, setDupOnly] = useState(false);
  const [find, setFind] = useState<string | null>(null);
  const [hit, setHit] = useState(-1);
  const [msg, setMsg] = useState('');
  const dups = useMemo(() => new Set(duplicateRows(d)), [d]);
  const view = useMemo(() => { const v = viewRows({ data: d, filter, sort }); return dupOnly ? v.filter((i) => dups.has(i)) : v; }, [d, filter, sort, dupOnly, dups]);
  const allOn = view.every((i) => !off.has(i));
  const toggle = (i: number) => setOff((s) => { const n = new Set(s); if (n.has(i)) n.delete(i); else n.add(i); return n; });
  const headSort = (f: string) => setSort((s) => (s[0]?.field === f ? [{ field: f, desc: !s[0].desc }] : [{ field: f, desc: false }]));
  const findNext = () => {
    const q = (find ?? '').trim().toLocaleLowerCase('vi'); if (!q) return;
    const start = view.indexOf(hit);
    for (let k = 1; k <= view.length; k++) {
      const i = view[(start + k + view.length) % view.length];
      if (d.rows[i].some((x) => x.toLocaleLowerCase('vi').includes(q))) { setHit(i); setMsg(''); document.querySelector(`[data-mmrow="${i}"]`)?.scrollIntoView({ block: 'nearest' }); return; }
    }
    setMsg('Không tìm thấy người nhận nào khớp.');
  };
  if (fs) return <FilterSortDialog fields={d.fields} filter={filter} sort={sort} tab={fs} onClose={() => setFs(null)} onOk={(f, s) => { setFilter(f); setSort(s); setFs(null); }} />;
  const nOn = view.filter((i) => !off.has(i)).length;
  return (
    <Dialog title="Người nhận thư trộn" width={760} onClose={p.onClose}
      footer={<><span className="muted" style={{ marginRight: 'auto' }}>{nOn} / {d.rows.length} người nhận sẽ được trộn{filter.length ? ' (đang lọc)' : ''}</span><button className="btn primary" onClick={() => p.onOk({ off: [...off].sort((a, b) => a - b), filter, sort })}>OK</button><button className="btn" onClick={p.onClose}>Hủy</button></>}>
      <div className="field">Đây là danh sách người nhận sẽ dùng trong lần trộn. Dùng hộp kiểm để thêm hoặc bỏ người nhận; bấm tiêu đề cột để sắp xếp.</div>
      {dupOnly && <div className="info-bar" style={{ marginBottom: 6 }}>Đang hiện các mục trùng lặp: bỏ chọn những mục không muốn trộn. <button className="link-btn" onClick={() => setDupOnly(false)}>Hiện tất cả</button></div>}
      <div style={{ ...tblBox, maxHeight: 260 }}>
        <table className="mm-tbl" role="grid" aria-label="Người nhận thư trộn" style={{ width: '100%', borderCollapse: 'collapse', fontSize: 12 }}>
          <thead><tr>
            <th style={cellSt}>Nguồn dữ liệu</th>
            <th style={cellSt}><input type="checkbox" aria-label="Chọn tất cả người nhận" checked={allOn} onChange={() => setOff((s) => { const n = new Set(s); view.forEach((i) => (allOn ? n.add(i) : n.delete(i))); return n; })} /></th>
            {d.fields.map((f) => <th key={f} style={{ ...cellSt, cursor: 'pointer' }} onClick={() => headSort(f)} title="Bấm để sắp xếp">{raw(f)}{sort[0]?.field === f ? (sort[0].desc ? ' ▼' : ' ▲') : ''}</th>)}
          </tr></thead>
          <tbody>
            {view.map((i) => (
              <tr key={i} data-mmrow={i} aria-selected={i === hit} style={{ background: i === hit ? 'var(--soft)' : undefined, opacity: off.has(i) ? 0.55 : 1 }}>
                <td style={cellSt}>{d.table ? `${d.src} (${d.table})` : raw(d.src)}</td>
                <td style={cellSt}><input type="checkbox" aria-label={`Người nhận ${i + 1}`} checked={!off.has(i)} onChange={() => toggle(i)} /></td>
                {d.fields.map((f, j) => <td key={f} style={cellSt}>{raw(d.rows[i][j])}</td>)}
              </tr>
            ))}
          </tbody>
        </table>
        {!view.length && <div className="muted" style={{ padding: 6 }}>Không có người nhận nào khớp điều kiện lọc.</div>}
      </div>
      <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 12, marginTop: 8 }}>
        <fieldset className="radio-col" style={{ alignContent: 'start' }}>
          <legend>Nguồn dữ liệu</legend>
          <div>{raw(d.src)}{d.table ? ` – trang ${d.table}` : ''} · {d.fields.length} trường</div>
          <div style={{ display: 'flex', gap: 6, alignItems: 'center' }}>
            <button className="btn" disabled={!d.typed} title={d.typed ? 'Sửa danh sách tự nhập' : 'Chỉ sửa được danh sách tạo bằng Nhập danh sách mới…'} onClick={p.onEditSource}>Sửa…</button>
            {p.onRefresh && <button className="btn" onClick={p.onRefresh}>Làm mới</button>}
          </div>
        </fieldset>
        <fieldset className="radio-col" style={{ alignContent: 'start', justifyItems: 'start' }}>
          <legend>Tinh chỉnh danh sách người nhận</legend>
          <button className="link-btn" onClick={() => setFs('sort')}>Sắp xếp…</button>
          <button className="link-btn" onClick={() => setFs('filter')}>Lọc…</button>
          <button className="link-btn" onClick={() => { if (!dups.size) setMsg('Không có mục trùng lặp nào.'); else { setMsg(''); setDupOnly(true); } }}>Tìm trùng lặp…</button>
          <button className="link-btn" onClick={() => setFind((f) => (f === null ? '' : null))}>Tìm người nhận…</button>
          {find !== null && (
            <div style={{ display: 'flex', gap: 6 }}>
              <input autoFocus aria-label="Tìm người nhận" value={find} onChange={(e) => setFind(e.target.value)} onKeyDown={(e) => { if (e.key === 'Enter') { e.preventDefault(); findNext(); } }} />
              <button className="btn" onClick={findNext}>Tìm tiếp</button>
            </div>
          )}
        </fieldset>
      </div>
      {msg && <div className="muted" role="status" style={{ marginTop: 6 }}>{msg}</div>}
    </Dialog>
  );
}

/** Chèn trường trộn: chọn trường, Chèn (hộp vẫn mở như Word để chèn tiếp), Đóng */
export function InsertFieldDialog(p: { fields: string[]; onInsert: (f: string) => void; onClose: () => void }) {
  const [cur, setCur] = useState(p.fields[0] ?? '');
  const [done, setDone] = useState(false);
  const ins = () => { if (cur) { p.onInsert(cur); setDone(true); } };
  return (
    <Dialog title="Chèn trường trộn" width={340} onClose={p.onClose}
      footer={<><button className="btn primary" disabled={!cur} onClick={ins}>Chèn</button><button className="btn" onClick={p.onClose}>{done ? 'Đóng' : 'Hủy'}</button></>}>
      <div className="field">Trường:</div>
      <select aria-label="Trường" size={Math.min(10, Math.max(4, p.fields.length))} style={{ width: '100%' }} value={cur} onChange={(e) => setCur(e.target.value)} onDoubleClick={ins}>
        {p.fields.map((f) => <option key={f} value={f}>{raw(f)}</option>)}
      </select>
    </Dialog>
  );
}

function RecNav(p: { n: number; i: number; set: (i: number) => void }) {
  return (
    <span style={{ display: 'inline-flex', alignItems: 'center', gap: 4 }}>
      <button className="btn icon" aria-label="Người nhận trước" disabled={p.i <= 0} onClick={() => p.set(p.i - 1)}><ChevronLeft size={14} /></button>
      <span>{p.n ? p.i + 1 : 0} / {p.n}</span>
      <button className="btn icon" aria-label="Người nhận sau" disabled={p.i >= p.n - 1} onClick={() => p.set(p.i + 1)}><ChevronRight size={14} /></button>
    </span>
  );
}

export const GREETS = ['Kính gửi', 'Thân gửi', 'Gửi', 'Thưa', '(không)'];
export const PUNCTS = [',', ':', '!', '(không)'];
/** Dòng chào: [Kính gửi] [trường] [trường] [,] – xem trước theo người nhận */
export function GreetingDialog(p: { data: MMData; rows: number[]; rec: number; onClose: () => void; onOk: (g: { greet: string; fields: string[]; punct: string }) => void }) {
  const f = p.data.fields;
  const guess = (re: RegExp) => f.find((x) => re.test(x)) ?? '';
  const [greet, setGreet] = useState(GREETS[0]);
  const [f1, setF1] = useState(guess(/danh.?x/i));
  const [f2, setF2] = useState(guess(/h[ọo].*t[êe]n|^t[êe]n|name/i) || f[0] || '');
  const [punct, setPunct] = useState(',');
  const [i, setI] = useState(Math.min(p.rec, Math.max(0, p.rows.length - 1)));
  const row = p.rows[i];
  const prev = [greet === '(không)' ? '' : greet, ...[f1, f2].filter(Boolean).map((x) => (row !== undefined ? valueOf(p.data, row, x) : `«${x}»`))].filter(Boolean).join(' ') + (punct === '(không)' ? '' : punct);
  return (
    <Dialog title="Chèn dòng chào" width={460} onClose={p.onClose}
      footer={<><button className="btn primary" onClick={() => p.onOk({ greet: greet === '(không)' ? '' : greet, fields: [f1, f2].filter(Boolean), punct: punct === '(không)' ? '' : punct })}>OK</button><button className="btn" onClick={p.onClose}>Hủy</button></>}>
      <fieldset className="radio-col">
        <legend>Định dạng dòng chào</legend>
        <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap' }}>
          <select aria-label="Lời chào" value={greet} onChange={(e) => setGreet(e.target.value)}>{GREETS.map((g) => <option translate="no" key={g}>{g}</option>)}</select>
          <select aria-label="Trường danh xưng" value={f1} onChange={(e) => setF1(e.target.value)}><option value="">(không)</option>{f.map((x) => <option key={x} value={x}>{raw(x)}</option>)}</select>
          <select aria-label="Trường tên" value={f2} onChange={(e) => setF2(e.target.value)}><option value="">(không)</option>{f.map((x) => <option key={x} value={x}>{raw(x)}</option>)}</select>
          <select aria-label="Dấu câu" value={punct} onChange={(e) => setPunct(e.target.value)}>{PUNCTS.map((g) => <option translate="no" key={g}>{g}</option>)}</select>
        </div>
      </fieldset>
      <fieldset className="radio-col">
        <legend>Xem trước <RecNav n={p.rows.length} i={i} set={setI} /></legend>
        <div className="mm-prev" aria-label="Xem trước dòng chào" style={{ border: '1px solid var(--line)', padding: 8, minHeight: 30 }}>{raw(prev)}</div>
      </fieldset>
    </Dialog>
  );
}

/** Khối địa chỉ: chọn trường và thứ tự dòng – xem trước theo người nhận (dòng trống tự bỏ khi xem trước) */
export function AddressBlockDialog(p: { data: MMData; rows: number[]; rec: number; onClose: () => void; onOk: (fields: string[]) => void }) {
  const f = p.data.fields;
  const def = f.filter((x) => /danh.?x|h[ọo].*t[êe]n|^t[êe]n|ch[ứu]c|c[ơo].?quan|c[ôo]ng.?ty|đ[ơo]n.?v|đ[ịi]a.?ch|ph[ưu][ờo]ng|qu[ậa]n|huy[ệe]n|t[ỉi]nh|th[àa]nh.?ph|name|company|address|city/i.test(x));
  const [list, setList] = useState<{ f: string; on: boolean }[]>(() => [...def.map((x) => ({ f: x, on: true })), ...f.filter((x) => !def.includes(x)).map((x) => ({ f: x, on: def.length === 0 }))]);
  const [cur, setCur] = useState(0);
  const [i, setI] = useState(Math.min(p.rec, Math.max(0, p.rows.length - 1)));
  const move = (d: number) => { const j = cur + d; if (j < 0 || j >= list.length) return; setList((a) => { const b = [...a]; [b[cur], b[j]] = [b[j], b[cur]]; return b; }); setCur(j); };
  const row = p.rows[i];
  const lines = list.filter((x) => x.on).map((x) => (row !== undefined ? valueOf(p.data, row, x.f) : `«${x.f}»`)).filter((x) => x.trim());
  return (
    <Dialog title="Chèn khối địa chỉ" width={560} onClose={p.onClose}
      footer={<><button className="btn primary" disabled={!list.some((x) => x.on)} onClick={() => p.onOk(list.filter((x) => x.on).map((x) => x.f))}>OK</button><button className="btn" onClick={p.onClose}>Hủy</button></>}>
      <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 12 }}>
        <fieldset className="radio-col">
          <legend>Các dòng của khối địa chỉ</legend>
          <div style={{ display: 'flex', gap: 6 }}>
            <div role="listbox" aria-label="Trường trong khối địa chỉ" style={{ ...tblBox, flex: 1, maxHeight: 200 }}>
              {list.map((x, k) => (
                <label key={x.f} className="chk" style={{ padding: '2px 6px', background: k === cur ? 'var(--soft)' : undefined }} onClick={() => setCur(k)}>
                  <input type="checkbox" checked={x.on} onChange={() => setList((a) => a.map((y, m) => (m === k ? { ...y, on: !y.on } : y)))} />{raw(x.f)}
                </label>
              ))}
            </div>
            <div style={{ display: 'grid', gap: 4, alignContent: 'start' }}>
              <button className="btn icon" aria-label="Chuyển lên" disabled={cur <= 0} onClick={() => move(-1)}><ArrowUp size={14} /></button>
              <button className="btn icon" aria-label="Chuyển xuống" disabled={cur >= list.length - 1} onClick={() => move(1)}><ArrowDown size={14} /></button>
            </div>
          </div>
        </fieldset>
        <fieldset className="radio-col">
          <legend>Xem trước <RecNav n={p.rows.length} i={i} set={setI} /></legend>
          <div className="mm-prev" aria-label="Xem trước khối địa chỉ" style={{ border: '1px solid var(--line)', padding: 8, minHeight: 90, whiteSpace: 'pre-line' }}>{lines.join('\n')}</div>
        </fieldset>
      </div>
      <div className="muted" style={{ marginTop: 6 }}>Mỗi trường là một dòng (ngắt dòng mềm). Sửa thứ tự bằng nút mũi tên.</div>
    </Dialog>
  );
}

/** Tìm mục: tìm người nhận theo nội dung (mọi trường hoặc một trường) */
export function FindRecipientDialog(p: { fields: string[]; onFind: (q: string, field: string | null) => boolean; onClose: () => void }) {
  const [q, setQ] = useState('');
  const [all, setAll] = useState(true);
  const [field, setField] = useState(p.fields[0] ?? '');
  const [msg, setMsg] = useState('');
  const go = () => { if (!q.trim()) return; setMsg(p.onFind(q, all ? null : field) ? '' : 'Không tìm thấy người nhận nào khớp.'); };
  return (
    <Dialog title="Tìm mục" width={380} onClose={p.onClose} modeless
      footer={<><button className="btn primary" onClick={go}>Tìm tiếp</button><button className="btn" onClick={p.onClose}>Hủy</button></>}>
      <label className="field">Tìm:<input autoFocus aria-label="Tìm" value={q} onChange={(e) => setQ(e.target.value)} onKeyDown={(e) => { if (e.key === 'Enter') { e.preventDefault(); go(); } }} /></label>
      <fieldset className="radio-col">
        <legend>Tìm trong</legend>
        <label className="chk"><input type="radio" name="mm-find" checked={all} onChange={() => setAll(true)} />Tất cả trường</label>
        <label className="chk"><input type="radio" name="mm-find" checked={!all} onChange={() => setAll(false)} />Trường này:
          <select aria-label="Trường tìm" value={field} disabled={all} onChange={(e) => setField(e.target.value)} style={{ marginLeft: 6 }}>{p.fields.map((f) => <option translate="no" key={f}>{f}</option>)}</select></label>
      </fieldset>
      {msg && <div className="muted" role="status">{msg}</div>}
    </Dialog>
  );
}

/** Trộn vào tài liệu mới / Trộn vào máy in: Tất cả, Bản ghi hiện tại, Từ … Đến … */
export function MergeRangeDialog(p: { title: string; total: number; cur: number; onClose: () => void; onOk: (from: number, to: number) => void }) {
  const [mode, setMode] = useState<'all' | 'cur' | 'range'>('all');
  const [a, setA] = useState('1');
  const [b, setB] = useState(String(p.total));
  const [err, setErr] = useState('');
  const ok = () => {
    if (mode === 'all') return p.onOk(0, p.total - 1);
    if (mode === 'cur') return p.onOk(p.cur, p.cur);
    const x = parseInt(a, 10), y = parseInt(b, 10);
    if (!(x >= 1 && y >= x && x <= p.total)) return setErr(`Hãy nhập khoảng bản ghi trong 1–${p.total}.`);
    p.onOk(x - 1, Math.min(y, p.total) - 1);
  };
  return (
    <Dialog title={p.title} width={320} onClose={p.onClose}
      footer={<><button className="btn primary" onClick={ok}>OK</button><button className="btn" onClick={p.onClose}>Hủy</button></>}>
      <fieldset className="radio-col" onKeyDown={(e) => { if (e.key === 'Enter') { e.preventDefault(); ok(); } }}>
        <legend>Trộn bản ghi</legend>
        <label className="chk"><input type="radio" name="mm-range" checked={mode === 'all'} onChange={() => setMode('all')} />Tất cả ({p.total})</label>
        <label className="chk"><input type="radio" name="mm-range" checked={mode === 'cur'} onChange={() => setMode('cur')} />Bản ghi hiện tại ({p.cur + 1})</label>
        <label className="chk"><input type="radio" name="mm-range" checked={mode === 'range'} onChange={() => setMode('range')} />Từ:
          <input aria-label="Từ bản ghi" value={a} style={{ width: 48, margin: '0 6px' }} onFocus={() => setMode('range')} onChange={(e) => setA(e.target.value)} />Đến:
          <input aria-label="Đến bản ghi" value={b} style={{ width: 48, marginLeft: 6 }} onFocus={() => setMode('range')} onChange={(e) => setB(e.target.value)} /></label>
      </fieldset>
      {err && <div className="err-text" role="alert">{err}</div>}
    </Dialog>
  );
}
