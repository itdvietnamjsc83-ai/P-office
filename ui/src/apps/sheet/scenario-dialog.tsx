/* Quản lý kịch bản (danh sách, Thêm, Sửa, Giá trị, Gộp, Tóm tắt) và hộp Bảng dữ liệu */
import { useEffect, useState } from 'react';
import { raw } from '../../i18n/raw';
import { Dialog } from '../../shell/ui';
import { PickBar, RefInput, refFromSel, type Pick } from './cf-dialogs';
import type { Scenario } from './model';
import { askOpenBooks, type OpenBook } from './open-books';
import { MAX_CELLS, cellsOf, freeName, refOf } from './scenario';

type View = { k: 'list' } | { k: 'edit'; old?: string; name: string; ref: string; note: string; locked: boolean; hidden: boolean; err?: string } | { k: 'values'; s: Scenario; old?: string; vals: string[]; more: boolean } | { k: 'merge' } | { k: 'sum'; ref: string; err?: string };
export function ScenarioDialog(p: {
  list: Scenario[]; shown?: number; sel: string; sheetName: string; bookId: string; user: string; result: string; prot: boolean;
  /** giá trị đang có của ô, đúng như khi gõ */ value: (a: string) => string; label: (a: string) => string; parse: (t: string) => string; hasFormula: (a: string) => boolean;
  onClose: () => void; onChange: (l: Scenario[], shown?: number) => boolean; onShow: (s: Scenario, i: number) => void; onSummary: (cells: string[], ref: string) => string | null;
}) {
  const vis = p.list.map((s, i) => ({ s, i })).filter((x) => !(p.prot && x.s.hidden));
  const [at, setAt] = useState(Math.max(0, vis.findIndex((x) => x.i === (p.shown ?? 0)))), [v, setV] = useState<View>({ k: 'list' }), [pick, setPick] = useState<Pick>(null);
  const [books, setBooks] = useState<OpenBook[] | null>(null), [bk, setBk] = useState(0), [sh, setSh] = useState(0);
  const cur = vis[at]?.s, lock = !!cur && p.prot && cur.locked !== false;
  const setRef = (ref: string) => setV((o) => (o.k === 'edit' || o.k === 'sum' ? { ...o, ref, err: undefined } : o));
  useEffect(() => { if (pick && p.sel !== pick.start) setRef(refFromSel(p.sel).slice(1)); }, [p.sel]); // eslint-disable-line react-hooks/exhaustive-deps
  useEffect(() => { if (v.k === 'merge' && !books) void askOpenBooks().then(setBooks); }, [v.k]); // eslint-disable-line react-hooks/exhaustive-deps
  if (pick && (v.k === 'edit' || v.k === 'sum')) return <PickBar label={v.k === 'edit' ? 'Ô thay đổi' : 'Ô kết quả'} value={v.ref} onChange={setRef} onDone={() => setPick(null)} />;
  const back = () => setV({ k: 'list' }), foot = (ok: () => void, dis = false) => <><button className="btn primary" disabled={dis} onClick={ok}>OK</button><button className="btn" onClick={back}>Hủy</button></>;
  const enter = (ok: () => void) => (e: React.KeyboardEvent) => { if (e.key === 'Enter' && (e.target as HTMLElement).tagName === 'INPUT') { e.preventDefault(); ok(); } };
  const openNew = (more?: string) => setV({ k: 'edit', name: '', ref: more ?? (cur ? refOf(cur.cells.map((c) => c.a)) : refOf(cellsOf(refFromSel(p.sel))?.slice(0, MAX_CELLS) ?? ['A1'])), note: `Tạo bởi ${p.user}, ${new Date().toLocaleDateString('vi-VN')}`, locked: true, hidden: false });

  if (v.k === 'edit') {
    const ok = () => {
      const name = v.name.trim(), fail = (err: string) => setV({ ...v, err }), cells = cellsOf(v.ref);
      if (!name) return fail('Hãy nhập tên kịch bản.');
      if (name.length > 255) return fail('Tên kịch bản quá dài.');
      if (p.list.some((s) => s.name.toLowerCase() === name.toLowerCase() && s.name !== v.old)) return fail('Đã có kịch bản tên này.');
      if (!cells || /!/.test(v.ref)) return fail('Ô thay đổi: tham chiếu không hợp lệ hoặc không nằm trên trang tính này.');
      if (cells.length > MAX_CELLS) return fail(`Mỗi kịch bản có tối đa ${MAX_CELLS} ô thay đổi.`);
      if (cells.some(p.hasFormula)) return fail('Ô thay đổi phải chứa giá trị, không phải công thức.');
      const had = new Map(p.list.find((s) => s.name === v.old)?.cells.map((c) => [c.a, c.v]));
      const s: Scenario = { name, cells: cells.map((a) => ({ a, v: had.get(a) ?? p.value(a) })), ...(v.note.trim() ? { note: v.note.trim() } : {}), user: p.user, locked: v.locked, ...(v.hidden ? { hidden: true } : {}) };
      setV({ k: 'values', s, old: v.old, vals: s.cells.map((c) => c.v), more: !v.old });
    };
    return (
      <Dialog title={v.old ? 'Sửa kịch bản' : 'Thêm kịch bản'} width={420} onClose={back} footer={foot(ok)}>
        <div className="tbl-dlg" onKeyDown={enter(ok)}>
          <label className="field"><span>Tên kịch bản</span><input aria-label="Tên kịch bản" autoFocus value={v.name} onChange={(e) => setV({ ...v, name: e.target.value, err: undefined })} /></label>
          <div className="field"><span><span>Ô thay đổi</span></span><RefInput label="Ô thay đổi" value={v.ref} onChange={setRef} width={330} onPick={() => setPick({ field: 'ref', start: p.sel })} /></div>
          <div className="muted small">Giữ Ctrl khi bấm ô để chọn các ô không liền nhau, hoặc gõ các ô cách nhau bằng dấu phẩy.</div>
          <label className="field">Ghi chú<textarea aria-label="Ghi chú" rows={2} value={v.note} onChange={(e) => setV({ ...v, note: e.target.value })} /></label>
          <label className="check"><input type="checkbox" checked={v.locked} onChange={(e) => setV({ ...v, locked: e.target.checked })} /> <span>Ngăn thay đổi</span></label>
          <label className="check"><input type="checkbox" checked={v.hidden} onChange={(e) => setV({ ...v, hidden: e.target.checked })} /> Ẩn</label>
          <div className="muted small">Hai mục trên chỉ có tác dụng khi trang tính được bảo vệ.</div>
          {v.err && <div className="err-text" role="alert">{v.err}</div>}
        </div>
      </Dialog>
    );
  }
  if (v.k === 'values') {
    const save = (again: boolean) => {
      const s: Scenario = { ...v.s, cells: v.s.cells.map((c, i) => ({ a: c.a, v: p.parse(v.vals[i]) })) }, i = p.list.findIndex((x) => x.name === v.old), l = i >= 0 ? p.list.map((x, k) => (k === i ? s : x)) : [...p.list, s], n = i >= 0 ? i : l.length - 1;
      if (!p.onChange(l, n)) return; setAt(Math.max(0, l.map((x, k) => ({ x, k })).filter((q) => !(p.prot && q.x.hidden)).findIndex((q) => q.k === n))); if (again) openNew(refOf(s.cells.map((c) => c.a))); else back();
    };
    return (
      <Dialog title="Giá trị kịch bản" width={380} onClose={back} footer={<>{v.more && <button className="btn" onClick={() => save(true)}>Thêm…</button>}{foot(() => save(false))}</>}>
        <div className="tbl-dlg" onKeyDown={enter(() => save(false))}>
          <div>Nhập giá trị cho từng ô thay đổi của “{raw(v.s.name)}”</div>
          <div className="sc-vals">{v.s.cells.map((c, i) => <label key={c.a} className="row"><span>{raw(p.label(c.a))}</span><input aria-label={c.a} autoFocus={!i} value={v.vals[i]} onFocus={(e) => e.currentTarget.select()} onChange={(e) => setV({ ...v, vals: v.vals.map((x, k) => (k === i ? e.target.value : x)) })} /></label>)}</div>
        </div>
      </Dialog>
    );
  }
  if (v.k === 'merge') {
    const all = books?.map((b) => ({ ...b, sheets: b.sheets.filter((s) => s.scen.length && !(b.id === p.bookId && s.name === p.sheetName)) })).filter((b) => b.sheets.length), b = all?.[bk], s = b?.sheets[sh];
    const ok = () => { if (!s) return; let l = p.list; for (const x of s.scen) l = [...l, { ...x, name: freeName(l, x.name) }]; if (p.onChange(l, p.shown)) back(); };
    return (
      <Dialog title="Gộp kịch bản" width={400} onClose={back} footer={foot(ok, !s)}>
        <div className="tbl-dlg">
          <label className="field"><span>Sổ</span><select aria-label="Sổ" value={bk} onChange={(e) => { setBk(+e.target.value); setSh(0); }}>{all?.map((x, i) => <option key={x.id} value={i}>{raw(x.name)}</option>)}</select></label>
          <div>Trang tính có kịch bản</div>
          <div className="pick-list" role="listbox" aria-label="Trang tính có kịch bản" style={{ height: 110 }}>{b?.sheets.map((x, i) => <div key={x.name} role="option" aria-selected={i === sh} className={i === sh ? 'on' : ''} onClick={() => setSh(i)}>{raw(x.name)}</div>)}{all && !all.length && <div className="pl-empty">Không có trang tính nào khác có kịch bản trong các sổ đang mở.</div>}</div>
          {s && <div className="small">Có {s.scen.length} kịch bản trên trang tính này.</div>}
        </div>
      </Dialog>
    );
  }
  if (v.k === 'sum') {
    const ok = () => { const c = cellsOf(v.ref); if (v.ref.trim() && (!c || /!/.test(v.ref))) return setV({ ...v, err: 'Ô kết quả: tham chiếu không hợp lệ hoặc không nằm trên trang tính này.' }); const err = p.onSummary(c ?? [], v.ref); if (err) setV({ ...v, err }); };
    return (
      <Dialog title="Tóm tắt kịch bản" width={360} onClose={back} footer={foot(ok)}>
        <div className="tbl-dlg" onKeyDown={enter(ok)}>
          <div className="field"><span>Ô kết quả</span><RefInput label="Ô kết quả" value={v.ref} onChange={setRef} width={280} autoFocus onPick={() => setPick({ field: 'ref', start: p.sel })} /></div>
          <div className="muted small">Bản tóm tắt nằm ở một trang tính mới, ghi giá trị của từng kịch bản và kết quả tương ứng.</div>
          {v.err && <div className="err-text" role="alert">{v.err}</div>}
        </div>
      </Dialog>
    );
  }
  const show = () => { if (cur) p.onShow(cur, vis[at].i); };
  return (
    <Dialog title="Quản lý kịch bản" width={480} onClose={p.onClose} footer={<><button className="btn primary" disabled={!cur} onClick={show}>Hiện</button><button className="btn" onClick={p.onClose}>Đóng</button></>}>
      <div className="tbl-dlg">
        <div>Kịch bản</div>
        <div className="sc-top">
          <div className="pick-list" role="listbox" aria-label="Kịch bản" style={{ height: 190 }}>{vis.map((x, i) => <div key={x.s.name} role="option" aria-selected={i === at} className={i === at ? 'on' : ''} onClick={() => setAt(i)} onDoubleClick={show}>{raw(x.s.name)}</div>)}{!vis.length && <div className="pl-empty">Chưa có kịch bản nào. Bấm Thêm… để tạo.</div>}</div>
          <div className="sc-btns">
            <button className="btn" onClick={() => openNew()}>Thêm…</button>
            <button className="btn" disabled={!cur || lock} onClick={() => { const i = vis[at].i; if (p.onChange(p.list.filter((_, k) => k !== i), 0)) setAt(Math.max(0, at - 1)); }}>Xóa</button>
            <button className="btn" disabled={!cur || lock} onClick={() => cur && setV({ k: 'edit', old: cur.name, name: cur.name, ref: refOf(cur.cells.map((c) => c.a)), note: cur.note ?? '', locked: cur.locked !== false, hidden: !!cur.hidden })}>Sửa…</button>
            <button className="btn" onClick={() => { setBooks(null); setBk(0); setSh(0); setV({ k: 'merge' }); }}>Gộp…</button>
            <button className="btn" disabled={!cur} onClick={() => setV({ k: 'sum', ref: p.result })}>Tóm tắt…</button>
          </div>
        </div>
        <label className="field"><span>Ô thay đổi</span><input aria-label="Ô thay đổi" readOnly value={cur ? refOf(cur.cells.map((c) => c.a)) : ''} /></label>
        <label className="field">Ghi chú<input aria-label="Ghi chú" readOnly value={cur?.note ?? ''} /></label>
      </div>
    </Dialog>
  );
}

export function DataTableDialog(p: { sel: string; err?: string; onClose: () => void; onOk: (row: string, col: string) => void }) {
  const [row, setRow] = useState(''), [col, setCol] = useState(''), [pick, setPick] = useState<Pick>(null);
  useEffect(() => { if (pick && p.sel !== pick.start) (pick.field === 'row' ? setRow : setCol)(refFromSel(p.sel).slice(1)); }, [p.sel]); // eslint-disable-line react-hooks/exhaustive-deps
  if (pick) return <PickBar label={pick.field === 'row' ? 'Ô nhập theo hàng' : 'Ô nhập theo cột'} value={pick.field === 'row' ? row : col} onChange={pick.field === 'row' ? setRow : setCol} onDone={() => setPick(null)} />;
  const ok = () => p.onOk(row.trim(), col.trim());
  return (
    <Dialog title="Bảng dữ liệu" width={330} onClose={p.onClose} footer={<><button className="btn primary" onClick={ok}>OK</button><button className="btn" onClick={p.onClose}>Hủy</button></>}>
      <div className="tbl-dlg" onKeyDown={(e) => { if (e.key === 'Enter' && (e.target as HTMLElement).tagName === 'INPUT') { e.preventDefault(); ok(); } }}>
        <div className="field"><span>Ô nhập theo hàng</span><RefInput label="Ô nhập theo hàng" value={row} onChange={setRow} autoFocus width={250} onPick={() => setPick({ field: 'row', start: p.sel })} /></div>
        <div className="field"><span>Ô nhập theo cột</span><RefInput label="Ô nhập theo cột" value={col} onChange={setCol} width={250} onPick={() => setPick({ field: 'col', start: p.sel })} /></div>
        {p.err && <div className="err-text" role="alert">{p.err}</div>}
        <p className="muted small">Chọn vùng gồm công thức ở góc, các giá trị thử theo hàng và cột, rồi điền ô được thay bằng các giá trị đó.</p>
      </div>
    </Dialog>
  );
}
