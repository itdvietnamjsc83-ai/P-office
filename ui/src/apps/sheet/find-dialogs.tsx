/* Hộp thoại Tìm và Thay thế, Đi tới, Đi tới đặc biệt như Excel (S22 góp ý sau 1.0.2).
   Tìm và Thay thế là hộp không chặn (vẫn bấm vào trang tính được), hai thẻ Tìm / Thay thế, nút Tùy chọn >> mở thêm
   Trong (Trang tính/Sổ làm việc), Tìm theo (Theo hàng/Theo cột), Tìm trong (Công thức/Giá trị/Ghi chú), Khớp chữ hoa/thường,
   Khớp toàn bộ nội dung ô, Định dạng… cho cả chuỗi tìm và chuỗi thay; Tìm tất cả liệt kê ô tìm thấy (bấm để tới ô, Ctrl+A chọn hết). */
import { raw } from '../../i18n/raw';
import { useEffect, useRef, useState, type ReactNode } from 'react';
import { Dialog } from '../../shell/ui';
import { findCame, rememberFind } from '../../shell/find-share';
import { FindField } from '../../shell/find-history';
import { useMenu } from '../../shell/Menu';
import type { Style } from './model';
import type { FindOpts, GsKind, GsOpts, GsTypes, Hit } from './find';
import { styleTileCss } from './cell-styles';

export type FindRow = Hit & { sheet: string; ref: string; value: string; formula: string };

function FmtPick(p: { fmt: Style | null | undefined; label: string; onSet: (s: Style | null) => void; renderFormat: (v: Style, done: (s: Style | null) => void) => ReactNode; fromCell: () => Style }) {
  const m = useMenu();
  const [open, setOpen] = useState(false);
  return (
    <>
      <span className={'fr-prev' + (p.fmt ? ' on' : '')} style={p.fmt ? (styleTileCss(p.fmt) as React.CSSProperties) : undefined} title={p.fmt ? 'Định dạng đang tìm/thay' : ''}>{p.fmt ? 'Xem trước*' : 'Chưa đặt định dạng'}</span>
      <button className="btn sm" aria-label={p.label} onClick={(e) => m.openBelow(e.currentTarget, [
        { label: 'Định dạng…', icon: null, onClick: () => setOpen(true) },
        { label: 'Lấy định dạng từ ô hiện hành', icon: null, onClick: () => p.onSet({ ...p.fromCell() }) },
        { label: 'Xóa định dạng tìm', icon: null, disabled: !p.fmt, onClick: () => p.onSet(null) },
      ])}>Định dạng… ▾</button>
      {m.node}
      {open && p.renderFormat(p.fmt ?? {}, (s) => { setOpen(false); if (s) p.onSet(Object.keys(s).length ? s : null); })}
    </>
  );
}

export function FindReplaceDialog(p: {
  tab: 'find' | 'replace';
  opts: FindOpts; onOpts: (o: FindOpts) => void;
  repl: string; onRepl: (s: string) => void;
  replFmt: Style | null; onReplFmt: (s: Style | null) => void;
  onClose: () => void;
  onNext: (back: boolean) => boolean;
  onAll: () => FindRow[];
  onPick: (h: FindRow) => void;
  onSelectAll: (rows: FindRow[]) => void;
  onReplace: () => void;
  onReplaceAll: () => number;
  renderFormat: (v: Style, done: (s: Style | null) => void) => ReactNode;
  fromCell: () => Style;
}) {
  const [tab, setTab] = useState(p.tab);
  useEffect(() => setTab(p.tab), [p.tab]);
  const [more, setMore] = useState(false);
  const [rows, setRows] = useState<FindRow[] | null>(null);
  const [cur, setCur] = useState(-1);
  const [msg, setMsg] = useState('');
  const what = useRef<HTMLInputElement>(null);
  const came = useRef(findCame.quiet); // hộp vừa sang từ cửa sổ khác: con trỏ ở lại ô người dùng vừa bấm
  useEffect(() => { if (came.current) { came.current = false; return; } what.current?.focus(); what.current?.select(); }, [tab]);
  const o = p.opts;
  const set = (x: Partial<FindOpts>) => { p.onOpts({ ...o, ...x }); setRows(null); setMsg(''); };
  const pickHist = (f?: string, r?: string) => { if (f !== undefined) set({ what: f }); if (r !== undefined) p.onRepl(r); };
  const all = () => { rememberFind(o.what); const r = p.onAll(); setRows(r); setCur(-1); setMsg(r.length ? `${r.length} ô được tìm thấy` : ''); };
  const next = (back: boolean) => { rememberFind(o.what); if (!p.onNext(back)) setMsg('Không tìm thấy nội dung bạn đang tìm.'); else setMsg(''); };
  const replace = tab === 'replace';
  const close = () => { if (replace && p.repl) rememberFind(o.what, p.repl); else rememberFind(o.what); p.onClose(); };
  return (
    <Dialog modeless title="Tìm và Thay thế" onClose={close} width={more ? 600 : 520}
      footer={<>
        {replace && <button className="btn" onClick={() => { rememberFind(o.what, p.repl); const n = p.onReplaceAll(); setRows(null); setMsg(n ? `Đã xong. Đã thay ${n} ô.` : 'Không tìm thấy gì để thay.'); }}>Thay tất cả</button>}
        {replace && <button className="btn" onClick={() => { rememberFind(o.what, p.repl); p.onReplace(); setRows(null); }}>Thay thế</button>}
        <button className="btn" onClick={all}>Tìm tất cả</button>
        <button className="btn primary" title="Shift+bấm: tìm ngược lên" onClick={(e) => next(e.shiftKey)}>Tìm tiếp</button>
        <button className="btn" onClick={close}>Đóng</button>
      </>}>
      <div className="seg fr-tabs">
        <button className={tab === 'find' ? 'on' : ''} onClick={() => setTab('find')}>Tìm</button>
        <button className={tab === 'replace' ? 'on' : ''} onClick={() => { setTab('replace'); if (o.look !== 'formulas') set({ look: 'formulas' }); }}>Thay thế</button>
      </div>
      <div className="fr-grid">
        <label htmlFor="fr-what">Tìm gì:</label>
        <FindField kind="find" pair={replace} onPick={pickHist}><input id="fr-what" ref={what} aria-label="Tìm gì" value={o.what} onChange={(e) => set({ what: e.target.value })} onKeyDown={(e) => { if (e.key === 'Enter') { e.preventDefault(); next(e.shiftKey); } }} /></FindField>
        {more ? <div className="fr-fmt"><FmtPick fmt={o.fmt} label="Định dạng tìm" onSet={(f) => set({ fmt: f })} renderFormat={p.renderFormat} fromCell={p.fromCell} /></div> : <span />}
        {replace && <>
          <label htmlFor="fr-repl">Thay bằng:</label>
          <FindField kind="replace" onPick={pickHist}><input id="fr-repl" aria-label="Thay bằng" value={p.repl} onChange={(e) => p.onRepl(e.target.value)} onKeyDown={(e) => { if (e.key === 'Enter') { e.preventDefault(); rememberFind(o.what, p.repl); p.onReplace(); } }} /></FindField>
          {more ? <div className="fr-fmt"><FmtPick fmt={p.replFmt} label="Định dạng thay" onSet={p.onReplFmt} renderFormat={p.renderFormat} fromCell={p.fromCell} /></div> : <span />}
        </>}
      </div>
      {more && (
        <div className="fr-opts">
          <label className="field-inline">Trong:<select aria-label="Trong" value={o.within} onChange={(e) => set({ within: e.target.value as FindOpts['within'] })}><option value="sheet">Trang tính</option><option value="book">Sổ làm việc</option></select></label>
          <label className="check"><input type="checkbox" checked={o.matchCase} onChange={(e) => set({ matchCase: e.target.checked })} /> Khớp chữ hoa/thường</label>
          <label className="field-inline">Tìm theo:<select aria-label="Tìm theo" value={o.by} onChange={(e) => set({ by: e.target.value as FindOpts['by'] })}><option value="rows">Theo hàng</option><option value="cols">Theo cột</option></select></label>
          <label className="check"><input type="checkbox" checked={o.whole} onChange={(e) => set({ whole: e.target.checked })} /> Khớp toàn bộ nội dung ô</label>
          <label className="field-inline">Tìm trong:<select aria-label="Tìm trong" value={replace ? 'formulas' : o.look} onChange={(e) => set({ look: e.target.value as FindOpts['look'] })}>
            <option value="formulas">Công thức</option>{!replace && <><option value="values">Giá trị</option><option value="notes">Ghi chú</option><option value="comments">Nhận xét</option></>}
          </select></label>
        </div>
      )}
      <div className="fr-more"><span className="muted small">{msg}</span><button className="btn sm" onClick={() => setMore((v) => !v)}>{more ? 'Tùy chọn <<' : 'Tùy chọn >>'}</button></div>
      {rows && rows.length > 0 && (
        <div className="fr-list" tabIndex={0} role="listbox" aria-label="Ô tìm thấy"
          onKeyDown={(e) => {
            if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'a') { e.preventDefault(); p.onSelectAll(rows); setMsg(`Đã chọn ${rows.length} ô.`); return; }
            if (e.key === 'ArrowDown' || e.key === 'ArrowUp') { e.preventDefault(); const i = Math.max(0, Math.min(rows.length - 1, cur + (e.key === 'ArrowDown' ? 1 : -1))); setCur(i); p.onPick(rows[i]); }
          }}>
          <table>
            <thead><tr><th>Trang tính</th><th>Ô</th><th>Giá trị</th><th>Công thức</th></tr></thead>
            <tbody>
              {rows.slice(0, 2000).map((h, i) => (
                <tr key={h.si + h.a} className={i === cur ? 'on' : ''} role="option" aria-selected={i === cur} onClick={() => { setCur(i); p.onPick(h); }}>
                  <td>{raw(h.sheet)}</td><td>{h.ref}</td><td>{raw(h.value)}</td><td>{raw(h.formula)}</td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      )}
      {rows && rows.length > 0 && <div className="muted small">{rows.length} ô được tìm thấy · bấm để tới ô · Ctrl+A trong danh sách để chọn tất cả</div>}
    </Dialog>
  );
}

/** Đi tới (F5, Ctrl+G): danh sách tên vùng + tham chiếu vừa đi tới, ô Tham chiếu, nút Đặc biệt… */
export function GotoDialog(p: { names: string[]; history: string[]; onClose: () => void; onGo: (ref: string) => boolean; onSpecial: () => void }) {
  const list = [...p.history, ...p.names.filter((n) => !p.history.includes(n))];
  const [v, setV] = useState(p.history[0] ?? '');
  const [sel, setSel] = useState<string | null>(null);
  const [err, setErr] = useState('');
  const go = (ref = v) => { if (!ref.trim()) return; if (!p.onGo(ref)) setErr('Tham chiếu không hợp lệ.'); };
  return (
    <Dialog title="Đi tới" onClose={p.onClose} width={380} footer={<><button className="btn" onClick={p.onSpecial}>Đặc biệt…</button><button className="btn" onClick={p.onClose}>Hủy</button><button className="btn primary" onClick={() => go()}>OK</button></>}>
      <div className="small">Đi tới:</div>
      <div className="goto-list" role="listbox" aria-label="Đi tới">
        {list.map((n) => <div key={n} role="option" aria-selected={sel === n} className={sel === n ? 'on' : ''} onClick={() => { setSel(n); setV(n); setErr(''); }} onDoubleClick={() => go(n)}>{n}</div>)}
        {!list.length && <div className="muted small">Chưa có tên vùng hay tham chiếu vừa đi tới.</div>}
      </div>
      <label className="field">Tham chiếu:<input autoFocus aria-label="Tham chiếu" value={v} placeholder="vd: E14, A1:F13, C:C, 'Trang 2'!B5, tên vùng" onChange={(e) => { setV(e.target.value); setSel(null); setErr(''); }} onKeyDown={(e) => e.key === 'Enter' && go()} /></label>
      {err && <div className="err-text" role="alert">{err}</div>}
    </Dialog>
  );
}

/** Đi tới đặc biệt: hai cột lựa chọn như Excel */
export function GoSpecialDialog(p: { onClose: () => void; onGo: (k: GsKind, o: GsOpts) => void }) {
  const [k, setK] = useState<GsKind>('notes');
  const [types, setTypes] = useState<GsTypes>({ num: true, text: true, logical: true, err: true });
  const [levels, setLevels] = useState<'direct' | 'all'>('direct');
  const [same, setSame] = useState(false);
  const R = (v: GsKind, l: string, dis = false) => <label className={'check' + (dis ? ' dis' : '')}><input type="radio" name="gs" disabled={dis} checked={k === v} onChange={() => setK(v)} /> {l}</label>;
  const typeOn = k === 'constants' || k === 'formulas';
  const T = (t: keyof GsTypes, l: string) => <label className={'check sub' + (typeOn ? '' : ' dis')}><input type="checkbox" disabled={!typeOn} checked={types[t]} onChange={(e) => setTypes({ ...types, [t]: e.target.checked })} /> {l}</label>;
  const lvOn = k === 'precedents' || k === 'dependents', sameOn = k === 'cf' || k === 'valid';
  return (
    <Dialog title="Đi tới đặc biệt" onClose={p.onClose} width={520} footer={<><button className="btn" onClick={p.onClose}>Hủy</button><button className="btn primary" onClick={() => p.onGo(k, { types, levels, same })}>OK</button></>}>
      <div className="gs-cols" onDoubleClick={(e) => { if ((e.target as HTMLElement).closest('label')) p.onGo(k, { types, levels, same }); }}>
        <fieldset><legend>Chọn</legend>
          {R('notes', 'Ghi chú, nhận xét')}
          {R('constants', 'Hằng số')}
          {R('formulas', 'Công thức')}
          {T('num', 'Số')}{T('text', 'Chữ')}{T('logical', 'Logic')}{T('err', 'Lỗi')}
          {R('blanks', 'Ô trống')}
          {R('region', 'Vùng hiện hành')}
          {R('array', 'Mảng hiện hành')}
          {R('objects', 'Đối tượng')}
        </fieldset>
        <fieldset><legend>&nbsp;</legend>
          {R('rowdiff', 'Khác biệt theo hàng')}
          {R('coldiff', 'Khác biệt theo cột')}
          {R('precedents', 'Ô tiền lệ')}
          {R('dependents', 'Ô phụ thuộc')}
          <label className={'check sub' + (lvOn ? '' : ' dis')}><input type="radio" name="lv" disabled={!lvOn} checked={levels === 'direct'} onChange={() => setLevels('direct')} /> Chỉ trực tiếp</label>
          <label className={'check sub' + (lvOn ? '' : ' dis')}><input type="radio" name="lv" disabled={!lvOn} checked={levels === 'all'} onChange={() => setLevels('all')} /> Mọi cấp</label>
          {R('last', 'Ô cuối cùng')}
          {R('visible', 'Chỉ ô đang hiện')}
          {R('cf', 'Định dạng có điều kiện')}
          {R('valid', 'Xác thực dữ liệu')}
          <label className={'check sub' + (sameOn ? '' : ' dis')}><input type="radio" name="sm" disabled={!sameOn} checked={!same} onChange={() => setSame(false)} /> Tất cả</label>
          <label className={'check sub' + (sameOn ? '' : ' dis')}><input type="radio" name="sm" disabled={!sameOn} checked={same} onChange={() => setSame(true)} /> Giống ô hiện hành</label>
        </fieldset>
      </div>
    </Dialog>
  );
}
