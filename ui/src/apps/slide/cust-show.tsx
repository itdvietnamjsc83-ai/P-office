/* Trình chiếu tùy chỉnh: mỗi bản là một danh sách trang của bài, theo thứ tự riêng; bài gốc giữ nguyên.
   Trang được nhớ theo mã trang nên dời, thêm trang trong bài không làm sai; trang bị xóa tự rời khỏi danh sách. */
import { useState } from 'react';
import { ChevronDown, ChevronUp, X } from 'lucide-react';
import { Dialog } from '../../shell/ui';
import { raw } from '../../i18n/raw';
import type { SlideT } from './model';

export type CustShow = { name: string; ids: string[] };
/** số thứ tự các trang của một bản (bỏ trang đã xóa) */
export const orderOf = (c: CustShow, slides: SlideT[]) => c.ids.map((id) => slides.findIndex((s) => s.id === id)).filter((i) => i >= 0);
const titleOf = (s: SlideT) => (s.title || s.body || '').split('\n')[0].trim();
const freeName = (base: string, all: CustShow[]) => { const has = (n: string) => all.some((x) => x.name.toLowerCase() === n.toLowerCase()); if (!has(base)) return base; for (let i = 2; ; i++) if (!has(`${base} ${i}`)) return `${base} ${i}`; };

export function CustShowDialog(p: { shows: CustShow[]; slides: SlideT[]; onChange: (v: CustShow[]) => void; onPlay: (c: CustShow) => void; onClose: () => void }) {
  const [at, setAt] = useState(0), [edit, setEdit] = useState<{ i: number; v: CustShow } | null>(null);
  const cur = p.shows[Math.min(at, p.shows.length - 1)], ci = Math.min(at, p.shows.length - 1), n = cur ? orderOf(cur, p.slides).length : 0;
  if (edit) return <DefineDialog init={edit.v} others={p.shows.filter((_, i) => i !== edit.i)} slides={p.slides} onClose={() => setEdit(null)}
    onOk={(v) => { p.onChange(edit.i < 0 ? [...p.shows, v] : p.shows.map((x, i) => (i === edit.i ? v : x))); setAt(edit.i < 0 ? p.shows.length : edit.i); setEdit(null); }} />;
  return (
    <Dialog title="Trình chiếu tùy chỉnh" width={470} onClose={p.onClose} footer={<><button className="btn primary" disabled={!n} onClick={() => p.onPlay(cur)}>Trình chiếu</button><button className="btn" onClick={p.onClose}>Đóng</button></>}>
      <div className="cshow">
        <div className="cshow-list" role="listbox" aria-label="Các bản trình chiếu">
          {p.shows.map((c, i) => <div key={i} role="option" aria-selected={i === ci} tabIndex={0} className={i === ci ? 'on' : ''} onClick={() => setAt(i)} onDoubleClick={() => setEdit({ i, v: c })} onKeyDown={(e) => { if (e.key === 'ArrowDown') setAt(Math.min(p.shows.length - 1, ci + 1)); else if (e.key === 'ArrowUp') setAt(Math.max(0, ci - 1)); }}><span>{raw(c.name)}</span> <small>({orderOf(c, p.slides).length} trang)</small></div>)}
          {!p.shows.length && <div className="cshow-none">Chưa có bản nào. Bấm Mới… để tạo.</div>}
        </div>
        <div className="cshow-btns">
          <button className="btn" onClick={() => setEdit({ i: -1, v: { name: freeName('Bản trình chiếu 1', p.shows), ids: [] } })}>Mới…</button>
          <button className="btn" disabled={!cur} onClick={() => setEdit({ i: ci, v: cur })}>Sửa…</button>
          <button className="btn" disabled={!cur} onClick={() => { p.onChange(p.shows.filter((_, i) => i !== ci)); setAt(Math.max(0, ci - 1)); }}>Xóa</button>
          <button className="btn" disabled={!cur} onClick={() => { p.onChange([...p.shows, { name: freeName(`Bản sao của ${cur.name}`, p.shows), ids: cur.ids }]); setAt(p.shows.length); }}>Nhân bản</button>
        </div>
      </div>
      <p className="muted small">Mỗi bản trình chiếu gồm một số trang của bài này, theo thứ tự riêng. Bài gốc giữ nguyên.</p>
    </Dialog>);
}

function DefineDialog(p: { init: CustShow; others: CustShow[]; slides: SlideT[]; onOk: (v: CustShow) => void; onClose: () => void }) {
  const [name, setName] = useState(p.init.name), [ids, setIds] = useState(() => p.init.ids.filter((id) => p.slides.some((s) => s.id === id)));
  const [on, setOn] = useState<Set<string>>(new Set()), [at, setAt] = useState(-1);
  const dup = p.others.some((x) => x.name.toLowerCase() === name.trim().toLowerCase());
  const mv = (d: -1 | 1) => { const j = at + d; if (at < 0 || j < 0 || j >= ids.length) return; const v = [...ids]; [v[at], v[j]] = [v[j], v[at]]; setIds(v); setAt(j); };
  const label = (s: SlideT) => { const i = p.slides.indexOf(s) + 1, t = titleOf(s); return <>{s.hidden ? `(${i})` : `${i}.`} {t ? raw(t) : 'Trang không có tiêu đề'}</>; };
  return (
    <Dialog title="Định nghĩa trình chiếu tùy chỉnh" width={640} onClose={p.onClose} footer={<><button className="btn primary" disabled={!name.trim() || dup || !ids.length} onClick={() => p.onOk({ name: name.trim(), ids })}>OK</button><button className="btn" onClick={p.onClose}>Hủy</button></>}>
      <label className="field">Tên bản trình chiếu<input autoFocus value={name} aria-label="Tên bản trình chiếu" onChange={(e) => setName(e.target.value)} /></label>
      {dup && <div className="cshow-err">Đã có bản trình chiếu tên này.</div>}
      <div className="cdef">
        <div><b>Trang trong bài</b><div className="cshow-list" aria-label="Trang trong bài">
          {p.slides.map((s) => <label key={s.id} className="cdef-row"><input type="checkbox" checked={on.has(s.id)} onChange={() => setOn((o) => { const v = new Set(o); if (!v.delete(s.id)) v.add(s.id); return v; })} /><span>{label(s)}</span></label>)}</div></div>
        <button className="btn cdef-add" disabled={!on.size} onClick={() => { const add = p.slides.filter((s) => on.has(s.id)).map((s) => s.id), k = at < 0 ? ids.length : at + 1; setIds([...ids.slice(0, k), ...add, ...ids.slice(k)]); if (at >= 0) setAt(at + add.length); setOn(new Set()); }}>Thêm ›</button>
        <div><b>Trang sẽ chiếu</b><div className="cshow-list" role="listbox" aria-label="Trang sẽ chiếu">
          {ids.map((id, i) => <div key={i} role="option" aria-selected={i === at} className={i === at ? 'on' : ''} onClick={() => setAt(i)}><span>{label(p.slides.find((s) => s.id === id)!)}</span></div>)}</div></div>
        <div className="cdef-ord">
          <button className="btn" aria-label="Chuyển lên" title="Chuyển lên" disabled={at <= 0} onClick={() => mv(-1)}><ChevronUp size={16} /></button>
          <button className="btn" aria-label="Bỏ khỏi danh sách" title="Bỏ khỏi danh sách" disabled={at < 0} onClick={() => { const v = ids.filter((_, i) => i !== at); setIds(v); setAt(Math.min(at, v.length - 1)); }}><X size={16} /></button>
          <button className="btn" aria-label="Chuyển xuống" title="Chuyển xuống" disabled={at < 0 || at >= ids.length - 1} onClick={() => mv(1)}><ChevronDown size={16} /></button>
        </div>
      </div>
    </Dialog>);
}
