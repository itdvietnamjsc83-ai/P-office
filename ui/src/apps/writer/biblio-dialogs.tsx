/* L8 (P2): hộp thoại Trích dẫn như Word – Tạo/Sửa nguồn, Quản lý nguồn (Danh sách chính ↔ Danh sách hiện tại), Sửa trích dẫn */
import { useMemo, useState } from 'react';
import { Dialog } from '../../shell/ui';
import {
  BIB_TYPES, FIELD_LABEL, authorsText, citeOrder, citeText, entryHtml, isPlaceholder, makeTag, newGuid, parseAuthors, sourceLabel,
  type BibField, type BibSource, type BibStyle, type BibType, type CiteRef,
} from './biblio';

/** Tạo nguồn / Sửa nguồn: loại nguồn, tác giả (hoặc tổ chức), các trường theo loại, tên thẻ */
export function SourceDialog(p: { init?: BibSource; used: Set<string>; onClose: () => void; onOk: (s: BibSource) => void }) {
  const edit = !!p.init && !isPlaceholder(p.init);
  const [s, setS] = useState<BibSource>(() => p.init ? { ...p.init } : { tag: '', type: 'Book', authors: [], title: '' });
  const [auText, setAuText] = useState(() => authorsText(p.init?.authors ?? []));
  const [corp, setCorp] = useState(!!p.init?.corporate);
  const [tagTouched, setTagTouched] = useState(!!p.init);
  const used = useMemo(() => { const u = new Set(p.used); if (p.init) u.delete(p.init.tag); return u; }, [p.used, p.init]);
  const cur: BibSource = { ...s, authors: corp ? [] : parseAuthors(auText), corporate: corp ? (s.corporate ?? '').trim() || undefined : undefined };
  const tag = tagTouched ? s.tag : makeTag(cur, used);
  const fields = BIB_TYPES.find((t) => t.id === s.type)!.fields;
  const set = (f: BibField, v: string) => setS((x) => ({ ...x, [f]: v || undefined, ...(f === 'title' ? { title: v } : {}) }));
  const dup = used.has(tag.trim());
  const ok = () => { if (!tag.trim() || dup) return; p.onOk({ ...cur, tag: tag.trim(), guid: cur.guid ?? newGuid() }); };
  return (
    <Dialog title={edit ? 'Sửa nguồn' : 'Tạo nguồn'} onClose={p.onClose} width={560} footer={<><button className="btn" onClick={p.onClose}>Hủy</button><button className="btn primary" disabled={!tag.trim() || dup} onClick={ok}>OK</button></>}>
      <div className="bib-form">
        <label>Loại nguồn</label>
        <select aria-label="Loại nguồn" value={s.type} onChange={(e) => setS((x) => ({ ...x, type: e.target.value as BibType }))}>{BIB_TYPES.map((t) => <option key={t.id} value={t.id}>{t.label}</option>)}</select>
        <label>{corp ? 'Tổ chức tác giả' : 'Tác giả'}</label>
        <div>
          {corp
            ? <input aria-label="Tổ chức tác giả" value={s.corporate ?? ''} onChange={(e) => setS((x) => ({ ...x, corporate: e.target.value }))} />
            : <input aria-label="Tác giả" value={auText} placeholder="Họ, Tên đệm và tên; Họ, Tên… (vd. Nguyễn, Văn An; Trần, Thị Bình)" onChange={(e) => setAuText(e.target.value)} />}
          <label className="check small"><input type="checkbox" checked={corp} onChange={(e) => setCorp(e.target.checked)} /> Tác giả là tổ chức</label>
        </div>
        {fields.map((f) => (
          <FieldRow key={f} label={FIELD_LABEL[f]} value={(s as unknown as Record<string, string | undefined>)[f] ?? ''} onChange={(v) => set(f, v)} />
        ))}
        <label>Tên thẻ</label>
        <div><input aria-label="Tên thẻ" value={tag} onChange={(e) => { setTagTouched(true); setS((x) => ({ ...x, tag: e.target.value.replace(/\s/g, '') })); }} />{dup && <div className="err small">Tên thẻ đã có trong danh sách nguồn.</div>}</div>
      </div>
      <p className="muted small">Ví dụ trích dẫn (APA): {citeText({ tags: [tag] }, new Map([[tag, { ...cur, tag }]]), 'APA', new Map())}</p>
    </Dialog>
  );
}
function FieldRow(p: { label: string; value: string; onChange: (v: string) => void }) {
  return <><label>{p.label}</label><input aria-label={p.label} value={p.value} onChange={(e) => p.onChange(e.target.value)} /></>;
}

/** Quản lý nguồn: Danh sách chính (mọi tài liệu) ↔ Danh sách hiện tại (tài liệu này), như Source Manager của Word */
export function SourceManager(p: {
  current: BibSource[]; master: BibSource[]; style: BibStyle; cited: Set<string>;
  onClose: () => void; onApply: (current: BibSource[], master: BibSource[]) => void;
}) {
  const [cur, setCur] = useState(p.current);
  const [mas, setMas] = useState(p.master);
  const [q, setQ] = useState('');
  const [sel, setSel] = useState<{ side: 'm' | 'c'; tag: string } | null>(null);
  const [edit, setEdit] = useState<null | { side: 'm' | 'c'; src?: BibSource }>(null);
  const match = (s: BibSource) => !q.trim() || sourceLabel(s).toLocaleLowerCase('vi').includes(q.trim().toLocaleLowerCase('vi'));
  const selSrc = sel ? (sel.side === 'm' ? mas : cur).find((x) => x.tag === sel.tag) : undefined;
  const copy = (to: 'm' | 'c') => {
    if (!selSrc) return;
    const [list, setList] = to === 'c' ? [cur, setCur] : [mas, setMas];
    const i = list.findIndex((x) => x.tag === selSrc.tag || (!!x.guid && x.guid === selSrc.guid));
    setList(i >= 0 ? list.map((x, k) => (k === i ? { ...selSrc } : x)) : [...list, { ...selSrc }]);
  };
  const del = () => {
    if (!sel) return;
    if (sel.side === 'c' && p.cited.has(sel.tag)) return; // nguồn đang được trích dẫn: Word không cho xóa
    if (sel.side === 'c') setCur(cur.filter((x) => x.tag !== sel.tag)); else setMas(mas.filter((x) => x.tag !== sel.tag));
    setSel(null);
  };
  const ord = citeOrder([], cur);
  const list = (side: 'm' | 'c') => {
    const l = (side === 'm' ? mas : cur).filter(match);
    return (
      <div className="bib-list" role="listbox" aria-label={side === 'm' ? 'Danh sách chính' : 'Danh sách hiện tại'}>
        {l.map((s) => (
          <button key={s.tag} role="option" aria-selected={sel?.side === side && sel.tag === s.tag} className={sel?.side === side && sel.tag === s.tag ? 'on' : ''} onClick={() => setSel({ side, tag: s.tag })} onDoubleClick={() => setEdit({ side, src: s })}>
            {side === 'c' && <span className="bib-mark" title={p.cited.has(s.tag) ? 'Đã trích dẫn' : isPlaceholder(s) ? 'Chỗ giữ chỗ' : ''}>{p.cited.has(s.tag) ? '✓' : isPlaceholder(s) ? '?' : ''}</span>}
            {sourceLabel(s)}
          </button>
        ))}
        {!l.length && <span className="muted small">(trống)</span>}
      </div>
    );
  };
  const usedOf = (side: 'm' | 'c') => new Set((side === 'm' ? mas : cur).map((x) => x.tag));
  return (
    <Dialog title="Quản lý nguồn" onClose={p.onClose} width={820} footer={<><button className="btn" onClick={p.onClose}>Hủy</button><button className="btn primary" onClick={() => p.onApply(cur, mas)}>Đóng</button></>}>
      <label className="row gap">Tìm: <input aria-label="Tìm nguồn" value={q} style={{ flex: 1 }} onChange={(e) => setQ(e.target.value)} placeholder="Tác giả, tiêu đề, năm…" /></label>
      <div className="bib-mgr">
        <div><div className="small b">Danh sách chính (dùng cho mọi tài liệu)</div>{list('m')}</div>
        <div className="bib-mid">
          <button className="btn" disabled={sel?.side !== 'm'} onClick={() => copy('c')}>Sao chép →</button>
          <button className="btn" disabled={sel?.side !== 'c'} onClick={() => copy('m')}>← Sao chép</button>
          <button className="btn" disabled={!sel || (sel.side === 'c' && p.cited.has(sel.tag))} title={sel?.side === 'c' && p.cited.has(sel.tag) ? 'Nguồn đang được trích dẫn trong tài liệu – xóa trích dẫn trước' : ''} onClick={del}>Xóa</button>
          <button className="btn" disabled={!selSrc} onClick={() => sel && setEdit({ side: sel.side, src: selSrc })}>Sửa…</button>
          <button className="btn" onClick={() => setEdit({ side: 'c' })}>Mới…</button>
        </div>
        <div><div className="small b">Danh sách hiện tại (tài liệu này)</div>{list('c')}<div className="muted small">✓ nguồn đã trích dẫn · ? chỗ giữ chỗ</div></div>
      </div>
      <div className="bib-prev">
        <div className="small b">Xem trước ({p.style}):</div>
        {selSrc ? <>
          <div>Trích dẫn: {citeText({ tags: [selSrc.tag] }, new Map([[selSrc.tag, selSrc]]), p.style, ord)}</div>
          <div>Tài liệu tham khảo: <span dangerouslySetInnerHTML={{ __html: entryHtml(selSrc, p.style, ord.get(selSrc.tag) ?? 1) }} /></div>
        </> : <span className="muted small">Chọn một nguồn để xem trước.</span>}
      </div>
      {edit && (
        <SourceDialog
          init={edit.src}
          used={usedOf(edit.side)}
          onClose={() => setEdit(null)}
          onOk={(src) => {
            const side = edit.side;
            const [l, setL] = side === 'c' ? [cur, setCur] : [mas, setMas];
            if (edit.src) setL(l.map((x) => (x.tag === edit.src!.tag ? src : x))); else setL([...l, src]);
            // nguồn mới tạo ở Danh sách hiện tại cũng vào Danh sách chính (như Word)
            if (!edit.src && side === 'c') setMas((m) => (m.some((x) => x.tag === src.tag) ? m : [...m, src]));
            setSel({ side, tag: src.tag }); setEdit(null);
          }}
        />
      )}
    </Dialog>
  );
}

/** Sửa trích dẫn: thêm số trang, bỏ tác giả/năm/tiêu đề (như Edit Citation của Word) */
export function CiteEditDialog(p: { init: CiteRef; onClose: () => void; onOk: (r: CiteRef) => void }) {
  const [r, setR] = useState<CiteRef>(p.init);
  return (
    <Dialog title="Sửa trích dẫn" onClose={p.onClose} width={380} footer={<><button className="btn" onClick={p.onClose}>Hủy</button><button className="btn primary" onClick={() => p.onOk(r)}>OK</button></>}>
      <label className="row gap">Trang: <input aria-label="Trang" value={r.pages ?? ''} style={{ flex: 1 }} onChange={(e) => setR({ ...r, pages: e.target.value || undefined })} /></label>
      <div className="small b" style={{ marginTop: 10 }}>Không hiện</div>
      <label className="check"><input type="checkbox" checked={!!r.noAuthor} onChange={(e) => setR({ ...r, noAuthor: e.target.checked || undefined })} /> Tác giả</label>
      <label className="check"><input type="checkbox" checked={!!r.noYear} onChange={(e) => setR({ ...r, noYear: e.target.checked || undefined })} /> Năm</label>
      <label className="check"><input type="checkbox" checked={!!r.noTitle} onChange={(e) => setR({ ...r, noTitle: e.target.checked || undefined })} /> Tiêu đề</label>
    </Dialog>
  );
}

/** Thêm chỗ giữ chỗ mới: trích dẫn tạm, điền thông tin nguồn sau (Quản lý nguồn › Sửa) */
export function PlaceholderDialog(p: { used: Set<string>; onClose: () => void; onOk: (tag: string) => void }) {
  const [v, setV] = useState(() => { let k = 1; while (p.used.has('ChoGiuCho' + k)) k++; return 'ChoGiuCho' + k; });
  const t = v.replace(/\s/g, '');
  const dup = p.used.has(t);
  return (
    <Dialog title="Tên chỗ giữ chỗ" onClose={p.onClose} width={380} footer={<><button className="btn" onClick={p.onClose}>Hủy</button><button className="btn primary" disabled={!t || dup} onClick={() => p.onOk(t)}>OK</button></>}>
      <p className="small">Nhập tên thẻ của chỗ giữ chỗ. Có thể điền thông tin nguồn sau ở Quản lý nguồn.</p>
      <input aria-label="Tên chỗ giữ chỗ" autoFocus value={v} style={{ width: '100%' }} onChange={(e) => setV(e.target.value)} onKeyDown={(e) => { if (e.key === 'Enter' && t && !dup) p.onOk(t); }} />
      {dup && <div className="err small">Tên đã có trong danh sách nguồn.</div>}
    </Dialog>
  );
}
