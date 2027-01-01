/* L9 (P2): hộp thoại So sánh tài liệu / Kết hợp tài liệu như Word */
import { raw } from '../../i18n/raw';
import { useState } from 'react';
import { ArrowLeftRight, FolderOpen } from 'lucide-react';
import { Dialog } from '../../shell/ui';
import { FT, openFile } from '../../shell/files';
import { readDocx } from './docx-read';
import type { DocxFile } from './docx-common';
import type { CmpLevel } from './compare';

export type CmpSrc = { kind: 'cur' } | { kind: 'file'; name: string; file: DocxFile };
export interface CmpChoice { orig: CmpSrc; rev: CmpSrc; author: string; level: CmpLevel }

export function CompareDialog(p: { mode: 'compare' | 'combine'; curName: string; me: string; onClose: () => void; onOk: (c: CmpChoice) => void; notify: (m: string) => void }) {
  const [orig, setOrig] = useState<CmpSrc | null>(p.mode === 'compare' ? { kind: 'cur' } : { kind: 'cur' });
  const [rev, setRev] = useState<CmpSrc | null>(null);
  const [author, setAuthor] = useState(p.me);
  const [level, setLevel] = useState<CmpLevel>('word');
  const [busy, setBusy] = useState(false);
  const browse = async (set: (s: CmpSrc) => void) => {
    const f = await openFile([FT.docx]);
    if (!f) return;
    setBusy(true);
    try { set({ kind: 'file', name: f.name, file: await readDocx(f.data) }); }
    catch (e) { p.notify(`Không đọc được ${f.name}: ${(e as Error).message}`); }
    finally { setBusy(false); }
  };
  const label = (s: CmpSrc | null) => (!s ? '' : s.kind === 'cur' ? `${p.curName} (tài liệu đang mở)` : s.name);
  const row = (title: string, aria: string, s: CmpSrc | null, set: (s: CmpSrc) => void) => (
    <>
      <label>{title}</label>
      <div className="cmp-src">
        <select aria-label={aria} value={s ? (s.kind === 'cur' ? 'cur' : 'file') : ''} onChange={(e) => { if (e.target.value === 'cur') set({ kind: 'cur' }); else if (e.target.value === 'browse') void browse(set); }}>
          {!s && <option value="">(chọn tài liệu)</option>}
          <option value="cur">{raw(p.curName)} (tài liệu đang mở)</option>
          {s?.kind === 'file' && <option value="file">{raw(s.name)}</option>}
          <option value="browse">Duyệt tìm…</option>
        </select>
        <button className="btn icon" title="Duyệt tìm tệp DOCX" aria-label={`Duyệt tìm ${aria.toLowerCase()}`} onClick={() => void browse(set)}><FolderOpen size={15} /></button>
      </div>
    </>
  );
  const same = !!orig && !!rev && orig.kind === 'cur' && rev.kind === 'cur';
  const ok = !!orig && !!rev && !same && !busy && author.trim();
  return (
    <Dialog title={p.mode === 'compare' ? 'So sánh tài liệu' : 'Kết hợp tài liệu'} onClose={p.onClose} width={560} footer={<><button className="btn" onClick={p.onClose}>Hủy</button><button className="btn primary" disabled={!ok} onClick={() => ok && p.onOk({ orig: orig!, rev: rev!, author: author.trim(), level })}>OK</button></>}>
      <div className="cmp-form">
        {row('Tài liệu gốc', 'Tài liệu gốc', orig, setOrig)}
        <span />
        <button className="btn sm" style={{ justifySelf: 'start' }} title="Đổi chỗ tài liệu gốc và tài liệu đã sửa" onClick={() => { const o = orig; setOrig(rev); setRev(o); }}><ArrowLeftRight size={14} /> Đổi chỗ</button>
        {row('Tài liệu đã sửa', 'Tài liệu đã sửa', rev, setRev)}
        <label>{p.mode === 'compare' ? 'Ghi nhãn thay đổi là' : 'Ghi nhãn thay đổi chưa đánh dấu là'}</label>
        <input aria-label="Ghi nhãn thay đổi" value={author} onChange={(e) => setAuthor(e.target.value)} />
        <label>Hiện thay đổi ở mức</label>
        <div className="row gap">
          <label className="check"><input type="radio" checked={level === 'word'} onChange={() => setLevel('word')} /> Theo từ</label>
          <label className="check"><input type="radio" checked={level === 'char'} onChange={() => setLevel('char')} /> Theo ký tự</label>
        </div>
      </div>
      {same && <div className="err small">Hai tài liệu phải khác nhau.</div>}
      <p className="muted small">
        {p.mode === 'compare'
          ? 'Kết quả mở ở tài liệu mới: chữ thêm gạch chân, chữ bỏ gạch ngang (thay đổi đã theo dõi sẵn trong hai tài liệu được coi như đã chấp nhận). Dùng Chấp nhận/Từ chối ở tab Xem lại.'
          : 'Kết quả mở ở tài liệu mới: giữ thay đổi đã theo dõi của cả hai tài liệu (đúng tên người sửa), phần khác nhau chưa đánh dấu ghi theo tên ở trên.'}
        {label(orig) && label(rev) && !same ? ` Gốc: ${label(orig)} · Đã sửa: ${label(rev)}.` : ''}
      </p>
    </Dialog>
  );
}
