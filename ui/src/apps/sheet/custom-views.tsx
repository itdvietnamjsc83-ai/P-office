/* L10 (P2): Xem › Dạng xem tùy chỉnh như Excel – danh sách dạng xem (Hiện, Đóng, Thêm…, Xóa) và hộp Thêm dạng xem
   (Tên, Bao gồm: Thiết đặt in; Hàng, cột ẩn và thiết đặt lọc). */
import { raw } from '../../i18n/raw';
import { useState } from 'react';
import { Dialog, askChoice } from '../../shell/ui';
import type { CustomView } from './model';

export function CustomViewsDialog(p: { views: CustomView[]; onShow: (v: CustomView) => void; onAdd: (name: string, print: boolean, hidden: boolean) => void; onDelete: (guid: string) => void; onClose: () => void }) {
  const [sel, setSel] = useState<string | null>(p.views[0]?.guid ?? null);
  const [adding, setAdding] = useState(false);
  const cur = p.views.find((v) => v.guid === sel) ?? null;
  const del = async () => {
    if (!cur) return;
    if ((await askChoice(`Xóa dạng xem “${cur.name}”?`, [{ id: 'yes', label: 'Có', primary: true }, { id: 'no', label: 'Không' }], 'Dạng xem tùy chỉnh')) !== 'yes') return;
    const i = p.views.indexOf(cur);
    p.onDelete(cur.guid);
    const rest = p.views.filter((v) => v !== cur);
    setSel(rest[Math.min(i, rest.length - 1)]?.guid ?? null);
  };
  if (adding) return <AddViewDialog names={p.views.map((v) => v.name)} onClose={() => setAdding(false)} onOk={(n, pr, h) => { setAdding(false); p.onAdd(n, pr, h); }} />;
  return (
    <Dialog title="Dạng xem tùy chỉnh" onClose={p.onClose} width={440}>
      <div className="cv-wrap">
        <div>
          <label className="small">Dạng xem:</label>
          <div className="bib-list cv-list" role="listbox" aria-label="Dạng xem" onKeyDown={(e) => { if (e.key === 'Enter' && cur) p.onShow(cur); }}>
            {p.views.map((v) => (
              <button key={v.guid} role="option" aria-selected={v.guid === sel} className={v.guid === sel ? 'on' : ''} onClick={() => setSel(v.guid)} onDoubleClick={() => p.onShow(v)}>{raw(v.name)}</button>
            ))}
            {!p.views.length && <p className="muted small" style={{ padding: 6 }}>Chưa có dạng xem nào. Bấm Thêm… để lưu cách hiển thị hiện tại.</p>}
          </div>
        </div>
        <div className="cv-btns">
          <button className="btn primary" disabled={!cur} onClick={() => cur && p.onShow(cur)}>Hiện</button>
          <button className="btn" onClick={p.onClose}>Đóng</button>
          <button className="btn" onClick={() => setAdding(true)}>Thêm…</button>
          <button className="btn" disabled={!cur} onClick={() => void del()}>Xóa</button>
        </div>
      </div>
      {cur && <p className="muted small">Gồm: thiết đặt hiển thị (thu phóng, cố định ngăn, vùng chọn, đường lưới){cur.print ? ', thiết đặt in' : ''}{cur.hidden ? ', hàng/cột ẩn và lọc' : ''}. Trang hiện hành: {raw(cur.active)}.</p>}
    </Dialog>
  );
}

function AddViewDialog(p: { names: string[]; onClose: () => void; onOk: (name: string, print: boolean, hidden: boolean) => void }) {
  const [name, setName] = useState('');
  const [print, setPrint] = useState(true);
  const [hidden, setHidden] = useState(true);
  const ok = async () => {
    const n = name.trim(); if (!n) return;
    if (p.names.includes(n) && (await askChoice(`Đã có dạng xem tên “${n}”. Bạn có muốn thay thế không?`, [{ id: 'yes', label: 'Có', primary: true }, { id: 'no', label: 'Không' }], 'Thêm dạng xem')) !== 'yes') return;
    p.onOk(n, print, hidden);
  };
  return (
    <Dialog title="Thêm dạng xem" onClose={p.onClose} width={360} footer={<><button className="btn" onClick={p.onClose}>Hủy</button><button className="btn primary" disabled={!name.trim()} onClick={() => void ok()}>OK</button></>}>
      <div className="col gap">
        <label className="small">Tên:</label>
        <input aria-label="Tên dạng xem" autoFocus value={name} onChange={(e) => setName(e.target.value)} onKeyDown={(e) => { if (e.key === 'Enter') void ok(); }} />
        <fieldset className="cv-inc"><legend className="small">Bao gồm trong dạng xem</legend>
          <label className="check"><input type="checkbox" checked={print} onChange={(e) => setPrint(e.target.checked)} /> Thiết đặt in</label>
          <label className="check"><input type="checkbox" checked={hidden} onChange={(e) => setHidden(e.target.checked)} /> Hàng, cột ẩn và thiết đặt lọc</label>
        </fieldset>
      </div>
    </Dialog>
  );
}
