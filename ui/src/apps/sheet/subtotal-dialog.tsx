/* Hộp thoại Tổng phụ – bố cục như Excel cho Windows (Dữ liệu › Phân cấp › Tổng phụ) */
import { raw } from '../../i18n/raw';
import { useState } from 'react';
import { Dialog } from '../../shell/ui';
import { SUB_FNS, type SubOpts } from './subtotal';

export function SubtotalDialog(p: { heads: { c: number; name: string }[]; init: SubOpts; hasSubs: boolean; onClose: () => void; onOk: (o: SubOpts) => void; onRemove: () => void }) {
  const [o, setO] = useState<SubOpts>(p.init);
  const set = (x: Partial<SubOpts>) => setO((v) => ({ ...v, ...x }));
  const toggleCol = (c: number) => set({ cols: o.cols.includes(c) ? o.cols.filter((x) => x !== c) : [...o.cols, c].sort((a, b) => a - b) });
  return (
    <Dialog title="Tổng phụ" onClose={p.onClose} width={360}
      footer={<>
        <button className="btn" style={{ marginRight: 'auto' }} disabled={!p.hasSubs} onClick={p.onRemove} title="Xóa mọi hàng tổng phụ, phân cấp và ngắt trang của danh sách">Xóa tất cả</button>
        <button className="btn" onClick={p.onClose}>Hủy</button>
        <button className="btn primary" disabled={!o.cols.length} onClick={() => p.onOk(o)}>Đồng ý</button>
      </>}>
      <div className="sub-dlg" style={{ display: 'grid', gap: 8 }}>
        <label className="field">Tại mỗi thay đổi trong:
          <select aria-label="Tại mỗi thay đổi trong" value={o.by} onChange={(e) => set({ by: +e.target.value })}>
            {p.heads.map((h) => <option key={h.c} value={h.c}>{raw(h.name)}</option>)}
          </select>
        </label>
        <label className="field">Dùng hàm:
          <select aria-label="Dùng hàm" value={o.code} onChange={(e) => set({ code: +e.target.value })}>
            {SUB_FNS.map((f) => <option key={f.code} value={f.code}>{f.name}</option>)}
          </select>
        </label>
        <div className="field">Thêm tổng phụ vào:
          <div role="group" aria-label="Thêm tổng phụ vào" style={{ border: '1px solid var(--line)', borderRadius: 4, maxHeight: 132, overflowY: 'auto', padding: '4px 8px', display: 'grid', gap: 3 }}>
            {p.heads.map((h) => <label key={h.c} className="chk"><input type="checkbox" checked={o.cols.includes(h.c)} onChange={() => toggleCol(h.c)} />{raw(h.name)}</label>)}
          </div>
        </div>
        <label className="chk"><input type="checkbox" checked={o.replace} onChange={(e) => set({ replace: e.target.checked })} />Thay tổng phụ hiện tại</label>
        <label className="chk"><input type="checkbox" checked={o.pageBreak} onChange={(e) => set({ pageBreak: e.target.checked })} />Ngắt trang giữa các nhóm</label>
        <label className="chk"><input type="checkbox" checked={o.below} onChange={(e) => set({ below: e.target.checked })} />Tổng ở dưới dữ liệu</label>
      </div>
    </Dialog>
  );
}
