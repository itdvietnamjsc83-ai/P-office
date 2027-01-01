/* Dữ liệu › Sửa liên kết: các tệp mà công thức của sổ lấy số liệu (S92). */
import { useState } from 'react';
import { Dialog } from '../../shell/ui';
import { raw } from '../../i18n/raw';
import type { ExtBook } from './ext-links';

export function ExtLinksDialog({ list, used, onClose, onUpdate, onChange, onBreak }: { list: ExtBook[]; used: (n: number) => number; onClose: () => void; onUpdate: (n: number) => void; onChange: (n: number) => void; onBreak: (n: number) => void }) {
  const rows = list.map((x, i) => ({ x, n: i + 1, k: used(i + 1) })).filter((q) => q.k || (q.x.rid && !q.x.gone)), [at, setAt] = useState(rows[0]?.n ?? 0), cur = rows.find((q) => q.n === at) ?? rows[0];
  return (
    <Dialog title="Sửa liên kết" width={640} onClose={onClose} footer={<button className="btn" onClick={onClose}>Đóng</button>}>
      {!rows.length ? <div>Sổ này chưa lấy số liệu từ tệp nào khác. Gõ dấu = vào một ô, rồi bấm sang ô của tệp đang mở ở cửa sổ hay tab khác để tạo liên kết.</div> : (
        <div className="ext-links">
          <table><thead><tr><th>Tệp nguồn</th><th>Số ô dùng</th><th>Tình trạng</th></tr></thead>
            <tbody>{rows.map(({ x, n, k }) => <tr key={n} className={n === cur.n ? 'on' : ''} onClick={() => setAt(n)}><td title={x.target}>{raw(x.name)}</td><td>{k}</td><td>{x.live ? 'Đang mở, tự cập nhật' : 'Đang đóng, dùng giá trị lưu lần cuối'}</td></tr>)}</tbody></table>
          <div className="ext-btns">
            <button className="btn" onClick={() => onUpdate(cur.n)}>Cập nhật giá trị</button>
            <button className="btn" onClick={() => onChange(cur.n)}>Đổi tệp nguồn…</button>
            <button className="btn" title="Các công thức lấy số liệu từ tệp này thành giá trị đang hiện" onClick={() => onBreak(cur.n)}>Ngắt liên kết</button>
          </div>
        </div>
      )}
    </Dialog>
  );
}
