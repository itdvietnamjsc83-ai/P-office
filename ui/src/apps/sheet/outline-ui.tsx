/* Dữ liệu › Phân cấp: biểu tượng, hộp Thiết lập phân cấp, hộp hỏi nhóm theo hàng hay cột (S90). */
import { useState, type ReactNode } from 'react';
import type { LucideIcon } from 'lucide-react';
import { Dialog } from '../../shell/ui';

const ic = (body: ReactNode) => (function OlIcon({ size = 24, strokeWidth = 1.4 }: { size?: number | string; strokeWidth?: number | string }) {
  return <svg className="lucide" width={size} height={size} viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth={strokeWidth} strokeLinecap="round" strokeLinejoin="round" aria-hidden>{body}</svg>;
}) as unknown as LucideIcon;
const rows = <><rect x="10" y="3.5" width="11" height="17" rx="1" /><path d="M10 9.2h11M10 14.8h11" /></>, brace = <path d="M7 5H3.5v14H7" />;
/** hàng được gom bằng ngoặc, mũi tên vào trong */
export const OlGroupIcon = ic(<>{rows}{brace}<path d="M12.5 12h6M16.3 9.9l2.2 2.1-2.2 2.1" stroke="var(--acc, #107c6c)" strokeWidth="1.8" /></>);
export const OlUngroupIcon = ic(<>{rows}<path d="M7 5H3.5v4.5M3.5 14.5V19H7" /><path d="M18.5 12h-6M14.7 9.9L12.5 12l2.2 2.1" stroke="var(--acc, #107c6c)" strokeWidth="1.8" /></>);
export const OlAutoIcon = ic(<>{rows}{brace}<path d="M15.5 9l.9 2.1 2.1.9-2.1.9-.9 2.1-.9-2.1-2.1-.9 2.1-.9z" stroke="var(--acc, #107c6c)" /></>);
export const OlSubtotalIcon = ic(<><path d="M9 4H3.5M9 9H3.5M9 14H3.5" /><rect x="2.5" y="17" width="19" height="4" rx="1" fill="var(--acc, #107c6c)" fillOpacity=".25" /><path d="M20.5 5V3.5h-8l4 4.5-4 4.5h8V11" /></>);
export const OlShowIcon = ic(<><rect x="2.5" y="8" width="8" height="8" rx="1" /><path d="M6.5 10v4M4.5 12h4" stroke="var(--acc, #107c6c)" strokeWidth="1.8" /><path d="M14 5h7.5M14 9.7h7.5M14 14.3h7.5M14 19h7.5" /></>);
export const OlHideIcon = ic(<><rect x="2.5" y="8" width="8" height="8" rx="1" /><path d="M4.5 12h4" stroke="var(--acc, #107c6c)" strokeWidth="1.8" /><path d="M14 12h7.5" /></>);

export function OutlineDialog({ above, left, onClose, onApply, onAuto }: { above: boolean; left: boolean; onClose: () => void; onApply: (above: boolean, left: boolean) => void; onAuto: (above: boolean, left: boolean) => void }) {
  const [below, setBelow] = useState(!above), [right, setRight] = useState(!left);
  return (
    <Dialog title="Thiết lập phân cấp" width={380} onClose={onClose} footer={<><button className="btn" title="Tạo nhóm từ các hàng tổng có công thức SUM, SUBTOTAL" onClick={() => onAuto(!below, !right)}>Tạo tự động</button><button className="btn primary" onClick={() => onApply(!below, !right)}>OK</button><button className="btn" onClick={onClose}>Hủy</button></>}>
      <div style={{ marginBottom: 8 }}>Vị trí của hàng, cột tổng:</div>
      <label className="chk"><input type="checkbox" checked={below} onChange={(e) => setBelow(e.target.checked)} /> Hàng tổng nằm dưới các hàng chi tiết</label>
      <label className="chk"><input type="checkbox" checked={right} onChange={(e) => setRight(e.target.checked)} /> Cột tổng nằm bên phải các cột chi tiết</label>
    </Dialog>
  );
}
export function RowsColsDialog({ title, onClose, onApply }: { title: string; onClose: () => void; onApply: (cols: boolean) => void }) {
  const [cols, setCols] = useState(false);
  return (
    <Dialog title={title} width={280} onClose={onClose} footer={<><button className="btn primary" autoFocus onClick={() => onApply(cols)}>OK</button><button className="btn" onClick={onClose}>Hủy</button></>}>
      <label className="chk"><input type="radio" name="olrc" checked={!cols} onChange={() => setCols(false)} /> Theo hàng</label>
      <label className="chk"><input type="radio" name="olrc" checked={cols} onChange={() => setCols(true)} /> Theo cột</label>
    </Dialog>
  );
}
