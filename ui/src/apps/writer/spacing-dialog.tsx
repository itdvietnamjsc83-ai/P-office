/* Thiết kế › Giãn đoạn › Tùy chỉnh: nhập khoảng cách trước, sau và giãn dòng cho toàn bộ tài liệu */
import { useState } from 'react';
import { Dialog } from '../../shell/ui';
import { lhCss } from './lineh';

const num = (v: string) => { const n = parseFloat(v.replace(',', '.')); return Number.isFinite(n) ? n : NaN; };
const vn = (n: number) => String(Math.round(n * 100) / 100).replace('.', ',');
export function SpacingDialog(p: { init: { before: number; after: number; ls: number }; onClose: () => void; onApply: (v: { before: number; after: number; ls: number }) => void }) {
  const [b, setB] = useState(vn(p.init.before)), [a, setA] = useState(vn(p.init.after)), [l, setL] = useState(vn(p.init.ls));
  const v = { before: num(b), after: num(a), ls: num(l) };
  const err = !(v.before >= 0 && v.before <= 1584) || !(v.after >= 0 && v.after <= 1584) ? 'Khoảng cách trước, sau từ 0 đến 1584 pt.' : !(v.ls >= 0.06 && v.ls <= 132) ? 'Giãn dòng từ 0,06 đến 132.' : '';
  /** co hoặc giãn cả ba thông số theo tỉ lệ */
  const scale = (k: number) => { if (err) return; setB(vn(v.before * k)); setA(vn(v.after * k)); setL(vn(Math.max(0.06, v.ls * k))); };
  const field = (label: string, val: string, set: (s: string) => void, step: number) => (
    <label className="field">{label}<input value={val} inputMode="decimal" onChange={(e) => set(e.target.value)} onKeyDown={(e) => { if (e.key !== 'ArrowUp' && e.key !== 'ArrowDown') return; e.preventDefault(); const n = num(val); if (Number.isFinite(n)) set(vn(Math.max(0, n + (e.key === 'ArrowUp' ? step : -step)))); }} /></label>
  );
  return (
    <Dialog title="Tùy chỉnh giãn đoạn" onClose={p.onClose} width={460} footer={<><button className="btn" onClick={p.onClose}>Hủy</button><button className="btn primary" disabled={!!err} onClick={() => p.onApply(v)}>OK</button></>}>
      <div className="form-grid ps-grid">{field('Trước đoạn (pt)', b, setB, 1)}{field('Sau đoạn (pt)', a, setA, 1)}{field('Giãn dòng (lần)', l, setL, 0.05)}</div>
      <div className="ps-scale"><button className="btn" disabled={!!err} onClick={() => scale(0.9)}>Thu hẹp 10%</button><button className="btn" disabled={!!err} onClick={() => scale(1.1)}>Giãn rộng 10%</button></div>
      {err ? <p className="ps-err">{err}</p> : (
        <div className="ps-prev">{['Đoạn thứ nhất cho thấy khoảng cách giữa các dòng khi chữ dài phải xuống dòng.', 'Đoạn thứ hai cho thấy khoảng cách trước và sau đoạn theo thông số đang nhập.', 'Đoạn thứ ba.'].map((t) => <p key={t} style={{ margin: `${v.before}pt 0 ${v.after}pt`, lineHeight: lhCss(v.ls) }}>{t}</p>)}</div>
      )}
      <p className="ps-note">Áp dụng cho mọi đoạn thường trong tài liệu. Tiêu đề, chú thích, mục lục và chữ trong bảng giữ khoảng cách riêng.</p>
    </Dialog>
  );
}
