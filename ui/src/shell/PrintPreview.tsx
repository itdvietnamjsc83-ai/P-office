import { useState } from 'react';
import { PX_PER_MM } from './print';

/** Bản xem trước khi in dùng chung: dựng các trang HTML đúng tỷ lệ giấy, thu nhỏ vừa khung. Tính một lần khi mở (đổi key để dựng lại). */
export function PrintPreview(p: { build: () => { pages: string[]; pw: number; ph: number }; width?: number; note?: string }) {
  const [d] = useState(p.build);
  const z = (p.width ?? 420) / (d.pw * PX_PER_MM);
  return (
    <div className="pp-pages">
      <div className="muted">{d.pages.length} trang{p.note ? ` · ${p.note}` : ''}</div>
      {d.pages.map((h, k) => (
        <div key={k} className="po-page pp-scaled" style={{ width: `${d.pw}mm`, height: `${d.ph}mm`, zoom: z }} dangerouslySetInnerHTML={{ __html: h }} />
      ))}
    </div>
  );
}
