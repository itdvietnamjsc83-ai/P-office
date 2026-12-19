import { useContext, useMemo, useState } from 'react';
import { monoPages, PX_PER_MM } from './print';
import { arrange, sideHtml, type PageMeta, type PageSizes } from './print-opts';
import { PrintOptsCtx } from './PrintPanel';

/** Bản xem trước khi in dùng chung: dựng các mặt giấy đúng tỷ lệ theo tùy chọn của bảng In
    (phạm vi, hai mặt – kèm trang trắng tự chèn, nhiều trang/tờ), thu nhỏ vừa khung. Tính trang một lần khi mở (đổi key để dựng lại). */
export function PrintPreview(p: { build: () => { pages: string[]; pw: number; ph: number; meta?: PageMeta[]; sizes?: PageSizes }; width?: number; note?: string }) {
  const [d0] = useState(p.build);
  const o = useContext(PrintOptsCtx);
  // in đen trắng: xem trước chữ đen, ảnh thang xám như sẽ in
  const d = useMemo(() => (o?.mono ? { ...d0, pages: monoPages(d0.pages) } : d0), [d0, o?.mono]);
  const a = useMemo(() => (o ? arrange(d.meta ?? d.pages.map((_x, i) => ({ n: i + 1 })), d.pw, d.ph, { ...o, copies: 1 }) : null), [d, o]);
  const width = p.width ?? 420;
  if (!a) {
    const z = width / (Math.max(d.pw, ...(d.sizes ?? []).map((x) => x?.[0] ?? 0)) * PX_PER_MM); // cùng tỷ lệ, trang rộng nhất vừa khung
    return (
      <div className={'pp-pages po-print' + (o?.mono ? ' po-mono' : '')}>
        <div className="muted">{d.pages.length} trang{p.note ? ` · ${p.note}` : ''}</div>
        {d.pages.map((h, k) => (
          <div key={k} className="po-page pp-scaled" style={{ width: `${d.sizes?.[k]?.[0] ?? d.pw}mm`, height: `${d.sizes?.[k]?.[1] ?? d.ph}mm`, zoom: z }} dangerouslySetInnerHTML={{ __html: h }} />
        ))}
      </div>
    );
  }
  const duplex = o!.duplex !== 'one';
  const sheets = duplex ? Math.ceil(a.sides.length / 2) : a.sides.length;
  const pw = duplex ? (width - 12) / 2 : width;
  const z = pw / (Math.max(a.wMm, ...(a.cols * a.rows === 1 ? (d.sizes ?? []).map((x) => x?.[0] ?? 0) : [])) * PX_PER_MM);
  // một trang/tờ: mặt giấy mang khổ riêng của trang in trên đó (trang ngang xen trang dọc)
  const sideSz = (k: number) => (a.cols * a.rows === 1 && a.sides[k].pages[0] >= 0 ? d.sizes?.[a.sides[k].pages[0]] ?? null : null);
  const lab = (i: number) => { const m = d.meta?.[i]; return m?.label ?? String(m?.n ?? i + 1); };
  const cap = (k: number) => {
    const s = a.sides[k];
    const what = s.blank === 'align' ? 'Trang trắng tự chèn' : s.blank === 'pad' ? 'Trang trắng (hết tài liệu)' : s.pages.length === 1 ? `Trang ${lab(s.pages[0])}` : `Trang ${lab(s.pages[0])}–${lab(s.pages[s.pages.length - 1])}`;
    return duplex ? `Tờ ${s.sheet} · ${s.side === 'front' ? 'mặt trước' : 'mặt sau'} · ${what}` : `Tờ ${s.sheet} · ${what}`;
  };
  const side = (k: number) => (
    <figure key={k} className={'pp-side' + (a.sides[k].blank ? ' blank' : '')} title={a.sides[k].blank === 'align' ? 'Phần mềm tự chèn trang trắng để trang mang số lẻ (trang số 1…) in ở mặt trước của tờ mới' : undefined}>
      <div className="po-page pp-scaled" style={{ width: `${sideSz(k)?.[0] ?? a.wMm}mm`, height: `${sideSz(k)?.[1] ?? a.hMm}mm`, zoom: z }} dangerouslySetInnerHTML={{ __html: sideHtml(a.sides[k], d.pages, a, d.pw, d.ph, d.sizes) }} />
      <figcaption>{cap(k)}</figcaption>
    </figure>
  );
  const rows: number[][] = [];
  for (let k = 0; k < a.sides.length; k += duplex ? 2 : 1) rows.push(duplex ? [k, k + 1].filter((x) => x < a.sides.length) : [k]);
  return (
    <div className={'pp-pages po-print' + (o!.mono ? ' po-mono' : '')}>
      <div className="muted pp-sum">
        {a.error ? <span className="pp-err">{a.error}</span> : <>{a.count} trang → {sheets} tờ giấy{duplex ? ' (in hai mặt)' : ''}{o!.perSheet > 1 ? ` · ${o!.perSheet} trang/tờ` : ''}{o!.copies > 1 ? ` · ${o!.copies} bản` : ''}{p.note ? ` · ${p.note}` : ''}</>}
        {a.aligned > 0 && <div className="pp-aligned">Đã tự chèn {a.aligned} trang trắng để trang số 1 (trang số lẻ mở đầu dãy số) in ở mặt trước tờ mới.</div>}
      </div>
      {rows.map((r) => <div key={r[0]} className={'pp-row' + (duplex ? ' duplex' : '')}>{r.map(side)}</div>)}
    </div>
  );
}
