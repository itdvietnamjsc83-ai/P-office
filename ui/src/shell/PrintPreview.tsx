import { memo, useContext, useEffect, useMemo, useRef, useState, type CSSProperties } from 'react';
import { lazyPages } from './page-slices';
import { monoPages, PX_PER_MM } from './print';
import { needsTransform } from './min-font';
import { arrange, sideHtml, type PageMeta, type PageSizes } from './print-opts';
import { PrintOptsCtx } from './PrintPanel';
import { PreviewZoomCtx } from './PreviewZoom';

/** Trang trong bản xem trước: chưa cuộn tới thì chỉ là tờ giấy trắng đúng cỡ, tới gần mới dựng nội dung – tài liệu vài trăm trang mở bảng In ngay */
const PageView = memo(function PageView(p: { at: number; first: number; style: CSSProperties; html: () => string; dep: unknown }) {
  const [on, setOn] = useState(p.at < p.first);
  const el = useRef<HTMLDivElement>(null);
  useEffect(() => {
    if (on) return;
    const go = () => setOn(true);
    const io = new IntersectionObserver((es) => { if (es.some((e) => e.isIntersecting)) go(); }, { rootMargin: '1200px 0px' });
    io.observe(el.current!);
    // tài liệu vừa phải: dựng dần cả những trang chưa cuộn tới
    const t = p.at < 40 ? setTimeout(go, 60 * (p.at - p.first + 1)) : 0;
    return () => { io.disconnect(); clearTimeout(t); };
  }, [on]); // eslint-disable-line react-hooks/exhaustive-deps
  const h = useMemo(() => (on ? p.html() : ''), [on, p.dep]); // eslint-disable-line react-hooks/exhaustive-deps
  // chữ nhỏ tới mức trình duyệt nâng cỡ (Safari: dưới 9 px) thì thu trang bằng transform, không thì chữ to hơn ô và bị cắt khác bản in (S80)
  const z = +(p.style.zoom ?? 1), tf = useMemo(() => !!h && needsTransform(h, z), [h, z]);
  const inner = <div ref={el} className={'po-page' + (tf ? '' : ' pp-scaled')} style={tf ? { ...p.style, zoom: undefined, transform: `scale(${z})`, transformOrigin: '0 0' } : p.style} dangerouslySetInnerHTML={{ __html: h }} />;
  return <div className={tf ? 'pp-scaled pp-tf' : 'pp-w'} style={tf ? { width: `calc(${p.style.width} * ${z})`, height: `calc(${p.style.height} * ${z})` } : undefined}>{inner}</div>;
}, (a, b) => a.dep === b.dep && a.at === b.at && JSON.stringify(a.style) === JSON.stringify(b.style));
const FIRST = 6;

/** Bản xem trước khi in dùng chung: dựng các mặt giấy đúng tỷ lệ theo tùy chọn của bảng In
    (phạm vi, hai mặt – kèm trang trắng tự chèn, nhiều trang/tờ), thu nhỏ vừa khung. Tính trang một lần khi mở (đổi key để dựng lại). */
export function PrintPreview(p: { build: () => { pages: string[]; pw: number; ph: number; meta?: PageMeta[]; sizes?: PageSizes }; width?: number; note?: string }) {
  const [d0] = useState(p.build);
  const o = useContext(PrintOptsCtx);
  // in đen trắng: xem trước chữ đen, ảnh thang xám như sẽ in
  const d = useMemo(() => (o?.mono ? { ...d0, pages: lazyPages(d0.pages.length, (i) => monoPages([d0.pages[i]])[0]) } : d0), [d0, o?.mono]);
  const a = useMemo(() => (o ? arrange(d.meta ?? Array.from({ length: d.pages.length }, (_x, i) => ({ n: i + 1 })), d.pw, d.ph, { ...o, copies: 1 }) : null), [d, o]);
  const width = p.width ?? 420, pv = useContext(PreviewZoomCtx);
  const duplex = !!o && o.duplex !== 'one', pageW = (a ? Math.max(a.wMm, ...(a.cols * a.rows === 1 ? (d.sizes ?? []).map((x) => x?.[0] ?? 0) : [])) : Math.max(d.pw, ...(d.sizes ?? []).map((x) => x?.[0] ?? 0))) * PX_PER_MM;
  // mức mặc định: trang rộng nhất vừa khung nhỏ; người dùng phóng to, thu nhỏ thì theo mức đã chọn
  const fit = (duplex ? (width - 12) / 2 : width) / pageW, z = pv?.z ?? fit, pageH = (a ? a.hMm : d.ph) * PX_PER_MM;
  useEffect(() => { pv?.report({ w: duplex ? pageW * 2 + 12 : pageW, h: pageH, fit }); }, [pv, duplex, pageW, pageH, fit]);
  if (!a) {
    return (
      <div className={'pp-pages po-print' + (o?.mono ? ' po-mono' : '')}>
        <div className="muted">{d.pages.length} trang{p.note ? ` · ${p.note}` : ''}</div>
        {Array.from({ length: d.pages.length }, (_x, k) => (
          <PageView key={k} at={k} first={FIRST} dep={d} html={() => d.pages[k]} style={{ width: `${d.sizes?.[k]?.[0] ?? d.pw}mm`, height: `${d.sizes?.[k]?.[1] ?? d.ph}mm`, zoom: z }} />
        ))}
      </div>
    );
  }
  const sheets = duplex ? Math.ceil(a.sides.length / 2) : a.sides.length;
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
      <PageView at={k} first={FIRST} dep={a} html={() => sideHtml(a.sides[k], d.pages, a, d.pw, d.ph, d.sizes)} style={{ width: `${sideSz(k)?.[0] ?? a.wMm}mm`, height: `${sideSz(k)?.[1] ?? a.hMm}mm`, zoom: z }} />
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
