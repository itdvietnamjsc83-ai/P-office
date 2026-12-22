/* Ngăn Dẫn hướng › Trang (W77, như Word): ảnh thu nhỏ từng trang, bấm để tới trang.
   Mỗi ô thu nhỏ dựng LƯỜI (chỉ khi cuộn tới) bằng bản sao các khối nằm trong trang đó, đặt đúng vị trí đo được, thu nhỏ bằng
   transform – không sao chép cả tài liệu cho từng trang (tài liệu vài trăm trang vẫn nhẹ). Dựng lại khi nội dung đổi (ver). */
import { useEffect, useLayoutEffect, useRef } from 'react';

const TW = 150; // bề rộng ô thu nhỏ (px)

/** sao chép trang k của tài liệu vào host (bản sao tĩnh, không sửa được, bỏ id để không trùng dấu trang) */
function renderPage(doc: HTMLElement, k: number, host: HTMLElement, rects: { el: HTMLElement; top: number; bottom: number }[]) {
  host.textContent = '';
  const sec = doc.querySelector<HTMLElement>('.body-sec');
  const cover = doc.querySelector<HTMLElement>('.page.cover');
  const ki = cover ? k - 1 : k;
  const pageEl = ki < 0 ? cover : sec?.querySelectorAll<HTMLElement>(':scope > .sheet')[ki];
  if (!pageEl || !sec) return;
  const pr = pageEl.getBoundingClientRect();
  const W = pageEl.offsetWidth, H = pageEl.offsetHeight, z = pr.width / (W || 1);
  const s = TW / (W || 1);
  host.style.height = Math.round(H * s) + 'px';
  const box = document.createElement('div');
  box.className = doc.className + ' np-clone';
  box.style.cssText = doc.style.cssText;
  Object.assign(box.style, { position: 'absolute', left: '0', top: '0', width: W + 'px', height: H + 'px', transform: `scale(${s})`, transformOrigin: '0 0', overflow: 'hidden', margin: '0', zoom: '1', pointerEvents: 'none' });
  if (ki < 0) {
    const c = pageEl.cloneNode(true) as HTMLElement; Object.assign(c.style, { position: 'absolute', left: '0', top: '0', margin: '0' }); box.append(c);
  } else {
    const sc = document.createElement('div'); sc.className = sec.className.replace(/\bbody-sec\b/, 'mpm-sec');
    // tên lớp khác (.mpm-sec, .np-ed): truy vấn '.body-sec …', '.body-ed' chỉ gặp tài liệu thật
    Object.assign(sc.style, { position: 'absolute', inset: '0', width: W + 'px', height: H + 'px', margin: '0', padding: '0' });
    const sh = pageEl.cloneNode(true) as HTMLElement; Object.assign(sh.style, { top: '0', left: '0' }); sc.append(sh);
    const flow = sec.querySelector<HTMLElement>(':scope > .body-flow'), ed = flow?.querySelector<HTMLElement>('.body-ed');
    if (flow && ed) {
      const fc = document.createElement('div'); fc.className = flow.className; Object.assign(fc.style, { position: 'absolute', inset: '0', padding: '0', margin: '0' });
      const ec = document.createElement('div'); ec.className = ed.className.replace(/\bbody-ed\b/, 'np-ed'); Object.assign(ec.style, { position: 'absolute', inset: '0', padding: '0', margin: '0', minHeight: '0' });
      for (const r of rects) {
        if (r.bottom <= pr.top || r.top >= pr.bottom) continue;
        const br = r.el.getBoundingClientRect();
        const c = r.el.cloneNode(true) as HTMLElement;
        Object.assign(c.style, { position: 'absolute', left: (br.left - pr.left) / z + 'px', top: (br.top - pr.top) / z + 'px', width: br.width / z + 'px', margin: '0', boxSizing: 'border-box' });
        ec.append(c);
      }
      fc.append(ec); sc.append(fc);
    }
    const ov = sec.querySelectorAll<HTMLElement>(':scope > .sheet-ov')[ki];
    if (ov) { const o = ov.cloneNode(true) as HTMLElement; Object.assign(o.style, { top: '0', left: '0' }); o.querySelector('.sec-tag')?.remove(); sc.append(o); }
    box.append(sc);
  }
  box.querySelectorAll('[contenteditable]').forEach((e) => e.removeAttribute('contenteditable'));
  box.querySelectorAll('[id]').forEach((e) => e.removeAttribute('id'));
  box.setAttribute('inert', ''); box.setAttribute('aria-hidden', 'true');
  host.append(box);
}

export function NavPages({ doc, pages, cur, ver, onGo }: { doc: () => HTMLElement | null; pages: number; cur: number; ver: number; onGo: (k: number) => void }) {
  const listRef = useRef<HTMLDivElement | null>(null);
  const done = useRef(new Map<number, number>()); // trang → ver đã dựng
  const rectsRef = useRef<{ ver: number; list: { el: HTMLElement; top: number; bottom: number }[] } | null>(null);
  const rects = () => {
    if (rectsRef.current?.ver === ver) return rectsRef.current.list;
    const ed = doc()?.querySelector<HTMLElement>('.body-sec .body-ed');
    const list = Array.from(ed?.children ?? []).map((el) => { const r = el.getBoundingClientRect(); return { el: el as HTMLElement, top: r.top, bottom: r.bottom }; });
    rectsRef.current = { ver, list };
    return list;
  };
  // vị trí khối đo theo khung nhìn hiện tại: cuộn tài liệu thì đo lại
  const invalidate = () => { rectsRef.current = null; };
  useEffect(() => {
    const host = listRef.current; if (!host) return;
    let t = 0;
    const draw = () => {
      const d = doc(); if (!d) return;
      invalidate();
      const hb = host.getBoundingClientRect();
      host.querySelectorAll<HTMLElement>('.np-page').forEach((el) => {
        const k = +el.dataset.k!; const b = el.getBoundingClientRect();
        if (b.bottom < hb.top - 200 || b.top > hb.bottom + 200) return;
        if (done.current.get(k) === ver) return;
        renderPage(d, k, el.querySelector<HTMLElement>('.np-box')!, rects());
        done.current.set(k, ver);
      });
    };
    const later = () => { clearTimeout(t); t = window.setTimeout(draw, 120); };
    later();
    host.addEventListener('scroll', later, { passive: true });
    return () => { clearTimeout(t); host.removeEventListener('scroll', later); };
  }, [ver, pages]); // eslint-disable-line react-hooks/exhaustive-deps
  useLayoutEffect(() => { listRef.current?.querySelector<HTMLElement>(`.np-page[data-k="${cur}"]`)?.scrollIntoView({ block: 'nearest' }); }, [cur]);
  return (
    <div className="nav-pages" ref={listRef}>
      {Array.from({ length: pages }, (_, k) => (
        <button key={k} className={'np-page' + (k === cur ? ' on' : '')} data-k={k} onClick={() => onGo(k)} title={`Trang ${k + 1}`}>
          <span className="np-box" style={{ width: TW }} />
          <span className="np-num">{k + 1}</span>
        </button>
      ))}
    </div>
  );
}
