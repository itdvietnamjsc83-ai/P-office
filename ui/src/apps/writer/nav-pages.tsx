/* Ngăn Dẫn hướng › Trang (W77, như Word): ảnh thu nhỏ từng trang, bấm để tới trang.
   Mỗi ô thu nhỏ dựng LƯỜI (chỉ khi cuộn tới) bằng bản sao phần tài liệu nằm trong trang đó, thu nhỏ bằng
   transform – không sao chép cả tài liệu cho từng trang (tài liệu vài trăm trang vẫn nhẹ). Dựng lại khi nội dung đổi (ver). */
import { useEffect, useLayoutEffect, useRef, useState } from 'react';
import { pageInView } from './nav-follow';
import { pageCutter, scaleOf, type PageBox } from '../../shell/page-slices';
import { HI_ZOOM } from './layout';

const TW = 150; // bề rộng ô thu nhỏ (px)

type Cutter = ReturnType<typeof pageCutter>;
/** sao chép trang k của tài liệu vào host (bản sao tĩnh, không sửa được, bỏ id để không trùng dấu trang).
    Phần thân cắt bằng pageCutter – cùng cách với bản in và lưới nhiều trang của bản Mac: hàng bảng của trang khác không chép, lớp phủ
    ở chỗ bảng sang trang (hàng tiêu đề lặp lại, dải che khoảng giữa hai trang, viền) chép theo nên ảnh thu nhỏ y như trang chính. */
function renderPage(doc: HTMLElement, k: number, host: HTMLElement, boxes: PageBox[], cut: Cutter) {
  host.textContent = '';
  const sec = doc.querySelector<HTMLElement>('.body-sec'), cover = doc.querySelector<HTMLElement>('.page.cover');
  const ki = cover ? k - 1 : k, b = boxes[ki];
  if (!sec || (ki < 0 ? !cover : !b)) return;
  const W = ki < 0 ? cover!.offsetWidth : b.w, H = ki < 0 ? cover!.offsetHeight : b.h, s = TW / (W || 1);
  host.style.height = Math.round(H * s) + 'px';
  const box = document.createElement('div');
  box.className = doc.className.replace(/\b(show-bounds|show-marks|hf-editing|tbl-lines)\b/g, '') + ' np-clone';
  box.style.cssText = doc.style.cssText;
  // dựng ở cỡ 100 % để so vị trí với tài liệu thật, xong mới thu nhỏ
  Object.assign(box.style, { position: 'absolute', left: '0', top: '0', width: W + 'px', minWidth: '0', height: H + 'px', transform: `scale(${1 / HI_ZOOM})`, transformOrigin: '0 0', overflow: 'hidden', margin: '0', padding: '0', pointerEvents: 'none' });
  let settle: ((z?: number) => boolean) | undefined;
  if (ki < 0) {
    const c = cover!.cloneNode(true) as HTMLElement; Object.assign(c.style, { position: 'absolute', left: '0', top: '0', margin: '0' }); box.append(c);
  } else {
    const c = cut?.(ki), x = c?.el ?? (sec.cloneNode(true) as HTMLElement); settle = c?.settle;
    // tên lớp khác (.mpm-sec, .np-ed): truy vấn '.body-sec …', '.body-ed' chỉ gặp tài liệu thật
    x.classList.remove('body-sec'); x.classList.add('mpm-sec'); x.querySelectorAll('.body-ed').forEach((e) => { e.classList.remove('body-ed'); e.classList.add('np-ed'); });
    Object.assign(x.style, { position: 'absolute', left: -b.x + 'px', top: -b.y + 'px', margin: '0' });
    x.querySelectorAll('.sec-tag, .bnd-ovl').forEach((e) => e.remove());
    box.append(x);
  }
  box.querySelectorAll('[contenteditable]').forEach((e) => e.removeAttribute('contenteditable'));
  box.querySelectorAll('[id]').forEach((e) => e.removeAttribute('id'));
  box.querySelectorAll('[data-rsel]').forEach((e) => e.removeAttribute('data-rsel')); box.querySelectorAll('.tsel').forEach((e) => e.classList.remove('tsel'));
  box.setAttribute('inert', ''); box.setAttribute('aria-hidden', 'true');
  host.append(box);
  settle?.(1);
  box.style.transform = `scale(${s / HI_ZOOM})`;
}

/** boxes: vị trí từng trang trong tài liệu xếp một cột; flat: chạy phép đo ở bố cục một cột (đang xem nhiều trang thì tạm gỡ lưới) */
export function NavPages({ doc, pages, cur: caret, ver, boxes, flat, sc, onGo }: { sc: HTMLElement | null; doc: () => HTMLElement | null; pages: number; cur: number; ver: number; boxes: () => PageBox[]; flat: <T>(fn: () => T) => T; onGo: (k: number) => void }) {
  const listRef = useRef<HTMLDivElement | null>(null);
  const done = useRef(new Map<number, number>()); // trang → ver đã dựng
  const cutRef = useRef<{ ver: number; boxes: PageBox[]; cut: Cutter; ms: number } | null>(null);
  const boxesRef = useRef(boxes); boxesRef.current = boxes;
  // khung chọn theo trang chứa con trỏ; cuộn tài liệu thì theo trang đang xem
  const [cur, setCur] = useState(caret);
  useEffect(() => setCur(caret), [caret]);
  useEffect(() => {
    if (!sc) return; let raf = 0;
    const on = () => { if (!raf) raf = requestAnimationFrame(() => { raf = 0; const d = doc(); if (d) setCur(pageInView(sc, d)); }); };
    on(); sc.addEventListener('scroll', on, { passive: true });
    return () => { cancelAnimationFrame(raf); sc.removeEventListener('scroll', on); };
  }, [sc]); // eslint-disable-line react-hooks/exhaustive-deps
  useEffect(() => {
    const host = listRef.current; if (!host) return;
    let t = 0;
    const draw = () => {
      const d = doc(), sec = d?.querySelector<HTMLElement>('.body-sec'); if (!d || !sec || !sec.offsetWidth) return;
      const hb = host.getBoundingClientRect();
      const todo = Array.from(host.querySelectorAll<HTMLElement>('.np-page')).filter((el) => { const b = el.getBoundingClientRect(); return b.bottom >= hb.top - 200 && b.top <= hb.bottom + 200 && done.current.get(+el.dataset.k!) !== ver; });
      if (!todo.length) return;
      if (cutRef.current?.ver !== ver) { // đo cả tài liệu một lần, dùng cho mọi trang tới khi nội dung đổi
        const t0 = performance.now(), bs = boxesRef.current();
        const cut = flat(() => pageCutter(sec, bs, scaleOf(sec)));
        cutRef.current = { ver, boxes: bs, cut, ms: performance.now() - t0 };
      }
      const c = cutRef.current;
      todo.forEach((el) => { const k = +el.dataset.k!; renderPage(d, k, el.querySelector<HTMLElement>('.np-box')!, c.boxes, c.cut); done.current.set(k, ver); });
    };
    const later = () => { clearTimeout(t); t = window.setTimeout(draw, 120); };
    // đang gõ trong tài liệu dài: chờ ngừng tay lâu hơn rồi mới đo lại, để không khựng
    t = window.setTimeout(draw, Math.min(1500, Math.max(120, (cutRef.current?.ms ?? 0) * 8)));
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
