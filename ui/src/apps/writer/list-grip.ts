/* Tay nắm ⋮⋮ trước dấu đầu dòng/số của mục danh sách: kéo ngang để đổi cấp.
   Dùng chung chuột (máy tính) và ngón tay (di động): mỗi nấc 1,27 cm = một cấp, có nhãn "Cấp n" báo trước. */
import { t } from '../../i18n/core';
import { liGeo } from './textfmt';

export interface ListGripOpts {
  /** vùng soạn thảo của tài liệu này (mỗi tab tài liệu một tay nắm riêng) */
  root: () => HTMLElement | null;
  /** đổi cấp mục đang có con trỏ: 1 = xuống cấp (thụt vào), -1 = lên cấp */
  level: (dir: 1 | -1) => void;
}

const STEP_PX = 48; // 1,27 cm ở 96 dpi

/** cấp của mục danh sách (1 = ngoài cùng) */
export function listLevel(li: HTMLElement): number {
  // danh sách con có thể nằm trong mục (li > ul) hoặc ngay trong danh sách (ol > ol, cách Chrome thụt lề): đếm số danh sách bao quanh
  let n = 0;
  for (let p = li.parentElement?.closest('ul,ol'); p && p.closest('.ed'); p = p.parentElement?.closest('ul,ol')) n++;
  return Math.max(1, n);
}

export function installListGrip(o: ListGripOpts): () => void {
  const grip = document.createElement('div');
  grip.className = 'li-grip';
  grip.title = t('Kéo sang phải để xuống cấp, sang trái để lên cấp');
  grip.setAttribute('aria-hidden', 'true');
  grip.innerHTML = '<span>⋮⋮</span>';
  grip.style.display = 'none';
  const tip = document.createElement('div');
  tip.className = 'li-grip-tip';
  tip.style.display = 'none';
  document.body.append(grip, tip);

  let cur: HTMLElement | null = null; // mục đang gắn tay nắm
  let hover: HTMLElement | null = null; // mục chuột đang rê (máy tính)
  let drag: { x0: number; done: number; scale: number } | null = null;

  const liOf = (n: Node | null): HTMLElement | null => {
    const el = n instanceof Element ? n : n?.parentElement ?? null;
    const li = el?.closest<HTMLElement>('li') ?? null;
    const root = o.root();
    return li && root && root.contains(li) && li.closest('[contenteditable="true"]') ? li : null;
  };
  const caretLi = () => liOf(window.getSelection()?.anchorNode ?? null);
  const scaleOf = (li: HTMLElement) => (li.offsetWidth ? li.getBoundingClientRect().width / li.offsetWidth : 1);

  const place = () => {
    if (drag) return;
    const li = hover?.isConnected ? hover : caretLi();
    const r = li?.getBoundingClientRect();
    if (!li || !r || !r.width || !r.height) { grip.style.display = 'none'; cur = null; return; }
    cur = li;
    const sc = scaleOf(li);
    const g = liGeo(li);
    const lh = Math.min(r.height, (parseFloat(getComputedStyle(li).lineHeight) || parseFloat(getComputedStyle(li).fontSize) * 1.3) * sc);
    const markX = r.left + (g.num - g.text) * sc; // mép trái dấu/số
    // mục bị thanh lệnh, bảng trượt, hộp thoại che (hoặc cuộn khuất): ẩn tay nắm
    const hit = document.elementFromPoint(Math.min(r.right - 1, r.left + 2), r.top + lh / 2);
    if (!hit || !(hit === li || li.contains(hit))) { grip.style.display = 'none'; cur = null; return; }
    grip.style.display = 'flex';
    grip.style.left = Math.round(markX - 4) + 'px';
    grip.style.top = Math.round(r.top + lh / 2) + 'px';
  };
  let raf = 0;
  const schedule = () => { if (!raf) raf = requestAnimationFrame(() => { raf = 0; place(); }); };

  const onMove = (e: PointerEvent) => {
    if (e.pointerType !== 'mouse' || drag) return;
    const t = e.target as Element | null;
    if (t === grip || grip.contains(t)) return;
    const li = liOf(t);
    if (li !== hover) { hover = li; schedule(); }
  };
  const showTip = (x: number, y: number) => {
    const li = caretLi();
    if (!li) return;
    tip.textContent = t('Cấp ') + listLevel(li);
    tip.style.display = 'block';
    tip.style.left = Math.round(x + 14) + 'px';
    tip.style.top = Math.round(y - 30) + 'px';
  };
  const down = (e: PointerEvent) => {
    if (!cur) return;
    e.preventDefault(); e.stopPropagation();
    // tay nắm của mục khác mục có con trỏ (rê chuột): đưa con trỏ vào mục đó trước
    const s = window.getSelection();
    if (s && caretLi() !== cur) {
      const r = document.createRange(); r.selectNodeContents(cur); r.collapse(true);
      s.removeAllRanges(); s.addRange(r);
      document.dispatchEvent(new Event('selectionchange'));
    }
    drag = { x0: e.clientX, done: 0, scale: scaleOf(cur) };
    grip.classList.add('on');
    grip.setPointerCapture(e.pointerId);
    showTip(e.clientX, e.clientY);
  };
  const move = (e: PointerEvent) => {
    if (!drag) return;
    e.preventDefault();
    const step = STEP_PX * drag.scale;
    const want = Math.round((e.clientX - drag.x0) / step);
    while (drag.done < want) { o.level(1); drag.done++; }
    while (drag.done > want) { o.level(-1); drag.done--; }
    grip.style.transform = `translateX(${e.clientX - drag.x0}px)`;
    showTip(e.clientX, e.clientY);
  };
  const up = () => {
    if (!drag) return;
    drag = null;
    grip.classList.remove('on');
    grip.style.transform = '';
    tip.style.display = 'none';
    hover = null;
    place();
  };
  grip.addEventListener('pointerdown', down);
  grip.addEventListener('pointermove', move);
  grip.addEventListener('pointerup', up);
  grip.addEventListener('pointercancel', up);
  document.addEventListener('selectionchange', schedule);
  document.addEventListener('pointermove', onMove, { passive: true });
  window.addEventListener('scroll', schedule, true);
  window.addEventListener('resize', schedule);
  const mo = new MutationObserver(schedule);
  const r0 = o.root(); if (r0) mo.observe(r0, { childList: true, subtree: true, attributes: true, attributeFilter: ['style', 'class'] });
  return () => {
    cancelAnimationFrame(raf); mo.disconnect();
    document.removeEventListener('selectionchange', schedule);
    document.removeEventListener('pointermove', onMove);
    window.removeEventListener('scroll', schedule, true);
    window.removeEventListener('resize', schedule);
    grip.remove(); tip.remove();
  };
}
