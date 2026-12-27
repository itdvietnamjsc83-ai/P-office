import { useEffect, useRef, useState, type MutableRefObject, type RefObject } from 'react';
import { androidBridge } from './desktop';
import { viewOnly } from './license';
import { notify } from './ui';

/* Khóa bàn phím trên máy cảm ứng (yêu cầu 27/12/2026): xem tệp thì chạm vào chữ chỉ đặt con trỏ, bàn phím không hiện; chạm nút nổi ở góc
   dưới bên phải trang mới gõ. Khóa bằng inputmode="none" trên vùng soạn thảo nên con trỏ, bôi đen, dán, bàn phím rời vẫn dùng được. */

const DOC = '.work-center, .fx-wrap';
/** vùng soạn thảo của tài liệu chứa n; ô tìm kiếm, hộp thoại, nhận xét… không tính (vẫn hiện bàn phím) */
const hostOf = (n: EventTarget | null): HTMLElement | null => {
  const e = n instanceof Element ? n.closest<HTMLElement>('[contenteditable="true"], [contenteditable=""], textarea') : null;
  return e && e.closest(DOC) && !e.closest('.dlg, .pane, .ctx-menu, [role="dialog"]') ? e : null;
};
const HINT = 'poffice.kbHint';
const hints = () => { try { return Number(localStorage.getItem(HINT)) || 0; } catch { return 9; } };

function KbIcon({ locked }: { locked: boolean }) {
  return (
    <svg width={28} height={28} viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth={1.7} strokeLinecap="round" strokeLinejoin="round" aria-hidden="true">
      <rect x="2" y="5" width="20" height="13" rx="2.2" />
      <path d="M6 9h.01M10 9h.01M14 9h.01M18 9h.01M6 13h.01M18 13h.01M9.5 13.8h5" />
      <rect className="kb-halo" x="12.6" y="11.2" width="12" height="12" rx="2" stroke="none" />
      <rect x="14.2" y="16.8" width="7.8" height="5.6" rx="1.2" fill="currentColor" stroke="none" />
      <path d={locked ? 'M16 16.6v-1.3a2.1 2.1 0 0 1 4.2 0v1.3' : 'M19.4 16.6v-2.4a2 2 0 0 1 4 0v1.1'} strokeWidth={1.5} />
    </svg>
  );
}

/** Chưa có con trỏ trong trang: đặt vào dòng chữ đang ở giữa màn hình để gõ được ngay, không cuộn đi chỗ khác */
function caretInView(area: HTMLElement): boolean {
  const eds = Array.from(area.querySelectorAll<HTMLElement>('.ed[contenteditable="true"]')); if (!eds.length) return false;
  const b = area.getBoundingClientRect(), d = document as Document & { caretRangeFromPoint?: (x: number, y: number) => Range | null };
  for (const f of [0.4, 0.3, 0.5, 0.2, 0.6, 0.1, 0.7]) {
    const r = d.caretRangeFromPoint?.(b.left + b.width * 0.4, b.top + b.height * f), ed = r && eds.find((e) => e.contains(r.startContainer));
    if (!r || !ed) continue;
    ed.focus({ preventScroll: true });
    const s = window.getSelection()!; s.removeAllRanges(); s.addRange(r);
    return true;
  }
  eds[0].focus({ preventScroll: true });
  return true;
}

export function KbLock({ app, active, opened, view }: { app: RefObject<HTMLElement> | MutableRefObject<HTMLElement | null>; active: boolean; opened: boolean; /** chế độ xem (chưa có giấy phép): luôn khóa, không có nút */ view: boolean }) {
  const [unlocked, setUnlocked] = useState(!opened);
  const locked = view || !unlocked;
  const [hint, setHint] = useState(false);
  const [lift, setLift] = useState(0);
  const lk = useRef(locked); lk.current = locked;
  const btn = useRef<HTMLButtonElement>(null);

  // đánh dấu ngay lúc chạm và lúc nhận tiêu điểm (ô sửa của Sheet, khung chữ của Slide chỉ có khi cần) – trước khi trình duyệt gọi bàn phím
  useEffect(() => {
    const root = app.current; if (!root) return;
    let t = 0;
    const mark = (e: Event) => {
      const h = hostOf(e.target); if (!h) return;
      if (lk.current) { if (h.getAttribute('inputmode') !== 'none') h.setAttribute('inputmode', 'none'); } else if (h.getAttribute('inputmode') === 'none') h.removeAttribute('inputmode');
    };
    const tapped = (e: Event) => {
      if (!lk.current || viewOnly() || !hostOf(e.target)) return;
      const n = hints(); if (n >= 3) return;
      try { localStorage.setItem(HINT, String(n + 1)); } catch { /* bỏ qua */ }
      setHint(true); clearTimeout(t); t = window.setTimeout(() => setHint(false), 2600);
    };
    root.addEventListener('pointerdown', mark, true); root.addEventListener('focusin', mark, true); root.addEventListener('click', tapped, true);
    return () => { clearTimeout(t); root.removeEventListener('pointerdown', mark, true); root.removeEventListener('focusin', mark, true); root.removeEventListener('click', tapped, true); };
  }, [app]);

  // nằm trên hàng thẻ trang tính (Sheet), trên ô ghi chú (Slide)
  useEffect(() => {
    const area = btn.current?.closest<HTMLElement>('.work-center'); if (!area || !active) return;
    const fit = () => {
      const f = Array.from(area.querySelectorAll<HTMLElement>('.sheet-tabs, .notes-pane, .notes-split.off')).filter((e) => e.offsetHeight);
      setLift(f.length ? Math.max(0, Math.round((area.getBoundingClientRect().bottom - Math.min(...f.map((e) => e.getBoundingClientRect().top))) / (area.getBoundingClientRect().height / area.offsetHeight || 1))) : 0);
    };
    fit();
    const ro = new ResizeObserver(fit); ro.observe(area);
    for (const c of area.children) if (!c.classList.contains('kb-fab')) { ro.observe(c); for (const d of c.children) if (d.matches('.slide-stage, .sheet-scroll, .notes-pane')) ro.observe(d); }
    return () => ro.disconnect();
  }, [active, view]);

  const toggle = () => {
    const next = !locked, root = app.current, area = btn.current?.closest<HTMLElement>('.work-center');
    lk.current = next; setUnlocked(!next); setHint(false);
    root?.querySelectorAll<HTMLElement>('[inputmode="none"]').forEach((e) => { if (hostOf(e) === e) e.removeAttribute('inputmode'); });
    const now = hostOf(document.activeElement);
    if (next) {
      now?.setAttribute('inputmode', 'none');
      androidBridge()?.keyboard?.(false);
      return;
    }
    if (!now && area) {
      const grid = area.querySelector<HTMLElement>('.sheet-scroll:not(.pane) .grid');
      if (grid) { grid.focus({ preventScroll: true }); grid.dispatchEvent(new KeyboardEvent('keydown', { key: 'F2', code: 'F2', bubbles: true, cancelable: true })); } // sửa ô đang chọn
      else if (!caretInView(area)) { notify('Chạm vào chỗ cần gõ.'); return; }
    }
    androidBridge()?.keyboard?.(true);
  };

  if (view) return null;
  return (
    <div className="kb-fab" style={{ bottom: 16 + lift }}>
      {hint && locked && <span className="kb-hint" role="status">Chạm nút này để gõ chữ</span>}
      <button ref={btn} type="button" className={locked ? '' : 'on'} aria-pressed={!locked} aria-label={locked ? 'Mở bàn phím' : 'Khóa bàn phím'} title={locked ? 'Bàn phím đang khóa. Chạm để gõ' : 'Bàn phím đang mở. Chạm để khóa'}
        onPointerDown={(e) => e.stopPropagation()} onMouseDown={(e) => e.preventDefault()} onClick={toggle}>
        <KbIcon locked={locked} />
      </button>
    </div>
  );
}
