/* Kiểu màn hình cho bản di động (kế hoạch 3.19, Mục 7.10).
   Chia theo bề rộng cửa sổ như hướng dẫn Android/iOS, không theo tên máy, nên đúng cho mọi đời máy:
   - phone:   bề rộng < 600 điểm – điện thoại dạng thanh (dọc/ngang thấp) và màn ngoài máy gập
              (Galaxy Z Fold 6/7/8, iPhone Duo) → bố cục điện thoại kiểu Office di động: thanh lệnh dưới đáy.
   - tablet:  bản di động hoặc màn hình cảm ứng, bề rộng ≥ 600 – máy tính bảng và màn trong máy gập → Ribbon gọn, nút lớn.
   - desktop: máy tính (chuột) – giữ nguyên giao diện bản máy tính. Bản di động cắm màn hình ngoài (Samsung DeX, chế độ máy tính
              của Android) cũng dùng giao diện này, giống hệt bản Windows/Mac (góp ý 18/12/2026).
   Gập/mở máy gập chỉ đổi kích thước cửa sổ: hook đổi kiểu ngay, giữ nguyên tài liệu, con trỏ, vùng chọn.
   Thử trên trình duyệt: thêm ?ff=phone | ?ff=tablet vào địa chỉ. */
import { useEffect, useState } from 'react';
import { androidBridge, applyUiScale, isMobileApp } from './desktop';

export type FormFactor = 'phone' | 'tablet' | 'desktop';
/** gập nửa (Flex Mode): bản lề nằm ngang, nửa trên là tài liệu, nửa dưới là thanh lệnh */
export type Posture = 'flat' | 'half';

const PHONE_MAX = 600;

function forced(): FormFactor | null {
  try {
    const q = new URLSearchParams(location.search).get('ff');
    if (q === 'phone' || q === 'tablet' || q === 'desktop') return q;
  } catch { /* bỏ qua */ }
  return null;
}

/** Samsung DeX / màn hình ngoài: vỏ Android báo qua PoAndroid.isDesktopMode(); dự phòng: con trỏ chính là chuột và cửa sổ rộng */
function deskMode(): boolean {
  try { if (androidBridge()?.isDesktopMode?.()) return true; } catch { /* bỏ qua */ }
  return typeof matchMedia === 'function' && matchMedia('(pointer: fine)').matches && matchMedia('(hover: hover)').matches && window.innerWidth >= 1024;
}

export function currentFormFactor(): FormFactor {
  const f = forced();
  if (!f && isMobileApp() && deskMode()) return 'desktop';
  const touch = isMobileApp() || (typeof matchMedia === 'function' && matchMedia('(pointer: coarse)').matches && !matchMedia('(pointer: fine)').matches);
  if (f) return f;
  if (!touch) return 'desktop';
  return window.innerWidth < PHONE_MAX ? 'phone' : 'tablet';
}

/** Kiểu màn hình khi có ?ff= trên địa chỉ vẫn đổi theo bề rộng (để kiểm thử gập/mở trong trình duyệt): ff=phone|tablet coi như máy cảm ứng */
function compute(): FormFactor {
  const f = forced();
  if (f === 'phone' || f === 'tablet') return window.innerWidth < PHONE_MAX ? 'phone' : 'tablet';
  return currentFormFactor();
}

function posture(): Posture {
  // ?posture=half: thử tư thế gập nửa trong trình duyệt
  if (new URLSearchParams(location.search).get('posture') === 'half') return 'half';
  const np = (navigator as unknown as { devicePosture?: { type?: string } }).devicePosture;
  if (np?.type === 'folded') return 'half';
  try { if (matchMedia('(device-posture: folded)').matches) return 'half'; } catch { /* bỏ qua */ }
  // Android WebView có API đoạn khung nhìn: hai đoạn xếp dọc = bản lề nằm ngang (gập nửa kiểu laptop)
  const segs = (window as unknown as { viewport?: { segments?: DOMRect[] } }).viewport?.segments;
  if (segs && segs.length === 2 && Math.abs(segs[0].left - segs[1].left) < 2) return 'half';
  return 'flat';
}

function apply(ff: FormFactor, ps: Posture) {
  const r = document.documentElement;
  r.dataset.ff = ff;
  r.dataset.posture = ps;
  if (isMobileApp()) applyUiScale();
}

export function useFormFactor(): { ff: FormFactor; posture: Posture } {
  const [st, setSt] = useState(() => ({ ff: compute(), posture: posture() }));
  useEffect(() => {
    const upd = () => {
      const n = { ff: compute(), posture: posture() };
      apply(n.ff, n.posture);
      setSt((o) => (o.ff === n.ff && o.posture === n.posture ? o : n));
    };
    upd();
    window.addEventListener('resize', upd);
    window.addEventListener('orientationchange', upd);
    const np = (navigator as unknown as { devicePosture?: EventTarget }).devicePosture;
    np?.addEventListener?.('change', upd);
    // vào/ra DeX, cắm/rút chuột: vỏ Android phát po-desk; con trỏ chính đổi cũng tính lại
    window.addEventListener('po-desk', upd);
    const mq = typeof matchMedia === 'function' ? matchMedia('(pointer: fine)') : null;
    mq?.addEventListener?.('change', upd);
    return () => {
      window.removeEventListener('po-desk', upd);
      mq?.removeEventListener?.('change', upd);
      window.removeEventListener('resize', upd);
      window.removeEventListener('orientationchange', upd);
      np?.removeEventListener?.('change', upd);
    };
  }, []);
  return st;
}

/** iOS (WKWebView) không phát contextmenu khi chạm giữ như Android → tự phát để menu chuột phải hiện như Office cho iPhone/iPad */
export function installLongPress() {
  if (!isMobileApp() && !forced()) return () => undefined;
  const isIOS = /iP(hone|ad|od)|Macintosh/.test(navigator.userAgent) && 'ontouchend' in document;
  if (!isIOS && !forced()) return () => undefined;
  let timer = 0; let x = 0; let y = 0; let target: EventTarget | null = null; let fired = false;
  const clear = () => { if (timer) { clearTimeout(timer); timer = 0; } };
  // đã mở menu bằng chạm giữ: nhấc ngón tay không được thành cú chạm (sẽ đóng menu vừa mở)
  const end = (e: TouchEvent) => { clear(); if (fired) { fired = false; if (e.cancelable) e.preventDefault(); } };
  const start = (e: TouchEvent) => {
    if (e.touches.length !== 1) { clear(); return; }
    const t = e.touches[0]; x = t.clientX; y = t.clientY; target = e.target;
    clear(); fired = false;
    timer = window.setTimeout(() => {
      timer = 0; fired = true;
      const ev = new MouseEvent('contextmenu', { bubbles: true, cancelable: true, clientX: x, clientY: y, button: 2 });
      target?.dispatchEvent(ev);
    }, 500);
  };
  const move = (e: TouchEvent) => { const t = e.touches[0]; if (t && Math.hypot(t.clientX - x, t.clientY - y) > 10) clear(); };
  document.addEventListener('touchstart', start, { passive: true });
  document.addEventListener('touchmove', move, { passive: true });
  document.addEventListener('touchend', end, { passive: false });
  document.addEventListener('touchcancel', clear, { passive: true });
  return () => {
    document.removeEventListener('touchstart', start);
    document.removeEventListener('touchmove', move);
    document.removeEventListener('touchend', end);
    document.removeEventListener('touchcancel', clear);
  };
}

/** Thu phóng vừa bề rộng màn hình cho trang có bề rộng tự nhiên `natural` (px ở 100%):
    máy tính giữ `def`; điện thoại/máy tính bảng không vượt quá `def`, làm tròn 5%, tối thiểu 25%. */
export function fitZoom(natural: number, def: number, ff: FormFactor = currentFormFactor()): number {
  if (ff === 'desktop') return def;
  const avail = window.innerWidth - (ff === 'phone' ? 16 : 48);
  return Math.max(25, Math.min(def, Math.floor(((avail / natural) * 100) / 5) * 5));
}

/** Chọn chữ bằng chạm như Word cho điện thoại, máy tính bảng (góp ý 18/12/2026 05:50):
    - chạm đúp vào chữ đang soạn = CHỈ bôi đen từ (chạm ba lần = cả đoạn), không hiện menu lệnh;
    - chạm giữ = mở menu lệnh (Cắt, Sao chép, Dán, Định dạng…) tác động lên phần đang bôi đen: chạm giữ trong vùng đã bôi đen
      thì giữ nguyên vùng đó (WebView Android tự chọn lại một từ khi chạm giữ – trả lại vùng cũ trước khi menu mở).
    Thanh lệnh nổi của Android (Cắt/Sao chép/Dán của hệ thống) bị tắt ở MainActivity.kt để không chồng lên menu của P.Office.
    Chỉ áp dụng trong vùng soạn thảo (contenteditable); Sheet giữ chạm đúp = sửa ô như Excel. */
let touchSelOn = false;
export function installTouchSelect() {
  // nhiều tài liệu mở cùng lúc (mỗi tab một Shell): chỉ cài một lần
  if ((!isMobileApp() && !forced()) || touchSelOn) return () => undefined;
  touchSelOn = true;
  const editable = (t: EventTarget | null) => (t instanceof Element ? t.closest('[contenteditable="true"], [contenteditable=""]') : null);
  let lastT = 0; let lastX = 0; let lastY = 0; let taps = 0;
  let saved: Range | null = null;
  const start = (e: TouchEvent) => {
    if (e.touches.length !== 1) return;
    const s = window.getSelection();
    saved = s && s.rangeCount && !s.isCollapsed ? s.getRangeAt(0).cloneRange() : null;
  };
  const end = (e: TouchEvent) => {
    const t = e.changedTouches[0];
    if (!t || e.touches.length) return;
    const ed = editable(e.target);
    const now = e.timeStamp;
    const near = Math.hypot(t.clientX - lastX, t.clientY - lastY) < 24;
    taps = now - lastT < 350 && near ? taps + 1 : 1;
    lastT = now; lastX = t.clientX; lastY = t.clientY;
    if (!ed || taps < 2) return;
    // chạm lần 2, 3: tự chọn, chặn chuột giả lập (dblclick/contextmenu) để không mở menu
    if (e.cancelable) e.preventDefault();
    const doc = document as Document & { caretRangeFromPoint?: (x: number, y: number) => Range | null };
    const r = doc.caretRangeFromPoint?.(t.clientX, t.clientY);
    const sel = window.getSelection();
    if (!r || !sel || !ed.contains(r.startContainer)) return;
    if (document.activeElement !== ed) (ed as HTMLElement).focus({ preventScroll: true });
    sel.removeAllRanges(); sel.addRange(r);
    const m = (sel as Selection & { modify?: (a: string, d: string, g: string) => void }).modify?.bind(sel);
    if (!m) return;
    if (taps === 2) { m('move', 'backward', 'word'); m('extend', 'forward', 'word'); }
    else { m('move', 'backward', 'paragraphboundary'); m('extend', 'forward', 'paragraphboundary'); }
    // bỏ khoảng trắng cuối từ như Word
    const txt = sel.toString();
    if (taps === 2 && /\s$/.test(txt) && txt.trim()) m('extend', 'backward', 'character');
    document.dispatchEvent(new Event('selectionchange'));
  };
  // chạm giữ trong vùng đã bôi đen: giữ nguyên vùng đó trước khi menu lệnh mở
  const ctx = (e: MouseEvent) => {
    if (!saved) return;
    const inside = [...saved.getClientRects()].some((q) => e.clientX >= q.left - 4 && e.clientX <= q.right + 4 && e.clientY >= q.top - 4 && e.clientY <= q.bottom + 4);
    const s = window.getSelection();
    if (inside && s) { s.removeAllRanges(); s.addRange(saved); }
  };
  document.addEventListener('touchstart', start, { passive: true, capture: true });
  document.addEventListener('touchend', end, { passive: false, capture: true });
  window.addEventListener('contextmenu', ctx, true);
  return () => {
    touchSelOn = false;
    document.removeEventListener('touchstart', start, true);
    document.removeEventListener('touchend', end, true);
    window.removeEventListener('contextmenu', ctx, true);
  };
}
