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
import { t as t18 } from '../i18n/core';
import { notify } from './ui';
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
    // màn hình mới có thể báo kích thước, mật độ trễ vài nhịp → tính lại thêm hai lần
    let t1 = 0, t2 = 0;
    const desk = () => { upd(); clearTimeout(t1); clearTimeout(t2); t1 = window.setTimeout(upd, 300); t2 = window.setTimeout(upd, 1200); };
    window.addEventListener('po-desk', desk);
    const mq = typeof matchMedia === 'function' ? matchMedia('(pointer: fine)') : null;
    mq?.addEventListener?.('change', upd);
    return () => {
      clearTimeout(t1); clearTimeout(t2); window.removeEventListener('po-desk', desk);
      mq?.removeEventListener?.('change', upd);
      window.removeEventListener('resize', upd);
      window.removeEventListener('orientationchange', upd);
      np?.removeEventListener?.('change', upd);
    };
  }, []);
  return st;
}

/** Mỗi tệp đang mở là một Shell; các bộ nghe chạm dưới đây chỉ được cài MỘT lần cho cả ứng dụng và phải còn khi đóng bớt tệp
    (trước 30/12/2026: đóng tệp mở đầu tiên là gỡ luôn, chạm đúp không còn chọn từ mà mở bảng lệnh của trình duyệt) */
const shared = (install: () => () => void) => { let n = 0, off: (() => void) | null = null; return () => { if (n++ === 0) off = install(); let done = false; return () => { if (done) return; done = true; if (--n === 0) { off?.(); off = null; } }; }; };

/** Thời gian chạm giữ (30/12/2026 22:24: chạm đúp chọn chữ mà bảng lệnh hiện ngay là sai, phải giữ lâu mới hiện).
    Android báo "chạm giữ" từ khoảng 0,4–0,5 giây, ngắn đến mức cú chạm thứ hai hơi lâu của chạm đúp cũng thành chạm giữ. Ở đây tách hai nấc như Word:
    0,5 giây chọn từ dưới ngón tay (thấy ngay là máy đã nhận), giữ tiếp đủ holdMs() mới mở bảng lệnh. Chạm đúp, chạm ba lần chỉ chọn; vừa chọn xong mà giữ tiếp đủ lâu thì vẫn mở. */
export const PICK_MS = 500, HOLD_CHOICES = [1000, 1500, 2000, 3000], HOLD_KEY = 'poffice.holdMs';
export const holdMs = () => { let v = 0; try { v = +(localStorage.getItem(HOLD_KEY) ?? 0); } catch { /* bỏ qua */ } return HOLD_CHOICES.includes(v) ? v : 1500; };
export const isTouchApp = () => isMobileApp() || forced();
/** ô bảng đang bôi đen (chọn ô, hàng, cột, cả bảng) nằm dưới ngón tay, kể cả khi tay nắm đường kẻ đè lên. Giữ ngón ở đó là nhắm vào bảng, không phải chữ hay đường kẻ bên dưới */
export const selCellAt = (x: number, y: number) => {
  for (const k of document.elementsFromPoint(x, y)) { const c = k.closest<HTMLTableCellElement>('td.tsel, th.tsel'); if (c) return c; if (!k.closest('.tt-colresize, .tt-rowresize')) return null; }
  return null;
};
/** điểm chạm nằm trong hình, sơ đồ đang chọn CẢ hình (không phải đang sửa chữ bên trong) */
export const onPickedObj = (x: number, y: number) => {
  const n = window.getSelection()?.anchorNode, e = n?.nodeType === 1 ? n as Element : n?.parentElement; if (e?.closest('.wsh-tx')) return false;
  return [...document.querySelectorAll('.obj-box')].some((b) => { const r = b.getBoundingClientRect(); return r.width > 0 && x >= r.left && x <= r.right && y >= r.top && y <= r.bottom; });
};
/** menu do chạm giữ tự phát (phân biệt với chuột phải) */
type TouchMenu = MouseEvent & { poTouch?: boolean };
/** Chủ duy nhất của chạm giữ: bỏ contextmenu mà trình duyệt tự phát từ ngón tay, tự đếm giờ rồi phát lại. iOS vốn không phát nên cũng đi đường này */
export const installLongPress = shared(() => {
  if (!isTouchApp()) return () => undefined;
  const isIOS = /iP(hone|ad|od)|Macintosh/.test(navigator.userAgent) && 'ontouchend' in document;
  const mine = () => (isIOS || currentFormFactor() !== 'desktop') && !document.documentElement.dataset.zen; // DeX: giữ rồi kéo là chọn (installTouchDrag)
  let dragUp = 0, moving = false; // đang kéo dời phần đã chọn: không phải chạm giữ để mở bảng lệnh (31/12/2026)
  let t1 = 0, t2 = 0, x = 0, y = 0, target: Element | null = null, fired = false, down = false, native = false, multi = false, upT = 0, upX = 0, upY = 0;
  const clear = () => { clearTimeout(t1); clearTimeout(t2); t1 = t2 = 0; };
  const pick = () => { if (!multi) target?.dispatchEvent(new CustomEvent('po-hold', { bubbles: true, detail: { x, y } })); };
  const start = (e: TouchEvent) => {
    clear(); fired = native = moving = false; down = true;
    if (e.touches.length !== 1 || !mine()) { target = null; return; }
    const t = e.touches[0]; x = t.clientX; y = t.clientY; target = e.target as Element;
    // nút chọn bảng bị gỡ khỏi trang khi menu mở: lúc nhấc ngón sự kiện không tới document nữa, trình duyệt thành cú chạm vào giấy làm đóng menu và bỏ vùng chọn
    const own = target; own.addEventListener('touchend', (q) => { if (!own.isConnected) end(q as TouchEvent); }, { once: true, passive: false });
    multi = Date.now() - upT < 350 && Math.hypot(x - upX, y - upY) < 24;
    t1 = window.setTimeout(pick, PICK_MS);
    t2 = window.setTimeout(() => {
      clear(); fired = true; const hit = target?.isConnected ? target : document.elementFromPoint(x, y);
      // tay nắm chọn, vạch đổi cỡ của Sheet nằm đè lên tên hàng thấp: giữ yên là mở bảng lệnh của hàng, ô bên dưới
      const el = hit?.closest('.tsel-h') ? document.elementsFromPoint(x, y).find((k) => !k.closest('.tsel-h')) : hit; if (!el) return;
      const ev: TouchMenu = new MouseEvent('contextmenu', { bubbles: true, cancelable: true, view: window, clientX: x, clientY: y, button: 2 }); ev.poTouch = true; el.dispatchEvent(ev);
    }, holdMs());
  };
  const move = (e: TouchEvent) => { const t = e.touches[0]; if (t && Math.hypot(t.clientX - x, t.clientY - y) > 10) clear(); };
  // đã mở menu bằng chạm giữ: nhấc ngón tay không được thành cú chạm (sẽ đóng menu vừa mở)
  const end = (e: TouchEvent) => { clear(); if (!e.touches.length) { down = false; upT = Date.now(); upX = e.changedTouches[0]?.clientX ?? 0; upY = e.changedTouches[0]?.clientY ?? 0; } if (fired) { fired = false; if (e.cancelable) e.preventDefault(); } };
  // trình duyệt tự coi là chạm giữ rồi thôi báo ngón tay: vẫn đếm tiếp; còn lại (cuộn trang) thì thôi
  const cancel = () => { if (!native) clear(); down = false; upT = Date.now(); };
  const ctx = (e: MouseEvent) => { // không xét pointerType: chạm nhẹ lên vùng đang bôi đen thì Chrome phát contextmenu ghi là 'mouse'
    if (!e.isTrusted || !(down || moving || Date.now() - Math.max(upT, dragUp) < 800) || !mine()) return;
    e.preventDefault(); e.stopImmediatePropagation(); native = true;
    if (moving || Date.now() - dragUp < 800) return;
    if (down && !t1 && !fired) pick();
  };
  const dragOn = () => { moving = true; clear(); }, dragOff = () => { moving = false; dragUp = Date.now(); clear(); };
  document.addEventListener('dragstart', dragOn, true); document.addEventListener('dragend', dragOff, true); document.addEventListener('drop', dragOff, true);
  window.addEventListener('contextmenu', ctx, true);
  document.addEventListener('touchstart', start, { passive: true, capture: true });
  document.addEventListener('touchmove', move, { passive: true, capture: true });
  document.addEventListener('touchend', end, { passive: false, capture: true });
  document.addEventListener('touchcancel', cancel, { passive: true, capture: true });
  return () => {
    clear(); window.removeEventListener('contextmenu', ctx, true);
    document.removeEventListener('dragstart', dragOn, true); document.removeEventListener('dragend', dragOff, true); document.removeEventListener('drop', dragOff, true);
    document.removeEventListener('touchstart', start, true); document.removeEventListener('touchmove', move, true);
    document.removeEventListener('touchend', end, true); document.removeEventListener('touchcancel', cancel, true);
  };
});

/** Thu phóng vừa bề rộng màn hình cho trang có bề rộng tự nhiên `natural` (px ở 100%):
    side = bề rộng ngăn bên trái đang mở trên màn trong (dải trang chiếu của Slide); máy tính giữ `def`; điện thoại/máy tính bảng không vượt quá `def`, làm tròn 5%, tối thiểu 25%. */
export function fitZoom(natural: number, def: number, ff: FormFactor = currentFormFactor(), side = 0): number {
  if (ff === 'desktop') return def;
  const avail = window.innerWidth - (ff === 'phone' ? 16 : 48 + side);
  return Math.max(25, Math.min(def, Math.floor(((avail / natural) * 100) / 5) * 5));
}

/** Chọn chữ bằng chạm như Word cho điện thoại, máy tính bảng (góp ý 18/12/2026 05:50 và 19/12/2026 09:09):
    - chạm đúp vào chữ = bôi đen từ (chạm ba lần = cả đoạn), KHÔNG hiện menu; hiện HAI TAY CẦM ở đầu và cuối vùng chọn,
      kéo tay cầm để mở rộng/thu hẹp vùng chọn (tay cầm tự vẽ – Android/iOS không hiện tay cầm cho vùng chọn đặt bằng mã);
    - chạm giữ = menu lệnh tác động ĐÚNG chỗ đang chạm: chạm giữ trong vùng đã bôi đen thì giữ nguyên vùng đó,
      chạm giữ ở chỗ khác thì chọn từ tại chỗ đó (như Word trên điện thoại); mở menu khi giữ đủ holdMs() (installLongPress).
    Thanh lệnh nổi của Android (Cắt/Sao chép/Dán của hệ thống) bị tắt ở MainActivity.kt để không chồng lên menu của P.Office.
    Chỉ áp dụng trong vùng soạn thảo (contenteditable); Sheet giữ chạm đúp = sửa ô như Excel. Chế độ máy tính (DeX) không dùng. */
type Doc2 = Document & { caretRangeFromPoint?: (x: number, y: number) => Range | null };
type Sel2 = Selection & { modify?: (a: string, d: string, g: string) => void };
const caretAt = (x: number, y: number) => (document as Doc2).caretRangeFromPoint?.(x, y) ?? null;
const touchUi = () => ['phone', 'tablet'].includes(document.documentElement.dataset.ff ?? '');

/** Kính lúp của Android (android.widget.Magnifier, vỏ vẽ): soi chỗ con trỏ hay đầu vùng chọn khi kéo, ngón tay che mất chữ (31/12/2026) */
const loupe = (x: number, top: number, h: number) => { try { androidBridge()?.magnify?.(x / window.innerWidth, (top + h / 2) / window.innerHeight, Math.max(1.5, Math.min(3, 30 / Math.max(8, h)))); } catch { /* vỏ cũ */ } };
const loupeOff = () => { try { androidBridge()?.magnifyEnd?.(); } catch { /* vỏ cũ */ } };
/** khung con trỏ tại một điểm trong văn bản (đoạn trống không có khung chữ: lấy dòng của đoạn) */
const caretBox = (n: Node, o: number): DOMRect | null => {
  const r = document.createRange(); try { r.setStart(n, o); } catch { return null; }
  const q = r.getClientRects(); if (q.length) return q[q.length - 1];
  const el = (n.nodeType === 1 ? (n.childNodes[o] ?? n) : n.parentElement) as Element | null, e = el?.nodeType === 1 ? el : el?.parentElement, b = e?.getBoundingClientRect();
  return b ? new DOMRect(b.left, b.top, 0, Math.min(b.height, 28)) : null;
};

export const installTouchSelect = shared(() => {
  if (!isTouchApp()) return () => undefined;
  const editable = (t: Node | EventTarget | null) => {
    const el = t instanceof Element ? t : t instanceof Node ? t.parentElement : null;
    return el?.closest('[contenteditable="true"], [contenteditable=""]') ?? null;
  };
  let lastX = 0; let lastY = 0; let taps = 0; let touchT = 0; let upT = 0;
  let saved: Range | null = null;

  /** chọn từ (taps = 2) hoặc đoạn (taps ≥ 3) tại điểm chạm */
  const selectAt = (x: number, y: number, ed: Element, unit: 'word' | 'para') => {
    const r = caretAt(x, y);
    const sel = window.getSelection() as Sel2 | null;
    if (!r || !sel || !ed.contains(r.startContainer)) return false;
    if (document.activeElement !== ed) (ed as HTMLElement).focus({ preventScroll: true });
    // trường (ngày, số trang…) là khối không gõ vào được: đúp chọn cả trường, chạm ba chọn cả đoạn, như bấm chuột
    const fd = document.elementFromPoint(x, y)?.closest('.fld:not(.cite)'), pr = fd?.closest('p, h1, h2, h3, h4, h5, h6, li, td, th');
    if (fd && ed.contains(fd)) { const q = document.createRange(); if (unit === 'para' && pr) q.selectNodeContents(pr); else q.selectNode(fd); sel.removeAllRanges(); sel.addRange(q); document.dispatchEvent(new Event('selectionchange')); return true; }
    sel.removeAllRanges(); sel.addRange(r);
    const m = sel.modify?.bind(sel);
    if (!m) return true;
    // chạm vào nửa trái chữ cái đầu: con trỏ đã ở đầu từ, lùi một từ sẽ sang từ trước (đầu đoạn thì sang đoạn trên) → tiến một từ rồi mới lùi
    const n0 = r.startContainer, on = n0.nodeType === 3 && /[^\s\u200b]/.test((n0 as Text).data.charAt(r.startOffset));
    if (unit === 'word') { if (on) m('move', 'forward', 'word'); m('move', 'backward', 'word'); m('extend', 'forward', 'word'); }
    else { m('move', 'backward', 'paragraphboundary'); m('extend', 'forward', 'paragraphboundary'); }
    // bỏ khoảng trắng cuối từ như Word
    const txt = sel.toString();
    if (unit === 'word' && /\s$/.test(txt) && txt.trim()) m('extend', 'backward', 'character');
    document.dispatchEvent(new Event('selectionchange'));
    return true;
  };

  /* ---- hai tay cầm đầu/cuối vùng chọn ---- */
  const mk = (k: 's' | 'e') => {
    const h = document.createElement('div');
    h.className = 'sel-h sel-h-' + k;
    h.setAttribute('aria-hidden', 'true');
    h.innerHTML = '<i></i>';
    h.style.display = 'none';
    document.body.appendChild(h);
    return h;
  };
  const hS = mk('s'); const hE = mk('e');
  let dragging: 's' | 'e' | null = null;
  /* ---- dòng lệnh nhỏ ngay trên chữ vừa chọn: Chép, Chọn tất cả, Thêm (31/12/2026). Thêm mở đúng bảng lệnh của chạm giữ ---- */
  const bar = document.createElement('div'); bar.className = 'sel-bar'; bar.setAttribute('role', 'toolbar'); bar.setAttribute('aria-label', t18('Lệnh cho phần đang chọn')); bar.style.display = 'none';
  const cmds: [string, string, () => void][] = [
    ['copy', 'Chép', () => { if (document.execCommand('copy')) notify('Đã chép phần đang chọn.'); }],
    ['all', 'Chọn tất cả', () => {
      const ed = editable(window.getSelection()?.anchorNode ?? null); if (!ed) return;
      // Writer tự chọn cả thân bài (kể cả bảng, ảnh) qua Ctrl+A; chỗ khác để trình duyệt chọn
      if (ed.dispatchEvent(new KeyboardEvent('keydown', { key: 'a', code: 'KeyA', ctrlKey: true, bubbles: true, cancelable: true }))) document.execCommand('selectAll');
      schedule();
    }],
    ['more', 'Thêm', () => {
      const q = seen(); if (!q) return; const r = q.list.find((k) => k.bottom > q.top && k.top < q.bottom) ?? q.list[0], el = (document.elementFromPoint(r.left + Math.min(6, r.width / 2), Math.max(q.top + 1, r.top + r.height / 2)) ?? q.ed);
      saved = window.getSelection()!.getRangeAt(0).cloneRange(); offBar();
      const ev: TouchMenu = new MouseEvent('contextmenu', { bubbles: true, cancelable: true, view: window, clientX: r.left + Math.min(6, r.width / 2), clientY: Math.max(q.top + 1, r.top + r.height / 2), button: 2 }); ev.poTouch = true; el.dispatchEvent(ev);
    }],
  ];
  for (const [id, label, run] of cmds) {
    const b = document.createElement('button'); b.type = 'button'; b.dataset.k = id; b.textContent = t18(label); bar.appendChild(b);
    b.addEventListener('pointerdown', (e) => { e.preventDefault(); e.stopPropagation(); }); b.addEventListener('mousedown', (e) => e.preventDefault()); b.addEventListener('click', (e) => { e.stopPropagation(); run(); });
  }
  document.body.appendChild(bar);
  let barT = 0, finger = false, dropT = 0, lifted = false; // lifted: đang kéo dời phần đã chọn
  const offBar = () => { clearTimeout(barT); barT = 0; bar.style.display = 'none'; };
  /** vùng chọn và khung nhìn thấy của phần chứa nó (vùng xem trên hoặc dưới khi chia đôi) */
  const seen = () => {
    const s = window.getSelection(); if (!s?.rangeCount || s.isCollapsed) return null;
    const ed = editable(s.anchorNode); if (!ed) return null;
    const list = [...s.getRangeAt(0).getClientRects()].filter((q) => q.width > 0 || q.height > 0); if (!list.length) return null;
    const b = (ed.closest('.writer-scroll, .slide-stage, .notes-pane, .dlg') ?? document.documentElement).getBoundingClientRect();
    return { ed, list, top: Math.max(0, b.top), bottom: Math.min(window.innerHeight, b.bottom), left: Math.max(0, b.left), right: Math.min(window.innerWidth, b.right) };
  };
  const showBar = () => {
    barT = 0; const q = seen(), zen = document.documentElement.dataset.zen;
    if (!q || lifted || Date.now() - dropT < 1200 || !touchUi() || zen || (finger && bar.style.display === 'none') || dragging || document.querySelector('.pop-menu, .dlg, .backstage, .m-sheet:not(.docked)')) { bar.style.display = 'none'; return; }
    const a = q.list[0], z = q.list[q.list.length - 1]; if (z.bottom < q.top || a.top > q.bottom) { bar.style.display = 'none'; return; }
    bar.style.display = 'flex';
    const w = bar.offsetWidth, h = bar.offsetHeight, up = a.top - h - 6, dn = z.bottom + 28; // dưới: chừa chỗ hai tay cầm
    const y = up >= q.top + 2 ? up : dn + h <= q.bottom ? dn : q.top + 8;
    const mid = (Math.max(q.left, a.left) + Math.min(q.right, a.right)) / 2;
    bar.style.left = Math.max(q.left + 6, Math.min(q.right - w - 6, mid - w / 2)) + 'px'; bar.style.top = y + 'px';
  };
  // còn bôi đen thì dòng lệnh còn hiện và chạy theo vùng chọn (31/12/2026 05:23); chỉ tạm ẩn khi đang kéo tay cầm, kéo dời chữ hoặc bảng lệnh đang mở
  const barSoon = () => { if (bar.style.display !== 'none') { showBar(); return; } clearTimeout(barT); barT = window.setTimeout(showBar, 180); };
  const barLive = window.setInterval(() => { if (!touchUi() || barT) return; const s = window.getSelection(); if (bar.style.display !== 'none' || (s?.rangeCount && !s.isCollapsed)) showBar(); }, 300);
  const hide = () => { hS.style.display = hE.style.display = 'none'; };
  const place = () => {
    if (dragging) return;
    const s = window.getSelection();
    if (!touchUi() || !s || !s.rangeCount || s.isCollapsed || !editable(s.anchorNode)) { hide(); return; }
    const rects = [...s.getRangeAt(0).getClientRects()].filter((q) => q.width > 0 || q.height > 0);
    if (!rects.length) { hide(); return; }
    const a = rects[0]; const b = rects[rects.length - 1];
    // đầu vùng chọn nằm ngoài phần đang nhìn thấy (cuộn đi, ở vùng xem kia khi chia đôi) thì không vẽ tay cầm
    const w = seen(), vis = (y: number, x: number) => (!w || (y >= w.top - 1 && y <= w.bottom + 1 && x >= w.left - 1 && x <= w.right + 1) ? 'block' : 'none');
    hS.style.display = vis(a.bottom, a.left); hE.style.display = vis(b.bottom, b.right);
    hS.style.left = a.left + 'px'; hS.style.top = a.bottom + 'px'; hS.style.setProperty('--lh', a.height + 'px');
    hE.style.left = b.right + 'px'; hE.style.top = b.bottom + 'px'; hE.style.setProperty('--lh', b.height + 'px');
  };
  let raf = 0;
  const schedule = () => { barSoon(); if (!raf) raf = requestAnimationFrame(() => { raf = 0; place(); }); };
  const drag = (k: 's' | 'e') => (e: PointerEvent) => {
    e.preventDefault(); e.stopPropagation();
    const s = window.getSelection(); if (!s || !s.rangeCount) return;
    const r0 = s.getRangeAt(0);
    // đầu cố định là đầu KHÔNG kéo
    let fixed = k === 's' ? { n: r0.endContainer, o: r0.endOffset } : { n: r0.startContainer, o: r0.startOffset };
    const ed = editable(r0.commonAncestorContainer);
    dragging = k; offBar();
    const h = k === 's' ? hS : hE;
    h.setPointerCapture(e.pointerId);
    const mv = (ev: PointerEvent) => {
      ev.preventDefault();
      const lh = parseFloat(h.style.getPropertyValue('--lh')) || 16;
      const y = ev.clientY - 14 - lh / 2; // ngón tay ở dưới dòng chữ
      hS.style.visibility = hE.style.visibility = 'hidden'; // tay cầm đang ở chỗ cũ che mất chữ khi kéo nhanh: tìm chữ bên dưới nó
      const c = [0, -8, 8].map((d) => caretAt(ev.clientX + d, y)).find((q) => q && (!ed || ed.contains(q.startContainer))); // đè lên thanh kéo ở cạnh cột bảng: lấy chữ ngay cạnh
      hS.style.visibility = hE.style.visibility = '';
      if (!c) return;
      s.setBaseAndExtent(fixed.n, fixed.o, c.startContainer, c.startOffset);
      const r = s.getRangeAt(0);
      if (r.collapsed) return;
      const q = [...r.getClientRects()]; const tip = k === 's' ? q[0] : q[q.length - 1];
      if (tip) { h.style.left = (k === 's' ? tip.left : tip.right) + 'px'; h.style.top = tip.bottom + 'px'; loupe(k === 's' ? tip.left : tip.right, tip.top, tip.height); }
    };
    const up = () => {
      h.removeEventListener('pointermove', mv); h.removeEventListener('pointerup', up); h.removeEventListener('pointercancel', up);
      dragging = null; loupeOff();
      // đưa vùng chọn về đúng thứ tự (đầu < cuối) để tay cầm đầu/cuối không đổi vai
      const r = s.rangeCount ? s.getRangeAt(0).cloneRange() : null;
      if (r) { s.removeAllRanges(); s.addRange(r); }
      fixed = { n: document.body, o: 0 };
      document.dispatchEvent(new Event('selectionchange'));
      // ứng dụng xử lý thêm sau khi thả tay cầm (Writer: hai đầu ở hai ô bảng khác nhau → chọn trọn các ô như kéo chuột)
      document.dispatchEvent(new CustomEvent('po-touch-select', { detail: { handle: k } }));
      place();
    };
    h.addEventListener('pointermove', mv); h.addEventListener('pointerup', up); h.addEventListener('pointercancel', up);
  };
  const dS = drag('s'); const dE = drag('e');
  hS.addEventListener('pointerdown', dS); hE.addEventListener('pointerdown', dE);

  let sx = 0, sy = 0;
  /* ---- kéo con trỏ: đặt ngón lên con trỏ (hoặc ngay dưới nó) rồi kéo thì con trỏ đi theo, có kính lúp ---- */
  let grab: { dx: number; dy: number; ed: Element; on: boolean } | null = null, lastIn = 0, native = 0, nativeT = 0;
  const caretGrab = (x: number, y: number) => {
    const s = window.getSelection(), ed = s?.isCollapsed && s.anchorNode ? editable(s.anchorNode) : null; if (!ed || !touchUi() || !ed.contains(document.activeElement) && document.activeElement !== ed) return null;
    const b = caretBox(s!.anchorNode!, s!.anchorOffset); if (!b || Math.abs(x - b.left) > 18 || y < b.top - 6 || y > b.bottom + 30) return null;
    return { dx: x - b.left, dy: y - (b.top + b.height / 2), ed, on: false };
  };
  const moveCaret = (e: TouchEvent) => {
    const t = e.touches[0]; if (!grab || !t) return;
    if (e.touches.length !== 1) { if (grab.on) loupeOff(); grab = null; return; }
    if (!grab.on) { if (Math.hypot(t.clientX - sx, t.clientY - sy) < 6) return; grab.on = true; }
    if (e.cancelable) e.preventDefault(); e.stopPropagation();
    const c = caretAt(t.clientX - grab.dx, t.clientY - grab.dy); if (!c || !grab.ed.contains(c.startContainer)) return;
    window.getSelection()!.collapse(c.startContainer, c.startOffset);
    const b = caretBox(c.startContainer, c.startOffset); if (b) loupe(b.left, b.top, b.height);
  };
  // tay nắm con trỏ do Android tự vẽ: kéo nó thì trang không nhận chạm, chỉ thấy vùng chọn đổi liên tục mà không có phím, không có ngón tay
  const byNative = () => {
    if (!touchUi() || finger || dragging || Date.now() - lastIn < 600) { native = 0; return; }
    const s = window.getSelection(); if (!s?.focusNode || !editable(s.focusNode)) return;
    clearTimeout(nativeT); nativeT = window.setTimeout(() => { native = 0; loupeOff(); }, 500);
    if (++native < 2) return;
    const b = caretBox(s.focusNode, s.focusOffset); if (b) loupe(b.left, b.top, b.height);
  };
  const typed = () => { lastIn = Date.now(); };
  const start = (e: TouchEvent) => {
    touchT = lastIn = Date.now(); finger = true; lifted = false;
    grab = e.touches.length === 1 ? caretGrab(e.touches[0].clientX, e.touches[0].clientY) : null;
    if (e.touches.length !== 1) { taps = 0; return; }
    const s = window.getSelection(), t = e.touches[0]; sx = t.clientX; sy = t.clientY;
    saved = s && s.rangeCount && !s.isCollapsed ? s.getRangeAt(0).cloneRange() : null;
    cellSel = s?.rangeCount && (selCellAt(sx, sy) || onPickedObj(sx, sy)) ? s.getRangeAt(0).cloneRange() : null;
    taps = touchT - upT < 350 && Math.hypot(sx - lastX, sy - lastY) < 24 ? taps + 1 : 1; // tính từ lúc nhấc tới lúc chạm lại: lần chạm sau giữ hơi lâu vẫn là chạm đúp
  };
  /** giữ ngón trên bảng đang bôi đen: Android tự bôi đen chữ dưới ngón tay, trả vùng chọn như cũ để lệnh vẫn nhắm vào bảng */
  let cellSel: Range | null = null;
  const keepCells = () => {
    const s = window.getSelection(), c = cellSel; if (!c || !s || !document.querySelector('td.tsel, th.tsel, .obj-box')) return;
    const r = s.rangeCount ? s.getRangeAt(0) : null; if (r && r.startContainer === c.startContainer && r.startOffset === c.startOffset && r.endContainer === c.endContainer && r.endOffset === c.endOffset) return;
    s.removeAllRanges(); s.addRange(c.cloneRange());
  };
  const end = (e: TouchEvent) => {
    if (Date.now() - touchT > PICK_MS) keepCells();
    if (e.target instanceof Element && e.target.closest('.sel-bar')) { finger = false; return; }
    if (!e.touches.length) { upT = lastIn = Date.now(); finger = false; barSoon(); }
    if (grab?.on) { grab = null; loupeOff(); taps = 0; if (e.cancelable) e.preventDefault(); document.dispatchEvent(new Event('selectionchange')); return; }
    grab = null;
    const t = e.changedTouches[0];
    if (!t || e.touches.length || (e.target instanceof Element && e.target.closest('.sel-h'))) return;
    const ed = editable(e.target);
    lastX = t.clientX; lastY = t.clientY;
    if (Math.hypot(lastX - sx, lastY - sy) > 24) { taps = 0; return; } // vuốt
    if (!ed || taps < 2) return;
    // chạm lần 2, 3: tự chọn, chặn chuột giả lập (dblclick) để không mở menu
    if (e.cancelable) e.preventDefault();
    selectAt(t.clientX, t.clientY, ed, taps === 2 ? 'word' : 'para');
    schedule();
  };
  // chạm giữ: chọn đúng chỗ chạm (trong vùng đã bôi đen → giữ vùng; ngoài → chọn từ tại chỗ chạm), ở nấc 0,5 giây và lần nữa khi menu mở
  const pickAt = (x: number, y: number, target: EventTarget | null) => {
    if (cellSel && (selCellAt(x, y) || onPickedObj(x, y))) { keepCells(); return; }
    const ed = editable(target);
    const s = window.getSelection();
    const inside = saved && [...saved.getClientRects()].some((q) => x >= q.left - 6 && x <= q.right + 6 && y >= q.top - 6 && y <= q.bottom + 6);
    if (inside && s && saved) { s.removeAllRanges(); s.addRange(saved); document.dispatchEvent(new Event('selectionchange')); }
    else if (ed) {
      // chạm giữ vào chữ: chọn từ; chạm giữ vào chỗ trống cuối dòng: đặt con trỏ tại đó
      const r = caretAt(x, y);
      const node = r?.startContainer;
      const onWord = node?.nodeType === 3 && /\S/.test((node.textContent ?? '').charAt(r!.startOffset) + (node.textContent ?? '').charAt(r!.startOffset - 1));
      if (onWord) selectAt(x, y, ed, 'word');
      else if (r && s) { if (document.activeElement !== ed) (ed as HTMLElement).focus({ preventScroll: true }); s.removeAllRanges(); s.addRange(r); document.dispatchEvent(new Event('selectionchange')); }
    }
    schedule();
  };
  const ctx = (e: MouseEvent) => { if (touchUi() && ((e as TouchMenu).poTouch || (e as PointerEvent).pointerType === 'touch')) pickAt(e.clientX, e.clientY, e.target); }; // chuột phải thật giữ nguyên
  const onHold = (e: Event) => { const d = (e as CustomEvent<{ x: number; y: number }>).detail; if (touchUi()) pickAt(d.x, d.y, e.target); };
  const dropped = (e: Event) => { lifted = e.type === 'dragstart'; dropT = Date.now(); offBar(); };
  document.addEventListener('dragstart', dropped, true); document.addEventListener('dragend', dropped, true); document.addEventListener('drop', dropped, true);
  const gone = () => { keepCells(); finger = false; if (grab?.on) loupeOff(); grab = null; };
  document.addEventListener('touchmove', moveCaret, { passive: false, capture: true }); document.addEventListener('touchcancel', gone, true);
  document.addEventListener('selectionchange', byNative); for (const n of ['keydown', 'beforeinput', 'input', 'mousedown']) document.addEventListener(n, typed, true);
  document.addEventListener('po-hold', onHold);
  document.addEventListener('touchstart', start, { passive: true, capture: true });
  document.addEventListener('touchend', end, { passive: false, capture: true });
  window.addEventListener('contextmenu', ctx, true);
  document.addEventListener('selectionchange', schedule);
  window.addEventListener('scroll', schedule, true);
  window.addEventListener('resize', schedule);
  return () => {
    document.removeEventListener('touchstart', start, true);
    document.removeEventListener('touchend', end, true);
    window.removeEventListener('contextmenu', ctx, true); document.removeEventListener('po-hold', onHold);
    document.removeEventListener('selectionchange', schedule);
    window.removeEventListener('scroll', schedule, true);
    window.removeEventListener('resize', schedule);
    document.removeEventListener('touchmove', moveCaret, true); document.removeEventListener('touchcancel', gone, true);
    document.removeEventListener('selectionchange', byNative); for (const n of ['keydown', 'beforeinput', 'input', 'mousedown']) document.removeEventListener(n, typed, true);
    for (const n of ['dragstart', 'dragend', 'drop']) document.removeEventListener(n, dropped, true);
    offBar(); clearInterval(barLive); clearTimeout(nativeT); bar.remove();
    hS.remove(); hE.remove();
  };
});

/** Đối tượng kéo bằng chuột ở cả ba ứng dụng: Slide (hình, chỗ giữ chỗ, 8 tay nắm, xoay, đường nối, cột bảng, chỗ giữ chỗ của Trang chiếu cái);
 *  Writer (khung ảnh/hình đang chọn, tay đổi cỡ, tay xoay, công cụ bảng, dấu trên thước); Sheet (biểu đồ, ảnh, Slicer đang chọn, thanh chia
 *  cửa sổ, đường ngắt trang); hộp thoại (thanh tiêu đề, mặt đồng hồ hướng chữ).
 *  Chrome chỉ tự sinh sự kiện chuột cho CHẠM (click), không cho KÉO; các mã này chỉ nghe mousedown/mousemove/mouseup → ngón tay kéo trên các
 *  phần tử này phát chuỗi chuột tương đương (mousedown tại chỗ đặt ngón khi đã kéo quá 6 px, mousemove theo ngón, mouseup khi nhấc).
 *  Chạm không kéo: không can thiệp, Chrome tự sinh click như cũ. Đang gõ chữ trong hình (contenteditable có tiêu điểm) hoặc hai ngón: bỏ qua. */
/** Chỉ trang chiếu đang soạn (.slide-stage): trang thu nhỏ, Sắp xếp trang, ngăn Trang chiếu cái, lưới chọn trang vẽ bằng cùng các lớp này nhưng ở đó
 *  vuốt là lướt danh sách. Hình phải đang chọn mới kéo được (chạm chọn trước, như biểu đồ của Sheet); hình chưa chọn thì vuốt là cuộn, sang trang. */
const SLIDE_SEL = ['.sl-shape.sel', '.sl-ph.sel', '.handle', '.rot-h', '.ln-h', '.ln-draw', '.ph-edge', '.tcol-h', '.sl-move', '.mph.sel'].map((q) => '.slide-stage .slide ' + q).join(', ');
/** kéo theo mọi hướng. Biểu đồ/ảnh/Slicer trong Sheet: phải chạm chọn trước (chưa chọn thì kéo là cuộn trang tính) */
const FREE_SEL = '.m3-knob, .shp-h, .shp-rot, .shp-end, .obj-box, .obj-box .obj-h.br, .obj-box .obj-rot, .tt-handle, .tt-size, .sh-chart.on, .sh-pic.on, .slicer.on .sl-h, .slicer .handle, .split-bar, .sbs-div, .rm, .rm-edge, .rm-tcol, .obj-pick-layer, .dlg-head, .fc-dial, .show-slide:is(.tool-pen, .tool-hl, .tool-eraser, .tool-laser)';
/** dải mảnh nằm đè lên nội dung: chỉ nhận khi kéo NGANG, kéo dọc vẫn là cuộn */
const X_SEL = '.tt-colresize, .tt-colsel, .pb-line.col, .pb-edge.l, .pb-edge.r';
/** dải mảnh nằm ngang: kéo dọc trùng với cuộn → giữ ngón một nhịp rồi mới kéo */
const HOLD_SEL = '.tt-rowresize, .tt-rowsel, .pb-line.row, .pb-edge.t, .pb-edge.b';
/** bàn di chuột ở chế độ máy tính: như chuột, hình chưa chọn cũng kéo được ngay */
const PAD_SEL = '.slide-stage .slide :is(.sl-shape, .sl-ph, .mph)';
const TOUCH_DRAG_SEL = [SLIDE_SEL, FREE_SEL, X_SEL, HOLD_SEL].join(', ');
const HOLD_MS = 280;
/** Chế độ máy tính trên Android (DeX): bàn di chuột – kể cả điện thoại làm bàn di chuột – tới trang dưới dạng CHẠM, không phải chuột, nên kéo chỉ
 *  làm cuộn. Kéo từ một ô, tiêu đề cột/hàng, ô vuông điền của Sheet = chọn/điền như chuột. Vỏ báo nguồn (PoAndroid.fromPad): bàn di chuột → kéo là chọn
 *  ngay, chữ cũng bôi đen được; ngón tay trên màn hình → giữ một nhịp rồi kéo mới là chọn, vuốt vẫn cuộn. */
const DESK_CELL = '.grid td, .grid th, .grid .fill-handle, .grid .col-rsz, .grid .row-rsz';
const deskTouch = () => isMobileApp() && currentFormFactor() === 'desktop';
export const fromPad = () => { try { return !!androidBridge()?.fromPad?.(); } catch { return false; } };
/** tay nắm nhỏ (8–14 px): ngón đặt gần (tính tới mép tay nắm) là bắt được, kể cả khi điểm chạm nằm ngoài đối tượng */
const NEAR: [string, number][] = [['.obj-box .obj-h.br, .obj-box .obj-rot, .tt-size, .sh-pic.on .handle, .slicer .handle, .shp-h, .shp-rot, .shp-end', 16], ['.rm, .rm-tcol, .rm-edge, .split-bar', 9]];
export const installTouchDrag = shared(() => {
  type St = { el: Element; x: number; y: number; id: number; on: boolean; t: number; how: 'free' | 'x' | 'hold'; /** ô dưới con trỏ (sinh mouseenter) */ over?: Element | null; /** chữ: chỗ bắt đầu bôi đen */ text?: Range | null; desk?: boolean; menu?: boolean };
  let st: St | null = null;
  const fire = (type: string, target: EventTarget, x: number, y: number, buttons: number) =>
    target.dispatchEvent(new MouseEvent(type, { bubbles: true, cancelable: true, composed: true, view: window, clientX: x, clientY: y, screenX: x, screenY: y, button: 0, buttons }));
  const at = (x: number, y: number): EventTarget => document.elementFromPoint(x, y) ?? document.body;
  const nearHandle = (tg: Element | null, x: number, y: number): Element | null => {
    const host = tg?.closest?.('.doc-host'); if (!host || tg!.closest('.dlg, [role="menu"]')) return null;
    let best = Infinity, hit: Element | null = null;
    for (const [q, rad] of NEAR) for (const h of Array.from(host.querySelectorAll(q))) {
      if (h.closest('.np-clone')) continue; // ảnh trang thu nhỏ chép cả khung hình đang chọn
      const r = h.getBoundingClientRect(); if (!r.width && !r.height) continue;
      const d = Math.hypot(Math.max(r.left - x, 0, x - r.right), Math.max(r.top - y, 0, y - r.bottom));
      // vật nhỏ (thu nhỏ trang còn 45 %): ngón ở trong khung thì thu hẹp tầm bắt tay nắm, còn chỗ mà kéo cả vật
      const bx = h.parentElement!.matches('.obj-box, .sh-pic, .slicer') ? h.parentElement!.getBoundingClientRect() : null;
      const inside = bx && x > bx.left && x < bx.right && y > bx.top && y < bx.bottom;
      if (d <= (inside ? Math.min(rad, Math.min(bx.width, bx.height) / 5) : rad) && d < best) { best = d; hit = h; }
    }
    // thước khi con trỏ ở trong bảng: con trỏ thụt lề của ô nằm đè sát vạch cột, ngón ở ngay vạch (lệch tới 7 điểm) là kéo cột; thụt lề bắt từ phía xa vạch hơn
    if (hit?.matches('.rm')) hit = Array.from(hit.parentElement!.querySelectorAll('.rm-tcol')).slice(1).find((h) => { const r = h.getBoundingClientRect(); return Math.abs(r.left + r.width / 2 - x) <= 7; }) ?? hit;
    return hit;
  };
  const start = (e: TouchEvent) => {
    st = null;
    const desk = deskTouch();
    if (document.documentElement.dataset.zen) return; // chế độ tập trung chỉ để đọc: không kéo hình
    if (e.touches.length !== 1 || (currentFormFactor() === 'desktop' && !desk)) return;
    const tg = e.target as Element | null, sel = desk && fromPad() ? TOUCH_DRAG_SEL + ', ' + PAD_SEL : TOUCH_DRAG_SEL;
    if (desk && tg && !tg.closest(sel) && !tg.closest('.doc-host[hidden], input, textarea, select, button, [role="menu"]')) {
      const t = e.touches[0], pad = fromPad(), base = { x: t.clientX, y: t.clientY, id: t.identifier, on: false, t: Date.now(), desk: true, over: tg };
      const cell = tg.closest(DESK_CELL), txt = cell || !pad ? null : tg.closest('[contenteditable="true"]');
      if (cell) st = { ...base, el: tg, how: pad ? 'free' : 'hold' };
      else if (txt) st = { ...base, el: tg, how: 'free', text: caretAt(t.clientX, t.clientY) };
      return;
    }
    const near = tg?.closest?.('.slide') ? null : nearHandle(tg, e.touches[0].clientX, e.touches[0].clientY);
    const el = near ?? tg?.closest?.(sel);
    if (!el || el.closest('.doc-host[hidden]') || (el.matches('.dlg-head') && tg?.closest('button, input, select, textarea, a'))) return;
    const ed = tg?.closest?.('[contenteditable="true"]');
    if (ed && ed.contains(document.activeElement)) return; // đang soạn chữ trong hình: để trình duyệt chọn chữ
    const t = e.touches[0];
    // tay nắm (8 px, lại bị thu nhỏ theo trang chiếu – trên điện thoại chỉ ~4 px) quá bé cho ngón tay: ngón đặt lên hình mà cách tâm một
    // tay nắm/đầu đường nối dưới 20 px thì coi như đặt vào tay nắm đó (đổi cỡ, xoay, nối) thay vì kéo cả hình
    let pick: Element = el;
    if (el.closest('.slide') && !el.matches('.handle, .rot-h, .ln-h, .tcol-h, .ph-edge')) {
      const slide = el.closest('.slide') ?? el; let best = 20 * 20;
      for (const h of Array.from(slide.querySelectorAll('.handle, .rot-h, .ln-h, .tcol-h, .ph-edge'))) {
        const r = h.getBoundingClientRect(); if (!r.width && !r.height) continue;
        const d = (r.left + r.width / 2 - t.clientX) ** 2 + (r.top + r.height / 2 - t.clientY) ** 2;
        if (d < best) { best = d; pick = h; }
      }
    }
    st = { el: pick, x: t.clientX, y: t.clientY, id: t.identifier, on: false, t: Date.now(), how: pick.matches(X_SEL) ? 'x' : pick.matches(HOLD_SEL) ? 'hold' : 'free', desk };
  };
  const touchOf = (e: TouchEvent) => st && Array.from(e.changedTouches).find((k) => k.identifier === st!.id);
  const move = (e: TouchEvent) => {
    const t = touchOf(e); if (!st || !t) return;
    if (e.touches.length > 1) { if (st.on) fire('mouseup', at(t.clientX, t.clientY), t.clientX, t.clientY, 0); st = null; return; } // thêm ngón = chụm phóng
    if (!st.on) {
      const dx = Math.abs(t.clientX - st.x), dy = Math.abs(t.clientY - st.y);
      if (Math.hypot(dx, dy) < 6) return;
      if ((st.how === 'x' && dy >= dx) || (st.how === 'hold' && Date.now() - st.t < HOLD_MS)) { st = null; return; } // là thao tác cuộn
      st.on = true; fire('mousedown', st.el, st.x, st.y, 1);
    }
    if (e.cancelable) e.preventDefault(); // không cuộn trang khi đang kéo hình
    const now = at(t.clientX, t.clientY);
    if (st.over && now instanceof Element && now !== st.over) { // mouseenter/mouseleave của React tính từ cặp mouseout + mouseover
      const o = st.over; st.over = now;
      const ev = (type: string, el: Element, rel: Element) => el.dispatchEvent(new MouseEvent(type, { bubbles: true, cancelable: true, composed: true, view: window, clientX: t.clientX, clientY: t.clientY, buttons: 1, relatedTarget: rel }));
      if (o.isConnected) ev('mouseout', o, now);
      ev('mouseover', now, o);
    }
    fire('mousemove', now, t.clientX, t.clientY, 1);
    if (st.text) {
      const r = caretAt(t.clientX, t.clientY), s = window.getSelection();
      if (r && s && st.text.startContainer.isConnected) s.setBaseAndExtent(st.text.startContainer, st.text.startOffset, r.startContainer, r.startOffset);
    }
  };
  const end = (e: TouchEvent) => {
    const t = touchOf(e); if (!st || !t) return;
    if (st.on) { if (e.cancelable) e.preventDefault(); fire('mouseup', at(t.clientX, t.clientY), t.clientX, t.clientY, 0); }
    else if ((st.desk || st.how === 'hold') && !st.text && e.type === 'touchend' && (st.menu || Date.now() - st.t > (st.desk ? 600 : holdMs()))) { // giữ mà không kéo: mở menu chuột phải lúc nhấc
      if (e.cancelable) e.preventDefault();
      const { el, x, y } = st; st = null; el.dispatchEvent(new MouseEvent('contextmenu', { bubbles: true, cancelable: true, view: window, clientX: x, clientY: y, button: 2 }));
    }
    st = null;
  };
  // chạm giữ đủ lâu thì menu ngữ cảnh mở ra: không kéo nữa
  // (DeX giữ rồi kéo để chọn ô, dải mảnh nằm ngang giữ rồi kéo để đổi cao hàng: hoãn menu tới khi nhấc tay, giữ lâu hơn nửa giây vẫn kéo được)
  const ctx = (e: MouseEvent) => {
    if (st && (st.desk || st.how === 'hold') && !st.text) { if (!st.on) st.menu = true; e.preventDefault(); e.stopImmediatePropagation(); return; }
    if (st && !st.on) st = null;
  };
  window.addEventListener('contextmenu', ctx, true);
  document.addEventListener('touchstart', start, { passive: true, capture: true });
  document.addEventListener('touchmove', move, { passive: false, capture: true });
  document.addEventListener('touchend', end, { passive: false, capture: true });
  document.addEventListener('touchcancel', end, { capture: true });
  return () => {
    window.removeEventListener('contextmenu', ctx, true);
    document.removeEventListener('touchstart', start, true); document.removeEventListener('touchmove', move, true);
    document.removeEventListener('touchend', end, true); document.removeEventListener('touchcancel', end, true);
  };
});
