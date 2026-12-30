/* =====================================================================
   Phím tắt chung: mọi phím tắt hiện trên Ribbon và trong menu đều chạy được
   (góp ý chạy thử 1.0.0: "các lệnh có phím tắt nhưng phím tắt chưa dùng được").
   - Ctrl và ⌘ (macOS) tương đương; trên macOS hiển thị ⌘ ⌥ ⇧ ⌃.
   - Bắt ở pha capture: chặn mặc định của trình duyệt (Ctrl+R tải lại, Ctrl+D đánh dấu…),
     nhưng chỉ chạy lệnh SAU khi các bộ xử lý riêng của ứng dụng đã có cơ hội xử lý
     (nếu chúng gọi preventDefault thì không chạy lại lần nữa).
   - Không đụng tới: sao chép/cắt/dán, chọn tất cả, hoàn tác (để mặc định của hệ thống),
     phím đơn (Delete, Esc, PgUp…), ô nhập liệu và hộp thoại.
   ===================================================================== */
import type { Tab, Cmd } from './types';
import type { MenuItem } from './Menu';

export const IS_MAC = typeof navigator !== 'undefined' && /Mac|iPhone|iPad/.test(navigator.platform || navigator.userAgent);
/** Phím macOS dành riêng cho hệ thống với ⌘ (ẩn ứng dụng, thu nhỏ, thoát…) → hiển thị ⌃ */
const MAC_SYS = new Set(['H', 'M', 'Q', '`']);

interface Combo { ctrl: boolean; alt: boolean; shift: boolean; key: string }
function parse(s: string): Combo | null {
  const parts = s.split('+');
  // "Ctrl+Shift+=" → ['Ctrl','Shift','=']; "Ctrl++" không dùng
  const key = parts.pop() ?? '';
  if (!key) return null;
  const mods = new Set(parts.map((x) => x.toLowerCase()));
  return { ctrl: mods.has('ctrl') || mods.has('cmd'), alt: mods.has('alt'), shift: mods.has('shift'), key: key.length === 1 ? key.toUpperCase() : key.toLowerCase() };
}
/** Tên phím theo vị trí vật lý (không phụ thuộc Option/Shift làm đổi ký tự) */
function keyOf(e: KeyboardEvent): string {
  const c = e.code || '';
  if (/^Key[A-Z]$/.test(c)) return c.slice(3);
  if (/^Digit\d$/.test(c)) return c.slice(5);
  if (/^Numpad\d$/.test(c)) return c.slice(6);
  const map: Record<string, string> = { Equal: '=', Minus: '-', Backquote: '`', BracketLeft: '[', BracketRight: ']', Semicolon: ';', Quote: "'", Comma: ',', Period: '.', Slash: '/', Backslash: '\\', NumpadMultiply: '*', NumpadAdd: '+', NumpadSubtract: '-' };
  if (map[c]) return map[c];
  return e.key.length === 1 ? e.key.toUpperCase() : e.key.toLowerCase();
}
function matches(c: Combo, e: KeyboardEvent): boolean {
  const ctrl = e.ctrlKey || e.metaKey;
  if (ctrl !== c.ctrl || e.altKey !== c.alt) return false;
  const k = keyOf(e);
  // "Ctrl+*" = Ctrl+Shift+8 trên bàn phím Mỹ hoặc phím * của bàn số
  if (c.key === '*') return e.key === '*' || k === '*' || (e.shiftKey && e.code === 'Digit8');
  if (c.key === '+') return e.key === '+' || k === '+';
  return e.shiftKey === c.shift && k === c.key;
}
/** Những phím để mặc định của hệ thống/ứng dụng tự xử lý */
const NATIVE = new Set(['C', 'X', 'V', 'A', 'Z', 'Y']);
const usable = (c: Combo) => (c.ctrl || c.alt || /^f\d+$/.test(c.key)) && !(c.ctrl && !c.alt && !c.shift && NATIVE.has(c.key)) && !(c.ctrl && c.shift && !c.alt && c.key === 'Z');

/** Danh sách (phím tắt, hành động) từ Ribbon – kể cả menu thả xuống (menu dạng hàm chỉ dựng khi cần) */
function* commands(tabs: Tab[], deep: boolean): Generator<{ sc: string; run: () => void; disabled?: boolean }> {
  const fromMenu = function* (items: MenuItem[]) { for (const m of items) if (m.shortcut && m.onClick) yield { sc: m.shortcut, run: m.onClick, disabled: m.disabled }; };
  const fromCmd = function* (c: Cmd) {
    if (c.shortcut && c.onClick) yield { sc: c.shortcut, run: c.onClick, disabled: c.disabled };
    if (Array.isArray(c.menu)) yield* fromMenu(c.menu);
    else if (deep && typeof c.menu === 'function') { try { yield* fromMenu(c.menu()); } catch { /* menu cần ngữ cảnh – bỏ qua */ } }
  };
  for (const t of tabs) for (const g of t.groups) for (const it of g.items) {
    if (it.type === 'big') yield* fromCmd(it.cmd);
    else if (it.type === 'stack') for (const c of it.rows.flat()) yield* fromCmd(c);
  }
}
export function findShortcut(tabs: Tab[], e: KeyboardEvent): (() => void) | null {
  for (const deep of [false, true]) {
    for (const x of commands(tabs, deep)) {
      const c = parse(x.sc);
      if (c && usable(c) && matches(c, e)) return x.disabled ? () => undefined : x.run;
    }
  }
  return null;
}

/** Gắn bộ phím tắt chung cho một cửa sổ ứng dụng; trả về hàm gỡ */
export function attachShortcuts(getTabs: () => Tab[], isActive: () => boolean): () => void {
  const onKey = (e: KeyboardEvent) => {
    if (document.documentElement.dataset.zen) return; // chế độ tập trung trên máy cảm ứng chỉ để đọc (focus-read.tsx)
    // sự kiện giả chỉ nhận từ nút trên thanh cảm ứng (sendShortcut): nút Tìm của điện thoại, máy tính bảng
    if (!(e.isTrusted || (e as KeyboardEvent & { poCmd?: boolean }).poCmd) || !isActive() || e.repeat && !(e.ctrlKey || e.metaKey)) return;
    if (!(e.ctrlKey || e.metaKey || e.altKey || /^F\d+$/.test(e.key))) return;
    const t = e.target as HTMLElement | null;
    if (t?.closest?.('input, textarea, select, .dlg, .pop-menu, [role="dialog"]')) return;
    const run = findShortcut(getTabs(), e);
    if (!run) return;
    // chặn mặc định của trình duyệt ngay; chỉ chạy lệnh nếu không bộ xử lý riêng nào đã xử lý
    let handled = false, done = false;
    const orig = e.preventDefault.bind(e);
    try { Object.defineProperty(e, 'preventDefault', { value: () => { handled = true; orig(); }, configurable: true }); } catch { /* bỏ qua */ }
    orig();
    // chạy ngay cuối chính sự kiện phím này (pha nổi bọt ở window, sau mọi bộ xử lý của ứng dụng) – không đợi
    // hẹn giờ: trình duyệt ưu tiên phím gõ tiếp theo hơn hẹn giờ nên Ctrl+B rồi gõ nhanh sẽ có chữ chưa đậm
    const finish = () => { if (done) return; done = true; window.removeEventListener('keydown', after); if (!handled) run(); };
    const after = (ev: KeyboardEvent) => { if (ev === e) finish(); };
    window.addEventListener('keydown', after);
    // bộ xử lý nào đó dừng lan truyền sự kiện (không tới pha nổi bọt) → chạy sau
    setTimeout(finish, 0);
  };
  window.addEventListener('keydown', onKey, true);
  return () => window.removeEventListener('keydown', onKey, true);
}

/** Hiển thị phím tắt theo hệ điều hành: macOS dùng ⌘ ⌥ ⇧ (⌃ cho phím hệ thống dành riêng) */
export function fmtShortcut(s?: string): string | undefined {
  if (!s || !IS_MAC) return s;
  const c = parse(s);
  if (!c) return s;
  const key = c.key.length === 1 ? c.key : c.key[0].toUpperCase() + c.key.slice(1);
  const keyName = ({ Enter: '↩', Delete: '⌦', Esc: '⎋', Pgup: '⇞', Pgdn: '⇟' } as Record<string, string>)[key] ?? key;
  return `${c.ctrl && MAC_SYS.has(c.key) ? '⌃' : ''}${c.alt ? '⌥' : ''}${c.shift ? '⇧' : ''}${c.ctrl && !MAC_SYS.has(c.key) ? '⌘' : ''}${keyName}`;
}
