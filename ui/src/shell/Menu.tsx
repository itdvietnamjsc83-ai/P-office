import { useEffect, useLayoutEffect, useRef, useState, type ReactNode } from 'react';
import { Check, ChevronRight } from 'lucide-react';
import { autoIcon } from './menu-icons';
import { fmtShortcut } from './shortcuts';

/** Một mục trong menu thả xuống / menu chuột phải */
export interface MenuItem {
  label?: string;
  onClick?: () => void;
  checked?: boolean;
  disabled?: boolean;
  shortcut?: string;
  /** dòng tiêu đề nhóm (không bấm được) */
  header?: boolean;
  /** đường phân cách */
  sep?: boolean;
  /** hình xem trước (dùng cho thư viện mẫu) */
  preview?: ReactNode;
  /** ô màu gọn (không chú thích, tên màu hiện khi rê chuột) */
  swatch?: string;
  /** biểu tượng minh họa bên trái (mục kiểu Excel: hình + tiêu đề + mô tả); null = không có biểu tượng; bỏ trống = tra theo nhãn (menu-icons.tsx) */
  icon?: ReactNode;
  /** dòng mô tả ngắn dưới tiêu đề */
  desc?: string;
  /** menu con (như Excel: Định dạng có điều kiện › Quy tắc tô sáng ô ▸): rê chuột hoặc bấm để mở; subCols: dạng lưới (thư viện) */
  sub?: MenuItem[] | (() => MenuItem[]);
  subCols?: number;
  /** thư viện kiểu Excel: chỉ hiện hình xem trước, tên hiện khi rê chuột */
  compact?: boolean;
  /** rê chuột vào/ra mục (xem trước trực tiếp như Excel: thanh dữ liệu, thang màu… hiện ngay trên vùng chọn) */
  hover?: (on: boolean) => void;
  /** menu chuột phải trên mục (như thư viện Kiểu ô của Excel: Áp dụng, Sửa…, Nhân bản…, Xóa) */
  ctx?: () => MenuItem[];
  /** bấm mục không đóng menu (như menu Tùy chỉnh thanh trạng thái của Excel: bật/tắt nhiều mục liền) */
  keepOpen?: boolean;
  /** hàng nút nhỏ (Đậm, Nghiêng, cỡ chữ…): bấm không đóng menu */
  bar?: { label: string; glyph: ReactNode; on?: boolean; /** bấm xong thì đóng menu */ close?: boolean; onClick: () => void }[];
}
/** menu đang mở theo thứ tự (menu con sau cùng) – Esc chỉ đóng menu trên cùng */
const MENU_STACK: object[] = [];

/* chạm giữ mở menu ngay dưới ngón tay: Chromium phát kèm chuột giả lên mục nằm dưới ngón, không được tính là rê chuột để tự bung menu con */
let fingerOn = false, fingerAt = 0;
if (typeof window !== 'undefined') for (const ev of ['touchstart', 'touchend', 'touchcancel'] as const) window.addEventListener(ev, (e) => { fingerOn = e.touches.length > 0; fingerAt = Date.now(); }, { capture: true, passive: true });
const touching = () => fingerOn || Date.now() - fingerAt < 800;

/** Menu nổi đặt tại tọa độ màn hình; tự đóng khi bấm ra ngoài hoặc Esc */
/** bấm lại đúng nút đã mở menu thì chỉ đóng (như Office), không mở lại ngay */
let toggled: { el: HTMLElement; at: number } | null = null;
const markToggle = (el: HTMLElement) => { toggled = { el, at: Date.now() }; };
/** true nếu cú bấm này trên nút vừa đóng menu của chính nó – nút không mở lại menu. Chỉ tính cho đúng một cú bấm: bấm tiếp ngay sau đó thì mở lại */
export const justClosedBy = (el: HTMLElement | null) => {
  const yes = !!el && !!toggled && toggled.el === el && Date.now() - toggled.at < 600;
  toggled = null;
  return yes;
};

export function PopupMenu(p: { x: number; y: number; items: MenuItem[]; cols?: number; onClose: () => void; minWidth?: number; anchor?: HTMLElement | null; /** chọn một mục: đóng cả chuỗi menu (menu con) */ onPick?: () => void; /** menu con: tràn phải thì đặt cạnh phải tại altX */ altX?: number; onHover?: () => void }) {
  const ref = useRef<HTMLDivElement>(null);
  const [pos, setPos] = useState({ x: p.x, y: p.y });
  const [subOpen, setSubOpen] = useState<null | { i: number; x: number; y: number; altX: number }>(null);
  const [ctxOpen, setCtxOpen] = useState<null | { items: MenuItem[]; x: number; y: number }>(null);
  const subTimer = useRef(0);
  const me = useRef({});
  /** mục đang được rê chuột có xem trước trực tiếp: đóng menu thì tắt xem trước */
  const hovered = useRef<{ i: number; fn: (on: boolean) => void } | null>(null);
  useEffect(() => { const tok = me.current; MENU_STACK.push(tok); return () => { const i = MENU_STACK.lastIndexOf(tok); if (i >= 0) MENU_STACK.splice(i, 1); clearTimeout(subTimer.current); hovered.current?.fn(false); hovered.current = null; }; }, []);
  const hoverOn = (i: number, it: MenuItem) => { if (hovered.current?.i === i) return; hovered.current?.fn(false); hovered.current = it.hover ? { i, fn: it.hover } : null; it.hover?.(true); };
  const hoverOff = (i: number) => { if (hovered.current?.i === i) { hovered.current.fn(false); hovered.current = null; } };
  const pick = p.onPick ?? p.onClose;
  /** mục bật/tắt giữ menu mở: dấu tích đổi ngay tại chỗ, kể cả khi danh sách mục được dựng một lần lúc mở (Ribbon) */
  const [flip, setFlip] = useState<Record<number, boolean>>({});
  const openSub = (i: number, el: HTMLElement, now = false) => {
    clearTimeout(subTimer.current);
    const go = () => { const r = el.getBoundingClientRect(); setSubOpen({ i, x: r.right - 3, y: r.top - 5, altX: r.left + 3 }); };
    if (now) go(); else subTimer.current = window.setTimeout(go, 140);
  };
  const leaveSub = () => { clearTimeout(subTimer.current); subTimer.current = window.setTimeout(() => setSubOpen(null), 220); };
  useLayoutEffect(() => {
    const el = ref.current;
    if (!el) return;
    const r = el.getBoundingClientRect();
    let { x, y } = { x: p.x, y: p.y };
    if (x + r.width > window.innerWidth - 4) x = p.altX !== undefined && p.altX - r.width >= 4 ? p.altX - r.width : Math.max(4, window.innerWidth - r.width - 4);
    if (y + r.height > window.innerHeight - 4) y = Math.max(4, window.innerHeight - r.height - 4);
    setPos({ x, y });
  }, [p.x, p.y]);
  // onClose luôn lấy bản mới nhất nhưng KHÔNG gắn lại trình nghe mỗi lần cha vẽ lại: trước đây cú bấm ra ngoài làm cha vẽ lại
  // (vd. chọn ô ở Sheet) → React gỡ trình nghe mousedown của window trước khi sự kiện tới window → menu không đóng.
  const closeRef = useRef(p.onClose);
  closeRef.current = p.onClose;
  useEffect(() => {
    const close = () => closeRef.current();
    // bấm (chuột trái/phải) ở bất kỳ đâu ngoài menu: đóng – bắt ở pha capture nên phần tử chặn lan truyền vẫn không giữ menu lại
    const down = (e: MouseEvent) => {
      if (ref.current && !ref.current.contains(e.target as Node)) {
        if (p.anchor && p.anchor.contains(e.target as Node)) markToggle(p.anchor);
        close();
      }
    };
    // Esc chỉ đóng menu (không đóng luôn hộp thoại phía sau): bắt ở pha capture và chặn lan truyền
    const key = (e: KeyboardEvent) => { if (e.key === 'Escape' && MENU_STACK[MENU_STACK.length - 1] === me.current) { e.stopImmediatePropagation(); close(); } };
    // như Office: chuyển sang cửa sổ/ứng dụng khác, đổi cỡ cửa sổ hay cuộn vùng phía sau cũng đóng menu
    const blur = () => close();
    const scroll = (e: Event) => { if (ref.current && e.target instanceof Node && !ref.current.contains(e.target)) close(); };
    window.addEventListener('keydown', key, true);
    window.addEventListener('blur', blur);
    window.addEventListener('resize', blur);
    // chuột: gắn sau một nhịp để cú bấm mở menu không đóng ngay menu; phím Esc gắn ngay (bấm Esc thật nhanh sau khi mở
    // menu không được lọt xuống đóng luôn trang Tệp/hộp thoại phía sau)
    const t = setTimeout(() => {
      window.addEventListener('mousedown', down, true);
      window.addEventListener('scroll', scroll, true);
    });
    return () => {
      clearTimeout(t);
      window.removeEventListener('mousedown', down, true);
      window.removeEventListener('scroll', scroll, true);
      window.removeEventListener('keydown', key, true);
      window.removeEventListener('blur', blur);
      window.removeEventListener('resize', blur);
    };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);
  const gridded = !!p.cols;
  return (
    <div
      ref={ref}
      className={'pop-menu' + (gridded ? ' gridded' : '')}
      style={{ left: pos.x, top: pos.y, minWidth: p.minWidth, gridTemplateColumns: gridded ? `repeat(${p.cols}, auto)` : undefined }}
      onMouseDown={(e) => e.preventDefault()}
      onMouseEnter={p.onHover}
      role="menu"
    >
      {p.items.map((it0, i) => {
        // mục không tự khai icon: tra biểu tượng mặc định theo nhãn (icon: null = không có biểu tượng)
        const itA = it0.keepOpen && it0.checked !== undefined && flip[i] !== undefined ? { ...it0, checked: flip[i] } : it0;
        const it = itA.icon === undefined && !it0.preview && !it0.swatch && !it0.desc && !it0.header && !it0.sep && !it0.bar ? { ...itA, icon: autoIcon(it0.label) } : itA;
        if (it.sep) return <div key={i} className="pm-sep" />;
        if (it.bar) return <div key={i} className="pm-bar" role="group">{it.bar.map((b) => <button key={b.label} type="button" title={b.label} aria-label={b.label} aria-pressed={!!b.on} className={b.on ? 'on' : ''} onClick={() => { if (b.close) pick(); b.onClick(); }}>{b.glyph}</button>)}</div>;
        if (it.header) return <div key={i} className="pm-head">{it.label}</div>;
        if (it.swatch) return (
          <button key={i} role="menuitem" className={'pm-sw' + (it.checked ? ' on' : '')} title={it.label} aria-label={it.label} style={{ background: it.swatch }}
            onClick={() => { pick(); it.onClick?.(); }} />
        );
        if (it.sub) return (
          <button key={i} role="menuitem" aria-haspopup="menu" aria-expanded={subOpen?.i === i} className={'pm-item has-sub' + (subOpen?.i === i ? ' open' : '')} disabled={it.disabled}
            onPointerEnter={(e) => { if (e.pointerType !== 'touch' && !touching()) openSub(i, e.currentTarget); }} onClick={(e) => openSub(i, e.currentTarget, true)}>
            <span className={'pm-check' + (it.icon ? ' has-ico' : '')}>{it.icon}</span>
            <span className="pm-label">{it.label}</span>
            <span className="pm-sub-ar"><ChevronRight size={13} /></span>
          </button>
        );
        return (
          <button
            key={i}
            role="menuitem"
            className={'pm-item' + (it.preview ? ' has-prev' : '') + (it.compact ? ' compact' : '') + (it.compact && it.checked ? ' on' : '') + (it.desc ? ' rich' : '')}
            disabled={it.disabled}
            onMouseEnter={() => { if (subOpen) leaveSub(); hoverOn(i, it0); }}
            onMouseLeave={() => hoverOff(i)}
            title={it.compact ? it.label : undefined}
            aria-label={it.compact ? it.label : undefined}
            aria-checked={it.checked !== undefined ? !!it.checked : undefined}
            data-keep={it0.keepOpen ? '' : undefined}
            onContextMenu={(e) => { e.preventDefault(); if (it0.ctx) { hoverOff(i); setSubOpen(null); setCtxOpen({ items: it0.ctx(), x: e.clientX, y: e.clientY }); } }}
            onClick={() => {
              hoverOff(i);
              if (!it0.keepOpen) pick();
              else if (it0.checked !== undefined) setFlip((f) => ({ ...f, [i]: !it.checked }));
              it.onClick?.();
            }}
          >
            {it.preview && it.compact ? (
              <span className="pm-prev">{it.preview}</span>
            ) : it.preview ? (
              <>
                <span className="pm-prev">{it.preview}</span>
                <span className="pm-cap">{it.label}</span>
              </>
            ) : it.desc ? (
              <>
                <span className="pm-ico">{it.icon}</span>
                <span className="pm-rich">
                  <span className="pm-title">{it.label}</span>
                  {it.desc && <span className="pm-desc">{it.desc}</span>}
                </span>
                {it.shortcut && <span className="pm-key">{fmtShortcut(it.shortcut)}</span>}
                {it.checked && <span className="pm-check"><Check size={13} /></span>}
              </>
            ) : (
              <>
                <span className={'pm-check' + (it.icon ? ' has-ico' : '')}>{it.icon ?? (it.checked && <Check size={13} />)}</span>
                <span className="pm-label">{it.label}</span>
                {it.shortcut && <span className="pm-key">{fmtShortcut(it.shortcut)}</span>}
                {it.icon && it.checked && <span className="pm-on"><Check size={13} /></span>}
              </>
            )}
          </button>
        );
      })}
      {subOpen && p.items[subOpen.i]?.sub && (() => {
        const s = p.items[subOpen.i].sub!;
        return <PopupMenu key={subOpen.i} x={subOpen.x} y={subOpen.y} altX={subOpen.altX} items={typeof s === 'function' ? s() : s} cols={p.items[subOpen.i].subCols} onClose={() => setSubOpen(null)} onPick={pick} onHover={() => clearTimeout(subTimer.current)} />;
      })()}
      {ctxOpen && <PopupMenu x={ctxOpen.x} y={ctxOpen.y} items={ctxOpen.items} onClose={() => setCtxOpen(null)} onPick={pick} />}
    </div>
  );
}

/** Tiện ích: mở menu dưới một phần tử */
export function useMenu() {
  const [m, setM] = useState<null | { x: number; y: number; items: MenuItem[]; cols?: number; anchor?: HTMLElement }>(null);
  const openAt = (x: number, y: number, items: MenuItem[], cols?: number) => setM({ x, y, items, cols });
  const openBelow = (el: HTMLElement, items: MenuItem[], cols?: number) => {
    if (justClosedBy(el)) return;
    const r = el.getBoundingClientRect();
    setM({ x: r.left, y: r.bottom + 2, items, cols, anchor: el });
  };
  const node = m && <PopupMenu x={m.x} y={m.y} items={m.items} cols={m.cols} anchor={m.anchor} onClose={() => setM(null)} />;
  return { openAt, openBelow, node, close: () => setM(null) };
}
