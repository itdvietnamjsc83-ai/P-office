import { useEffect, useLayoutEffect, useRef, useState, type ReactNode } from 'react';
import { Check } from 'lucide-react';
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
}

/** Menu nổi đặt tại tọa độ màn hình; tự đóng khi bấm ra ngoài hoặc Esc */
export function PopupMenu(p: { x: number; y: number; items: MenuItem[]; cols?: number; onClose: () => void; minWidth?: number }) {
  const ref = useRef<HTMLDivElement>(null);
  const [pos, setPos] = useState({ x: p.x, y: p.y });
  useLayoutEffect(() => {
    const el = ref.current;
    if (!el) return;
    const r = el.getBoundingClientRect();
    let { x, y } = { x: p.x, y: p.y };
    if (x + r.width > window.innerWidth - 4) x = Math.max(4, window.innerWidth - r.width - 4);
    if (y + r.height > window.innerHeight - 4) y = Math.max(4, window.innerHeight - r.height - 4);
    setPos({ x, y });
  }, [p.x, p.y]);
  useEffect(() => {
    const down = (e: MouseEvent) => {
      if (ref.current && !ref.current.contains(e.target as Node)) p.onClose();
    };
    // Esc chỉ đóng menu (không đóng luôn hộp thoại phía sau): bắt ở pha capture và chặn lan truyền
    const key = (e: KeyboardEvent) => { if (e.key === 'Escape') { e.stopImmediatePropagation(); p.onClose(); } };
    // chuột: gắn sau một nhịp để cú bấm mở menu không đóng ngay menu; phím Esc gắn ngay (bấm Esc thật nhanh sau khi mở
    // menu không được lọt xuống đóng luôn trang Tệp/hộp thoại phía sau)
    window.addEventListener('keydown', key, true);
    const t = setTimeout(() => {
      window.addEventListener('mousedown', down);
    });
    return () => {
      clearTimeout(t);
      window.removeEventListener('mousedown', down);
      window.removeEventListener('keydown', key, true);
    };
  }, [p]);
  const gridded = !!p.cols;
  return (
    <div
      ref={ref}
      className={'pop-menu' + (gridded ? ' gridded' : '')}
      style={{ left: pos.x, top: pos.y, minWidth: p.minWidth, gridTemplateColumns: gridded ? `repeat(${p.cols}, auto)` : undefined }}
      onMouseDown={(e) => e.preventDefault()}
      role="menu"
    >
      {p.items.map((it0, i) => {
        // mục không tự khai icon: tra biểu tượng mặc định theo nhãn (icon: null = không có biểu tượng)
        const it = it0.icon === undefined && !it0.preview && !it0.swatch && !it0.desc && !it0.header && !it0.sep ? { ...it0, icon: autoIcon(it0.label) } : it0;
        if (it.sep) return <div key={i} className="pm-sep" />;
        if (it.header) return <div key={i} className="pm-head">{it.label}</div>;
        if (it.swatch) return (
          <button key={i} role="menuitem" className={'pm-sw' + (it.checked ? ' on' : '')} title={it.label} aria-label={it.label} style={{ background: it.swatch }}
            onClick={() => { p.onClose(); it.onClick?.(); }} />
        );
        return (
          <button
            key={i}
            role="menuitem"
            className={'pm-item' + (it.preview ? ' has-prev' : '') + (it.desc ? ' rich' : '')}
            disabled={it.disabled}
            onClick={() => {
              p.onClose();
              it.onClick?.();
            }}
          >
            {it.preview ? (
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
    </div>
  );
}

/** Tiện ích: mở menu dưới một phần tử */
export function useMenu() {
  const [m, setM] = useState<null | { x: number; y: number; items: MenuItem[]; cols?: number }>(null);
  const openAt = (x: number, y: number, items: MenuItem[], cols?: number) => setM({ x, y, items, cols });
  const openBelow = (el: HTMLElement, items: MenuItem[], cols?: number) => {
    const r = el.getBoundingClientRect();
    setM({ x: r.left, y: r.bottom + 2, items, cols });
  };
  const node = m && <PopupMenu x={m.x} y={m.y} items={m.items} cols={m.cols} onClose={() => setM(null)} />;
  return { openAt, openBelow, node, close: () => setM(null) };
}
