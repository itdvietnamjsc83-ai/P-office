import { raw, rawA } from '../i18n/raw';
import { IS_MAC } from './shortcuts';
/** C24: bản Mac không có thanh tiêu đề riêng → chỗ trống của dải tab là nơi kéo dời cửa sổ, bấm đúp để phóng to (Windows, Linux giữ thanh tiêu đề của hệ thống) */
const dragZone = IS_MAC && isDesktop() ? { 'data-tauri-drag-region': '' } : {};
import { useEffect, useRef, useState, type MouseEvent, type PointerEvent } from 'react';
import { Home, Plus, X, AppWindow, FileText, Table, Presentation, FolderOpen, CopyPlus, Maximize2, CircleHelp, BookOpen, Keyboard, Info } from 'lucide-react';
import { showAbout } from './DevInfo';
import { showGuide, showKeys } from './Guide';
import { openAppWindow, toggleFullscreen, isDesktop } from './desktop';
import { PopupMenu, type MenuItem } from './Menu';
import { APPS, type AppId } from './types';
import { getWinMode, oneWindow, setWinMode } from './docs';
import { dragOut, dragOver, hostTabs, screenAt } from './tab-move';
import { notify, soon } from './ui';

/** Toàn màn hình: bản cài đặt đổi cửa sổ, bản web dùng toàn màn hình của trình duyệt */
const fullScreen = () => { if (isDesktop()) void toggleFullscreen(); else if (document.fullscreenElement) void document.exitFullscreen(); else void document.documentElement.requestFullscreen?.().catch(() => undefined); };

export type DocApp = Exclude<AppId, 'center'>;
export interface OpenDoc { id: number; app: DocApp; name: string; file?: import('./files').OpenedFile; dirty?: boolean; template?: string; /** chuyển từ cửa sổ khác với thay đổi chưa lưu */ startDirty?: boolean; /** tài liệu mẫu có nội dung minh họa (không có thì là trang trắng) */ sample?: boolean }

/** Thanh tab tệp trên cùng (giống phần mềm chỉnh sửa PDF): tab Trang chủ + mỗi tệp một tab, nút + mở thêm. */
export function DocTabs(p: {
  docs: OpenDoc[]; active: number | 'center';
  setActive: (id: number | 'center') => void;
  openDoc: (app: DocApp, name?: string) => void;
  /** Mở tệp từ máy (hộp thoại chọn tệp) */
  openAny?: () => void;
  closeDoc: (id: number) => void; closeOthers: (id: number) => void; closeAll: () => void;
  detach: (id: number) => void; reorder: (from: number, to: number) => void;
  /** thả tab ngoài cửa sổ này (tọa độ màn hình) */
  moveOut: (id: number, at: { x: number; y: number }) => void;
  /** nhận tab của cửa sổ khác */
  takeDoc: (token: string, at?: number) => Promise<boolean>;
}) {
  const [menu, setMenu] = useState<{ x: number; y: number; items: MenuItem[] } | null>(null);
  /* Kéo tab: trong thanh tab thì đổi thứ tự; ra ngoài cửa sổ rồi thả vào thanh tab của cửa sổ P.Office khác thì ghép sang đó (tab-move.ts) */
  const bar = useRef<HTMLDivElement>(null);
  const [drag, setDrag] = useState<number | null>(null);
  const [over, setOver] = useState<number | null>(null);
  const [ghost, setGhost] = useState<{ x: number; y: number; name: string } | null>(null);
  const moved = useRef(false);
  /** vị trí chèn theo tọa độ ngang: trước tab đầu tiên có nửa phải nằm bên phải con trỏ */
  const slot = (x: number) => { const l = Array.from(bar.current?.querySelectorAll('.doc-tab:not(.home)') ?? [], (e) => e.getBoundingClientRect()); const i = l.findIndex((q) => x < q.left + q.width / 2); return i < 0 ? l.length : i; };
  /** con trỏ trên thanh tab; tab của cửa sổ khác thả trúng thanh tiêu đề ngay phía trên cũng nhận */
  const onBar = (q: { x: number; y: number }, above = 0) => { const b = bar.current?.getBoundingClientRect(); return !!b && q.x >= b.left && q.x <= b.right && q.y >= b.top - above && q.y <= b.bottom + 8; };
  const hostRef = useRef({ indexAt: (_: { x: number; y: number }): number | null => null, hint: (_: number | null) => { /* gắn ở dưới */ }, take: p.takeDoc });
  hostRef.current = { indexAt: (q) => (onBar(q, 40) ? slot(q.x) : null), hint: setOver, take: p.takeDoc };
  useEffect(() => hostTabs(() => hostRef.current), []);
  const beginDrag = (e: PointerEvent<HTMLButtonElement>, d: OpenDoc, i: number) => {
    moved.current = false;
    if (e.button !== 0 || e.pointerType === 'touch' || (e.target as HTMLElement).closest('.dt-x')) return;
    const tab = e.currentTarget, x0 = e.clientX, y0 = e.clientY; let told = 0, away = false;
    const inside = (ev: globalThis.PointerEvent) => ev.clientX >= 0 && ev.clientY >= 0 && ev.clientX < window.innerWidth && ev.clientY < window.innerHeight;
    const mv = (ev: globalThis.PointerEvent) => {
      if (!moved.current) { if (Math.hypot(ev.clientX - x0, ev.clientY - y0) < 6) return; moved.current = true; tab.setPointerCapture(ev.pointerId); setDrag(i); document.body.classList.add('tab-dragging'); }
      const c = { x: ev.clientX, y: ev.clientY };
      setGhost(inside(ev) ? { ...c, name: d.name } : null); setOver(onBar(c) ? slot(c.x) : null);
      if (inside(ev)) { if (away) { away = false; dragOut(); } } else if (Date.now() - told > 60) { told = Date.now(); away = true; dragOver(screenAt(ev)); }
    };
    const end = (ev: globalThis.PointerEvent | KeyboardEvent) => {
      if (ev instanceof KeyboardEvent && ev.key !== 'Escape') return;
      tab.removeEventListener('pointermove', mv); tab.removeEventListener('pointerup', end); tab.removeEventListener('pointercancel', end); window.removeEventListener('keydown', end, true);
      if (!moved.current) return;
      document.body.classList.remove('tab-dragging'); setDrag(null); setOver(null); setGhost(null); if (away) dragOut();
      if (ev instanceof KeyboardEvent) { ev.preventDefault(); ev.stopPropagation(); return; }
      if (ev.type !== 'pointerup') return;
      if (!inside(ev)) { p.moveOut(d.id, screenAt(ev)); return; }
      if (onBar({ x: ev.clientX, y: ev.clientY })) { const s = slot(ev.clientX), to = s > i ? s - 1 : s; if (to !== i) p.reorder(i, to); }
    };
    tab.addEventListener('pointermove', mv); tab.addEventListener('pointerup', end); tab.addEventListener('pointercancel', end); window.addEventListener('keydown', end, true);
  };
  const [mode, setMode] = useState(getWinMode());
  const tabMenu = (e: MouseEvent, d: OpenDoc) => {
    e.preventDefault();
    setMenu({ x: e.clientX, y: e.clientY, items: [
      ...(oneWindow() ? [] : [{ label: 'Mở trong cửa sổ riêng', icon: <AppWindow size={16} />, onClick: () => p.detach(d.id) }, { sep: true } as MenuItem]),
      { label: 'Đóng', shortcut: 'Ctrl+W', icon: <X size={16} />, onClick: () => p.closeDoc(d.id) },
      { label: 'Đóng các tab khác', disabled: p.docs.length < 2, onClick: () => p.closeOthers(d.id) },
      { label: 'Đóng tất cả', onClick: p.closeAll },
    ] });
  };
  const addMenu = (e: MouseEvent) => {
    const r = (e.currentTarget as HTMLElement).getBoundingClientRect();
    setMenu({ x: r.left, y: r.bottom + 2, items: [
      { header: true, label: 'Tạo mới' },
      { label: 'Tài liệu Writer', icon: <FileText size={16} color={APPS.writer.accent} />, onClick: () => p.openDoc('writer') },
      { label: 'Bảng tính Sheet', icon: <Table size={16} color={APPS.sheet.accent} />, onClick: () => p.openDoc('sheet') },
      { label: 'Trình chiếu Slide', icon: <Presentation size={16} color={APPS.slide.accent} />, onClick: () => p.openDoc('slide') },
      { sep: true },
      { label: 'Mở tệp…', shortcut: 'Ctrl+O', icon: <FolderOpen size={16} />, onClick: () => p.openAny ? p.openAny() : notify('Hộp thoại mở tệp') },
      ...(oneWindow() ? [] : [{ sep: true } as MenuItem, { label: 'Mỗi tệp một cửa sổ riêng', checked: mode === 'windows', icon: <AppWindow size={16} />, onClick: () => { const m = mode === 'windows' ? 'tabs' : 'windows'; setWinMode(m); setMode(m); } }]),
    ] });
  };
  useEffect(() => { const k = (e: KeyboardEvent) => { if (e.key === 'F11' && !e.shiftKey && !e.ctrlKey && !e.altKey && !e.metaKey) { e.preventDefault(); fullScreen(); } }; window.addEventListener('keydown', k); return () => window.removeEventListener('keydown', k); }, []);
  // cảm ứng: hàng thẻ cuộn ngang → thẻ đang mở luôn nằm trong vùng thấy, không bị nhóm nút bên phải che (scroll-padding ở styles.css)
  useEffect(() => {
    const show = () => document.querySelector('.doc-tabs .doc-tab.on')?.scrollIntoView({ inline: 'nearest', block: 'nearest' });
    show(); const slot = document.getElementById('dt-touch'); if (!slot || typeof ResizeObserver === 'undefined') return;
    const ro = new ResizeObserver(show); ro.observe(slot); return () => ro.disconnect(); // nhóm nút gắn vào sau khi tài liệu mở xong
  }, [p.active, p.docs.length]);
  const helpMenu = (e: MouseEvent) => {
    const r = (e.currentTarget as HTMLElement).getBoundingClientRect();
    setMenu({ x: Math.max(8, r.right - 230), y: r.bottom + 2, items: [
      { label: 'Hướng dẫn sử dụng', icon: <BookOpen size={16} />, onClick: () => showGuide() },
      { label: 'Bảng phím tắt', icon: <Keyboard size={16} />, onClick: () => showKeys() },
      { sep: true },
      { label: 'Thông tin phần mềm', icon: <Info size={16} />, onClick: () => showAbout() },
    ] });
  };
  return (
    <div className="doc-tabs" ref={bar} role="tablist" aria-label="Tệp đang mở" {...dragZone}>
      <button role="tab" className={'doc-tab home' + (p.active === 'center' ? ' on' : '')} onClick={() => p.setActive('center')} title="P.Office Center">
        <Home size={14} /><span className="dt-name">Trang chủ</span>
      </button>
      {p.docs.map((d, i) => (
        <button
          key={d.id} role="tab"
          className={'doc-tab' + (p.active === d.id ? ' on' : '') + (over === i ? ' drag-over' : '') + (over === p.docs.length && i === p.docs.length - 1 ? ' drag-after' : '') + (drag === i ? ' dragging' : '')}
          style={{ ['--acc' as string]: APPS[d.app].accent }}
          title={rawA(`${d.name} – ${APPS[d.app].name}`)}
          onPointerDown={(e) => beginDrag(e, d, i)}
          onClick={() => { if (moved.current) { moved.current = false; return; } p.setActive(d.id); }}
          onAuxClick={(e) => { if (e.button === 1) { e.preventDefault(); p.closeDoc(d.id); } }}
          onContextMenu={(e) => tabMenu(e, d)}
        >
          <span className="dt-badge" style={{ background: APPS[d.app].accent }}>{APPS[d.app].short}</span>
          <span className="dt-name">{raw(d.name)}{d.dirty ? ' •' : ''}</span>
          <span className="dt-x" role="button" aria-label={`Đóng ${d.name}`} title="Đóng (Ctrl+W)" onClick={(e) => { e.stopPropagation(); p.closeDoc(d.id); }}><X size={12} /></span>
        </button>
      ))}
      <button className={'doc-add' + (over !== null && !p.docs.length ? ' drag-over' : '')} title="Mở thêm tệp (tab mới)" onClick={addMenu}><Plus size={16} /></button>
      <span className="spacer" {...dragZone} />
      <span className="doc-mode" {...dragZone} title="Đổi trong Tệp › Tùy chọn hoặc menu +">{mode === 'windows' ? 'Mỗi tệp một cửa sổ' : `${p.docs.length} tệp trong cửa sổ này`}</span>
      {/* lệnh riêng của thanh menu cũ (Cửa sổ, Xem › Toàn màn hình, Trợ giúp) – các lệnh trùng (Tệp, thu phóng) đã có ở thẻ Tệp, thanh trạng thái */}
      <span className="dt-tools">
        {!oneWindow() && <button title="Cửa sổ mới" aria-label="Cửa sổ mới" onClick={() => openAppWindow(location.pathname + '#center')}><CopyPlus size={15} /></button>}
        <button title="Toàn màn hình (F11)" aria-label="Toàn màn hình" onClick={fullScreen}><Maximize2 size={15} /></button>
        <button title="Trợ giúp" aria-label="Trợ giúp" onClick={helpMenu}><CircleHelp size={15} /></button>
      </span>
      {/* máy cảm ứng: Hoàn tác, Làm lại, Tìm (và Lưu) của tệp đang mở – Shell đưa vào đây; đứng yên khi vuốt các thẻ */}
      <span className="dt-touch" id="dt-touch" />
      {ghost && <div className="tab-ghost" style={{ left: ghost.x + 12, top: ghost.y + 10 }}>{raw(ghost.name)}</div>}
      {menu && <PopupMenu x={menu.x} y={menu.y} items={menu.items} onClose={() => setMenu(null)} />}
    </div>
  );
}
