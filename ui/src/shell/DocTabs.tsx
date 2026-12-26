import { useEffect, useState, type MouseEvent } from 'react';
import { Home, Plus, X, AppWindow, FileText, Table, Presentation, FolderOpen, CopyPlus, Maximize2, CircleHelp, BookOpen, Keyboard, Info } from 'lucide-react';
import { openAppWindow, openExternalUrl, toggleFullscreen, isDesktop } from './desktop';
import { PopupMenu, type MenuItem } from './Menu';
import { APPS, type AppId } from './types';
import { getWinMode, oneWindow, setWinMode } from './docs';
import { notify, soon } from './ui';

const HELP_URL = 'https://github.com/itdvietnamjsc83-ai/P-office/blob/main/docs/HUONG_DAN_SU_DUNG.md';
const KEYS_URL = HELP_URL + '#7-b%E1%BA%A3ng-ph%C3%ADm-t%E1%BA%AFt';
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
}) {
  const [menu, setMenu] = useState<{ x: number; y: number; items: MenuItem[] } | null>(null);
  const [drag, setDrag] = useState<number | null>(null);
  const [over, setOver] = useState<number | null>(null);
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
      { label: 'Hướng dẫn sử dụng', icon: <BookOpen size={16} />, onClick: () => openExternalUrl(HELP_URL) },
      { label: 'Bảng phím tắt', icon: <Keyboard size={16} />, onClick: () => openExternalUrl(KEYS_URL) },
      { sep: true },
      { label: 'Giới thiệu P.Office', icon: <Info size={16} />, onClick: () => notify(`P.Office ${__APP_VERSION__} – Writer, Sheet, Slide. Bản chạy thử, chưa cấp phép bản quyền.`) },
    ] });
  };
  return (
    <div className="doc-tabs" role="tablist" aria-label="Tệp đang mở">
      <button role="tab" className={'doc-tab home' + (p.active === 'center' ? ' on' : '')} onClick={() => p.setActive('center')} title="P.Office Center">
        <Home size={14} /><span className="dt-name">Trang chủ</span>
      </button>
      {p.docs.map((d, i) => (
        <button
          key={d.id} role="tab" draggable={document.documentElement.dataset.ff === 'desktop' || !document.documentElement.dataset.ff}
          className={'doc-tab' + (p.active === d.id ? ' on' : '') + (over === i && drag !== null && drag !== i ? ' drag-over' : '')}
          style={{ ['--acc' as string]: APPS[d.app].accent }}
          title={`${d.name} – ${APPS[d.app].name}`}
          onClick={() => p.setActive(d.id)}
          onAuxClick={(e) => { if (e.button === 1) { e.preventDefault(); p.closeDoc(d.id); } }}
          onContextMenu={(e) => tabMenu(e, d)}
          onDragStart={(e) => { setDrag(i); e.dataTransfer.effectAllowed = 'move'; }}
          onDragOver={(e) => { e.preventDefault(); setOver(i); }}
          onDragLeave={() => setOver(null)}
          onDrop={(e) => { e.preventDefault(); if (drag !== null && drag !== i) p.reorder(drag, i); setDrag(null); setOver(null); }}
          onDragEnd={() => { setDrag(null); setOver(null); }}
        >
          <span className="dt-badge" style={{ background: APPS[d.app].accent }}>{APPS[d.app].short}</span>
          <span className="dt-name">{d.name}{d.dirty ? ' •' : ''}</span>
          <span className="dt-x" role="button" aria-label={`Đóng ${d.name}`} title="Đóng (Ctrl+W)" onClick={(e) => { e.stopPropagation(); p.closeDoc(d.id); }}><X size={12} /></span>
        </button>
      ))}
      <button className="doc-add" title="Mở thêm tệp (tab mới)" onClick={addMenu}><Plus size={16} /></button>
      <span className="spacer" />
      <span className="doc-mode" title="Đổi trong Tệp › Tùy chọn hoặc menu +">{mode === 'windows' ? 'Mỗi tệp một cửa sổ' : `${p.docs.length} tệp trong cửa sổ này`}</span>
      {/* lệnh riêng của thanh menu cũ (Cửa sổ, Xem › Toàn màn hình, Trợ giúp) – các lệnh trùng (Tệp, thu phóng) đã có ở thẻ Tệp, thanh trạng thái */}
      <span className="dt-tools">
        {!oneWindow() && <button title="Cửa sổ mới" aria-label="Cửa sổ mới" onClick={() => openAppWindow(location.pathname + '#center')}><CopyPlus size={15} /></button>}
        <button title="Toàn màn hình (F11)" aria-label="Toàn màn hình" onClick={fullScreen}><Maximize2 size={15} /></button>
        <button title="Trợ giúp" aria-label="Trợ giúp" onClick={helpMenu}><CircleHelp size={15} /></button>
      </span>
      {/* máy cảm ứng: Hoàn tác, Làm lại, Tìm (và Lưu) của tệp đang mở – Shell đưa vào đây; đứng yên khi vuốt các thẻ */}
      <span className="dt-touch" id="dt-touch" />
      {menu && <PopupMenu x={menu.x} y={menu.y} items={menu.items} onClose={() => setMenu(null)} />}
    </div>
  );
}
