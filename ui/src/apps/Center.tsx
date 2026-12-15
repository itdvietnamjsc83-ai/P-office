import { useEffect, useState } from 'react';
import { FileText, Sheet as SheetIcon, Presentation, FolderOpen, Moon, Sun, Search, Pin, PinOff, X } from 'lucide-react';
import type { AppId } from '../shell/types';
import { APPS } from '../shell/types';
import { PopupMenu, type MenuItem } from '../shell/Menu';
import { notify } from '../shell/ui';

type Recent = { name: string; app: Exclude<AppId, 'center'>; when: string; path: string; pinned?: boolean };
const RECENT_DEFAULT: Recent[] = [
  { name: 'Ke_hoach_2026.docx', app: 'writer', when: 'Hôm nay, 22:41', path: 'D:\\Tai lieu\\2026', pinned: true },
  { name: 'Du_toan_2026.xlsx', app: 'sheet', when: 'Hôm nay, 21:05', path: 'D:\\Tai lieu\\2026' },
  { name: 'Bao_cao_tong_ket.pptx', app: 'slide', when: 'Hôm qua', path: 'D:\\Tai lieu\\2026' },
  { name: 'To_trinh_so_12.docx', app: 'writer', when: '12/12/2026', path: 'D:\\Tai lieu\\2026' },
];
const RECENT_KEY = 'poffice.recent';
const loadRecent = (): Recent[] => { try { const v = localStorage.getItem(RECENT_KEY); return v ? JSON.parse(v) : RECENT_DEFAULT; } catch { return RECENT_DEFAULT; } };

const TEMPLATES: { name: string; app: Exclude<AppId, 'center'> }[] = [
  { name: 'Công văn (NĐ 30/2020)', app: 'writer' },
  { name: 'Tờ trình', app: 'writer' },
  { name: 'Bìa thuyết minh dự án', app: 'writer' },
  { name: 'Bảng dự toán', app: 'sheet' },
  { name: 'Bảng lương', app: 'sheet' },
  { name: 'Báo cáo trình chiếu', app: 'slide' },
];
const ICON = { writer: FileText, sheet: SheetIcon, slide: Presentation };

export default function Center(p: { open: (a: Exclude<AppId, 'center'>, name?: string) => void; theme: 'light' | 'dark'; setTheme: (t: 'light' | 'dark') => void }) {
  const [recent, setRecent] = useState<Recent[]>(loadRecent);
  const [menu, setMenu] = useState<{ x: number; y: number; items: MenuItem[] } | null>(null);
  useEffect(() => { try { localStorage.setItem(RECENT_KEY, JSON.stringify(recent)); } catch { /* bỏ qua */ } }, [recent]);

  const remove = (name: string) => { setRecent((r) => r.filter((x) => x.name !== name)); notify(`Đã bỏ “${name}” khỏi danh sách gần đây (tệp trên đĩa không bị xóa)`); };
  const togglePin = (name: string) => setRecent((r) => r.map((x) => (x.name === name ? { ...x, pinned: !x.pinned } : x)));
  const clearAll = () => { setRecent((r) => r.filter((x) => x.pinned)); notify('Đã xóa danh sách gần đây (giữ các mục đã ghim)'); };
  const restore = () => setRecent(RECENT_DEFAULT);
  const ctx = (e: React.MouseEvent, r: Recent) => {
    e.preventDefault();
    setMenu({ x: e.clientX, y: e.clientY, items: [
      { label: 'Mở', onClick: () => p.open(r.app, r.name) },
      { label: r.pinned ? 'Bỏ ghim' : 'Ghim vào danh sách', onClick: () => togglePin(r.name) },
      { label: 'Sao chép đường dẫn', onClick: () => { navigator.clipboard?.writeText(r.path + '\\' + r.name).catch(() => undefined); notify('Đã sao chép đường dẫn'); } },
      { sep: true },
      { label: 'Xóa khỏi danh sách', onClick: () => remove(r.name) },
      { label: 'Xóa toàn bộ mục chưa ghim', onClick: clearAll },
    ] });
  };
  const sorted = [...recent.filter((x) => x.pinned), ...recent.filter((x) => !x.pinned)];

  return (
    <div className="po-center">
      <header className="center-top">
        <div className="brand"><span className="brand-mark">P</span> P.OFFICE <small>Center</small></div>
        <div className="center-search"><Search size={15} /><input placeholder="Tìm tài liệu, mẫu…" /></div>
        <button className="icon-btn" title="Giao diện sáng/tối" onClick={() => p.setTheme(p.theme === 'light' ? 'dark' : 'light')}>{p.theme === 'light' ? <Moon size={16} /> : <Sun size={16} />}</button>
      </header>
      <main className="po-center-main">
        <h1>Chào buổi tối</h1>
        <div className="launch-row">
          {(Object.keys(APPS) as (keyof typeof APPS)[]).map((k) => {
            const I = ICON[k];
            return (
              <button key={k} className="launch" style={{ ['--acc' as string]: APPS[k].accent, ['--soft' as string]: APPS[k].soft }} onClick={() => p.open(k)}>
                <span className="launch-ic"><I size={28} /></span>
                <b>{APPS[k].name}</b>
                <small>{{ writer: 'Soạn thảo văn bản', sheet: 'Bảng tính', slide: 'Trình chiếu' }[k]}</small>
              </button>
            );
          })}
          <button className="launch open" onClick={() => notify('Hộp thoại Mở tệp (bản dựng sau)')}>
            <span className="launch-ic"><FolderOpen size={28} /></span>
            <b>Mở tệp</b>
            <small>DOCX, XLSX, PPTX, PDF</small>
          </button>
        </div>
        <h3>Mẫu tiếng Việt</h3>
        <div className="tpl-row">
          {TEMPLATES.map((t) => (
            <button key={t.name} className="tpl" onClick={() => p.open(t.app)}>
              <div className="tpl-thumb" style={{ borderTopColor: APPS[t.app].accent }}><i /><i /><i /></div>
              {t.name}
            </button>
          ))}
        </div>
        <div className="recent-head">
          <h3>Gần đây</h3>
          {recent.some((x) => !x.pinned) && <button className="link-btn" onClick={clearAll}>Xóa danh sách</button>}
          {recent.length < RECENT_DEFAULT.length && <button className="link-btn" onClick={restore}>Khôi phục dữ liệu mẫu</button>}
        </div>
        {sorted.length === 0 ? (
          <p className="muted">Chưa có tài liệu gần đây. Tệp anh mở hoặc lưu sẽ hiện ở đây.</p>
        ) : (
          <table className="recent">
            <tbody>
              {sorted.map((r) => {
                const I = ICON[r.app];
                return (
                  <tr key={r.name} onClick={() => p.open(r.app, r.name)} onContextMenu={(e) => ctx(e, r)}>
                    <td><I size={16} color={APPS[r.app].accent} /> {r.name} {r.pinned && <Pin size={12} className="muted" />}</td>
                    <td className="muted">{r.path}</td>
                    <td className="muted">{r.when}</td>
                    <td className="recent-act">
                      <button className="icon-btn" title={r.pinned ? 'Bỏ ghim' : 'Ghim'} onClick={(e) => { e.stopPropagation(); togglePin(r.name); }}>{r.pinned ? <PinOff size={14} /> : <Pin size={14} />}</button>
                      <button className="icon-btn" title="Xóa khỏi danh sách (không xóa tệp)" onClick={(e) => { e.stopPropagation(); remove(r.name); }}><X size={14} /></button>
                    </td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        )}
        <p className="muted small">Bản dựng giao diện 0.5 · Dữ liệu mẫu · Không cần Internet</p>
      </main>
      {menu && <PopupMenu x={menu.x} y={menu.y} items={menu.items} onClose={() => setMenu(null)} />}
    </div>
  );
}
