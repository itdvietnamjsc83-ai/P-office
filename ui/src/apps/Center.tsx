import { raw } from '../i18n/raw';
import { useEffect, useState } from 'react';
import { FileText, Sheet as SheetIcon, Presentation, FolderOpen, Moon, Sun, Search, Pin, PinOff, X } from 'lucide-react';
import type { AppId } from '../shell/types';
import { APPS } from '../shell/types';
import { loadRecent, saveRecent, SAMPLES, type Recent, placeOf } from '../shell/recent';
import { openFiles, OPEN_TYPES, type OpenedFile } from '../shell/files';
import { PopupMenu, type MenuItem } from '../shell/Menu';
import { notify } from '../shell/ui';
import { DevInfo } from '../shell/DevInfo';
import { viewOnly } from '../shell/license';
import { TEMPLATES as DOC_TEMPLATES } from './writer/templates';
import { listRecoverable, removeEntry, type RecoveryEntry } from '../shell/recovery';
import { LifeBuoy } from 'lucide-react';


/* mẫu văn bản hành chính theo NĐ 30/2020 (Writer) + mẫu bảng tính/trình chiếu */
const TEMPLATES: { name: string; app: Exclude<AppId, 'center'>; tpl?: string }[] = [
  ...DOC_TEMPLATES.map((t) => ({ name: `${t.name} (NĐ 30)`, app: 'writer' as const, tpl: t.id })),
  { name: 'Bảng dự toán', app: 'sheet' },
  { name: 'Báo cáo trình chiếu', app: 'slide' },
];
const ICON = { writer: FileText, sheet: SheetIcon, slide: Presentation };

export default function Center(p: { open: (a: Exclude<AppId, 'center'>, name?: string, file?: OpenedFile, template?: string) => void; openExternal?: (f: OpenedFile | OpenedFile[]) => void; openRecent?: (r: Recent) => void; theme: 'light' | 'dark'; setTheme: (t: 'light' | 'dark') => void }) {
  const [recent, setRecent] = useState<Recent[]>(loadRecent);
  const [menu, setMenu] = useState<{ x: number; y: number; items: MenuItem[] } | null>(null);
  /* bản chụp tự lưu của phiên trước (đóng đột ngột) */
  const [recov, setRecov] = useState<RecoveryEntry[]>([]);
  const refreshRecov = () => { void listRecoverable().then(setRecov); };
  useEffect(() => { refreshRecov(); const t = setInterval(refreshRecov, 5000); return () => clearInterval(t); }, []);
  const restoreEntry = (e: RecoveryEntry) => { p.openExternal?.({ name: e.name, data: e.bytes.buffer.slice(e.bytes.byteOffset, e.bytes.byteOffset + e.bytes.byteLength) as ArrayBuffer }); if (!viewOnly()) void removeEntry(e.key).then(refreshRecov); }; // chế độ xem không lưu được: giữ bản phục hồi
  const dropEntry = (e: RecoveryEntry) => { void removeEntry(e.key).then(refreshRecov); };
  const fmtTime = (t: number) => { const d = new Date(t); return `${String(d.getHours()).padStart(2, '0')}:${String(d.getMinutes()).padStart(2, '0')} ${String(d.getDate()).padStart(2, '0')}/${String(d.getMonth() + 1).padStart(2, '0')}`; };
  // chỉ ghi khi Center tự đổi danh sách (bỏ, ghim, xóa). Trước đây ghi lại mỗi khi danh sách đổi → sự kiện 'poffice-recent' →
  // đọc lại → ghi lại… vòng lặp vô tận sau mỗi lần mở/lưu tệp, làm cả ứng dụng chậm/treo (góp ý 1.0.2: mở sổ vài trang tính đã treo)
  const update = (f: (r: Recent[]) => Recent[]) => saveRecent(f(loadRecent()));
  useEffect(() => { const on = () => setRecent(loadRecent()); window.addEventListener('poffice-recent', on); return () => window.removeEventListener('poffice-recent', on); }, []);
  const browse = async () => { const fs = await openFiles(OPEN_TYPES); if (fs.length) p.openExternal?.(fs); };

  const remove = (name: string) => { update((r) => r.filter((x) => x.name !== name)); notify(`Đã bỏ “${name}” khỏi danh sách gần đây (tệp trên đĩa không bị xóa)`); };
  const togglePin = (name: string) => update((r) => r.map((x) => (x.name === name ? { ...x, pinned: !x.pinned } : x)));
  const clearAll = () => { update((r) => r.filter((x) => x.pinned)); notify('Đã xóa danh sách gần đây (giữ các mục đã ghim)'); };
  const ctx = (e: React.MouseEvent, r: Recent) => {
    e.preventDefault();
    setMenu({ x: e.clientX, y: e.clientY, items: [
      { label: 'Mở', onClick: () => (p.openRecent ? p.openRecent(r) : p.open(r.app, r.name)) },
      { label: r.pinned ? 'Bỏ ghim' : 'Ghim vào danh sách', onClick: () => togglePin(r.name) },
      ...(/^content:/i.test(r.path) ? [] : [{ label: 'Sao chép đường dẫn', onClick: () => { navigator.clipboard?.writeText(r.path + '\\' + r.name).catch(() => undefined); notify('Đã sao chép đường dẫn'); } }]),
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
        <h1>{(() => { const h = new Date().getHours(); return h < 11 ? 'Chào buổi sáng' : h < 13 ? 'Chào buổi trưa' : h < 18 ? 'Chào buổi chiều' : 'Chào buổi tối'; })()}</h1>
        <div className="launch-row">
          {(Object.keys(APPS) as (keyof typeof APPS)[]).map((k) => {
            const I = ICON[k];
            return (
              <button key={k} className={"launch launch-" + k} style={{ ['--acc' as string]: APPS[k].accent, ['--soft' as string]: APPS[k].soft }} onClick={() => p.open(k)}>
                <span className="launch-ic"><I size={28} /></span>
                <b>{APPS[k].name}</b>
                <small>{{ writer: 'Soạn thảo văn bản', sheet: 'Bảng tính', slide: 'Trình chiếu' }[k]}</small>
              </button>
            );
          })}
          <button className="launch open" onClick={browse}>
            <span className="launch-ic"><FolderOpen size={28} /></span>
            <b>Mở tệp</b>
            <small>DOCX, XLSX, PPTX, CSV, TXT</small>
          </button>
        </div>
        {recov.length > 0 && (
          <section className="recover-box" role="status">
            <div className="recover-head"><LifeBuoy size={16} /> <b>Phục hồi tài liệu</b> <span className="muted">P.Office đã tự lưu {recov.length} tài liệu chưa kịp lưu ở phiên trước.</span>
              <button className="link-btn" onClick={() => { recov.forEach((e) => void removeEntry(e.key)); setRecov([]); }}>Bỏ tất cả</button></div>
            <ul>
              {recov.map((e) => { const I = ICON[e.app]; return (
                <li key={e.key}><I size={15} color={APPS[e.app].accent} /> <span className="recover-name">{raw(e.name)}</span> <span className="muted">tự lưu lúc {fmtTime(e.time)}</span>
                  <button className="btn primary sm" onClick={() => restoreEntry(e)}>Mở</button><button className="btn sm" onClick={() => dropEntry(e)}>Bỏ</button></li>
              ); })}
            </ul>
          </section>
        )}
        <h3>Tài liệu mẫu</h3>
        <div className="tpl-row samples">
          {SAMPLES.map((t) => (
            <button key={t.name} className="tpl sample" data-sample={t.name} onClick={() => p.open(t.app, t.name)} title={`Mở ${t.name} – tài liệu có sẵn nội dung minh họa các chức năng`}>
              <div className="tpl-thumb" style={{ borderTopColor: APPS[t.app].accent }}><i /><i /><i /></div>
              {t.title}
            </button>
          ))}
        </div>
        <h3>Mẫu tiếng Việt</h3>
        <div className="tpl-row">
          {TEMPLATES.map((t) => (
            <button key={t.name} className="tpl" data-tpl={t.tpl} onClick={() => p.open(t.app, undefined, undefined, t.tpl)}>
              <div className="tpl-thumb" style={{ borderTopColor: APPS[t.app].accent }}><i /><i /><i /></div>
              {t.name}
            </button>
          ))}
        </div>
        <div className="recent-head">
          <h3>Gần đây</h3>
          {recent.some((x) => !x.pinned) && <button className="link-btn" onClick={clearAll}>Xóa danh sách</button>}
        </div>
        {sorted.length === 0 ? (
          <p className="muted">Chưa có tài liệu gần đây. Tệp anh mở hoặc lưu sẽ hiện ở đây.</p>
        ) : (
          <table className="recent">
            <tbody>
              {sorted.map((r) => {
                const I = ICON[r.app];
                return (
                  <tr key={r.name} onClick={() => (p.openRecent ? p.openRecent(r) : p.open(r.app, r.name))} onContextMenu={(e) => ctx(e, r)}>
                    <td><I size={16} color={APPS[r.app].accent} /> {raw(r.name)} {r.pinned && <Pin size={12} className="muted" />}</td>
                    <td className="muted">{placeOf(r.path)}</td>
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
      </main>
      <DevInfo bar />
      {menu && <PopupMenu x={menu.x} y={menu.y} items={menu.items} onClose={() => setMenu(null)} />}
    </div>
  );
}
