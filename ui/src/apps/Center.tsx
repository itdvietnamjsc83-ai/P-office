import { FileText, Sheet as SheetIcon, Presentation, FolderOpen, Moon, Sun, Search, Pin } from 'lucide-react';
import type { AppId } from '../shell/types';
import { APPS } from '../shell/types';
import { notify } from '../shell/ui';

const RECENT: { name: string; app: Exclude<AppId, 'center'>; when: string; pinned?: boolean }[] = [
  { name: 'Ke_hoach_2026.docx', app: 'writer', when: 'Hôm nay, 22:41', pinned: true },
  { name: 'Du_toan_2026.xlsx', app: 'sheet', when: 'Hôm nay, 21:05' },
  { name: 'Bao_cao_tong_ket.pptx', app: 'slide', when: 'Hôm qua' },
  { name: 'To_trinh_so_12.docx', app: 'writer', when: '12/12/2026' },
];
const TEMPLATES: { name: string; app: Exclude<AppId, 'center'> }[] = [
  { name: 'Công văn (NĐ 30/2020)', app: 'writer' },
  { name: 'Tờ trình', app: 'writer' },
  { name: 'Bìa thuyết minh dự án', app: 'writer' },
  { name: 'Bảng dự toán', app: 'sheet' },
  { name: 'Bảng lương', app: 'sheet' },
  { name: 'Báo cáo trình chiếu', app: 'slide' },
];
const ICON = { writer: FileText, sheet: SheetIcon, slide: Presentation };

export default function Center(p: { open: (a: Exclude<AppId, 'center'>) => void; theme: 'light' | 'dark'; setTheme: (t: 'light' | 'dark') => void }) {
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
        <h3>Gần đây</h3>
        <table className="recent">
          <tbody>
            {RECENT.map((r) => {
              const I = ICON[r.app];
              return (
                <tr key={r.name} onClick={() => p.open(r.app)}>
                  <td><I size={16} color={APPS[r.app].accent} /> {r.name} {r.pinned && <Pin size={12} className="muted" />}</td>
                  <td className="muted">D:\Tai lieu\2026</td>
                  <td className="muted">{r.when}</td>
                </tr>
              );
            })}
          </tbody>
        </table>
        <p className="muted small">Bản dựng giao diện 0.5 · Dữ liệu mẫu · Không cần Internet</p>
      </main>
    </div>
  );
}
