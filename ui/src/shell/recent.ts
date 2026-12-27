/* Danh sách tệp gần đây dùng chung (Center, trang Tệp › Mở). Lưu trong localStorage; phát sự kiện 'poffice-recent' khi đổi. */
import { contentName } from './desktop';
import type { AppId } from './types';

export type Recent = { name: string; app: Exclude<AppId, 'center'>; when: string; path: string; pinned?: boolean };
const KEY = 'poffice.recent';
/** Tài liệu mẫu có sẵn nội dung minh họa (mở từ mục Tài liệu mẫu ở Center) – không nằm trong Gần đây */
export const SAMPLES: { name: string; app: Recent['app']; title: string }[] = [
  { name: 'Ke_hoach_2026.docx', app: 'writer', title: 'Kế hoạch triển khai (văn bản mẫu)' },
  { name: 'Du_toan_2026.xlsx', app: 'sheet', title: 'Dự toán 2026 (bảng tính mẫu)' },
  { name: 'Bao_cao_tong_ket.pptx', app: 'slide', title: 'Báo cáo tổng kết (trình chiếu mẫu)' },
];
export const isSampleName = (name: string) => SAMPLES.some((s) => s.name === name);
// danh sách Gần đây chỉ gồm tệp người dùng thật sự mở/lưu (bỏ các mục mẫu của bản 1.0.0)
export const loadRecent = (): Recent[] => { try { const v = localStorage.getItem(KEY); return v ? (JSON.parse(v) as Recent[]).filter((r) => r.path !== 'Tài liệu mẫu') : []; } catch { return []; } };
export const saveRecent = (list: Recent[]) => { try { localStorage.setItem(KEY, JSON.stringify(list)); } catch { /* bỏ qua */ } window.dispatchEvent(new Event('poffice-recent')); };
const whenText = () => { const d = new Date(); return `Hôm nay, ${String(d.getHours()).padStart(2, '0')}:${String(d.getMinutes()).padStart(2, '0')}`; };
/** Đưa tệp lên đầu danh sách (giữ trạng thái ghim nếu đã có) */
export function addRecent(name: string, app: Recent['app'], path?: string) {
  const list = loadRecent();
  const old = list.find((r) => r.name === name && r.app === app);
  const item: Recent = { name, app, when: whenText(), path: path ?? old?.path ?? (name.includes('/') || name.includes('\\') ? name : 'Tệp đã mở'), pinned: old?.pinned };
  saveRecent([item, ...list.filter((r) => !(r.name === name && r.app === app) && !(path && r.path === path))].slice(0, 30));
}
/** Mục Gần đây lưu từ bản cũ mang mã số thay cho tên tệp (Android): hỏi lại tên thật, giữ đuôi đã nhận ra */
export function fixRecentNames() {
  const list = loadRecent(); let hit = false;
  const out = list.map((r) => {
    if (!/^(\d+|(msf|document|image)[:_ ]?\d+)(\.\w+)?$/i.test(r.name)) return r;
    let n = contentName(r.path); if (!n) return r;
    if (!appOfName(n)) n += /\.\w+$/.exec(r.name)?.[0] ?? '';
    hit = true; return { ...r, name: n };
  });
  if (hit) saveRecent(out);
}
/** Nơi để tệp, đọc được: Android đưa địa chỉ content://… rất dài → tên thư mục hoặc tên ứng dụng giữ tệp; đường dẫn máy tính giữ nguyên */
export function placeOf(path: string): string {
  const m = /^(content|file):\/\/([^/]*)\/(.*)$/i.exec(path); if (!m) return path;
  let rest = m[3]; try { rest = decodeURIComponent(rest); } catch { /* giữ nguyên */ }
  const host = m[2].toLowerCase();
  const dir = (root: string, p: string) => [root, ...p.split('/').filter(Boolean).slice(0, -1).map((x) => (x === 'Download' ? 'Tải xuống' : x === 'Documents' ? 'Tài liệu' : x))].join(' › ');
  const abs = /(?:^|raw:\/?|\/)storage\/(emulated\/\d+|[^/]+)\/(.*)$/.exec(rest);
  if (abs) return dir(abs[1].startsWith('emulated') ? 'Bộ nhớ máy' : 'Thẻ nhớ', abs[2]);
  if (host === 'com.android.externalstorage.documents') { const d = /(?:^|\/)document\/([^:/]+):(.*)$/.exec(rest); return d ? dir(d[1] === 'primary' || d[1] === 'home' ? 'Bộ nhớ máy' : 'Thẻ nhớ', d[1] === 'home' ? 'Documents/' + d[2] : d[2]) : 'Bộ nhớ máy'; }
  if (host.includes('downloads')) return 'Bộ nhớ máy › Tải xuống';
  const apps: [string, string][] = [['google.android.apps.docs', 'Google Drive'], ['skydrive', 'OneDrive'], ['dropbox', 'Dropbox'], ['zalo', 'Zalo'], ['gmail', 'Gmail'], ['google.android.gm', 'Gmail'], ['providers.media', 'Bộ nhớ máy'], ['myfiles', 'Bộ nhớ máy'], ['media', 'Bộ nhớ máy']];
  return apps.find(([k]) => host.includes(k))?.[1] ?? (m[1].toLowerCase() === 'file' ? 'Bộ nhớ máy' : 'Từ ứng dụng khác');
}
export const appOfName = (name: string): Recent['app'] | null => { const e = (name.split('.').pop() ?? '').toLowerCase(); return e === 'docx' || e === 'doc' || e === 'docm' || e === 'dotx' || e === 'txt' ? 'writer' : e === 'xlsx' || e === 'xlsm' || e === 'xls' || e === 'csv' ? 'sheet' : e === 'pptx' || e === 'pptm' || e === 'ppt' ? 'slide' : null; };
