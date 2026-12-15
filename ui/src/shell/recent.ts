/* Danh sách tệp gần đây dùng chung (Center, trang Tệp › Mở). Lưu trong localStorage; phát sự kiện 'poffice-recent' khi đổi. */
import type { AppId } from './types';

export type Recent = { name: string; app: Exclude<AppId, 'center'>; when: string; path: string; pinned?: boolean };
const KEY = 'poffice.recent';
export const DEFAULT_RECENT: Recent[] = [
  { name: 'Ke_hoach_2026.docx', app: 'writer', when: 'Hôm nay, 22:41', path: 'Tài liệu mẫu', pinned: true },
  { name: 'Du_toan_2026.xlsx', app: 'sheet', when: 'Hôm nay, 21:05', path: 'Tài liệu mẫu' },
  { name: 'Bao_cao_tong_ket.pptx', app: 'slide', when: 'Hôm qua', path: 'Tài liệu mẫu' },
];
export const loadRecent = (): Recent[] => { try { const v = localStorage.getItem(KEY); return v ? JSON.parse(v) : DEFAULT_RECENT; } catch { return DEFAULT_RECENT; } };
export const saveRecent = (list: Recent[]) => { try { localStorage.setItem(KEY, JSON.stringify(list)); } catch { /* bỏ qua */ } window.dispatchEvent(new Event('poffice-recent')); };
const whenText = () => { const d = new Date(); return `Hôm nay, ${String(d.getHours()).padStart(2, '0')}:${String(d.getMinutes()).padStart(2, '0')}`; };
/** Đưa tệp lên đầu danh sách (giữ trạng thái ghim nếu đã có) */
export function addRecent(name: string, app: Recent['app'], path?: string) {
  const list = loadRecent();
  const old = list.find((r) => r.name === name && r.app === app);
  const item: Recent = { name, app, when: whenText(), path: path ?? old?.path ?? (name.includes('/') || name.includes('\\') ? name : 'Tệp đã mở'), pinned: old?.pinned };
  saveRecent([item, ...list.filter((r) => !(r.name === name && r.app === app))].slice(0, 30));
}
export const appOfName = (name: string): Recent['app'] | null => { const e = (name.split('.').pop() ?? '').toLowerCase(); return e === 'docx' || e === 'dotx' || e === 'txt' || e === 'rtf' ? 'writer' : e === 'xlsx' || e === 'xlsm' || e === 'csv' ? 'sheet' : e === 'pptx' ? 'slide' : null; };
