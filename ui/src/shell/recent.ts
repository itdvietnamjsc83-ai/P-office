/* Danh sách tệp gần đây dùng chung (Center, trang Tệp › Mở). Lưu trong localStorage; phát sự kiện 'poffice-recent' khi đổi. */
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
  saveRecent([item, ...list.filter((r) => !(r.name === name && r.app === app))].slice(0, 30));
}
export const appOfName = (name: string): Recent['app'] | null => { const e = (name.split('.').pop() ?? '').toLowerCase(); return e === 'docx' || e === 'doc' || e === 'docm' || e === 'dotx' || e === 'txt' ? 'writer' : e === 'xlsx' || e === 'xlsm' || e === 'xls' || e === 'csv' ? 'sheet' : e === 'pptx' || e === 'pptm' || e === 'ppt' ? 'slide' : null; };
