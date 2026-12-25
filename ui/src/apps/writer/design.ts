/* Tab Thiết kế: chủ đề, bộ kiểu, bảng màu, cặp phông, giãn đoạn, hình mờ */

export interface Palette { id: string; name: string; c: string[] } // 6 màu nhấn
export const PALETTES: Palette[] = [
  { id: 'poffice', name: 'P.Office', c: ['#3C81B5', '#0F766E', '#9D174D', '#B45309', '#475569', '#7C3AED'] },
  { id: 'hanhchinh', name: 'Hành chính', c: ['#111827', '#1F2937', '#374151', '#7F1D1D', '#1E3A8A', '#4B5563'] },
  { id: 'xanhbien', name: 'Xanh biển', c: ['#0369A1', '#0E7490', '#1D4ED8', '#0891B2', '#2563EB', '#155E75'] },
  { id: 'xanhla', name: 'Xanh lá', c: ['#15803D', '#4D7C0F', '#047857', '#65A30D', '#166534', '#0F766E'] },
  { id: 'camdo', name: 'Cam đỏ', c: ['#C2410C', '#B91C1C', '#D97706', '#9A3412', '#BE123C', '#A16207'] },
  { id: 'tim', name: 'Tím', c: ['#6D28D9', '#7E22CE', '#A21CAF', '#4338CA', '#86198F', '#5B21B6'] },
  { id: 'xam', name: 'Thang xám', c: ['#0F172A', '#334155', '#475569', '#64748B', '#1E293B', '#94A3B8'] },
];

export interface FontPair { id: string; name: string; head: string; body: string }
export const FONT_PAIRS: FontPair[] = [
  { id: 'tnr', name: 'Times New Roman', head: 'Times New Roman', body: 'Times New Roman' },
  { id: 'arial', name: 'Arial', head: 'Arial', body: 'Arial' },
  { id: 'cambria', name: 'Cambria – Calibri', head: 'Cambria', body: 'Calibri' },
  { id: 'georgia', name: 'Georgia – Verdana', head: 'Georgia', body: 'Verdana' },
  { id: 'tahoma', name: 'Tahoma', head: 'Tahoma', body: 'Tahoma' },
  { id: 'arialtnr', name: 'Arial – Times New Roman', head: 'Arial', body: 'Times New Roman' },
];

export interface Spacing { id: string; name: string; before: number; after: number; lh: number }
export const SPACINGS: Spacing[] = [
  // lh: bội số theo Word (1 = dòng đơn = chiều cao tự nhiên của phông ≈ 1,15 cỡ chữ với Times New Roman)
  { id: 'none', name: 'Không giãn đoạn', before: 0, after: 0, lh: 1.0 },
  { id: 'compact', name: 'Gọn', before: 0, after: 4, lh: 1.0 },
  { id: 'tight', name: 'Chặt', before: 0, after: 6, lh: 1.0 },
  { id: 'default', name: 'Mặc định (hành chính)', before: 6, after: 6, lh: 1.25 },
  { id: 'open', name: 'Mở', before: 0, after: 10, lh: 1.3 },
  { id: 'relaxed', name: 'Thoáng', before: 6, after: 12, lh: 1.5 },
  { id: 'double', name: 'Giãn dòng đôi', before: 0, after: 8, lh: 2.0 },
];

export interface StyleSet { id: string; name: string; cls: string }
export const STYLE_SETS: StyleSet[] = [
  { id: 'basic', name: 'Cơ bản', cls: 'ss-basic' },
  { id: 'hanhchinh', name: 'Hành chính', cls: 'ss-hanhchinh' },
  { id: 'formal', name: 'Trang trọng', cls: 'ss-formal' },
  { id: 'modern', name: 'Hiện đại', cls: 'ss-modern' },
  { id: 'minimal', name: 'Tối giản', cls: 'ss-minimal' },
  { id: 'lined', name: 'Kẻ chân tiêu đề', cls: 'ss-lined' },
];

export interface Theme { id: string; name: string; palette: string; fonts: string; styleSet: string }
export const THEMES: Theme[] = [
  { id: 'poffice', name: 'P.Office', palette: 'poffice', fonts: 'tnr', styleSet: 'basic' },
  { id: 'congvan', name: 'Công văn', palette: 'hanhchinh', fonts: 'tnr', styleSet: 'hanhchinh' },
  { id: 'baocao', name: 'Báo cáo', palette: 'xanhbien', fonts: 'cambria', styleSet: 'lined' },
  { id: 'hiendai', name: 'Hiện đại', palette: 'tim', fonts: 'arial', styleSet: 'modern' },
  { id: 'xanh', name: 'Xanh tự nhiên', palette: 'xanhla', fonts: 'georgia', styleSet: 'formal' },
  { id: 'am', name: 'Ấm áp', palette: 'camdo', fonts: 'arialtnr', styleSet: 'minimal' },
];

/** rot: góc xoay theo chiều kim đồng hồ (độ, 0–359; 315 = chéo lên); size: cỡ chữ pt (không có = tự động); w, h: khung hình mờ (pt);
    page: canh giữa theo trang giấy thay cho vùng chữ; img: hình mờ ảnh; wash: ảnh làm nhạt */
export interface Watermark { text: string; color: string; opacity: number; rot: number; font: string; size?: number; w?: number; h?: number; page?: boolean; img?: string; wash?: boolean }
export const WATERMARKS: { name: string; w: Watermark }[] = [
  { name: 'BẢN NHÁP', w: { text: 'BẢN NHÁP', color: '#94a3b8', opacity: 0.35, rot: 315, font: 'Arial' } },
  { name: 'MẬT', w: { text: 'MẬT', color: '#dc2626', opacity: 0.25, rot: 315, font: 'Times New Roman' } },
  { name: 'KHẨN', w: { text: 'KHẨN', color: '#dc2626', opacity: 0.25, rot: 0, font: 'Times New Roman' } },
  { name: 'MẪU', w: { text: 'MẪU', color: '#64748b', opacity: 0.3, rot: 315, font: 'Arial' } },
  { name: 'KHÔNG SAO CHÉP', w: { text: 'KHÔNG SAO CHÉP', color: '#94a3b8', opacity: 0.3, rot: 315, font: 'Arial' } },
  { name: 'TÀI LIỆU NỘI BỘ', w: { text: 'TÀI LIỆU NỘI BỘ', color: '#3C81B5', opacity: 0.2, rot: 315, font: 'Arial' } },
];

export const PAGE_COLORS = [
  '#ffffff', '#f8fafc', '#fdf6e3', '#fef9c3', '#fef3c7', '#ffedd5', '#fee2e2', '#fce7f3',
  '#f3e8ff', '#e0e7ff', '#dbeafe', '#e0f2fe', '#ccfbf1', '#dcfce7', '#ecfccb', '#f5f5f4',
];
