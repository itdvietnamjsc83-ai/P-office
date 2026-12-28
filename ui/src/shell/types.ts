import type { LucideIcon } from 'lucide-react';
import type { CSSProperties, ReactNode } from 'react';
import type { MenuItem } from './Menu';

/** Một lệnh trên Ribbon. Cùng một định nghĩa dùng cho Ribbon, ô tìm lệnh và phím tắt. */
export interface Cmd {
  id: string;
  label: string;
  icon?: LucideIcon;
  /** big: nút lớn có nhãn; small: nút nhỏ có nhãn; icon: chỉ biểu tượng; select: danh sách thả xuống; input: ô nhập chữ có nhãn (vd. Tên bảng) – onChange khi Enter/rời ô */
  size?: 'big' | 'small' | 'icon' | 'select' | 'input' | 'stepper';
  /** chữ/ký hiệu thay biểu tượng (vd. kiểu dấu đầu dòng •, kiểu số 1.) */
  glyph?: string;
  tip?: string;
  shortcut?: string;
  active?: boolean;
  disabled?: boolean;
  /** khóa cả mũi tên mở menu của nút tách (tài liệu đang hạn chế chỉnh sửa) */
  lock?: boolean;
  onClick?: () => void;
  /** bấm đúp (vd. Chép định dạng hàng loạt) */
  onDoubleClick?: () => void;
  /** size = 'stepper': nút − giá trị + ; onChange('-1' | '+1') */
  /** Cho size = 'select' */
  options?: string[];
  /** size = 'select': gõ được giá trị ngoài danh sách (cỡ chữ, khoảng cách) */
  edit?: boolean;
  value?: string;
  width?: number;
  onChange?: (v: string) => void;
  /** Ô màu nhỏ dưới biểu tượng (màu chữ, tô sáng, màu nền) */
  swatch?: string;
  /** Menu thả xuống. Có cả onClick thì thành nút tách (bấm phần chính chạy onClick, mũi tên mở menu) */
  menu?: MenuItem[] | (() => MenuItem[]);
  menuCols?: number;
  /** size = 'select': hiện biểu tượng và nhãn trước danh sách (vd. Chiều rộng: [Tự động]) */
  labeled?: boolean;
}

export interface GalleryEntry {
  label: string;
  preview?: ReactNode;
  style?: CSSProperties;
  active?: boolean;
  onClick?: () => void;
  /** rê chuột vào/ra mục: xem trước trực tiếp (vd. kiểu bảng hiện ngay trên bảng như Excel) */
  hover?: (on: boolean) => void;
  /** chuột phải lên mục trong bộ sưu tập (vd. Sửa kiểu, Bỏ khỏi bộ sưu tập) */
  onContext?: (e: { clientX: number; clientY: number; preventDefault: () => void }) => void;
  title?: string;
}

export type GroupItem =
  | { type: 'big'; cmd: Cmd }
  | { type: 'stack'; rows: Cmd[][] }
  | { type: 'gallery'; entries: GalleryEntry[]; /** mẫu phụ: chỉ bày thêm khi cửa sổ rộng còn chỗ trống trên cùng hàng */ extra?: GalleryEntry[]; width?: number; /** lớp CSS thêm (vd. gal-thumbs: ô hình mẫu nhỏ) */ cls?: string; /** nút ▾ Thêm: mở toàn bộ thư viện dạng lưới như Excel */ more?: () => MenuItem[]; moreCols?: number };

export interface Group {
  id: string;
  label: string;
  items: GroupItem[];
  launcher?: () => void;
}

export interface Tab {
  id: string;
  label: string;
  keytip: string;
  contextual?: boolean;
  /** thẻ ngữ cảnh tự mở trên màn hình cảm ứng khi xuất hiện, tự về thẻ cũ khi mất (vd. Danh sách) */
  autoOpen?: boolean;
  groups: Group[];
}

export type AppId = 'center' | 'writer' | 'sheet' | 'slide';

export interface AppMeta {
  id: AppId;
  name: string;
  short: string;
  accent: string;
  soft: string;
}

export const APPS: Record<Exclude<AppId, 'center'>, AppMeta> = {
  writer: { id: 'writer', name: 'P.Office Writer', short: 'W', accent: '#3C81B5', soft: '#e3f0f9' },
  sheet: { id: 'sheet', name: 'P.Office Sheet', short: 'S', accent: '#0F766E', soft: '#e6f4f1' },
  slide: { id: 'slide', name: 'P.Office Slide', short: 'P', accent: '#9D174D', soft: '#fbeaf1' },
};

/** Tiện ích tạo lệnh ngắn gọn */
export const big = (cmd: Cmd): GroupItem => ({ type: 'big', cmd: { ...cmd, size: 'big' } });
export const stack = (...rows: Cmd[][]): GroupItem => ({ type: 'stack', rows });
export const sm = (c: Cmd): Cmd => ({ ...c, size: 'small' });
export const ic = (c: Cmd): Cmd => ({ ...c, size: 'icon' });
export const sel = (c: Cmd): Cmd => ({ ...c, size: 'select' });
export const inp = (c: Cmd): Cmd => ({ ...c, size: 'input' });
