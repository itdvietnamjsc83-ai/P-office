import type { ChartSpec } from '../writer/chart';
import type { ChartRefs } from '../ooxml/chart-xml';

/* Mô hình dữ liệu bảng tính của P.Office Sheet (dùng chung cho giao diện và bộ đọc/ghi XLSX) */
export type BorderK = 'thin' | 'thick' | 'double';
export type Style = {
  b?: boolean; i?: boolean; u?: boolean; align?: 'left' | 'center' | 'right' | 'ca'; valign?: 'top' | 'middle' | 'bottom'; shrink?: boolean; indent?: number;
  fill?: string; color?: string; fmt?: string; wrap?: boolean; font?: string; size?: number;
  bt?: BorderK; bb?: BorderK; bl?: BorderK; br?: BorderK;
};
/** v: nội dung thô ('=...' là công thức); cv: giá trị đã tính đọc từ tệp (dùng khi hàm chưa hỗ trợ) */
export type Cell = { v: string; s?: Style; note?: string; link?: string; cv?: string };
export type Rect = { r0: number; c0: number; r1: number; c1: number };
export type CF = Rect & { type: 'gt' | 'lt' | 'bar' | 'scale' | 'dup' | 'icons'; v?: number };
export type Outline = { r0: number; r1: number; collapsed?: boolean; /** độ rộng cột trước khi thu gọn (nhóm cột) */ saved?: Record<number, number> };
export type Valid = Rect & {
  list: string[];
  /** kiểu xác thực XLSX; mặc định 'list' */
  type?: 'list' | 'whole' | 'decimal' | 'date' | 'time' | 'textLength' | 'custom';
  op?: string; f1?: string; f2?: string; allowBlank?: boolean;
  promptTitle?: string; prompt?: string; errorTitle?: string; error?: string; errorStyle?: 'stop' | 'warning' | 'information';
};
/** Biểu đồ trên lưới (x, y px kể cả tiêu đề 40×24). refs: công thức vùng nguồn; raw/orig/rid/part: anchor XML, bản chụp spec và phần biểu đồ gốc trong XLSX (giữ nguyên khi chưa sửa) */
export type SChart = { spec: ChartSpec; x: number; y: number; refs?: ChartRefs; raw?: string; orig?: string; rid?: string; part?: string };
/** Ảnh hoặc đối tượng vẽ nổi trên lưới (px theo lưới 100%). raw: XML anchor gốc của đối tượng P.Office chưa hiểu (biểu đồ Excel, hình vẽ…) */
export type Pic = { id: string; x: number; y: number; w: number; h: number; src?: string; name?: string; rid?: string; raw?: string; label?: string };
/** Nét vẽ tay (tab Vẽ) – tọa độ px theo lưới 100% */
export type Stroke = { tool: 'pen' | 'hl'; color: string; width?: number; pts: [number, number][] };
export type Setup = {
  orient: 'portrait' | 'landscape';
  paper: 'A4' | 'A3' | 'A5' | 'Letter';
  scale: 'none' | 'fitSheet' | 'fitCols' | 'fitRows';
  margins: [number, number, number, number];
  centerH: boolean; centerV: boolean; header: string; footer: string; gridlines: boolean; headings: boolean;
  printArea: string; titleRows: string; firstPage: string;
  /** cột lặp lại bên trái mỗi trang ($A:$B); thứ tự đánh số trang khi in nhiều trang (Excel pageOrder) */
  titleCols?: string; pageOrder?: 'downThenOver' | 'overThenDown';
  /** ô lỗi (#DIV/0!…) khi in: như hiển thị / để trống / -- / #N/A (Excel pageSetup errors) */
  errorsAs?: 'displayed' | 'blank' | 'dash' | 'NA';
};
export type SheetData = {
  name: string; cells: Record<string, Cell>; setup: Setup; color?: string; hidden?: boolean; veryHidden?: boolean; protected?: boolean; autoFit?: boolean;
  freeze?: { r: number; c: number }; colW?: Record<number, number>; rowH?: Record<number, number>; merges?: Rect[];
  filter?: Rect & { hide: Record<number, string[]> }; cf?: CF[]; tableStyle?: Rect & { total?: boolean; banded?: boolean; name?: string };
  groups?: Outline[]; colGroups?: Outline[]; valid?: Valid[]; charts?: SChart[];
  /** ảnh và đối tượng vẽ; nét vẽ tay; chia cửa sổ tại ô (hàng, cột) */
  pics?: Pic[]; ink?: Stroke[]; split?: { r: number; c: number };
  /** ngắt trang thủ công (chỉ số hàng/cột bắt đầu trang mới) */
  breaks?: { rows: number[]; cols: number[] };
  /** độ rộng cột / chiều cao hàng mặc định của trang (px), nếu khác CW/RH */
  defColW?: number; defRowH?: number;
  /** thiết lập hiển thị lưu trong tệp */
  view?: { gridlines?: boolean; zoom?: number };
  /** quy tắc XLSX chưa ánh xạ được vào mô hình, giữ nguyên dạng XML để ghi lại */
  raw?: { cf?: string[]; dv?: string[] };
  /** phần XLSX chưa hỗ trợ của trang tính này (giữ nguyên khi lưu) */
  extra?: string[];
};

/** Kích thước lưới tối thiểu và mặc định (px) */
export const MIN_ROWS = 200, MIN_COLS = 52, CW = 96, RH = 24;
export const PAPER_MM: Record<Setup['paper'], [number, number]> = { A4: [210, 297], A3: [297, 420], A5: [148, 210], Letter: [216, 279] };
export const defaultSetup = (): Setup => ({
  orient: 'portrait', paper: 'A4', scale: 'none', margins: [1.9, 1.8, 1.9, 1.8], centerH: false, centerV: false,
  header: '&[Tab]', footer: 'Trang &[Page] / &[Pages]', gridlines: false, headings: false, printArea: '', titleRows: '$1:$1', firstPage: 'Tự động',
});
