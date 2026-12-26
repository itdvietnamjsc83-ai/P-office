/* Trạng thái tab Thiết kế của một tài liệu; tài liệu mới lấy theo "Đặt làm mặc định" */
import type { ParaSpec } from './textfmt';
import { PALETTES, type Watermark } from './design';

export type DocFont = { family: string; size: number; kern?: boolean };
export interface DesignState {
  /** null = trang trắng */
  pageColor: string | null; watermark: Watermark | null;
  /** mã bảng màu ('' = màu của tệp) và sáu màu nhấn đang dùng */
  palette: string; accents: string[];
  /** mức giãn đoạn, bộ kiểu vừa chọn (đánh dấu trên thanh lệnh; '' = không theo mức nào) */
  spacing: string; styleSet: string;
  docFont: DocFont | null; paraDef: ParaSpec | null;
  /** cặp phông đã đổi trong phiên này → ghi vào chủ đề của tệp */
  themeFonts?: { head: string; body: string };
}
export const paletteOf = (c: string[]) => PALETTES.find((p) => p.c.every((x, i) => x.toUpperCase() === c[i]?.toUpperCase()))?.id ?? '';
const read = <T,>(k: string): T | null => { try { const v = localStorage.getItem(k); return v ? (JSON.parse(v) as T) : null; } catch { return null; } };
/** plain: bỏ qua mặc định riêng của người dùng (mẫu văn bản có thể thức quy định) */
export function newDesign(plain = false): DesignState {
  const d = plain ? null : read<Partial<DesignState>>('poffice.writer.design');
  const accents = Array.isArray(d?.accents) && d.accents.length === 6 ? d.accents : PALETTES[0].c;
  return {
    pageColor: null, watermark: null, palette: paletteOf(accents), accents, spacing: d?.spacing ?? 'default', styleSet: d?.styleSet ?? 'basic',
    docFont: plain ? null : read<DocFont>('poffice.writer.font'), paraDef: plain ? null : read<ParaSpec>('poffice.writer.para'),
  };
}
