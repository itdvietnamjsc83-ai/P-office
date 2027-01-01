/** Kiểu chia: trên và dưới, hoặc trái và phải (31/12/2026); nhớ lựa chọn lần trước */
export type SplitDir = 'stack' | 'side';
const DIR_KEY = 'poffice.splitDir';
export const savedSplitDir = (): SplitDir => { let v: string | null = null; try { v = localStorage.getItem(DIR_KEY); } catch { /* bỏ qua */ } return v === 'side' || v === 'stack' ? v : window.innerWidth > window.innerHeight ? 'side' : 'stack'; }; // chưa chọn lần nào: màn hình ngang thì trái và phải
export const keepSplitDir = (d: SplitDir) => { try { localStorage.setItem(DIR_KEY, d); } catch { /* bỏ qua */ } };
