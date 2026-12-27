import { createContext, useContext, useRef, useState } from 'react';
import { AppWindow, Columns2 } from 'lucide-react';
import type { Recent } from './recent';
import { isMobileApp } from './desktop';

/** Mở tệp dùng chung cho trang Tệp › Mở của cả ba ứng dụng (mở tệp gần đây, duyệt trong một thư mục) */
export type OpenApi = { openRecent: (r: Recent) => void; openIn: (dir?: string) => void };
export const OpenCtx = createContext<OpenApi | null>(null);

/** Tài liệu này có đang là tab hiện hành không (các tab khác vẫn được giữ trong bộ nhớ nhưng bỏ qua phím tắt toàn cục). */
export const ActiveDocCtx = createContext(true);
/** tài liệu mở từ tệp có sẵn (khác với tài liệu mới tạo) – bàn phím máy cảm ứng khóa sẵn */
export const OpenedDocCtx = createContext(false);
export function useActiveRef() {
  const a = useContext(ActiveDocCtx);
  const r = useRef(a);
  r.current = a;
  return r;
}

/** Cách mở tệp: 'tabs' = nhiều tệp trong một cửa sổ (theo tab); 'windows' = mỗi tệp một cửa sổ riêng. */
export type WinMode = 'tabs' | 'windows';
const KEY = 'poffice.winMode';
/** Android/iOS chỉ có một cửa sổ: luôn mở thành tab. Bật "Mỗi tệp một cửa sổ" ở đó từng làm mọi tệp mở thêm không hiện ra, kể cả sau khi khởi động lại */
export const oneWindow = () => isMobileApp();
export const getWinMode = (): WinMode => { if (oneWindow()) return 'tabs'; try { return localStorage.getItem(KEY) === 'windows' ? 'windows' : 'tabs'; } catch { return 'tabs'; } };
export const setWinMode = (m: WinMode) => { try { localStorage.setItem(KEY, m); } catch { /* bỏ qua */ } window.dispatchEvent(new Event('poffice-winmode')); };

/** Dòng tùy chọn "Mở tệp" trong trang Tệp › Tùy chọn */
export function WinModeOpt() {
  const [m, setM] = useState<WinMode>(getWinMode());
  const pick = (v: WinMode) => { setWinMode(v); setM(v); };
  if (oneWindow()) return null;
  return (
    <div className="opt-row">
      <span>Mở tệp</span>
      <div className="seg">
        <button className={m === 'tabs' ? 'on' : ''} onClick={() => pick('tabs')} title="Mỗi tệp là một tab trên thanh tab tệp, giống phần mềm chỉnh sửa PDF"><Columns2 size={14} /> Nhiều tệp trong một cửa sổ</button>
        <button className={m === 'windows' ? 'on' : ''} onClick={() => pick('windows')} title="Mỗi tệp mở ra một cửa sổ riêng"><AppWindow size={14} /> Mỗi tệp một cửa sổ riêng</button>
      </div>
    </div>
  );
}
