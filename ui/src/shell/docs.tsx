import { createContext, useContext, useRef, useState } from 'react';
import { AppWindow, Columns2 } from 'lucide-react';
import type { Recent } from './recent';

/** Mở tệp dùng chung cho trang Tệp › Mở của cả ba ứng dụng (mở tệp gần đây, duyệt trong một thư mục) */
export type OpenApi = { openRecent: (r: Recent) => void; openIn: (dir?: string) => void };
export const OpenCtx = createContext<OpenApi | null>(null);

/** Tài liệu này có đang là tab hiện hành không (các tab khác vẫn được giữ trong bộ nhớ nhưng bỏ qua phím tắt toàn cục). */
export const ActiveDocCtx = createContext(true);
/** Tài liệu này có đang hiện trên màn hình không: tab hiện hành, hoặc tài liệu kia khi Xem song song (kiểu chữ, dàn trang phải còn hiệu lực) */
export const ShownDocCtx = createContext(true);
/** Phạm vi cho kiểu chữ của tài liệu khi hai tài liệu Writer cùng hiện (scope-css.ts); rỗng: không cần */
export const ScopeCtx = createContext('');
export function useActiveRef() {
  const a = useContext(ActiveDocCtx);
  const r = useRef(a);
  r.current = a;
  return r;
}

/** Cách mở tệp: 'tabs' = nhiều tệp trong một cửa sổ (theo tab); 'windows' = mỗi tệp một cửa sổ riêng. */
export type WinMode = 'tabs' | 'windows';
const KEY = 'poffice.winMode';
export const getWinMode = (): WinMode => { try { return localStorage.getItem(KEY) === 'windows' ? 'windows' : 'tabs'; } catch { return 'tabs'; } };
export const setWinMode = (m: WinMode) => { try { localStorage.setItem(KEY, m); } catch { /* bỏ qua */ } window.dispatchEvent(new Event('poffice-winmode')); };

/** Dòng tùy chọn "Mở tệp" trong trang Tệp › Tùy chọn */
export function WinModeOpt() {
  const [m, setM] = useState<WinMode>(getWinMode());
  const pick = (v: WinMode) => { setWinMode(v); setM(v); };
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
