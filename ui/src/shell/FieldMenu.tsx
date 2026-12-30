import { useEffect, useState } from 'react';
import { PopupMenu, type MenuItem } from './Menu';
import { currentFormFactor } from './formfactor';
import { readClipboard } from './clipboard';
import { notify } from './ui';

type Field = HTMLInputElement | HTMLTextAreaElement;
const TEXTY = /^(text|search|url|tel|email|password|number|)$/;

/** Chạm giữ vào ô nhập chữ (hộp thoại, ô tìm, thanh công thức, ghi chú, nhận xét…) trên điện thoại, máy tính bảng → Cắt, Sao chép, Dán, Chọn tất cả.
 *  Thanh lệnh nổi của Android đã tắt (MainActivity.onWindowStartingActionMode) nên không có menu này thì ô nhập không dán được.
 *  Vùng nào tự mở menu riêng (trang Writer, ô Sheet, trang chiếu) đã preventDefault → bỏ qua. */
export function FieldMenu() {
  const [m, setM] = useState<{ x: number; y: number; items: MenuItem[] } | null>(null);
  useEffect(() => {
    const on = (e: MouseEvent) => {
      if (e.defaultPrevented || currentFormFactor() === 'desktop') return;
      const t = e.target as Element | null, f = t?.closest?.('input, textarea') as Field | null, ed = f ? null : (t?.closest?.('[contenteditable="true"]') as HTMLElement | null);
      if (!(f || ed) || (f && (f.disabled || (f instanceof HTMLInputElement && !TEXTY.test(f.type))))) return;
      e.preventDefault();
      const ro = !!f?.readOnly, s = window.getSelection();
      let a: number | null = null, b: number | null = null; try { a = f?.selectionStart ?? null; b = f?.selectionEnd ?? null; } catch { /* ô số không có vùng chọn */ }
      const rg = ed && s?.rangeCount ? s.getRangeAt(0).cloneRange() : null;
      const some = f ? a !== b : !!rg && !rg.collapsed;
      // menu lấy tiêu điểm → trả con trỏ và vùng chọn về đúng chỗ trước khi làm
      const back = () => {
        (f ?? ed)!.focus({ preventScroll: true });
        if (f && a !== null) f.setSelectionRange(a, b); else if (rg && s) { s.removeAllRanges(); s.addRange(rg); }
      };
      const paste = async () => {
        try {
          const text = (await readClipboard()).text.replace(/\r\n?/g, '\n').replace(/\n$/, '');
          if (!text) { notify('Bộ nhớ tạm không có chữ để dán.'); return; }
          if (!(f ?? ed)!.isConnected) return;
          back(); document.execCommand('insertText', false, f instanceof HTMLInputElement ? text.replace(/\n/g, ' ') : text);
        } catch { notify('Chưa đọc được bộ nhớ tạm.'); }
      };
      const secret = f instanceof HTMLInputElement && f.type === 'password';
      setM({ x: e.clientX, y: e.clientY, items: [
        { label: 'Cắt', disabled: !some || ro || secret, onClick: () => { back(); document.execCommand('cut'); } },
        { label: 'Sao chép', disabled: !some || secret, onClick: () => { back(); document.execCommand('copy'); } },
        { label: 'Dán', disabled: ro, onClick: () => void paste() },
        { sep: true },
        { label: 'Chọn tất cả', onClick: () => { back(); if (f) f.select(); else document.execCommand('selectAll'); } },
      ] });
    };
    window.addEventListener('contextmenu', on); return () => window.removeEventListener('contextmenu', on);
  }, []);
  return m ? <PopupMenu x={m.x} y={m.y} items={m.items} onClose={() => setM(null)} /> : null;
}
