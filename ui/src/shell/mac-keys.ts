/* Phím Home/End trên máy Mac như Word, Excel, PowerPoint cho Mac: về đầu/cuối DÒNG đang gõ (Shift: bôi chọn tới đó).
   Mặc định của macOS/WebKit là cuộn trang lên đầu/cuối và không dời con trỏ – bản cài đặt macOS (WKWebView) gõ End
   rồi gõ tiếp sẽ chèn chữ vào giữa dòng (lỗi tìm ra khi chạy kịch bản trên WebKit 17/12/2026).
   Chỉ áp cho ô soạn thảo (contenteditable, textarea, input chữ); lưới bảng tính tự xử lý Home/End như Excel. */
export function installMacHomeEnd() {
  if (!/Mac|iPhone|iPad/.test(navigator.platform)) return;
  document.addEventListener('keydown', (e) => {
    if ((e.key !== 'Home' && e.key !== 'End') || e.defaultPrevented || e.altKey || e.metaKey || e.isComposing) return;
    const t = e.target as HTMLElement | null;
    if (!t) return;
    const fwd = e.key === 'End';
    if (t instanceof HTMLTextAreaElement || (t instanceof HTMLInputElement && /^(text|search|url|email|tel|)$/.test(t.type))) {
      const v = t.value, caret = t.selectionDirection === 'backward' ? t.selectionStart ?? 0 : t.selectionEnd ?? 0;
      let p: number;
      if (e.ctrlKey) p = fwd ? v.length : 0;
      else if (fwd) { const i = v.indexOf('\n', caret); p = i < 0 ? v.length : i; } else p = v.lastIndexOf('\n', caret - 1) + 1;
      e.preventDefault();
      if (e.shiftKey) { const anchor = t.selectionDirection === 'backward' ? t.selectionEnd ?? 0 : t.selectionStart ?? 0; t.setSelectionRange(Math.min(anchor, p), Math.max(anchor, p), p < anchor ? 'backward' : 'forward'); }
      else t.setSelectionRange(p, p);
      return;
    }
    if (!t.isContentEditable) return;
    const s = window.getSelection() as (Selection & { modify?: (a: string, d: string, g: string) => void }) | null;
    if (!s?.modify || !s.rangeCount) return;
    e.preventDefault();
    s.modify(e.shiftKey ? 'extend' : 'move', fwd ? 'forward' : 'backward', e.ctrlKey ? 'documentboundary' : 'lineboundary');
  }, true);
}
