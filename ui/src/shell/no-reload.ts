/* Bản cài đặt: cửa sổ là một WebView, bấm chuột phải ngoài vùng soạn thảo hiện bảng lệnh của trình duyệt có "Tải lại", F5 và Ctrl+R cũng tải lại trang –
   mất hết phần chưa lưu (31/12/2026). Lệnh nào phần mềm đã nhận (F5 của Writer, Sheet, Slide, bảng chuột phải) thì giữ nguyên. */
export function noReload(t: Pick<Window, 'addEventListener' | 'removeEventListener'>) {
  const key = (e: KeyboardEvent) => { if (e.key === 'F5' || ((e.ctrlKey || e.metaKey) && !e.altKey && e.key.toLowerCase() === 'r') || (e.altKey && !e.ctrlKey && (e.key === 'ArrowLeft' || e.key === 'ArrowRight'))) e.preventDefault(); };
  const menu = (e: MouseEvent) => { if (!(e.target as Element | null)?.closest?.('input, textarea, [contenteditable="true"]')) e.preventDefault(); };
  t.addEventListener('keydown', key); t.addEventListener('contextmenu', menu);
  return () => { t.removeEventListener('keydown', key); t.removeEventListener('contextmenu', menu); };
}
