/* Android không có phông Windows (Times New Roman, Arial, Courier New, Calibri, Cambria) → trình duyệt thay bằng phông khác
   rộng hơn, dòng và trang chia lệch hẳn so với Word (góp ý 20/12/2026: tệp 31 trang thành 53 trang, bảng tràn lề).
   Nạp bộ phông cùng số đo chữ (Liberation Serif/Sans/Mono, Carlito, Caladea, Gelasio – SIL OFL 1.1) dưới đúng tên phông Windows
   (Times New Roman, Arial, Courier New, Calibri, Cambria, Georgia).
   public/fonts/compat/compat.css dùng local() trước nên máy có phông thật vẫn dùng phông thật.
   Thử trên máy tính: ?compatFonts=1 (kịch bản kiểm thử). */
const FAMILIES = ['Times New Roman', 'Arial', 'Courier New', 'Calibri', 'Cambria', 'Georgia'];

export function needCompatFonts(): boolean {
  try {
    if (/[?&]compatFonts=1\b/.test(location.search)) return true;
  } catch { /* bỏ qua */ }
  return typeof navigator !== 'undefined' && /Android/i.test(navigator.userAgent);
}

export function installCompatFonts(): void {
  if (typeof document === 'undefined' || !needCompatFonts() || document.getElementById('po-compat-fonts')) return;
  const l = document.createElement('link');
  l.id = 'po-compat-fonts';
  l.rel = 'stylesheet';
  l.href = './fonts/compat/compat.css';
  // nạp sẵn mọi kiểu chữ (thường/đậm/nghiêng) có dấu tiếng Việt để lần chia trang đầu đã đo đúng phông
  l.onload = () => {
    for (const f of FAMILIES)
      for (const s of ['', 'bold ', 'italic ', 'italic bold '])
        void document.fonts?.load(`${s}16px "${f}"`, 'Aa Ăă Đđ Ưư Ơơ ệ ẫ').catch(() => undefined);
  };
  document.head.appendChild(l);
}
