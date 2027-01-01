import { isInstalled } from './fonts';

/* Android không có phông Windows (Times New Roman, Arial, Courier New, Calibri, Cambria) → trình duyệt thay bằng phông khác
   rộng hơn, dòng và trang chia lệch hẳn so với Word (góp ý 20/12/2026: tệp 31 trang thành 53 trang, bảng tràn lề).
   Nạp bộ phông cùng số đo chữ (Liberation Serif/Sans/Mono, Carlito, Caladea, Gelasio – SIL OFL 1.1) dưới đúng tên phông Windows
   (Times New Roman, Arial, Courier New, Calibri, Cambria, Georgia).
   public/fonts/compat/compat.css dùng local() trước nên máy có phông thật vẫn dùng phông thật.
   Thử trên máy tính: ?compatFonts=1 (kịch bản kiểm thử). */
const FAMILIES = ['Times New Roman', 'Arial', 'Courier New', 'Calibri', 'Cambria', 'Georgia', 'Aptos Narrow'];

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

/* Máy tính: tệp Office mới dùng Aptos Narrow (phông mặc định của Excel 2024/365), Office tải phông này về riêng cho mình nên phần mềm khác không thấy
   → trình duyệt thay bằng Arial rộng hơn khoảng 25 %, chữ tiêu đề tràn khỏi ô (S94). Bản Mac cũng vậy với Calibri, Cambria: phông nằm trong gói Office.
   Phông nào máy thiếu thì vẽ bằng phông cùng bề rộng chữ; tên phông trong tệp giữ nguyên. Máy có phông thật thì dùng phông thật. */
const OFFICE: [family: string, file: string][] = [['Aptos Narrow', 'Carlito'], ['Calibri', 'Carlito'], ['Calibri Light', 'Carlito'], ['Cambria', 'Caladea']];
const FACES = [['normal', 400, 'Regular', ''], ['normal', 700, 'Bold', 'bold '], ['italic', 400, 'Italic', 'italic '], ['italic', 700, 'BoldItalic', 'italic bold ']] as const;
let missing: string[] = [];

export function installOfficeFonts(): void {
  if (typeof document === 'undefined' || needCompatFonts() || document.getElementById('po-office-fonts')) return;
  const add = OFFICE.filter(([f]) => !isInstalled(f)); if (!add.length) return;
  const st = document.createElement('style'); st.id = 'po-office-fonts';
  // Aptos Narrow: máy có Calibri thì dùng Calibri thật trước, thiếu nữa mới tới phông kèm theo
  st.textContent = add.map(([f, file]) => FACES.map(([style, w, name]) => `@font-face { font-family: '${f}'; font-style: ${style}; font-weight: ${w}; font-display: block; src: ${file === 'Carlito' && f !== 'Calibri' ? `local('Calibri${name === 'Regular' ? '' : ' ' + name.replace('dI', 'd I')}'), ` : ''}url('${new URL(`./fonts/compat/${file}-${name}.woff2`, document.baseURI).href}') format('woff2'); }`).join('\n')).join('\n');
  document.head.appendChild(st); missing = add.map(([f]) => f);
}

/** chờ phông thay thế của các phông tệp dùng: đo cỡ hàng, chỗ xuống dòng ngay lần đầu đã đúng */
export async function officeFontsReady(names: Iterable<string | undefined> = missing): Promise<void> {
  const use = [...new Set(names)].filter((f): f is string => !!f && missing.some((m) => m.toLowerCase() === f.toLowerCase())); if (!use.length || !document.fonts) return;
  const all = Promise.all(use.flatMap((f) => FACES.map(([, , , css]) => document.fonts.load(`${css}16px "${f}"`, 'Aa Ăă Đđ Ưư Ơơ ệ ẫ'))));
  await Promise.race([all, new Promise((r) => setTimeout(r, 2000))]).catch(() => undefined);
}
