/* =====================================================================
   Danh sách phông chữ như Word: mọi phông đã cài trên máy.
   - Bản cài đặt: vỏ ứng dụng đọc thư mục phông của hệ điều hành (lệnh list_fonts)
   - Trình duyệt: dò các phông thông dụng của Windows/macOS/Linux bằng cách đo chữ
   Cộng thêm phông có trong tài liệu đang mở (kể cả khi máy chưa cài, như Word).
   ===================================================================== */
import { useEffect, useState } from 'react';
import { tauri } from './desktop';

/** Phông luôn đứng đầu danh sách (dùng nhiều trong văn bản hành chính) */
export const PREFERRED = ['Times New Roman', 'Arial', 'Calibri', 'Cambria', 'Tahoma', 'Verdana', 'Segoe UI', 'Georgia', 'Courier New'];

const CANDIDATES = [
  ...PREFERRED,
  'Aptos', 'Aptos Display', 'Arial Black', 'Arial Narrow', 'Arial Rounded MT Bold', 'Bahnschrift', 'Book Antiqua', 'Bookman Old Style', 'Calibri Light', 'Cambria Math', 'Candara',
  'Century', 'Century Gothic', 'Comic Sans MS', 'Consolas', 'Constantia', 'Corbel', 'Franklin Gothic Medium', 'Gabriola', 'Garamond', 'Gill Sans MT', 'Impact', 'Lucida Console',
  'Lucida Sans Unicode', 'Microsoft Sans Serif', 'Palatino Linotype', 'Segoe Print', 'Segoe Script', 'Segoe UI Light', 'Segoe UI Semibold', 'Sitka Text', 'Sylfaen', 'Symbol',
  'Trebuchet MS', 'Webdings', 'Wingdings', 'Wingdings 2', 'Wingdings 3', 'Yu Gothic', 'MS Gothic', 'MS Mincho', 'SimSun', 'Malgun Gothic',
  // macOS
  'Helvetica', 'Helvetica Neue', 'Avenir', 'Avenir Next', 'Baskerville', 'Big Caslon', 'Charter', 'Cochin', 'Copperplate', 'Didot', 'Futura', 'Geneva', 'Gill Sans', 'Hoefler Text',
  'Lucida Grande', 'Marker Felt', 'Menlo', 'Monaco', 'Optima', 'Palatino', 'Rockwell', 'SF Pro', 'SF Pro Text', 'Skia', 'Snell Roundhand', 'American Typewriter', 'Andale Mono', 'Apple Chancery',
  // Linux / phông mở
  'DejaVu Sans', 'DejaVu Serif', 'DejaVu Sans Mono', 'Liberation Sans', 'Liberation Serif', 'Liberation Mono', 'Noto Sans', 'Noto Serif', 'Noto Sans Mono', 'Ubuntu', 'Cantarell',
  'Roboto', 'Open Sans', 'Lato', 'Montserrat', 'Source Sans Pro', 'Carlito', 'Caladea', 'Tinos', 'Arimo', 'Cousine',
  // phông tiếng Việt cũ (VNI/TCVN3) hay gặp trong hồ sơ
  'VNI-Times', 'VNI-Helve', 'VNI-Aptima', '.VnTime', '.VnTimeH', '.VnArial', '.VnArialH',
];

let ctx: CanvasRenderingContext2D | null = null;
/** Dò phông đã cài bằng cách so độ rộng chữ với phông dự phòng */
export function isInstalled(font: string): boolean {
  try {
    if (!ctx) ctx = document.createElement('canvas').getContext('2d');
    if (!ctx) return false;
    const txt = 'mmmmmmmmmmlli Ẫẩ 0123456789 WwQq';
    return ['monospace', 'serif', 'sans-serif'].some((base) => {
      ctx!.font = `32px ${base}`;
      const w0 = ctx!.measureText(txt).width;
      ctx!.font = `32px "${font}", ${base}`;
      return Math.abs(ctx!.measureText(txt).width - w0) > 0.5;
    });
  } catch { return false; }
}

const sortFonts = (list: string[]) => {
  const uniq = [...new Set(list.map((f) => f.trim()).filter((f) => f && !f.startsWith('.') || /^\.Vn/.test(f)))];
  const pref = PREFERRED.filter((f) => uniq.includes(f));
  const rest = uniq.filter((f) => !PREFERRED.includes(f)).sort((a, b) => a.localeCompare(b, 'vi'));
  return [...pref, ...rest];
};

let cache: Promise<string[]> | null = null;
export function systemFonts(): Promise<string[]> {
  if (!cache) {
    cache = (async () => {
      const t = tauri();
      if (t) {
        try {
          const l = await t.core.invoke<string[]>('list_fonts');
          if (l?.length) return sortFonts(l);
        } catch { /* rơi về cách dò */ }
      }
      await new Promise((r) => setTimeout(r, 0));
      return sortFonts(CANDIDATES.filter(isInstalled));
    })();
  }
  return cache;
}

/** Danh sách phông cho ô chọn phông: phông máy + phông của tài liệu (đặt đầu nếu máy chưa có) */
export function useFontList(docFonts: string[] = []): string[] {
  const [sys, setSys] = useState<string[]>(PREFERRED);
  useEffect(() => { let on = true; void systemFonts().then((l) => { if (on && l.length) setSys(l); }); return () => { on = false; }; }, []);
  const missing = docFonts.filter((f) => f && !sys.includes(f));
  return missing.length ? [...missing, ...sys] : sys;
}

/** Phông dùng trong một đoạn HTML (style="font-family: …") */
export function fontsInHtml(html: string): string[] {
  const out = new Set<string>();
  for (const m of html.matchAll(/font-family:\s*([^;"]+)/g)) {
    const f = m[1].split(',')[0].replace(/&quot;|["']/g, '').trim();
    if (f && !/^(serif|sans-serif|monospace|inherit|var\()/.test(f)) out.add(f);
  }
  return [...out];
}
