import { createRequire } from 'node:module';
import type { Plugin } from 'vite';

/* Chống dịch ngược cho gói phát hành (yêu cầu 27/12/2026). Chỉ bật khi dựng với PO_PROTECT=1; dựng để thử vẫn như thường.
   - Tên biến, hàm: đổi thành tên vô nghĩa. Câu chữ, đoạn XML/CSS, thông báo: mã hóa, chỉ giải khi chạy tới.
   - KHÔNG đổi tên thuộc tính (dataset, trường DOCX, localStorage, lệnh Tauri đọc theo tên); lời gọi tới chúng đi qua bảng mã hóa.
     Đo 27/12/2026: mở tệp 176 trang tốn thêm khoảng 8 % thời gian xử lý, khởi động chậm thêm 0,06 giây.
   - KHÔNG bật làm rối luồng chạy, mã rác, chặn gỡ lỗi: chậm nhiều lần và dễ hỏng.
   - Thư viện mã nguồn mở (react, jszip, lucide) tách riêng, để nguyên. */
export const PROTECT = process.env.PO_PROTECT === '1';

/** cùng số bản → cùng hạt giống → dựng lại ra cùng kết quả */
const seedOf = (s: string) => { let h = 2166136261; for (const c of s) h = Math.imul(h ^ c.charCodeAt(0), 16777619) >>> 0; return h % 2147483646 + 1; };

export function protect(version: string): Plugin {
  return {
    name: 'po-protect', apply: 'build', enforce: 'post',
    generateBundle(_o, bundle) {
      const { obfuscate } = createRequire(import.meta.url)('javascript-obfuscator') as typeof import('javascript-obfuscator');
      for (const f of Object.values(bundle)) {
        if (f.type !== 'chunk' || f.name === 'vendor' || !f.code.trim()) continue;
        f.code = obfuscate(f.code, {
          seed: seedOf(version + f.name), target: 'browser', compact: true, sourceMap: false, log: false,
          identifierNamesGenerator: 'mangled-shuffled', renameGlobals: false, renameProperties: false,
          controlFlowFlattening: false, deadCodeInjection: false, selfDefending: false, debugProtection: false, transformObjectKeys: false, unicodeEscapeSequence: false,
          stringArray: true, stringArrayThreshold: 1, stringArrayEncoding: ['base64'], stringArrayRotate: true, stringArrayShuffle: true, stringArrayIndexShift: true,
          stringArrayWrappersCount: 1, stringArrayWrappersType: 'variable', stringArrayCallsTransform: false, splitStrings: false,
          reservedStrings: ['^[\\w$-]{0,24}$', '^\\.{0,2}/'], // chuỗi một từ (lớp CSS, khóa) và đường dẫn import
        }).getObfuscatedCode();
        f.map = null;
      }
    },
  };
}
