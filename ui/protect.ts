import { createRequire } from 'node:module';
import type { Plugin } from 'vite';

/* Chống dịch ngược cho gói phát hành (yêu cầu 27/12/2026). Chỉ bật khi dựng với PO_PROTECT=1; dựng để thử vẫn như thường.
   - Tên biến, hàm: đổi thành tên vô nghĩa. Câu chữ, đoạn XML/CSS, thông báo: mã hóa, chỉ giải khi chạy tới.
   - KHÔNG đổi tên thuộc tính (dataset, trường DOCX, localStorage, lệnh Tauri đọc theo tên); lời gọi tới chúng đi qua bảng mã hóa.
     Riêng tên có sẵn của JavaScript và vài tên trường chung chung để nguyên (keepPlain), nếu không trang nhiều công thức chậm thêm 20–60 %.
   - KHÔNG bật làm rối luồng chạy, mã rác, chặn gỡ lỗi: chậm nhiều lần và dễ hỏng.
   - Thư viện mã nguồn mở (react, jszip, lucide) tách riêng, để nguyên. */
export const PROTECT = process.env.PO_PROTECT === '1';

/** cùng số bản → cùng hạt giống → dựng lại ra cùng kết quả */
const seedOf = (s: string) => { let h = 2166136261; for (const c of s) h = Math.imul(h ^ c.charCodeAt(0), 16777619) >>> 0; return h % 2147483646 + 1; };

/** Tên có sẵn của JavaScript (length, slice, get…): để lộ không cho biết gì về mã của ta, mà vòng lặp tính công thức gọi hàng triệu lần. */
const BUILTIN = new Set([Array, String, Number, Map, Set, WeakMap, Object, Function, RegExp, Date, Promise, Uint8Array, DataView]
  .flatMap((c) => [...Object.getOwnPropertyNames(c), ...Object.getOwnPropertyNames(c.prototype)])
  .concat(Object.getOwnPropertyNames(Object.getPrototypeOf(Uint8Array.prototype)), Object.getOwnPropertyNames(Math), Object.getOwnPropertyNames(JSON), ['index', 'done', 'value']));
/** Tên trường chung chung nằm trong vòng lặp tính từng ô của Sheet (đo bằng hồ sơ CPU 27/12/2026); tên từ 3 chữ trở xuống cũng để nguyên. */
const HOT = new Set(['external', 'origin', 'cols', 'rows', 'sheet', 'sheets', 'cells', 'cell', 'raw', 'vals', 'star', 'names', 'defs', 'rdeps', 'volatile']);
const plain = (n: string) => n.length <= 3 || BUILTIN.has(n) || HOT.has(n);

/** a.length → a["length"]: công cụ làm rối chỉ xét reservedStrings với chuỗi có sẵn trong mã, còn tên thuộc tính thì nó tự đổi thành
    chuỗi ở bước sau rồi đưa vào bảng mã hóa. Viết sẵn thành chuỗi thì tên được giữ nguyên, tốc độ như gọi bằng dấu chấm. */
function keepPlain(code: string, ast: unknown): string {
  const at: { start: number; end: number; name: string }[] = [];
  const walk = (n: unknown): void => {
    if (Array.isArray(n)) { n.forEach(walk); return; }
    if (!n || typeof n !== 'object') return;
    const m = n as { type?: string; computed?: boolean; property?: { type: string; name: string; start: number; end: number } };
    if (m.type === 'MemberExpression' && !m.computed && m.property?.type === 'Identifier' && plain(m.property.name) && code[m.property.start - 1] === '.') at.push(m.property);
    for (const v of Object.values(n)) if (v && typeof v === 'object') walk(v);
  };
  walk(ast);
  let out = '', i = 0;
  for (const p of at.sort((a, b) => a.start - b.start)) {
    const dot = p.start - 1, opt = code[dot - 1] === '?'; // a?.length → a?.["length"]
    out += `${code.slice(i, opt ? p.start : dot)}["${p.name}"]`; i = p.end;
  }
  return out + code.slice(i);
}

export function protect(version: string): Plugin {
  return {
    name: 'po-protect', apply: 'build', enforce: 'post',
    generateBundle(_o, bundle) {
      const { obfuscate } = createRequire(import.meta.url)('javascript-obfuscator') as typeof import('javascript-obfuscator');
      for (const f of Object.values(bundle)) {
        if (f.type !== 'chunk' || f.name === 'vendor' || !f.code.trim()) continue;
        f.code = obfuscate(keepPlain(f.code, this.parse(f.code)), {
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
