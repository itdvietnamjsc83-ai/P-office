// @vitest-environment node
import { describe, expect, it } from 'vitest';
import { parseAst } from 'vite';
import { protect } from '../../protect';

/* C6 (27/12/2026): gói phát hành làm rối mã. Chuỗi dài và tên trường riêng phải được giấu, kết quả chạy không đổi,
   tên có sẵn của JavaScript giữ nguyên – nếu đi qua hàm giải mã thì trang nhiều công thức chậm thêm 20–60 %. */
const run = (code: string) => {
  const chunk = { type: 'chunk', name: 'index', code, map: null as unknown };
  (protect('1.0.0').generateBundle as (...a: unknown[]) => void).call({ parse: parseAst }, {}, { 'index.js': chunk });
  return chunk.code;
};
const src = `const doc = { secretField: [3, 4], cols: 2 };
globalThis.__r = (function (a) { let tongCong = 0; for (let i = 0; i < a.length; i++) tongCong += a[i]; return tongCong + doc.cols + a?.slice(1).length + 1..toFixed(1); })(doc.secretField)
  + "Câu thông báo dài hơn hai mươi bốn ký tự" + (null?.length ?? "-");`;

describe('Làm rối mã gói phát hành', () => {
  const out = run(src);
  it('chạy ra cùng kết quả', () => {
    const g = globalThis as unknown as { __r?: string };
    (0, eval)(`{${src}}`); const want = g.__r; g.__r = undefined;
    (0, eval)(`{${out}}`); expect(g.__r).toBe(want);
  });
  it('giấu câu chữ, tên biến', () => { expect(out).not.toContain('Câu thông báo'); expect(out).not.toContain('tongCong'); });
  it('tên có sẵn của JavaScript và tên trong vòng lặp tính ô không qua hàm giải mã', () => {
    const body = out.slice(out.lastIndexOf('__r') - 200);
    expect(body).toMatch(/\['length'\]/); expect(body).toMatch(/\['cols'\]/);
  });
  it('cùng số bản dựng lại ra cùng mã', () => { expect(run(src)).toBe(out); });
  it('thư viện mã nguồn mở để nguyên', () => {
    const v = { type: 'chunk', name: 'vendor', code: src };
    (protect('1.0.0').generateBundle as (...a: unknown[]) => void).call({ parse: parseAst }, {}, { 'v.js': v });
    expect(v.code).toBe(src);
  });
});
