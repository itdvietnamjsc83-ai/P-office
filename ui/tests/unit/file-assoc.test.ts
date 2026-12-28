import { readFileSync } from 'node:fs';
import { expect, it } from 'vitest';

/* C13 (28/12/2026): kích đúp, Mở bằng, đặt mặc định cho tệp Office cũ. tauri.windows.conf.json đè cả danh sách của tauri.conf.json nên hai tệp phải cùng đủ đuôi;
   Linux chỉ nhận theo kiểu MIME nên mỗi đuôi cần MIME của chính nó. */
const EXT = ['doc', 'docm', 'docx', 'ppt', 'pptm', 'pptx', 'xls', 'xlsm', 'xlsx'];
for (const f of ['tauri.conf.json', 'tauri.windows.conf.json']) {
  it(`${f}: đăng ký đủ đuôi tệp Office mới và cũ`, () => {
    const a = JSON.parse(readFileSync(`src-tauri/${f}`, 'utf8')).bundle.fileAssociations as { ext: string[]; name: string; mimeType: string }[];
    expect(a.flatMap((x) => x.ext).sort()).toEqual(EXT);
    expect(new Set(a.map((x) => x.mimeType)).size).toBe(EXT.length);
    expect(new Set(a.map((x) => x.name)).size).toBe(EXT.length);
  });
}
