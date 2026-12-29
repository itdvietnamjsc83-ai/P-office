/* W163: vài đời WebKit nhân cỡ phóng vào 1lh khi giãn dòng ghi bằng pt → đoạn giãn dòng Chính xác tụt khỏi trang (gói Linux, 29/12/2026) */
import { describe, it, expect } from 'vitest';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { lhCssFor } from '../../src/apps/writer/layout';

describe('bù lỗi 1lh của WebKit', () => {
  it('chỉ bù cho kiểu giãn dòng bị lỗi, không lan sang mục con', () => {
    expect(lhCssFor(false, false)).toBe('');
    const x = lhCssFor(true, false);
    expect(x).toContain(':is([data-lr="x"]) { --l1: calc(1lh /'); expect(x).not.toContain('[data-lr="a"]'); expect(x).toMatch(/li\) \{ --l1: 1lh; \}/);
    expect(lhCssFor(true, true)).toContain('[data-lr="x"], [data-lr="a"]');
  });
  it('luật dời chữ trong dòng chỉ đọc chiều cao dòng qua --l1', () => {
    const css = readFileSync(join(__dirname, '../../src/styles.css'), 'utf8').split('\n').filter((l) => /--lN: calc|\[data-lr="[xa]"\]:not/.test(l));
    expect(css.length).toBe(3); for (const l of css) expect(l.replace(/var\(--l1, 1lh\)/g, '')).not.toMatch(/\b1lh\b/);
  });
});
