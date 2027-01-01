import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { parseGuide, spans, type Block } from '../../src/shell/guide-md';

const md = readFileSync(join(process.cwd(), '../docs/HUONG_DAN_SU_DUNG.md'), 'utf8');
describe('Hướng dẫn trong phần mềm', () => {
  it('đọc đủ nội dung tệp hướng dẫn, không sót ký hiệu Markdown', () => {
    const text: string[] = [];
    const walk = (b: Block): void => {
      if (b.t === 'list') b.items.forEach((x) => x.forEach(walk));
      else if (b.t === 'table') { [b.head, ...b.rows].forEach((r) => { expect(r.length).toBe(b.head.length); r.forEach((c) => text.push(...spans(c).map((x) => x.text))); }); }
      else if (b.t === 'code') text.push(b.text); else text.push(...spans(b.text).map((x) => x.text));
    };
    parseGuide(md).forEach(walk);
    const words = (s: string) => (s.match(/[\p{L}\p{N}]+/gu) ?? []).join(' ');
    expect(words(text.join(' '))).toBe(words(md.replace(/^\d+\. /gm, '')));
    expect(text.join('')).not.toMatch(/\*\*|^#|^\|/m);
  });
  it('khối lệnh và bảng nằm trong mục danh sách', () => {
    const [l] = parseGuide('- a\n\n  ```\n  x -y\n  ```\n\n- b\n\n1. c\n2. d');
    expect(l).toEqual({ t: 'list', ordered: false, items: [[{ t: 'p', text: 'a' }, { t: 'code', text: 'x -y' }], [{ t: 'p', text: 'b' }]] });
    expect(spans('x **a** `b` *c*').map((x) => x.k)).toEqual(['text', 'b', 'text', 'code', 'text', 'i']);
    expect(spans('Ctrl+`')).toEqual([{ k: 'text', text: 'Ctrl+`' }]);
  });
  it('không còn dẫn tới kho GitHub', () => { expect(md).not.toMatch(/github/i); });
});
