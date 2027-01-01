/* L42-03 (01/01/2027): bảng vài trăm trang – hai chỗ dễ làm chậm hoặc sai lại khi sửa về sau */
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { expect, it } from 'vitest';
import { cleanClone, DocHistory } from '../../src/apps/writer/history';

it('bản chụp bảng dài ghép từng hàng giống hệt chép cả bảng', () => {
  const ed = document.createElement('div'); document.body.append(ed);
  ed.innerHTML = '<table class="tsel" data-jw="1" style="width: 300px"><colgroup><col style="width: 10px"><col></colgroup><thead><tr><th>TT &amp; tên</th><th>B</th></tr></thead><tbody>'
    + Array.from({ length: 90 }, (_, i) => `<tr data-rid="r${i}" style="height: ${i}px"><td>${i}</td><td><p data-zr="">Ô "${i}" &lt;b&gt; <b>đậm</b></p>${i === 7 ? '<table><tbody><tr data-rsel=""><td>lồng</td></tr></tbody></table>' : ''}</td></tr>${i % 20 === 19 ? '<tr class="pg-gap pg-gap-tr"><td colspan="2"></td></tr>' : ''}`).join('') + '</tbody></table>';
  const t = ed.firstElementChild as HTMLTableElement, h = new DocHistory(() => [ed]) as any;
  h.attach(); const want = () => cleanClone(t).outerHTML;
  expect(h.serTable(t) === want()).toBe(true);
  t.rows[30].cells[1].querySelector('p')!.append(' thêm'); t.rows[40].remove(); (t.querySelector('col') as HTMLElement).style.width = '55px'; t.rows[8].querySelector('table td')!.textContent = 'khác';
  h.dirty(h.mo.takeRecords());
  expect(h.serTable(t) === want()).toBe(true);
});

it('styles.css không dò thuộc tính style ở thẻ cha: mỗi lần đổi style của một thẻ cha, Chromium tính lại kiểu cho mọi thẻ con (bảng 500 trang: 0,35 giây)', () => {
  const css = readFileSync(join(process.cwd(), 'src/styles.css'), 'utf8').replace(/\/\*[\s\S]*?\*\//g, '');
  const bad: string[] = [];
  for (const m of css.matchAll(/([^{}]+)\{/g)) {
    const sel = m[1]; if (!/\[style/.test(sel) || sel.trim().startsWith('@')) continue;
    // bỏ ngoặc vuông, rồi xét phần đứng trước dấu kết hợp cuối của từng bộ chọn
    let d = 0, cur = ''; const list: string[] = [];
    for (const c of sel) { if ('(['.includes(c)) d++; if (')]'.includes(c)) d--; if (c === ',' && !d) { list.push(cur); cur = ''; } else cur += c; } list.push(cur);
    for (const s of list) { let k = -1; d = 0; const q = s.trim(); [...q].forEach((c, i) => { if ('(['.includes(c)) d++; if (')]'.includes(c)) d--; if (!d && /[\s>+~]/.test(c)) k = i; }); if (/\[style/.test(q.slice(0, Math.max(0, k)))) bad.push(q); }
  }
  expect(bad).toEqual([]);
});
