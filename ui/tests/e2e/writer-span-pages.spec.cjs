/* 27/12/2026 – Tệp BCKTKT IDP trang 35 (góp ý trên Android): bảng có ô gộp dọc phủ hơn chục hàng, hàng mở đầu ô gộp rơi vào cuối trang thì các
   hàng sau bị tính thấp hơn nửa trang → một hàng ở giữa trang bị xẻ, nửa trang dưới bỏ trống. Kèm hai luật của Word đo trên cùng tệp:
   lề trên/dưới của hàng = lề lớn nhất của mọi ô, kể cả ô tiếp nối của ô gộp dọc; hàng mở đầu ô gộp dọc cũng ngắt theo dòng. */
const { execFileSync } = require('node:child_process'); const { join } = require('node:path'); const { tmpdir } = require('node:os');
const PY = `
import sys, docx
from docx.shared import Pt, Mm
from docx.oxml import OxmlElement as E
from docx.oxml.ns import qn
d = docx.Document(); s = d.sections[0]; s.page_width, s.page_height = Mm(210), Mm(297)
n = d.styles['Normal']; n.font.name = 'Times New Roman'; n.font.size = Pt(13); n.paragraph_format.space_after = Pt(0)
def mar(name, v):
    m = E(name)
    for k in ('top', 'left', 'bottom', 'right'):
        e = E('w:' + k); e.set(qn('w:w'), str(v)); e.set(qn('w:type'), 'dxa'); m.append(e)
    return m
def merge(c, start):
    p = c._tc.get_or_add_tcPr(); v = E('w:vMerge')
    if start: v.set(qn('w:val'), 'restart')
    p.append(v)
for k in range(int(sys.argv[2])):
    p = d.add_paragraph('Mốc %d' % k); p.paragraph_format.page_break_before = k > 0
    p.paragraph_format.space_after = Pt(int(sys.argv[3]) + 14 * k)
    t = d.add_table(rows=15, cols=4); t.style = 'Table Grid'; t._tbl.tblPr.append(mar('w:tblCellMar', 113))
    h = E('w:tblHeader'); t.rows[0]._tr.get_or_add_trPr().append(h)
    for i, r in enumerate(t.rows):
        for j, c in enumerate(r.cells):
            cont = (j == 0 and i > 1) or (j == 3 and i > 2)
            if not cont: c._tc.get_or_add_tcPr().append(mar('w:tcMar', 0))
            if j == 0 and i > 0: merge(c, i == 1)
            if j == 3 and i > 1: merge(c, i == 2)
            va = E('w:vAlign'); va.set(qn('w:val'), 'center'); c._tc.get_or_add_tcPr().append(va)
            c.paragraphs[0].text = ('Cột %d' % j if i == 0 else '4.17' if (i, j) == (1, 0) else 'Áp dụng' if (i, j) == (1, 3) else 'K%dH%d cú pháp thông tin thẻ mật mã cá nhân dùng chung' % (k, i) if j == 1 else 'PKCS#%d' % i if j == 2 else '')
d.save(sys.argv[1])
`;
module.exports = async ({ page, baseURL, expect, step }) => {
  const f = join(tmpdir(), 'po-span-pages.docx'); execFileSync('python3', ['-c', PY, f, '9', '520']);
  await page.goto(baseURL + '?compatFonts=1'); await page.waitForSelector('button.launch.open');
  const [fc] = await Promise.all([page.waitForEvent('filechooser'), page.locator('button.launch.open:visible').click()]); await fc.setFiles(f);
  await page.waitForFunction(() => document.querySelectorAll('.body-sec > .sheet').length >= 18, null, { timeout: 30000 }); await page.waitForTimeout(1500);
  const r = await page.evaluate(() => {
    const sh = [...document.querySelectorAll('.body-sec > .sheet')].map((x) => x.getBoundingClientRect()), tb = [...document.querySelectorAll('.body-ed table')];
    const rows = tb.map((t) => [...t.rows].filter((x) => !x.classList.contains('pg-gap') && /^K\d+H/.test(x.cells[x.cells.length > 2 ? (x.cells[0].rowSpan > 1 ? 1 : 0) : 0]?.textContent ?? '')));
    const blank = [], lost = [];
    tb.forEach((t, k) => {
      // đáy chữ thấp nhất của bảng trên từng trang; trang nào còn hàng sang trang sau thì phải đầy tới gần lề dưới
      const by = new Map();
      const w = document.createTreeWalker(t, NodeFilter.SHOW_TEXT);
      for (let n; (n = w.nextNode());) {
        if (!n.data.trim()) continue; const g = document.createRange(); g.selectNodeContents(n);
        for (const c of g.getClientRects()) { const p = sh.findIndex((s) => c.top >= s.top - 1 && c.bottom <= s.bottom + 1); if (p < 0) { lost.push(k + ':' + n.data.slice(0, 12)); continue; } by.set(p, Math.max(by.get(p) ?? 0, c.bottom - sh[p].top)); }
      }
      const ps = [...by.keys()].sort((a, b) => a - b); ps.slice(0, -1).forEach((p) => blank.push(Math.round(sh[p].height - by.get(p))));
    });
    // hàng nằm trọn trên một trang: hai dòng chữ + 11,3 pt lề
    const one = rows.flat().map((x) => x.getBoundingClientRect().height).filter((h) => h < 120);
    return { blank, lost, min: Math.min(...one), max: Math.max(...one), n: tb.length, split: rows.map((l) => l.findIndex((x) => x.getBoundingClientRect().height > 150)) };
  });
  step('không trang nào bỏ trống quá một hàng; không chữ nào rơi vào khe trang'); expect.equal(r.n, 9); expect.deepEqual(r.lost, []);
  expect.ok(Math.max(...r.blank) < 96 + 110, 'phần trống cuối trang: ' + r.blank.join());
  step('hàng có ô tiếp nối cao thêm lề trên, dưới của ô tiếp nối (113 + 113 twip)'); expect.ok(Math.abs(r.max - r.min - 15.07) < 0.6, `cao thêm ${r.max - r.min}`);
  step('hàng mở đầu ô gộp dọc ngắt theo dòng khi rơi vào cuối trang'); expect.ok(r.split.some((i) => i === 0 || i === 1), r.split.join());
};
