/* Góp ý 10:16 18/12/2026: Chèn › Bảng phải ra bảng như Word (Table Grid): viền đen nét liền, ô trống – không hàng tiêu đề
   "Cột 1, Cột 2…" tô màu. Kiểm ở tệp Word đang mở (tệp có lưới bảng không viền theo tệp gốc) qua menu nhanh và hộp Chèn bảng;
   lưu DOCX → python-docx thấy viền single 0,5 pt (sz=4) màu đen ở mọi ô (tblBorders hoặc tcBorders), không chữ nào trong ô. */
const { execFileSync } = require('node:child_process');
const { join } = require('node:path');
const W = require('./lib/wedit.cjs');

module.exports = async ({ page, baseURL, expect, step, out }) => {
  const f = W.makeAdminDoc(out, 'ins-table.docx', 6);
  await W.openDocx(page, baseURL, f);
  const H = '.doc-host:not([hidden])';
  const cells = () => page.evaluate(() => {
    const t = [...document.querySelectorAll('.doc-host:not([hidden]) .body-ed table')].filter((x) => !x.textContent.trim()).pop();
    return { th: t.querySelectorAll('th').length, rows: t.rows.length, cols: t.rows[0].cells.length,
      text: t.textContent.trim(), borders: [...t.querySelectorAll('td')].map((c) => { const s = getComputedStyle(c); return [s.borderTopStyle, s.borderTopColor, s.borderLeftStyle, s.borderRightStyle, s.borderBottomStyle].join(' '); }) };
  });
  const ok = (r) => r.borders.every((b) => b === 'solid rgb(0, 0, 0) solid solid solid');

  step('Chèn › Bảng ▾ › Bảng 3 cột × 3 hàng: 3 hàng × 3 cột ô trống, viền đen nét liền, không hàng "Cột 1…"');
  await W.caretAt(page, /^Nhiệm vụ 2:/, 'end');
  await page.keyboard.press('Enter');
  await page.click(`${H} nav.tabs button.tab:text-is("Chèn")`);
  await page.click(`${H} .ribbon .rb-split:has(.rb-label:text-is("Bảng")) .rb-caret`);
  await page.click('.pop-menu button:has-text("Bảng 3 cột × 3 hàng")');
  await W.settle(page);
  let r = await cells();
  expect.deepEqual([r.th, r.rows, r.cols, r.text], [0, 3, 3, ''], 'bảng trống đúng số hàng/cột');
  expect.ok(ok(r), 'viền đen nét liền: ' + r.borders.slice(0, 2).join(' | '));

  step('Hộp Chèn bảng (lưới chọn 5 × 2) → cũng là bảng viền đen nét liền, ô trống');
  await W.caretAt(page, /^Nhiệm vụ 4:/, 'end');
  await page.keyboard.press('Enter');
  await page.click(`${H} .ribbon .rb-split:has(.rb-label:text-is("Bảng")) .rb-caret`);
  await page.click('.pop-menu button:has-text("Chèn bảng…")');
  await page.locator('.dlg .tgrid i').nth(1 * 10 + 4).click();
  await W.settle(page);
  r = await cells();
  expect.deepEqual([r.th, r.rows, r.cols, r.text], [0, 2, 5, '']);
  expect.ok(ok(r), 'viền đen nét liền: ' + r.borders.slice(0, 2).join(' | '));

  step('Lưu DOCX → mọi ô của hai bảng mới có viền single 0,5 pt màu đen (như Table Grid của Word)');
  const saved = await W.saveDocx(page, join(out, 'ins-table-saved.docx'));
  const py = `
import sys, docx
from docx.oxml.ns import qn
d = docx.Document(sys.argv[1]); res = []
for t in d.tables:
  if any(c.text.strip() for r in t.rows for c in r.cells): continue
  bad = 0
  tb = t._tbl.tblPr.find(qn('w:tblBorders'))
  rows = t._tbl.findall(qn('w:tr'))
  for ri, tr in enumerate(rows):
    tcs = tr.findall(qn('w:tc'))
    for ci, tc in enumerate(tcs):
      b = tc.find(qn('w:tcPr')); b = b.find(qn('w:tcBorders')) if b is not None else None
      for side in ('top','left','bottom','right'):
        e = b.find(qn('w:' + side)) if b is not None else None
        if e is None and tb is not None:
          inner = {'top': ri > 0, 'bottom': ri < len(rows) - 1, 'left': ci > 0, 'right': ci < len(tcs) - 1}[side]
          e = tb.find(qn('w:' + (('insideH' if side in ('top','bottom') else 'insideV') if inner else side)))
        if e is None or e.get(qn('w:val')) != 'single' or e.get(qn('w:sz')) != '4' or (e.get(qn('w:color')) or '000000').upper() not in ('000000','AUTO'): bad += 1
  res.append([len(t.rows), len(t.columns), bad])
print(res)`;
  const res = execFileSync('python3', ['-I', '-c', py, saved]).toString().trim();
  expect.equal(res, '[[3, 3, 0], [2, 5, 0]]', 'DOCX: ' + res);
};
