/* 27/12/2026 – Hiệu năng khi chọn tất cả ở tệp dài: gõ đè, xóa, căn lề. Trước đây tệp kết thúc bằng bảng thì trình duyệt tự xóa từng nút (176 trang: 69 giây),
   Căn giữa đọc/ghi xen kẽ từng đoạn (8 giây). Kiểm cả kết quả: còn một đoạn trống, hoàn tác đủ nội dung. */
const { join } = require('node:path'); const { execFileSync } = require('node:child_process'); const W = require('./lib/wedit.cjs');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  const f = join(out, 'all-wipe.docx');
  execFileSync('python3', ['-c', `import docx,sys
d=docx.Document()
for i in range(1500):
    d.add_paragraph('Đoạn số %d: '%i+'nội dung thử hiệu năng khi chọn tất cả tài liệu dài. '*4)
    if i%50==49:
        t=d.add_table(3,3)
        for c in t._cells: c.text='Ô bảng %d'%i
d.save(sys.argv[1])`, f]);
  await W.openDocx(page, baseURL, f, /Đoạn số 1499/); await W.settle(page, 1500);
  const ed = page.locator('.doc-host:not([hidden]) .body-ed'), text = () => ed.evaluate((e) => e.textContent.replace(/[\u200b\s]/g, '')), t0 = await text();
  const kids = () => ed.evaluate((e) => [...e.children].filter((x) => !x.matches('.pg-gap')).map((x) => x.tagName).join());
  const timed = async (fn, done) => { const t = Date.now(); await fn(); await page.waitForFunction(done); return Date.now() - t; };
  const all = async () => { await ed.evaluate((e) => e.focus({ preventScroll: true })); await page.keyboard.press('ControlOrMeta+a'); await page.waitForTimeout(300); };
  await all(); expect.ok(await page.evaluate(() => { const e = getSelection().getRangeAt(0).endContainer, p = e.nodeType === 1 ? e : e.parentElement; return !!p.closest('td') || p.previousElementSibling?.tagName === 'TABLE'; }), 'vùng chọn kết thúc trong bảng hoặc ở đoạn trống ngay sau bảng cuối tệp');
  step('Gõ đè lên cả tài liệu: còn đúng chữ vừa gõ, nhanh; Hoàn tác trả đủ nội dung');
  let ms = await timed(() => page.keyboard.type('x'), () => document.querySelector('.doc-host:not([hidden]) .body-ed').textContent.replace(/[\u200b\s]/g, '') === 'x');
  console.log('      gõ đè ' + ms + ' ms'); expect.ok(ms < 4000, 'gõ đè ' + ms); expect.equal(await kids(), 'P');
  await page.keyboard.type('yz'); expect.equal(await text(), 'xyz'); await W.settle(page, 500);
  for (let i = 0; i < 4 && (await text()) !== t0; i++) { await page.keyboard.press('ControlOrMeta+z'); await W.settle(page, 600); } expect.equal(await text(), t0);
  step('Xóa cả tài liệu: còn một đoạn trống, con trỏ ở đó, gõ tiếp được');
  await all(); ms = await timed(() => page.keyboard.press('Delete'), () => document.querySelector('.doc-host:not([hidden]) .body-ed').textContent.replace(/[\u200b\s]/g, '') === '');
  console.log('      xóa ' + ms + ' ms'); expect.ok(ms < 4000, 'xóa ' + ms); expect.equal(await kids(), 'P'); await page.keyboard.type('moi'); expect.equal(await text(), 'moi'); await W.settle(page, 500);
  for (let i = 0; i < 4 && (await text()) !== t0; i++) { await page.keyboard.press('ControlOrMeta+z'); await W.settle(page, 600); } expect.equal(await text(), t0);
  step('Chọn vài đoạn rồi gõ, chọn cả tài liệu rồi Enter: không mất chữ đầu, không thừa đoạn');
  await ed.evaluate((e) => { const p = [...e.children].filter((x) => x.tagName === 'P'), t = (k) => document.createTreeWalker(p[k], 4).nextNode(); e.focus({ preventScroll: true }); getSelection().setBaseAndExtent(t(3), 0, t(6), 5); }); await page.waitForTimeout(200);
  await page.keyboard.type('gõ'); expect.ok(/^gõsố6:/.test(await ed.evaluate((e) => [...e.children].filter((x) => x.tagName === 'P')[3].textContent.replace(/[\u200b\s]/g, ''))), 'gõ đè vài đoạn: ' + await ed.evaluate((e) => [...e.children].filter((x) => x.tagName === 'P')[3].textContent.slice(0, 30)));
  await W.settle(page, 500); for (let i = 0; i < 4 && (await text()) !== t0; i++) { await page.keyboard.press('ControlOrMeta+z'); await W.settle(page, 600); } expect.equal(await text(), t0);
  await all(); await page.keyboard.press('Enter'); await page.keyboard.type('sau'); expect.equal(await text(), 'sau'); expect.equal(await kids(), 'P,P'); await W.settle(page, 500);
  for (let i = 0; i < 4 && (await text()) !== t0; i++) { await page.keyboard.press('ControlOrMeta+z'); await W.settle(page, 600); } expect.equal(await text(), t0);
  step('Căn giữa rồi căn đều cả tài liệu: mọi đoạn đổi, đứng không quá lâu');
  await all(); for (const [k, v] of [['e', 'center'], ['j', 'justify']]) {
    const t = Date.now(); await page.keyboard.press('ControlOrMeta+' + k); await W.settle(page, 400); await page.waitForFunction(() => !document.querySelector('.work-busy')); ms = Date.now() - t; console.log(`      căn ${v} ${ms} ms`); expect.ok(ms < 12000, v + ' ' + ms);
    expect.deepEqual(await ed.evaluate((e) => [...new Set([...e.querySelectorAll(':scope > p')].filter((p) => p.textContent.trim()).map((p) => getComputedStyle(p).textAlign))]), [v]);
  }
};
