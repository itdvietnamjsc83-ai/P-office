/* 31/12/2026 18:19 (W175): bôi đen đúng phần chữ tô vàng rồi Tô sáng › Không màu thì màu phải hết, dù Word ghi bằng w:highlight, w:shd, kiểu ký tự,
   kiểu đoạn, trong trường ngày, liên kết, khung nội dung, theo dõi thay đổi; lưu, mở lại vẫn hết; phần không chọn giữ màu. */
const { join } = require('node:path'); const { execFileSync } = require('node:child_process');
module.exports = async ({ page, baseURL, expect, step, out, fixtures }) => {
  const H = '.doc-host:not([hidden]) ', f = join(out, 'to-vang.docx'); execFileSync('python3', ['-I', join(fixtures, 'make_highlight_doc.py'), f]); await page.setViewportSize({ width: 1440, height: 900 });
  const open = async (x) => { await page.goto('about:blank'); await page.goto(baseURL); const [c] = await Promise.all([page.waitForEvent('filechooser'), page.click('button.launch.open')]); await c.setFiles(x); await page.waitForSelector(H + '.body-ed p'); await page.waitForTimeout(400); };
  const P = H + '.body-ed > p';
  const bg = () => page.$$eval(P, (l) => l.slice(0, 12).map((p) => { let y = 0; const w = document.createTreeWalker(p, 4); for (let n; (n = w.nextNode());) { if (!n.data.trim()) continue; for (let e = n.parentElement; e && e.closest('.body-ed') !== e; e = e.parentElement) { const c = getComputedStyle(e).backgroundColor; if (c === 'rgb(255, 255, 0)') { y++; break; } } } return y; }));
  const pick = async (i, how) => { const p = page.locator(P).nth(i); if (how === 'all' || i === 10) { await (i === 6 ? p.locator('.fld') : p).click({ clickCount: 3 }); return; } if (i === 6) { await p.locator('.fld').dblclick(); expect.equal(await page.evaluate(() => String(getSelection())), 'năm 2027', 'bấm đúp chọn cả trường'); return; } await p.evaluate((p) => { const w = document.createTreeWalker(p, 4), l = []; for (let n; (n = w.nextNode());) l.push(n); let k = p.textContent.indexOf('năm'), a, b; for (const n of l) { if (!a && k < n.length) a = [n, k]; k -= n.length; } b = l[l.length - 1]; const r = document.createRange(); r.setStart(...a); r.setEnd(b, b.length); const s = getSelection(); s.removeAllRanges(); s.addRange(r); }); await page.waitForTimeout(60); };
  const off = async () => { await page.locator(H + '.ribbon .rb-split:has([aria-label="Tô sáng"]) .rb-caret, ' + H + '.ribbon [aria-label="Tô sáng"] ~ button').first().click(); await page.locator('.pop-menu').getByText('Không màu').click(); await page.waitForTimeout(150); };
  const zero = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0];
  for (const how of ['part', 'all']) {
    step(how === 'part' ? 'bôi đen đúng chữ tô vàng' : 'bấm ba chọn cả đoạn'); await open(f); expect.ok((await bg()).slice(0, 11).every((n) => n > 0), 'mở ra đều có màu ' + await bg());
    for (let i = 0; i < 11; i++) { await pick(i, how); await off(); } expect.deepEqual((await bg()).slice(0, 11), zero);
  }
  step('lưu, mở lại vẫn hết màu'); await page.evaluate(() => { delete window.showSaveFilePicker; }); const g = join(out, 'to-vang-luu.docx'), dl = page.waitForEvent('download'); await page.keyboard.press('ControlOrMeta+s'); await (await dl).saveAs(g); await open(g); expect.deepEqual((await bg()).slice(0, 11), zero);
  step('chọn một phần: phần còn lại giữ màu; tô lại, Hoàn tác được'); await open(f);
  await page.locator(P).nth(0).evaluate((p) => { const w = document.createTreeWalker(p, 4); let n; while ((n = w.nextNode()) && !n.data.includes('2027')); const r = document.createRange(), k = n.data.indexOf('2027'); r.setStart(n, k); r.setEnd(n, k + 2); const s = getSelection(); s.removeAllRanges(); s.addRange(r); }); await page.waitForTimeout(60); await off();
  const col = () => page.locator(P).nth(0).evaluate((p) => { const w = document.createTreeWalker(p, 4); let o = ''; for (let n; (n = w.nextNode());) { let y = false; for (let e = n.parentElement; e !== p; e = e.parentElement) if (getComputedStyle(e).backgroundColor === 'rgb(255, 255, 0)') y = true; if (y) o += '[' + n.data + ']'; } return o.replace(/\]\[/g, '|'); });
  expect.equal(await col(), '[năm |27]'); await page.keyboard.press('ControlOrMeta+z'); await page.waitForTimeout(200); expect.equal(await col(), '[năm 2027]');
};
