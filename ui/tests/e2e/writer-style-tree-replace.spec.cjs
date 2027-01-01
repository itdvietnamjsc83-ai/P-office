/* Sửa kiểu cha thì kiểu dựa trên nó đổi theo ngay (trừ thuộc tính nó tự đặt), Hoàn tác trả lại cả kiểu; Thay tất cả thay cả đầu trang,
   Hoàn tác một bước; chữ bỏ đậm trong kiểu đậm còn nguyên sau khi sửa, lưu, mở lại. */
const { execFileSync } = require('node:child_process');
const { join } = require('node:path');
const { tmpdir } = require('node:os');
const W = require('./lib/wedit.cjs');
const H = '.doc-host:not([hidden])';
module.exports = async ({ page, baseURL, expect, step }) => {
  const a = join(tmpdir(), 'po-kieu-cha.docx'), out = join(tmpdir(), 'po-kieu-cha-luu.docx');
  execFileSync('python3', [join(__dirname, '..', 'fixtures', 'make_style_tree.py'), a]);
  const look = () => page.evaluate((H) => {
    const ed = document.querySelector(H + ' .body-ed'), f = (e) => { const c = getComputedStyle(e); return `${Math.round(parseFloat(c.fontSize) * 7.5) / 10}${+c.fontWeight >= 600 ? 'đ' : ''}${c.fontStyle === 'italic' ? 'n' : ''}`; };
    const o = [];
    for (const p of ed.querySelectorAll('p')) { const w = document.createTreeWalker(p, NodeFilter.SHOW_TEXT); for (let n = w.nextNode(); n; n = w.nextNode()) if (n.data.replace(/\u200b/g, '').trim()) o.push(`${n.data.replace(/[\u200b\u00a0]/g, ' ').trim()}|${f(n.parentElement)}`); }
    const h = document.querySelector(H + ' .hf.hdr'); o.push('ĐT ' + h.textContent.replace(/[\u200b\u00a0]/g, ' ').trim());
    return o;
  }, H);
  const base = ['Mục A đậm|13đ', 'phần mềm thường|13', 'Mục B phần mềm|13đn', 'Mục C|11đn', 'Nội dung phần mềm.|13', 'Ô phần mềm|13', 'ĐT Đầu trang phần mềm'];
  step('Sửa cỡ chữ kiểu cha: kiểu con không tự đặt cỡ chữ đổi theo, kiểu có cỡ riêng giữ nguyên');
  await W.openDocx(page, baseURL, a, /Mục A/); await W.settle(page);
  expect.deepEqual(await look(), base, 'lúc mở');
  await page.locator(`${H} .body-ed p`).first().click(); await W.settle(page, 200);
  await page.locator(`${H} .ribbon button:has-text("Sửa kiểu")`).click();
  await page.locator('.sd-f:has-text("Cỡ chữ") input').first().fill('18');
  await page.locator('button.btn.primary:has-text("Đồng ý")').click(); await W.settle(page, 500);
  const big = base.map((x) => (/^Mục A|^phần mềm thường|^Mục B/.test(x) ? x.replace('|13', '|18') : x));
  expect.deepEqual(await look(), big, 'sau khi sửa kiểu cha');
  await page.keyboard.press('ControlOrMeta+z'); await W.settle(page, 500);
  expect.deepEqual(await look(), base, 'Hoàn tác trả lại kiểu');
  await page.keyboard.press('ControlOrMeta+y'); await W.settle(page, 500);
  expect.deepEqual(await look(), big, 'Làm lại');

  step('Thay tất cả: thân bài, bảng và đầu trang; Hoàn tác một bước');
  await page.keyboard.press('ControlOrMeta+h');
  await page.locator('.fr-body input').nth(0).fill('phần mềm'); await page.locator('.fr-body input').nth(1).fill('ứng dụng');
  await page.locator('button:has-text("Thay tất cả")').click();
  await page.waitForFunction(() => /Đã thay 5 chỗ, gồm 1 chỗ ở đầu trang/.test(document.querySelector('.fr-msg')?.textContent ?? ''));
  await page.keyboard.press('Escape'); await W.settle(page, 500);
  const rep = big.map((x) => x.replace('phần mềm', 'ứng dụng'));
  expect.deepEqual(await look(), rep, 'sau khi thay');
  await page.locator(`${H} .body-ed p`).nth(3).click();
  await page.keyboard.press('ControlOrMeta+z'); await W.settle(page, 500);
  expect.deepEqual(await look(), big, 'Hoàn tác một bước trả lại cả đầu trang');
  await page.keyboard.press('ControlOrMeta+y'); await W.settle(page, 500);

  step('Lưu, mở lại: kiểu, chữ bỏ đậm, đầu trang giữ nguyên');
  await W.saveDocx(page, out);
  await W.openDocx(page, baseURL, out, /Mục A/); await W.settle(page);
  expect.deepEqual(await look(), rep, 'sau khi mở lại');
};
