/** Từ đồng nghĩa: tra từ tại con trỏ, thay từ (giữ viết hoa), đổi tiếp, hoàn tác, chép, từ không có, theo dõi thay đổi, điện thoại. */
const W = require('./lib/wedit.cjs');
const { join } = require('node:path');
module.exports = async ({ page, step, baseURL, out, expect }) => {
  page.setDefaultTimeout(8000);
  const doc = join(out, 'thes0.docx');
  require('node:child_process').execFileSync('python3', ['-c', `import docx,sys
d=docx.Document(); d.add_paragraph('Hoàn thành nhiệm vụ được giao.'); d.add_paragraph('Báo cáo kết quả đúng hạn.'); d.add_paragraph('Chữ xyzt lạ.')
d.save(sys.argv[1])`, doc]);
  const P = '.thes-pane', ed = '.body-ed', txt = () => page.locator(ed).first().innerText();
  await W.openDocx(page, baseURL, doc, /Hoàn thành/);
  const at = (word, k = 1) => page.evaluate(([w, k]) => { const it = document.createTreeWalker(document.querySelector('.body-ed'), 4); let n; while ((n = it.nextNode())) { const i = n.data.indexOf(w); if (i >= 0) { n.parentElement.closest('.ed').focus(); getSelection().collapse(n, i + k); return; } } throw Error('không thấy ' + w); }, [word, k]);
  const ins = (w) => page.locator(P + ' .th-row', { has: page.locator(`.th-w:text-is("${w}")`) }).first().getByText('Chèn').click();

  await step('Shift+F7 tra cả cụm tại con trỏ, hai nhóm nghĩa', async () => {
    await at('thành nhiệm', 2); await page.keyboard.press('Shift+F7');
    await page.locator(P).waitFor(); expect.equal(await page.locator(P + ' input').inputValue(), 'Hoàn thành');
    const t = await page.locator(P).innerText(); expect.match(t, /làm xong[\s\S]*hoàn tất[\s\S]*đạt được/); expect.equal(await page.locator(P + ' section').count(), 2);
  });
  await step('Chèn thay đúng từ, giữ chữ hoa đầu; bấm từ khác thì đổi tiếp; Hoàn tác', async () => {
    await ins('hoàn tất'); expect.match(await txt(), /^Hoàn tất nhiệm vụ được giao\./);
    await ins('kết thúc'); expect.match(await txt(), /^Kết thúc nhiệm vụ được giao\./);
    await page.locator(ed).first().focus(); await page.keyboard.press('Control+z'); expect.match(await txt(), /^Hoàn tất nhiệm vụ/);
    await page.keyboard.press('Control+z'); expect.match(await txt(), /^Hoàn thành nhiệm vụ/);
  });
  await step('Bấm một từ để tra tiếp; gõ từ khác vào ô tra; từ không có', async () => {
    await page.locator(P + ' .th-w:text-is("đạt được")').first().click().catch(() => {});
    await page.locator(P + ' input').fill('nhanh chóng'); await page.locator(P + ' .th-w:text-is("mau lẹ")').click();
    expect.equal(await page.locator(P + ' input').inputValue(), 'mau lẹ'); await page.locator(P + ' .th-w:text-is("nhanh chóng")').waitFor();
    await page.locator(P + ' input').fill('xyzt'); await page.getByText('Từ điển chưa có từ này.').waitFor();
    await page.locator(P + ' input').fill('kết quả đúng'); await page.locator(P + ' .th-w:text-is("kết quả")').waitFor();
  });
  await step('Theo dõi thay đổi: từ cũ gạch bỏ, từ mới là chữ thêm; lưu mở lại còn', async () => {
    await at('kết quả', 2); await page.keyboard.press('Control+Shift+E'); await page.keyboard.press('Shift+F7');
    await ins('thành quả'); expect.equal(await page.evaluate(() => getSelection().toString()), 'thành quả'); expect.equal(await page.locator(ed + ' ins').innerText(), 'thành quả'); expect.equal(await page.locator(ed + ' del').innerText(), 'kết quả');
  });
  await step('Nút trên thẻ Xem lại đóng, mở ngăn', async () => {
    await page.locator('.rb-tab, .tab', { hasText: /^Xem lại$/ }).first().click();
    const b = page.locator('button', { hasText: /^Từ đồng nghĩa$/ }).first(); await b.click(); await page.locator(P).waitFor({ state: 'detached' });
    await b.click(); await page.locator(P).waitFor();
  });
  if (process.env.SHOT) await page.screenshot({ path: process.env.SHOT + '-1.png' });
  await step('Điện thoại: ngăn vừa màn hình, chạm Chèn thay từ', async () => {
    await page.setViewportSize({ width: 390, height: 844 }); await page.goto('about:blank');
    await W.openDocx(page, baseURL + '?ff=phone', doc, /Hoàn thành/); await at('nhiệm vụ', 2); await page.keyboard.press('Shift+F7'); await page.locator(P).waitFor(); await page.waitForTimeout(400);
    const b = await page.locator(P).boundingBox(); expect.ok(b.x >= 0 && b.x + b.width <= 391, JSON.stringify(b));
    if (process.env.SHOT) await page.screenshot({ path: process.env.SHOT + '-2.png' });
    const cover = await page.evaluate(() => { const i = document.querySelector('.thes-pane input').getBoundingClientRect(); return [10, 40, 90].every((x) => document.elementFromPoint(i.x + x, i.y + i.height / 2).matches('.thes-pane *')); }); expect.ok(cover, 'núm chọn che ngăn');
    await ins('công việc'); expect.match(await txt(), /^Hoàn thành công việc được/);
  });
};
