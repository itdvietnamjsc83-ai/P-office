// Chuyển thẻ: vùng chọn của tài liệu vừa ẩn được cất đi (để nguyên thì mỗi khung hình trình duyệt dò cả tài liệu, mở tệp sau chậm hàng chục giây),
// quay lại thì con trỏ, vùng bôi đen vẫn đúng chỗ, dù thẻ đứng trước hay sau
module.exports = async ({ page, baseURL, expect, step }) => {
  const H = '.doc-host:not([hidden])', E = H + ' .body-ed';
  const sel = () => page.evaluate(() => { const s = getSelection(); return [s.rangeCount, s.toString(), s.anchorOffset, s.focusOffset, !!s.anchorNode?.parentElement?.closest('.doc-host:not([hidden])')]; });
  const pick = (a, b) => page.evaluate(([E, a, b]) => { const t = document.createTreeWalker(document.querySelector(E), 4).nextNode(); getSelection().setBaseAndExtent(t, a, t, b); }, [E, a, b]);
  const tab = (i) => page.locator('.doc-tab').nth(i).click();
  await page.goto(baseURL);
  for (const x of ['Tài liệu thứ nhất', 'Tài liệu thứ hai']) { await page.click('.doc-tab.home'); await page.click('.launch-writer'); await page.waitForSelector(E); await page.click(E); await page.keyboard.type(x); await page.waitForTimeout(400); }
  await step('sang thẻ đứng trước rồi về: đúng vùng bôi đen, giữ cả chiều chọn', async () => {
    await pick(8, 4); await tab(1); await page.waitForTimeout(200);
    const a = await sel(); expect.ok(!a[0] || a[4], 'vùng chọn còn nằm trong tài liệu đã ẩn ' + JSON.stringify(a));
    await pick(2, 2); await tab(2); await page.waitForTimeout(200);
    expect.deepEqual((await sel()).slice(1), ['liệu', 8, 4, true]);
  });
  await step('thẻ kia giữ con trỏ riêng; về Trang chủ thì không còn vùng chọn trong phần ẩn', async () => {
    await tab(1); await page.waitForTimeout(200); expect.deepEqual((await sel()).slice(1), ['', 2, 2, true]);
    await tab(0); await page.waitForTimeout(200); expect.equal((await sel())[0], 0);
    await tab(1); await page.waitForTimeout(200); expect.deepEqual((await sel()).slice(1), ['', 2, 2, true]);
  });
  await step('đóng thẻ đang gõ: không để vùng chọn ở khung chung', async () => {
    await tab(2); await page.waitForTimeout(200); await page.locator('.doc-tab.on .dt-x').click(); await page.locator('.dlg button').filter({ hasText: /^Không lưu/ }).first().click(); await page.waitForTimeout(400);
    const a = await sel(); expect.ok(!a[0] || a[4], 'vùng chọn rơi ra ngoài tài liệu ' + JSON.stringify(a));
  });
};
