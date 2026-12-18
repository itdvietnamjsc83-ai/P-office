/* Trình chiếu hai màn hình (góp ý P7): có màn hình thứ hai → cửa sổ khán giả chiếu toàn màn hình,
   cửa sổ này thành chế độ người thuyết trình (trang hiện tại, trang tiếp theo, ghi chú, đồng hồ).
   Bản web thử bằng cửa sổ bật lên (poffice.showDual=1). */
module.exports = async ({ page, baseURL, expect, step }) => {
  await page.setViewportSize({ width: 1400, height: 800 });
  await page.goto(baseURL + '#slide');
  await page.waitForSelector('.slide-stage .slide');
  await page.evaluate(() => localStorage.setItem('poffice.showDual', '1'));
  await page.fill('.notes-pane .notes', 'Ghi chú trang một để đọc');
  step('nút Trình chiếu nổi bật cạnh Nhận xét → mở cửa sổ khán giả, cửa sổ này thành người thuyết trình');
  await page.click('.thumbs .thumb >> nth=0');
  const [aud] = await Promise.all([page.context().waitForEvent('page'), page.click('.pill-show')]);
  await aud.waitForSelector('.show .show-slide .slide', { timeout: 10000 });
  await page.waitForSelector('.show.presenter .pv-notes');
  expect.match(await page.$eval('.pv-notes', (e) => e.textContent), /Ghi chú trang một/);
  expect.equal(await page.locator('.pv-dual').count(), 1);
  expect.equal(await aud.locator('.show-tools').count(), 0);
  step('phím → ở cửa sổ người thuyết trình: khán giả sang trang theo');
  const h0 = await aud.$eval('.show .show-slide', (e) => e.innerHTML);
  for (let i = 0; i < 4; i++) { await page.keyboard.press('ArrowRight'); await page.waitForTimeout(120); }
  await aud.waitForFunction((h) => document.querySelector('.show .show-slide').innerHTML !== h, h0, { timeout: 5000 });
  const top = await page.$eval('.pv-top', (e) => e.textContent);
  expect.match(top, /Trang [2-9]\//);
  step('phím ở cửa sổ khán giả cũng điều khiển trình chiếu');
  const t1 = await page.$eval('.pv-top', (e) => e.textContent);
  await aud.keyboard.press('PageDown'); await page.waitForTimeout(300);
  for (let i = 0; i < 4 && (await page.$eval('.pv-top', (e) => e.textContent)) === t1; i++) { await aud.keyboard.press('PageDown'); await page.waitForTimeout(200); }
  expect.notEqual(await page.$eval('.pv-top', (e) => e.textContent), t1);
  step('màn hình đen (B) hiện ở khán giả');
  await page.keyboard.press('b'); await aud.waitForSelector('.show-screen.black', { timeout: 3000 });
  await page.keyboard.press('b'); await aud.waitForSelector('.show-screen.black', { state: 'detached', timeout: 3000 });
  step('Esc kết thúc: cửa sổ khán giả tự đóng');
  await page.keyboard.press('Escape');
  await page.waitForSelector('.show', { state: 'detached' });
  await page.waitForTimeout(500);
  if (!aud.isClosed()) await aud.waitForEvent('close', { timeout: 5000 });
  step('một màn hình (không bật thử hai màn hình): trình chiếu như cũ trong cửa sổ');
  await page.evaluate(() => localStorage.removeItem('poffice.showDual'));
  await page.click('.pill-show');
  await page.waitForSelector('.show .show-slide');
  await page.waitForTimeout(300);
  expect.equal(await page.locator('.show.presenter').count(), 0);
  await page.keyboard.press('Escape');
  await page.waitForSelector('.show', { state: 'detached' });
};
