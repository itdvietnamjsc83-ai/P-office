/* 27/12/2026 – W125: bấm vào phần giấy trắng dưới đoạn cuối hoặc ngoài lề thì con trỏ vào dòng gần nhất, gõ ra chữ (trước đây mất con trỏ) */
module.exports = async ({ page, baseURL, expect, step }) => {
  await page.goto(baseURL); await page.locator('.launch-writer').click();
  const H = '.doc-host:not([hidden])', ed = page.locator(`${H} .body-ed`); await ed.waitFor(); await page.waitForTimeout(600);
  const texts = () => page.$$eval(`${H} .body-ed > *`, (a) => a.map((e) => e.textContent.replace(/[\u200b\n]/g, '')));
  const box = () => page.evaluate((H) => { const q = (s) => document.querySelector(H + s).getBoundingClientRect(), r = q(' .body-ed'), p = [...document.querySelectorAll(H + ' .body-ed > *')].map((e) => e.getBoundingClientRect()); return { left: r.left, right: r.right, bottom: p[p.length - 1].bottom, mid: p.map((x) => (x.top + x.bottom) / 2) }; }, H);
  const blur = () => page.evaluate(() => { document.activeElement.blur(); getSelection().removeAllRanges(); });
  step('Tài liệu trắng vừa mở: bấm giữa trang giấy rồi gõ');
  await page.mouse.click(683, 720); await page.keyboard.type('Dong mot'); expect.deepEqual(await texts(), ['Dong mot']);
  await page.keyboard.press('Enter'); await page.keyboard.type('Dong hai'); await page.keyboard.press('Enter'); await page.keyboard.type('Dong ba');
  step('Bấm xa bên dưới, lệch phải: con trỏ ở cuối đoạn cuối');
  await blur(); let b = await box(); await page.mouse.click(b.right - 5, b.bottom + 150); await page.keyboard.type('X'); expect.deepEqual(await texts(), ['Dong mot', 'Dong hai', 'Dong baX']);
  step('Bấm ở lề phải ngang dòng hai: con trỏ cuối dòng hai; lề trái ngang dòng một: đầu dòng một');
  await blur(); await page.mouse.click(b.right + 30, b.mid[1]); await page.keyboard.type('Y'); expect.deepEqual(await texts(), ['Dong mot', 'Dong haiY', 'Dong baX']);
  await blur(); await page.mouse.click(b.left - 30, b.mid[0]); await page.keyboard.type('Z'); expect.deepEqual(await texts(), ['ZDong mot', 'Dong haiY', 'Dong baX']);
  step('Kéo chuột từ chữ xuống chỗ trống: vẫn giữ vùng chọn');
  await page.mouse.move(b.left + 3, b.mid[1]); await page.mouse.down(); await page.mouse.move(b.left + 120, b.bottom + 60, { steps: 6 }); await page.mouse.up();
  expect.ok((await page.evaluate(() => getSelection().toString())).includes('Dong hai'), 'còn vùng chọn');
  step('Bỏ vùng chọn bằng cách bấm chỗ trống rồi gõ tiếp: không xóa chữ đã chọn');
  await page.mouse.click(b.left + 40, b.bottom + 100); await page.keyboard.type('W'); expect.ok((await texts())[2].includes('W'));
};
