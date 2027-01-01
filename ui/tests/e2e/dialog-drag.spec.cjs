/* Hộp thoại kéo được bằng thanh tiêu đề như Word/Excel (góp ý 17/12/2026): mọi hộp thoại (có chặn và không chặn),
   kéo tới đâu nằm đó, không ra khỏi cửa sổ (luôn thấy thanh tiêu đề), mở lại trong phiên thì ở chỗ cũ,
   bấm nút Đóng trên thanh tiêu đề không bị coi là kéo, kéo không bôi đen chữ. */
module.exports = async ({ page, baseURL, expect, step }) => {
  const rect = () => page.$eval('.dlg', (d) => { const r = d.getBoundingClientRect(); return { x: Math.round(r.left), y: Math.round(r.top), w: Math.round(r.width) }; });
  const dragHead = async (dx, dy, from = 0.35) => {
    const h = await page.$eval('.dlg-head', (e) => { const r = e.getBoundingClientRect(); return { x: r.left, y: r.top + r.height / 2, w: r.width }; });
    const x = h.x + h.w * from;
    await page.mouse.move(x, h.y); await page.mouse.down();
    for (let i = 1; i <= 6; i++) await page.mouse.move(x + (dx * i) / 6, h.y + (dy * i) / 6);
    await page.mouse.up();
  };
  const launch = (g) => page.click(`.ribbon .rb-launch[title="Mở hộp thoại ${g}"]`);
  const tab = (t) => page.click(`nav.tabs button.tab:text-is("${t}")`);

  await page.goto(baseURL + '#writer');
  await page.waitForSelector('.body-ed');

  step('Writer › Bố cục › Thiết lập trang (hộp có chặn): kéo thanh tiêu đề sang phải 180, xuống 60 → hộp dời đúng chừng ấy');
  await tab('Bố cục'); await launch('Thiết lập trang');
  await page.waitForSelector('.dlg[aria-label="Thiết lập trang"]');
  const a = await rect();
  await dragHead(180, 60);
  let b = await rect();
  expect.ok(Math.abs(b.x - a.x - 180) <= 2 && Math.abs(b.y - a.y - 60) <= 2, `hộp dời (${a.x},${a.y}) → (${b.x},${b.y})`);
  expect.equal(await page.locator('.dlg').count(), 1, 'kéo xong hộp vẫn mở');
  expect.equal(await page.evaluate(() => String(getSelection())), '', 'kéo không bôi đen chữ');
  expect.equal(await page.$eval('.dlg-head', (e) => getComputedStyle(e).cursor), 'move', 'con trỏ bốn chiều trên thanh tiêu đề');

  step('Kéo quá mép cửa sổ → hộp dừng ở mép, vẫn thấy thanh tiêu đề');
  await dragHead(-3000, -3000);
  b = await rect();
  expect.ok(b.y === 0 && b.x + b.w >= 100, `kẹp trong cửa sổ: (${b.x},${b.y})`);
  const vp = page.viewportSize();
  await dragHead(5000, 5000);
  b = await rect();
  expect.ok(b.x <= vp.width - 100 && b.y <= vp.height - 28, `kẹp mép phải/dưới: (${b.x},${b.y})`);

  step('Đặt về giữa-trái rồi đóng bằng Hủy; mở lại → hộp hiện đúng chỗ đã kéo (như Word nhớ vị trí trong phiên)');
  await dragHead(-(b.x - 40), -(b.y - 90));
  const kept = await rect();
  await page.click('.dlg .dlg-foot button:text-is("Hủy")');
  await page.waitForSelector('.dlg', { state: 'detached' });
  await launch('Thiết lập trang');
  await page.waitForSelector('.dlg');
  const re = await rect();
  expect.deepEqual([re.x, re.y], [kept.x, kept.y], 'mở lại ở chỗ cũ');

  step('Bấm nút Đóng (X) trên thanh tiêu đề → đóng, không kéo');
  await page.click('.dlg-head button[aria-label="Đóng"]');
  await page.waitForSelector('.dlg', { state: 'detached' });

  step('Hộp Phông chữ (hộp khác) vẫn mở ở giữa, kéo được độc lập');
  await tab('Trang đầu'); await launch('Phông chữ');
  await page.waitForSelector('.dlg');
  const f0 = await rect();
  expect.ok(Math.abs(f0.x + f0.w / 2 - vp.width / 2) <= 2, 'hộp Phông chữ ở giữa cửa sổ');
  await dragHead(-120, 40);
  const f1 = await rect();
  expect.ok(Math.abs(f1.x - f0.x + 120) <= 2 && Math.abs(f1.y - f0.y - 40) <= 2, 'hộp Phông chữ dời theo chuột');
  await page.keyboard.press('Escape');
  await page.waitForSelector('.dlg', { state: 'detached' });

  step('Tìm và Thay thế (không chặn) vẫn kéo được');
  await page.keyboard.press('ControlOrMeta+h');
  await page.waitForSelector('.dlg[aria-label="Tìm và Thay thế"]');
  const g0 = await rect();
  await dragHead(-200, 120);
  const g1 = await rect();
  expect.ok(Math.abs(g1.x - g0.x + 200) <= 2 && Math.abs(g1.y - g0.y - 120) <= 2, 'Tìm và Thay thế dời theo chuột');
  await page.click('.dlg-head button[aria-label="Đóng"]');

  step('Sheet › Định dạng ô (Ctrl+1) kéo được như Excel');
  await page.goto(baseURL + '#sheet');
  await page.reload();
  await page.waitForSelector('.cells td');
  await page.click('td[data-a="B2"]');
  await page.keyboard.press('ControlOrMeta+1');
  await page.waitForSelector('.dlg');
  const s0 = await rect();
  await dragHead(150, -40);
  const s1 = await rect();
  expect.ok(Math.abs(s1.x - s0.x - 150) <= 2 && Math.abs(s1.y - s0.y + 40) <= 2, `Định dạng ô dời (${s0.x},${s0.y}) → (${s1.x},${s1.y})`);
  await page.keyboard.press('Escape');
};
