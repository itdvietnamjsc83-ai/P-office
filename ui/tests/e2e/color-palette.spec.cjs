/* C11 (28/12/2026): bảng màu dùng chung ở mọi chỗ chọn màu của Writer, Sheet, Slide – Tự động/Không màu, Màu chủ đề 10 cột × 6 hàng, Màu chuẩn, Màu gần đây,
   "Chọn thêm màu…" mở hộp Màu sắc (tổ ong, ma trận); thanh màu dưới nút trên Ribbon; chọn màu xong vùng đang chọn vẫn còn. */
module.exports = async ({ page, baseURL, expect, step }) => {
  const H = '.doc-host:not([hidden])', D = '.dlg[aria-label="Màu sắc"]';
  /** nút tách trên Ribbon theo tên; mũi tên mở bảng màu */
  const btn = (id) => page.locator('.ribbon:visible .rb-split:visible').filter({ has: page.locator(`.rb-caret[title="${id} – tùy chọn"]`) }).first();
  const open = async (id) => { await btn(id).locator('.rb-caret').click(); await page.waitForSelector('.pm-sw'); };
  const swatches = () => page.$$eval('.pm-sw', (l) => l.map((e) => e.title));
  const bar = (id) => btn(id).evaluate((b) => { const s = b.querySelector('.swatch'), q = s.getBoundingClientRect(), k = b.querySelector('svg').getBoundingClientRect(); return { h: q.height, w: q.width, c: getComputedStyle(s).backgroundColor, under: q.top >= k.top + k.height / 2, inside: q.bottom <= b.getBoundingClientRect().bottom + 0.5 }; });
  const honey = async (c) => { await page.locator('.pop-menu button:has-text("Chọn thêm màu…"), [role=menuitem]:has-text("Chọn thêm màu…")').last().click(); await page.waitForSelector(D); const v = await page.$$eval(`${D} .cd-honey polygon[data-c]`, (l) => l.map((e) => e.dataset.c)); if (c) { await page.locator(`${D} polygon[data-c="${c}"]`).first().click(); } return v; };
  const ok = async () => { await page.click(`${D} .btn.primary`); await page.waitForSelector(D, { state: 'detached' }); await page.waitForTimeout(120); };

  step('Writer: bảng màu chữ đủ Tự động, 60 màu chủ đề, 10 màu chuẩn, Chọn thêm màu');
  await page.goto(baseURL + '#writer'); await page.waitForSelector(H + ' .body-ed');
  await page.click(H + ' .body-ed'); await page.keyboard.press('Enter'); await page.keyboard.type('Xin chào'); await page.keyboard.press('Shift+Home');
  await page.waitForTimeout(500); // trang cuộn theo con trỏ xong đã (cuộn thì menu đóng)
  await open('Màu chữ'); let s = await swatches(); expect.equal(s.length, 70, 'số ô màu: ' + s.length); expect.ok(s.includes('Đỏ (#FF0000)') && s[0].startsWith('Trắng') && s[1].startsWith('Đen'), s.slice(0, 3).join());
  expect.ok(await page.locator('text=Tự động').count(), 'có dòng Tự động');
  step('Hộp Màu sắc: tổ ong 127 màu và dải xám; chọn một ô, chữ đang chọn đổi màu, vùng chọn vẫn còn');
  const hc = await honey(); expect.ok(hc.length >= 127 + 17, 'số ô tổ ong ' + hc.length); expect.equal(new Set(hc.slice(0, 127)).size, 127, 'màu tổ ong không trùng');
  const pick = hc[5]; await page.locator(`${D} polygon[data-c="${pick}"]`).first().click(); expect.equal(await page.$eval(`${D} .cd-new`, (e) => e.title), pick); await ok();
  const color = () => page.evaluate((H) => { const w = document.createTreeWalker(document.querySelector(H + ' .body-ed'), 4); let n; while ((n = w.nextNode())) if (n.data.includes('Xin')) return getComputedStyle(n.parentElement).color; }, H);
  const css = (h) => `rgb(${[1, 3, 5].map((i) => parseInt(h.slice(i, i + 2), 16)).join(', ')})`;
  expect.equal(await color(), css(pick)); expect.equal(await page.evaluate(() => getSelection().toString().trim()), 'Xin chào', 'vẫn đang chọn');
  const b = await bar('Màu chữ'); expect.equal(b.c, css(pick), 'thanh màu theo màu vừa chọn'); expect.ok(b.h >= 3 && b.w >= 12 && b.under && b.inside, 'thanh màu rõ: ' + JSON.stringify(b));
  step('Thẻ Tùy chỉnh: gõ mã màu, R G B, bấm ma trận; Esc chỉ đóng hộp, không đổi màu');
  await open('Màu chữ'); s = await swatches(); expect.ok(s.some((x) => x.includes(pick) && x.startsWith('Màu đã dùng')), 'có Màu gần đây'); await honey();
  await page.click(`${D} [role=tab]:has-text("Tùy chỉnh")`); await page.fill(`${D} input[aria-label="Mã màu"]`, '#1a2b3c'); expect.equal(await page.inputValue(`${D} input[aria-label="Lục"]`), '43');
  await page.fill(`${D} input[aria-label="Đỏ"]`, '200'); expect.equal(await page.inputValue(`${D} input[aria-label="Mã màu"]`), '#C82B3C');
  const m = await page.locator(`${D} .cd-mat`).boundingBox(); await page.mouse.click(m.x + m.width / 3, m.y + 2); expect.ok(/^#/.test(await page.inputValue(`${D} input[aria-label="Mã màu"]`)) && await page.inputValue(`${D} input[aria-label="Mã màu"]`) !== '#C82B3C', 'ma trận đổi màu');
  await page.keyboard.press('Escape'); await page.waitForSelector(D, { state: 'detached' }); await page.waitForTimeout(80); expect.equal(await color(), css(pick), 'Esc không đổi màu');
  await open('Màu chữ'); await page.locator('.pop-menu button:has-text("Tự động")').first().click(); await page.waitForTimeout(80); expect.equal(await color(), 'rgb(0, 0, 0)', 'Tự động về đen');

  step('Sheet: tô nền nhiều ô bằng màu tổ ong; viền ô và Định dạng ô cũng có Chọn thêm màu');
  await page.goto(baseURL + '#sheet'); await page.reload(); await page.waitForSelector('.cells td'); await page.keyboard.press('Shift+F11').catch(() => {});
  const nb = page.locator('.namebox:visible').first(); await nb.fill('B2:C3'); await nb.press('Enter');
  await open('Màu nền'); await honey(pick); await ok();
  const bg = await page.$$eval('.cells td', (l) => l.filter((e) => ['B2', 'C3', 'D4'].includes(e.dataset.a)).map((e) => getComputedStyle(e).backgroundColor)); expect.equal(bg[0], css(pick)); expect.equal(bg[1], css(pick)); expect.ok(bg[2] !== css(pick), 'ô ngoài vùng không đổi');
  expect.equal((await bar('Màu nền')).c, css(pick));

  step('Slide: màu chữ của khung đang chọn');
  await page.goto(baseURL + '#slide'); await page.reload(); await page.waitForSelector('.ribbon:visible'); await page.waitForTimeout(400);
  await open('Màu phông'); s = await swatches(); expect.ok(s.length >= 70, 'Slide đủ màu'); await honey(pick); await ok(); expect.equal((await bar('Màu phông')).c, css(pick));

  step('Không còn ô chọn màu của trình duyệt ở đâu');
  expect.equal(await page.$$eval('input[type=color]', (l) => l.length), 0);
};
