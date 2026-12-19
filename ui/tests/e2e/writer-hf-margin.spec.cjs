/* Đầu/chân trang vượt lề như Word (góp ý 17/12/2026): khoảng cách đầu trang + chiều cao đầu trang lớn hơn lề trên
   → chữ trong trang tự đẩy xuống dưới đầu trang (chân trang: chữ cuối trang dừng trên chân trang), không đè lên số trang;
   hộp Thiết lập trang cảnh báo khi vượt lề, không cho OK khi vượt khoảng cách tối đa; đơn vị mm/cm chọn một lần
   áp cho cả ba thẻ Lề, Giấy, Bố cục (nhớ cho lần mở sau). */
module.exports = async ({ page, baseURL, expect, step }) => {
  await page.goto(baseURL + '#writer');
  await page.waitForSelector('.body-ed');
  await page.evaluate(() => {
    localStorage.removeItem('poffice.writer.unit');
    const ed = document.querySelector('.body-ed');
    ed.innerHTML = Array.from({ length: 90 }, (_, i) => `<p>Đoạn ${i + 1}: nội dung một dòng của văn bản.</p>`).join('');
    ed.dispatchEvent(new Event('input', { bubbles: true }));
  });
  await page.waitForFunction(() => document.querySelectorAll('.sheet-ov').length >= 2);
  const tab = (t) => page.click(`nav.tabs button.tab:text-is("${t}")`);
  const dtab = (t) => page.click(`.dlg .seg button:text-is("${t}")`);
  const field = (l) => page.locator(`.dlg label.field:has-text("${l}") input`);
  const openSetup = async () => { await tab('Bố cục'); await page.click('.ribbon .rb-launch[title="Mở hộp thoại Thiết lập trang"]'); await page.waitForSelector('.dlg[aria-label="Thiết lập trang"]'); };
  /** đoạn chữ nằm lấn vào vùng đầu/chân trang của trang mình (px màn hình) */
  const overlaps = () => page.evaluate(() => {
    const ovs = [...document.querySelectorAll('.sheet-ov')].map((o) => ({ r: o.getBoundingClientRect(), h: o.querySelector('.hf.hdr').getBoundingClientRect(), f: o.querySelector('.hf.ftr').getBoundingClientRect() }));
    const bad = [];
    let perPage = ovs.map(() => 0);
    const rg = document.createRange();
    document.querySelectorAll('.body-ed > p').forEach((p, i) => {
      rg.selectNodeContents(p); const r = rg.getBoundingClientRect(); // hình chữ thật (không tính khoảng đệm dòng)
      const k = ovs.findIndex((o) => r.top >= o.r.top - 1 && r.top < o.r.bottom);
      if (k < 0) return;
      perPage[k]++;
      if (r.top < ovs[k].h.bottom - 0.5) bad.push(`đoạn ${i + 1} đè đầu trang ${k + 1} (${(ovs[k].h.bottom - r.top).toFixed(1)}px)`);
      if (r.bottom > ovs[k].f.top + 0.5) bad.push(`đoạn ${i + 1} đè chân trang ${k + 1} (${(r.bottom - ovs[k].f.top).toFixed(1)}px)`);
    });
    return { bad, perPage, firstTop: (() => { const r = document.querySelector('.body-ed > p').getBoundingClientRect(); return (r.top - ovs[0].r.top) / (ovs[0].r.height / ovs[0].r.height); })() };
  });

  step('Thiết lập trang › Lề: chọn đơn vị xentimét → thẻ Giấy và Bố cục cũng hiện cm');
  await openSetup();
  await page.selectOption('.dlg label.field:has-text("Đơn vị") select', 'cm');
  expect.equal(await field('Trên (cm)').count(), 1, 'thẻ Lề theo cm');
  await dtab('Giấy');
  expect.equal(await field('Rộng (cm)').inputValue(), '21', 'thẻ Giấy: A4 rộng 21 cm');
  expect.equal(await page.$eval('.dlg label.field:has-text("Đơn vị") select', (s) => s.value), 'cm', 'thẻ Giấy có cùng ô Đơn vị, đang là cm');
  await dtab('Bố cục');
  const h0 = await field('Đầu trang cách mép (cm)').inputValue();
  expect.ok(/^\d+(\.\d+)?$/.test(h0) && +h0 < 3, `thẻ Bố cục: khoảng cách đầu trang theo cm (${h0})`);

  step('Lề trên 1,2 cm, lề dưới 1 cm; đầu trang cách mép 1,3 cm, chân trang 1,2 cm → cảnh báo vượt lề, OK được');
  await dtab('Lề');
  await field('Trên (cm)').fill('1.2');
  await field('Dưới (cm)').fill('1');
  await dtab('Bố cục');
  await field('Đầu trang cách mép (cm)').fill('1.3');
  await field('Chân trang cách mép (cm)').fill('1.2');
  const warn = await page.locator('.dlg .dlg-note.warn').innerText();
  expect.ok(/vượt lề trên/.test(warn) && /vượt lề dưới/.test(warn), 'cảnh báo cả đầu và chân trang: ' + warn.replace(/\n/g, ' | '));
  expect.ok(await page.locator('.dlg .dlg-foot button:text-is("OK")').isEnabled(), 'vẫn cho OK');
  await page.click('.dlg .dlg-foot button:text-is("OK")');
  await page.waitForSelector('.dlg', { state: 'detached' });
  await page.waitForTimeout(400);
  let o = await overlaps();
  expect.deepEqual(o.bad, [], 'không đoạn nào đè đầu/chân trang');
  const MM = 96 / 25.4;
  const ov0 = await page.$eval('.sheet-ov', (e) => { const r = e.getBoundingClientRect(); const h = e.querySelector('.hf.hdr').getBoundingClientRect(); return { z: r.height / parseFloat(e.style.height), hb: (h.bottom - r.top) / (r.height / parseFloat(e.style.height)) }; });
  expect.ok(o.firstTop / ov0.z >= ov0.hb - 0.5 && ov0.hb > 12 * MM + 1, `chữ trang 1 bắt đầu dưới đầu trang (${(o.firstTop / ov0.z).toFixed(1)} ≥ ${ov0.hb.toFixed(1)} px), không theo lề 1,2 cm`);
  const n1 = o.perPage[0];

  step('Gõ thêm 3 dòng vào đầu trang → chữ mọi trang đẩy xuống thêm, vẫn không đè; mỗi trang ít dòng hơn');
  await page.dblclick('.sheet-ov >> nth=0 >> .hf.hdr');
  await page.waitForSelector('.hf.hdr.hf-mode');
  await page.click('.sheet-ov >> nth=0 >> .hf.hdr .slot.s1');
  await page.keyboard.type('CÔNG TY ABC');
  for (const t of ['Dòng thứ hai', 'Dòng thứ ba']) { await page.keyboard.press('Enter'); await page.keyboard.type(t); }
  await page.waitForTimeout(500);
  o = await overlaps();
  expect.deepEqual(o.bad, [], 'đầu trang cao hơn vẫn không đè chữ');
  expect.ok(o.perPage[0] < n1, `trang 1 còn ${o.perPage[0]} đoạn (trước ${n1})`);
  await page.keyboard.press('Escape');
  const closeHf = page.locator('.ribbon button:has-text("Đóng đầu trang")');
  if (await closeHf.count()) await closeHf.first().click();
  await page.waitForTimeout(300);

  step('Mở lại Thiết lập trang: đơn vị vẫn cm; đầu trang cách mép 28 cm → báo vượt khoảng cách tối đa, nút OK mờ');
  await openSetup();
  expect.equal(await page.$eval('.dlg label.field:has-text("Đơn vị") select', (s) => s.value), 'cm', 'nhớ đơn vị cm');
  await dtab('Bố cục');
  await field('Đầu trang cách mép (cm)').fill('28');
  const err = await page.locator('.dlg .dlg-note.err').innerText();
  expect.ok(/vượt quá mức tối đa/.test(err), 'thông báo lỗi: ' + err);
  expect.ok(await page.locator('.dlg .dlg-foot button:text-is("OK")').isDisabled(), 'OK bị chặn');
  await page.click('.dlg .dlg-foot button:text-is("Hủy")');

  step('Tab Đầu trang & Chân trang: chọn "Đầu trang: 15 mm" (lớn hơn lề trên 12 mm) → thông báo chữ tự đẩy xuống');
  await page.dblclick('.sheet-ov >> nth=0 >> .hf.hdr');
  await page.waitForSelector('.hf.hdr.hf-mode');
  await page.locator('.ribbon select').filter({ has: page.locator('option:text-is("Đầu trang: 15 mm")') }).first().selectOption('Đầu trang: 15 mm');
  await page.waitForSelector('.toast:has-text("chữ trong trang tự đẩy xuống")');
  await page.waitForTimeout(400);
  o = await overlaps();
  expect.deepEqual(o.bad, [], 'vẫn không đè sau khi đổi ở tab ngữ cảnh');
};
