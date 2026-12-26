/* Thước Writer như Word (góp ý 17/12/2026): con trỏ Thụt dòng đầu / Thụt treo / Thụt lề trái / Thụt lề phải hiện theo đoạn
   đang đặt con trỏ (nhận biết từng đoạn, cả trong ô bảng), kéo để chỉnh nhanh (bước 0,25 cm), một bước Hoàn tác;
   nhấp đúp mở hộp Đoạn văn; số đo tính từ lề trái; kéo ranh giới lề để đổi lề trang. */
module.exports = async ({ page, baseURL, expect, step }) => {
  await page.goto(baseURL + '#writer');
  await page.waitForSelector('.body-ed');
  await page.evaluate(() => {
    const ed = document.querySelector('.body-ed');
    ed.innerHTML = '<p id="a" style="text-indent:1cm">Đoạn thứ nhất có thụt dòng đầu một xentimét, đủ dài để chạy qua nhiều dòng của trang văn bản mẫu khi chỉnh thụt lề bằng thước.</p>'
      + '<p id="b">Đoạn hai không thụt lề.</p><table style="width:100%;border-collapse:collapse"><tbody><tr><td style="width:50%;border:1px solid #000;padding:0 6px"><p id="c">Ô một</p></td><td style="border:1px solid #000;padding:0 6px"><p id="d">Ô hai</p></td></tr></tbody></table><p id="e">Cuối.</p>';
    ed.dispatchEvent(new Event('input', { bubbles: true }));
  });
  await page.waitForTimeout(300);
  const caret = async (id) => { await page.evaluate((id) => { const p = document.getElementById(id); const w = document.createTreeWalker(p, NodeFilter.SHOW_TEXT); let n = w.nextNode(); while (n && n.length < 2) n = w.nextNode(); /* dòng căn đều được bọc span: nút chữ đầu có thể rỗng */ const r = document.createRange(); r.setStart(n, 2); r.collapse(true); const s = getSelection(); s.removeAllRanges(); s.addRange(r); p.closest('[contenteditable="true"]').focus(); }, id); await page.waitForTimeout(80); };
  const zNow = () => page.$eval('.doc', (d) => d.getBoundingClientRect().width / d.offsetWidth);
  const z = await zNow();
  const CM = (96 / 2.54) * z; // 1 cm trên màn hình
  const mk = async (k) => { const b = await page.locator('.rm-' + k).boundingBox(); return { x: b.x + b.width / 2, y: b.y + b.height / 2 }; };
  const drag = async (k, dx) => { const p = await mk(k); await page.mouse.move(p.x, p.y); await page.mouse.down(); await page.mouse.move(p.x + dx / 2, p.y, { steps: 3 }); await page.mouse.move(p.x + dx, p.y, { steps: 3 }); await page.mouse.up(); await page.waitForTimeout(150); };
  const st = (id) => page.$eval('#' + id, (e) => ({ ml: e.style.marginLeft, ti: e.style.textIndent, mr: e.style.marginRight }));
  const near = (a, b, tol = 1.5) => Math.abs(a - b) <= tol;

  step('Con trỏ trong đoạn thụt dòng đầu 1 cm → tam giác Thụt dòng đầu lệch 1 cm so với Thụt treo/Thụt lề trái; tooltip như Word');
  await caret('a');
  let f = await mk('first'), h = await mk('hang'), l = await mk('left');
  expect.ok(near(f.x - h.x, CM) && near(h.x, l.x), `dòng đầu cách lề ${(f.x - h.x).toFixed(1)}px ≈ ${CM.toFixed(1)}px`);
  expect.deepEqual(await page.$$eval('.ruler .rm', (l) => l.map((x) => x.title)), ['Thụt dòng đầu', 'Thụt treo', 'Thụt lề trái', 'Thụt lề phải']);

  step('Đặt con trỏ sang đoạn không thụt → hai con trỏ trùng nhau (thước báo đúng từng đoạn)');
  await caret('b');
  f = await mk('first'); h = await mk('hang');
  expect.ok(near(f.x, h.x), 'đoạn 2 không thụt dòng đầu');

  step('Kéo Thụt dòng đầu của đoạn 1 sang phải 1 cm → text-indent 2 cm; Ctrl+Z trả về 1 cm (một bước)');
  await caret('a');
  await drag('first', CM);
  expect.equal((await st('a')).ti, '2cm');
  await page.keyboard.press('ControlOrMeta+z'); await page.waitForTimeout(200);
  expect.equal(await page.$eval('#a', (e) => e.style.textIndent), '1cm', 'hoàn tác về 1 cm');

  step('Kéo Thụt treo sang phải 1 cm → các dòng sau thụt 1 cm, dòng đầu giữ nguyên (lề trái 1 cm, dòng đầu +0)');
  await caret('a');
  await drag('hang', CM);
  let s = await st('a');
  expect.equal(s.ml, '1cm'); expect.ok(!s.ti || s.ti === '0cm' || s.ti === '', 'dòng đầu trùng lề (text-indent bỏ): ' + s.ti);

  step('Kéo Thụt lề trái (ô vuông) sang phải 0,5 cm → cả đoạn dời: lề trái 1,5 cm');
  await caret('a');
  await drag('left', CM / 2);
  expect.equal((await st('a')).ml, '1.5cm');

  step('Kéo Thụt lề phải sang trái 1 cm → lề phải đoạn 1 cm');
  await caret('a');
  await drag('right', -CM);
  expect.equal((await st('a')).mr, '1cm');

  step('Con trỏ trong ô bảng → thước theo mép ô: vùng ngoài ô tô xám, Thụt lề trái nằm ở mép trong ô');
  await caret('d');
  expect.ok(await page.locator('.ruler .ruler-cell').count() >= 1, 'có vùng xám ngoài ô');
  const tdL = await page.$eval('#d', (p) => { const td = p.closest('td'); const r = td.getBoundingClientRect(); return r.left + parseFloat(getComputedStyle(td).paddingLeft) + parseFloat(getComputedStyle(td).borderLeftWidth); });
  l = await mk('left');
  expect.ok(near(l.x, tdL, 2), `Thụt lề trái ${l.x.toFixed(1)} ≈ mép ô ${tdL.toFixed(1)}`);

  step('Nhấp đúp con trỏ thước → mở hộp Đoạn văn');
  await caret('b');
  await page.dblclick('.rm-first');
  await page.waitForSelector('.dlg[aria-label="Đoạn văn"]');
  await page.click('.dlg .dlg-foot button:text-is("Hủy")');

  step('Kéo ranh giới lề trái trên thước sang phải 1 cm → lề trái trang tăng 1 cm, chữ dời theo');
  const x0 = await page.$eval('#b', (e) => e.getBoundingClientRect().left);
  const edge = await page.locator('.ruler-margin:not(.r) .rm-edge').boundingBox();
  await page.mouse.move(edge.x + edge.width / 2, edge.y + 8); await page.mouse.down();
  await page.mouse.move(edge.x + edge.width / 2 + CM, edge.y + 8, { steps: 5 }); await page.mouse.up();
  await page.waitForTimeout(300);
  const x1 = await page.$eval('#b', (e) => e.getBoundingClientRect().left);
  expect.ok(near(x1 - x0, CM, 2), `chữ dời ${(x1 - x0).toFixed(1)}px`);
  step('Phóng to 200% → thước như Word: vạch giãn theo trang (1 cm = 2 lần), chiều cao và cỡ chữ số đo giữ nguyên, không bị cắt/đè');
  const h0 = await page.$eval('.ruler', (r) => [r.getBoundingClientRect().height, getComputedStyle(r.querySelector('.ruler-in span:not(.rz)')).fontSize]);
  await page.evaluate(() => window.dispatchEvent(new CustomEvent('po-zoom', { detail: 100 })));
  await page.waitForTimeout(500);
  const z2 = await zNow();
  expect.ok(Math.abs(z2 - 2 * z) < 0.05, 'mức thu phóng ' + z2);
  const r2 = await page.evaluate(() => {
    const r = document.querySelector('.ruler'), rr = r.getBoundingClientRect(), sp = [...r.querySelectorAll('.ruler-in span:not(.rz)')];
    const scr = document.querySelector('.writer-scroll').getBoundingClientRect();
    const one = sp.find((x) => x.textContent === '1' && x.offsetLeft > (r.querySelector('.ruler-margin').offsetWidth));
    const zero = r.querySelector('.ruler-in span.rz');
    return { h: rr.height, fs: getComputedStyle(sp[0]).fontSize, top: rr.top - scr.top, cm: one.getBoundingClientRect().left + one.getBoundingClientRect().width / 2 - zero.getBoundingClientRect().left,
      clipped: sp.filter((x) => x.getBoundingClientRect().bottom > rr.bottom + 0.5 || x.getBoundingClientRect().top < rr.top - 0.5).length };
  });
  expect.ok(Math.abs(r2.h - h0[0]) < 0.5 && r2.fs === h0[1], `thước cao ${r2.h} (trước ${h0[0]}), chữ ${r2.fs} (trước ${h0[1]})`);
  expect.ok(near(r2.cm, (96 / 2.54) * z2, 2), `1 cm trên thước = ${r2.cm.toFixed(1)}px`);
  expect.ok(r2.top >= -0.5 && r2.clipped === 0, `thước nằm trọn trong khung: top ${r2.top}, số bị cắt ${r2.clipped}`);
  await caret('a');
  const h2 = await mk('hang');
  const ed = await page.$eval('#a', (e) => e.getBoundingClientRect().left);
  expect.ok(near(h2.x, ed, 2), `Thụt treo thẳng mép chữ: ${h2.x.toFixed(1)} / ${ed.toFixed(1)}`);
};
