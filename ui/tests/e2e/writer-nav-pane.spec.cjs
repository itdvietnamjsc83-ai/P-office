/* Góp ý W77 (21:01 22/12/2026): ngăn Dẫn hướng như Word – mỗi đề mục MỘT dòng, dài thì "…" (không xuống dòng); chữ đen hết,
   phông/đậm/in hoa đúng như đề mục trên trang; cấp sau chỉ thụt nhẹ; chọn số cấp hiện (2, 3… tất cả); thẻ Trang có ảnh thu nhỏ
   từng trang, bấm để tới trang. */
module.exports = async ({ page, baseURL, expect, step }) => {
  await page.setViewportSize({ width: 1400, height: 900 });
  await page.goto(baseURL);
  await page.click('button.launch.launch-writer');
  await page.waitForSelector('.body-ed');
  await page.waitForTimeout(400);
  const H = '.doc-host:not([hidden])';
  await page.evaluate(() => {
    const ed = document.querySelector('.doc-host:not([hidden]) .body-ed');
    const long = 'Chương một: đề mục rất dài để thử hiển thị một dòng có dấu ba chấm trong ngăn dẫn hướng khi ngăn hẹp';
    const fill = '<p>' + 'Nội dung đoạn văn thử nghiệm. '.repeat(60) + '</p>';
    ed.innerHTML = `<h1 style="font-family:'Courier New', monospace;text-transform:uppercase">${long}</h1>${fill}<h2>Mục 1.1 thường</h2>${fill}<h3><b>Mục 1.1.1 cấp ba</b></h3>${fill}${fill}<h1>Chương hai</h1>${fill}${fill}`;
    ed.dispatchEvent(new Event('input', { bubbles: true }));
  });
  await page.waitForTimeout(900);
  if (!(await page.$(`${H} .nav-list`))) {
    await page.click(`${H} nav.tabs button.tab:text-is("Xem")`);
    await page.click(`${H} .ribbon .rb-btn:has(.rb-label:text-is("Ngăn dẫn hướng")), ${H} .ribbon .rb-btn:has(.rb-label:text-is("Dẫn hướng"))`);
  }
  await page.waitForSelector(`${H} .nav-list button`);
  const rows = () => page.$$eval(`${H} .nav-list button`, (bs) => bs.map((b) => { const t = b.querySelector('.nav-t'); const cs = getComputedStyle(b); return { text: t.textContent, h: b.getBoundingClientRect().height, cut: t.scrollWidth > t.clientWidth, ov: getComputedStyle(t).textOverflow, color: cs.color, font: cs.fontFamily, bold: +cs.fontWeight >= 600, pad: parseFloat(cs.paddingLeft) }; }));

  step('Đề mục dài hiện một dòng có "…" (không xuống dòng), chữ đen, phông và in hoa như trên trang');
  let r = await rows();
  expect.equal(r.length, 4);
  expect.ok(r[0].h < 26, 'đề mục dài chỉ một dòng, cao ' + r[0].h);
  expect.ok(r[0].cut && r[0].ov === 'ellipsis', 'đề mục dài bị cắt bằng "…"');
  expect.ok(r.every((x) => x.color === 'rgb(0, 0, 0)'), 'chữ đen: ' + r.map((x) => x.color).join(','));
  expect.match(r[0].font, /Courier New/, 'phông của đề mục trên trang');
  expect.equal(r[0].text, r[0].text.toLocaleUpperCase('vi'), 'đề mục in hoa trên trang → in hoa trong ngăn');
  expect.ok(r.every((x) => !x.bold), 'W156: chữ trong ngăn không đậm, kể cả đề mục đậm trên trang');
  expect.ok(r[1].pad - r[0].pad > 4 && r[1].pad - r[0].pad < 14 && r[2].pad - r[1].pad > 4 && r[2].pad - r[1].pad < 14, 'thụt nhẹ theo cấp: ' + r.map((x) => x.pad).join(','));

  step('Hiện 2 cấp → ẩn đề mục cấp 3; Tất cả các cấp → hiện lại; lựa chọn được nhớ');
  await page.selectOption(`${H} .nav-lv select`, '2');
  r = await rows();
  expect.deepEqual(r.map((x) => x.text.slice(0, 10)), [r[0].text.slice(0, 10), 'Mục 1.1 th', 'Chương hai']);
  expect.equal(await page.evaluate(() => localStorage.getItem('poffice.writerNavMax')), '2');
  await page.selectOption(`${H} .nav-lv select`, '0');
  expect.equal((await rows()).length, 4);

  step('Thẻ Trang: một ảnh thu nhỏ cho mỗi trang, có nội dung; bấm trang 2 → tài liệu cuộn tới trang 2');
  await page.click(`${H} .nav-tabs button:text-is("Trang")`);
  await page.waitForTimeout(800);
  const n = await page.$eval(`${H} .nav-pane`, (np) => np.closest('.doc-host').querySelectorAll('.body-sec > .sheet').length);
  expect.ok(n >= 2, 'tài liệu nhiều trang: ' + n);
  expect.equal(await page.$$eval(`${H} .nav-pages .np-page`, (s) => s.length), n, 'đủ ảnh thu nhỏ');
  const th = await page.$eval(`${H} .nav-pages .np-page .np-box`, (b) => ({ kids: b.querySelectorAll('p, h1').length, editable: b.querySelectorAll('[contenteditable]').length, w: b.getBoundingClientRect().width }));
  expect.ok(th.kids > 0, 'ảnh trang 1 có nội dung'); expect.equal(th.editable, 0, 'bản thu nhỏ không sửa được');
  await page.click(`${H} .nav-pages .np-page >> nth=1`);
  await page.waitForTimeout(500);
  const top = await page.$eval(`${H} .nav-pane`, (np) => { const s = np.closest('.doc-host').querySelectorAll('.body-sec > .sheet')[1]; const sc = s.closest('.doc-scroll, .scroll, [class*="scroll"]') ?? document.scrollingElement; return s.getBoundingClientRect().top - (sc.getBoundingClientRect?.().top ?? 0); });
  expect.ok(Math.abs(top) < 60, 'trang 2 lên đầu khung nhìn: ' + top);
};
