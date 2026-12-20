/* Góp ý 11:15 18/12/2026: tham khảo các chức năng đề mục hay của Word, trình bày gọn, chạy thử nhiều ngữ cảnh.
   Ngăn Dẫn hướng: thu gọn/mở rộng, tô đề mục đang ở, kéo dời cả mục, chuột phải (đề mục mới trước/sau/con, nâng/hạ cấp cả mục con,
   chọn/xóa đề mục và nội dung, hiện tới cấp); số đề mục tự đánh lại sau mỗi thao tác; Hoàn tác. */
module.exports = async ({ page, baseURL, expect, step }) => {
  await page.goto(baseURL);
  await page.click('button.launch.launch-writer');
  await page.waitForSelector('.body-ed');
  await page.waitForTimeout(500);
  const H = '.doc-host:not([hidden])';
  await page.click(`${H} .body-ed`);
  const seq = [[1, 'Chương A'], [0, 'nội dung A'], [2, 'Mục A1'], [0, 'nội dung A1'], [2, 'Mục A2'], [0, 'nội dung A2'], [1, 'Chương B'], [0, 'nội dung B']];
  step('Gõ 2 chương, chương A có 2 mục, mỗi đề mục có một đoạn nội dung; bật số đề mục I. – I.1.');
  for (const [i, [l, t]] of seq.entries()) {
    if (l) await page.keyboard.press(`ControlOrMeta+Alt+${l}`);
    await page.keyboard.type(t);
    if (i < seq.length - 1) await page.keyboard.press('Enter');
  }
  await page.click(`${H} nav.tabs button.tab:text-is("Trang đầu")`);
  await page.click(`${H} .ribbon button[title^="Danh sách nhiều cấp"]`);
  await page.click('.pop-menu button:has-text("I. – I.1. – I.1.1.")');
  await page.waitForTimeout(500);
  if (!(await page.$(`${H} .nav-list`))) {
    await page.click(`${H} nav.tabs button.tab:text-is("Xem")`);
    await page.click(`${H} .ribbon .rb-btn:has(.rb-label:text-is("Ngăn dẫn hướng")), ${H} .ribbon .rb-btn:has(.rb-label:text-is("Dẫn hướng"))`);
  }
  await page.waitForSelector(`${H} .nav-list button`);
  const nav = () => page.$$eval(`${H} .nav-list button`, (bs) => bs.map((b) => b.textContent));
  const body = () => page.$$eval(`${H} .body-ed > :is(p,h1,h2,h3,[data-outline])`, (es) => es.map((e) => (e.matches('h1,h2,h3,[data-outline]') ? (e.dataset.outline ? 'h' + e.dataset.outline : e.tagName.toLowerCase()) + ':' : '') + (e.dataset.hn ?? '') + e.textContent));
  const row = (t) => `${H} .nav-list button:has-text("${t}")`;
  expect.deepEqual(await nav(), ['I.Chương A', 'I.1.Mục A1', 'I.2.Mục A2', 'II.Chương B']);

  step('Con trỏ trong nội dung A2 → Dẫn hướng tô sáng "Mục A2"');
  await page.click(`${H} .body-ed p:text-is("nội dung A2")`);
  await page.waitForTimeout(200);
  expect.equal(await page.$eval(`${H} .nav-list button.cur`, (b) => b.textContent), 'I.2.Mục A2');

  step('Bấm mũi tên thu gọn "Chương A" → ẩn mục con; bấm lại → hiện');
  await page.click(`${row('Chương A')} .nav-tw`);
  expect.deepEqual(await nav(), ['I.Chương A', 'II.Chương B']);
  await page.click(`${row('Chương A')} .nav-tw`);
  expect.deepEqual(await nav(), ['I.Chương A', 'I.1.Mục A1', 'I.2.Mục A2', 'II.Chương B']);

  step('Chuột phải › Hiện tới cấp › Cấp 1, rồi Mở rộng tất cả');
  await page.click(row('Chương B'), { button: 'right' });
  await page.hover('.pop-menu button:has-text("Hiện tới cấp")');
  await page.click('.pop-menu button:has-text("Cấp 1")');
  expect.deepEqual(await nav(), ['I.Chương A', 'II.Chương B']);
  await page.click(row('Chương B'), { button: 'right' });
  await page.click('.pop-menu button:has-text("Mở rộng tất cả")');
  expect.equal((await nav()).length, 4);

  step('Kéo "Chương B" lên trên "Chương A" → cả chương B và nội dung dời lên, số đánh lại');
  await page.dragAndDrop(row('Chương B'), row('Chương A'), { targetPosition: { x: 20, y: 2 } });
  await page.waitForTimeout(500);
  expect.deepEqual(await body(), ['h1:I.Chương B', 'nội dung B', 'h1:II.Chương A', 'nội dung A', 'h2:II.1.Mục A1', 'nội dung A1', 'h2:II.2.Mục A2', 'nội dung A2']);

  step('Kéo "Mục A2" lên trên "Mục A1" → đổi chỗ hai mục');
  await page.dragAndDrop(row('Mục A2'), row('Mục A1'), { targetPosition: { x: 20, y: 2 } });
  await page.waitForTimeout(500);
  expect.deepEqual((await body()).slice(4), ['h2:II.1.Mục A2', 'nội dung A2', 'h2:II.2.Mục A1', 'nội dung A1']);

  step('Không thả được đề mục vào chính mục con của nó');
  await page.dragAndDrop(row('Chương A'), row('Mục A1'), { targetPosition: { x: 20, y: 2 } });
  await page.waitForTimeout(300);
  expect.equal((await body())[2], 'h1:II.Chương A');

  step('Chuột phải "Chương A" › Hạ cấp (cả mục con) → chương thành cấp 2, các mục thành cấp 3');
  await page.click(row('Chương A'), { button: 'right' });
  await page.click('.pop-menu button:has-text("Hạ cấp (cả mục con)")');
  await page.waitForTimeout(400);
  expect.deepEqual((await body()).filter((x) => x.startsWith('h')), ['h1:I.Chương B', 'h2:I.1.Chương A', 'h3:I.1.1.Mục A2', 'h3:I.1.2.Mục A1']);
  step('Nâng cấp (cả mục con) → trở lại như cũ');
  await page.click(row('Chương A'), { button: 'right' });
  await page.click('.pop-menu button:has-text("Nâng cấp (cả mục con)")');
  await page.waitForTimeout(400);
  expect.deepEqual((await body()).filter((x) => x.startsWith('h')), ['h1:I.Chương B', 'h1:II.Chương A', 'h2:II.1.Mục A2', 'h2:II.2.Mục A1']);

  step('Đề mục mới phía sau "Chương B" → chèn sau nội dung B, gõ đè tên');
  await page.click(row('Chương B'), { button: 'right' });
  await page.click('.pop-menu button:has-text("Đề mục mới phía sau")');
  await page.keyboard.type('Chương C');
  await page.waitForTimeout(400);
  expect.deepEqual((await body()).slice(0, 3), ['h1:I.Chương B', 'nội dung B', 'h1:II.Chương C']);
  step('Đề mục con mới của "Chương C" → cấp 2 ngay sau');
  await page.click(row('Chương C'), { button: 'right' });
  await page.click('.pop-menu button:has-text("Đề mục con mới")');
  await page.keyboard.type('Mục C1');
  await page.waitForTimeout(400);
  expect.deepEqual((await body()).slice(2, 5), ['h1:II.Chương C', 'h2:II.1.Mục C1', 'h1:III.Chương A']);
  step('Đề mục mới phía trước "Chương B" → thành chương đầu');
  await page.click(row('Chương B'), { button: 'right' });
  await page.click('.pop-menu button:has-text("Đề mục mới phía trước")');
  await page.keyboard.type('Mở đầu');
  await page.waitForTimeout(400);
  expect.equal((await body())[0], 'h1:I.Mở đầu');

  step('Chọn đề mục và nội dung "Chương A" → chọn đúng chương A và các mục con, không lẫn chương khác');
  await page.click(row('Chương A'), { button: 'right' });
  await page.click('.pop-menu button:has-text("Chọn đề mục và nội dung")');
  const selTxt = await page.evaluate(() => getSelection().toString());
  expect.ok(/Chương A/.test(selTxt) && /nội dung A1/.test(selTxt) && !/Chương C|Mở đầu/.test(selTxt), selTxt);

  step('Xóa đề mục và nội dung "Mục A1" → mất cả mục; Ctrl+Z khôi phục');
  const before = await body();
  await page.click(row('Mục A1'), { button: 'right' });
  await page.click('.pop-menu button:has-text("Xóa đề mục và nội dung")');
  await page.waitForTimeout(500);
  const after = await body();
  expect.ok(!after.some((x) => /Mục A1|nội dung A1/.test(x)), after.join(' | '));
  expect.equal(after.length, before.length - 2);
  await page.keyboard.press('ControlOrMeta+z');
  await page.waitForTimeout(600);
  expect.deepEqual(await body(), before);

  step('Alt+Shift+→ trong thân văn bản hạ cấp đề mục, Dẫn hướng cập nhật');
  await page.click(`${H} .body-ed :is(h1,h2):text-is("Mục C1")`);
  await page.keyboard.press('Alt+Shift+ArrowRight');
  await page.waitForTimeout(500);
  expect.ok((await nav()).includes('III.0.1.Mục C1'), (await nav()).join(' | '));

  step('Kéo cạnh phải ngăn Dẫn hướng để đổi bề rộng, lưu cho lần sau; bấm đúp về mặc định');
  const paneW = () => page.$eval(`${H} aside.nav-pane`, (e) => Math.round(e.getBoundingClientRect().width));
  const w0 = await paneW();
  const sp = await page.$eval(`${H} aside.nav-pane + .pane-split`, (e) => { const r = e.getBoundingClientRect(); return { x: r.x + r.width / 2, y: r.y + r.height / 2 }; });
  await page.mouse.move(sp.x, sp.y); await page.mouse.down(); await page.mouse.move(sp.x + 60, sp.y, { steps: 5 }); await page.mouse.move(sp.x + 120, sp.y, { steps: 5 }); await page.mouse.up();
  const w1 = await paneW();
  expect.ok(Math.abs(w1 - w0 - 120) <= 2, `rộng ${w0} → ${w1}`);
  expect.equal(await page.evaluate(() => localStorage.getItem('poffice.writerNavW')), String(w1));
  await page.dblclick(`${H} aside.nav-pane + .pane-split`);
  expect.equal(await paneW(), 240);
};
