/* 30/12/2026 22:24 – người dùng: chạm đúp để chọn chữ thì bảng lệnh hiện luôn. Chạm đúp, chạm ba lần (kể cả lần sau nhấc tay chậm) chỉ chọn;
   chạm giữ 0,5 giây chọn từ, giữ đủ thời gian (mặc định 1,5 giây, đổi trong Tùy chọn) mới mở bảng lệnh; đóng bớt tệp mở trước vẫn vậy. */
const { kit } = require('./lib/focus.cjs');
module.exports = async ({ page, baseURL, expect, step }) => {
  if (page.context().browser().browserType().name() !== 'chromium') { step('Cần CDP để phát chạm thật'); return; }
  const { cx, p, errs, H, T, open } = await kit({ page, baseURL });
  const menu = () => p.locator('.pop-menu:visible, .ctx-menu:visible').count(), sel = () => p.evaluate(() => getSelection().toString().trim());
  const tap = async (x, y, ms = 40) => { await T('touchStart', [[x, y]]); await p.waitForTimeout(ms); await T('touchEnd', []); };
  const word = () => p.evaluate((H) => { const e = [...document.querySelectorAll(H + '.body-ed p')].find((q) => q.textContent.trim().length > 60 && q.offsetWidth), tw = document.createTreeWalker(e, 4); let n; while ((n = tw.nextNode()) && n.data.trim().length < 20); const k = n.data.indexOf(' ', 8) + 1, z = n.data.indexOf(' ', k), r = document.createRange(); r.setStart(n, k); r.setEnd(n, z < 0 ? n.length : z); const b = r.getBoundingClientRect(); return { x: b.left + b.width / 2, y: b.top + b.height / 2, w: r.toString() }; }, H);
  const writer = async (who) => {
    const w = await word();
    for (const ms of [40, 200, 420, 700]) {
      await tap(w.x, w.y); await p.waitForTimeout(90); await tap(w.x, w.y, ms); await p.waitForTimeout(120); expect.equal(await menu(), 0, `${who}: chạm đúp, lần hai giữ ${ms} ms không mở bảng lệnh`); expect.equal(await sel(), w.w, `${who}: chạm đúp (${ms} ms) chọn từ`);
      await p.waitForTimeout(900); expect.equal(await menu(), 0, `${who}: sau chạm đúp ${ms} ms bảng lệnh không hiện muộn`);
    }
    await tap(w.x, w.y); await p.waitForTimeout(90); await tap(w.x, w.y); await p.waitForTimeout(90); await tap(w.x, w.y); await p.waitForTimeout(700); expect.equal(await menu(), 0, who + ': chạm ba lần'); expect.ok((await sel()).length > w.w.length + 20, who + ': chạm ba lần chọn cả đoạn');
    await p.waitForTimeout(500); await tap(w.x, w.y); await p.waitForTimeout(700); expect.equal(await menu(), 0, who + ': chạm nhẹ lên vùng đang chọn');
    await p.evaluate(() => getSelection().collapseToEnd()); await p.waitForTimeout(500); await T('touchStart', [[w.x, w.y]]); await p.waitForTimeout(800); expect.equal(await menu(), 0, who + ': giữ 0,8 giây chưa mở'); expect.equal(await sel(), w.w, who + ': giữ 0,5 giây thì từ được chọn');
    await p.waitForTimeout(900); expect.equal(await menu(), 1, who + ': giữ 1,7 giây thì mở'); await T('touchEnd', []); await p.waitForTimeout(500); expect.equal(await menu(), 1, who + ': nhấc tay bảng lệnh vẫn còn'); expect.equal(await sel(), w.w); await p.keyboard.press('Escape'); await p.waitForTimeout(400);
    await T('touchStart', [[w.x, w.y]]); await p.waitForTimeout(900); await T('touchEnd', []); await p.waitForTimeout(1200); expect.equal(await menu(), 0, who + ': giữ 0,9 giây rồi nhấc thì chỉ chọn từ'); expect.equal(await sel(), w.w);
    await T('touchStart', [[w.x, w.y]]); await p.waitForTimeout(200); await T('touchMove', [[w.x, w.y - 40]]); await p.waitForTimeout(1700); expect.equal(await menu(), 0, who + ': vuốt không mở'); await T('touchEnd', []); await p.waitForTimeout(500);
  };
  for (const [name, w, h] of [['màn ngoài', 384, 832], ['màn trong', 816, 906]]) {
    step(`Writer ${name}: chạm đúp, chạm ba lần, chạm giữ`); await open(w, h, '', 'd07_van_ban_dai.docx'); await p.waitForTimeout(800); await writer(name);
    step(`Sheet ${name}: chạm đúp sửa ô, chạm giữ mở bảng lệnh`); await open(w, h, '', 'x02_dinh_dang.xlsx');
    const b = await p.locator(H + 'td[data-a="B4"]').boundingBox(), x = b.x + b.width / 2, y = b.y + b.height / 2;
    await tap(x, y); await p.waitForTimeout(90); await tap(x, y, 600); await p.waitForTimeout(1200); expect.equal(await menu(), 0, name + ': Sheet chạm đúp'); await p.keyboard.press('Escape'); await p.waitForTimeout(400);
    await T('touchStart', [[x, y]]); await p.waitForTimeout(1000); expect.equal(await menu(), 0); await p.waitForTimeout(700); expect.equal(await menu(), 1, name + ': Sheet chạm giữ'); await T('touchEnd', []); await p.waitForTimeout(300); expect.equal(await menu(), 1); await p.keyboard.press('Escape');
  }
  step('Mở hai tệp, đóng tệp mở trước: tệp còn lại vẫn chạm đúp chọn từ, không mở bảng lệnh');
  await open(816, 906, '', 'x02_dinh_dang.xlsx'); await p.evaluate(() => { window.__n = 0; window.addEventListener('contextmenu', () => window.__n++); });
  await p.locator('.doc-add').tap(); await p.waitForTimeout(300); const add = p.locator('[role=menu] [role=menuitem]:visible, [role=menu] button:visible').filter({ hasText: 'Tài liệu Writer' }).first(); await add.tap(); await p.waitForSelector(H + '.body-ed p');
  await p.locator(H + '.body-ed p').first().evaluate((e) => { e.textContent = 'Một hai ba bốn năm sáu bảy tám chín mười mười một mười hai mười ba mười bốn'; });
  await p.locator('.doc-tab:not(.home) .dt-x').first().tap(); await p.waitForTimeout(600); expect.equal(await p.locator('.doc-tab:not(.home)').count(), 1, 'đã đóng tệp đầu'); await writer('còn một tệp');
  step('Đổi thời gian trong Tệp › Tùy chọn: 3 giây');
  await p.evaluate(() => localStorage.setItem('poffice.holdMs', '3000')); { const w = await word(); await T('touchStart', [[w.x, w.y]]); await p.waitForTimeout(2400); expect.equal(await menu(), 0, '3 giây: 2,4 giây chưa mở'); await p.waitForTimeout(900); expect.equal(await menu(), 1, '3 giây: mở'); await T('touchEnd', []); await p.keyboard.press('Escape'); }
  await p.waitForTimeout(300); await p.locator('nav.tabs button.file:visible, .t-tabs button:visible').filter({ hasText: /^Tệp$/ }).first().tap(); await p.waitForTimeout(400); await p.locator('.bs-nav button', { hasText: 'Tùy chọn' }).tap();
  expect.equal(await p.evaluate(() => [...document.querySelectorAll('.sel-h i')].some((i) => { const b = i.getBoundingClientRect(); return b.width && !!document.elementFromPoint(b.left + b.width / 2, b.top + b.height / 2)?.closest('.sel-h'); })), false, 'tay cầm chọn chữ không đè lên trang Tệp');
  const seg = p.locator('.opt-row', { hasText: 'Chạm giữ để mở bảng lệnh' }); expect.equal((await seg.locator('button.on').innerText()).trim(), '3 giây'); await seg.locator('button', { hasText: '1,5 giây' }).tap(); expect.equal(await p.evaluate(() => localStorage.getItem('poffice.holdMs')), '1500'); if (process.env.SHOT) await p.screenshot({ path: process.env.SHOT + '/hold-opt.png' });
  expect.equal(errs.join('|'), ''); await cx.close();
};
