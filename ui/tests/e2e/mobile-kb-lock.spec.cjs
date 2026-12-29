/* 27/12/2026 – Khóa bàn phím trên máy cảm ứng (kế hoạch 3.27): mở tệp có sẵn thì khóa, chạm chữ chỉ đặt con trỏ; nút nổi góc dưới bên phải mở/khóa. */
const { join } = require('node:path');
const F = (n) => join(__dirname, '../fixtures/compat', n);
module.exports = async ({ page, baseURL, expect, step }) => {
  const cx = await page.context().browser().newContext({ hasTouch: true, isMobile: true, viewport: { width: 384, height: 832 } }); const p = await cx.newPage(); p.setDefaultTimeout(15000);
  await p.addInitScript(() => { window.__poMobile = true; window.__kb = []; window.PoAndroid = { keyboard: (v) => window.__kb.push(v), takeIntentUri: () => null }; });
  const open = async (ff, f) => {
    await p.setViewportSize(ff === 'phone' ? { width: 384, height: 832 } : ff === 'tablet' ? { width: 816, height: 906 } : { width: 1400, height: 860 });
    await p.goto(baseURL + '?ff=' + ff); await p.waitForSelector('button.launch.open');
    const [fc] = await Promise.all([p.waitForEvent('filechooser'), p.locator('button.launch.open:visible').first().click()]); await fc.setFiles(F(f)); await p.waitForTimeout(1500);
  };
  const st = () => p.evaluate(() => {
    const a = document.activeElement, b = document.querySelector('.kb-fab button'), r = b?.getBoundingClientRect(), w = b?.closest('.work-center').getBoundingClientRect();
    const low = [...(b?.closest('.work-center').querySelectorAll('.sheet-tabs, .notes-pane') ?? [])].map((e) => e.getBoundingClientRect().top).filter(Boolean);
    return { edit: a.isContentEditable || a.tagName === 'TEXTAREA', mode: a.getAttribute('inputmode'), name: b?.getAttribute('aria-label'), gapR: r && Math.round(w.right - r.right), gapB: r && Math.round(Math.min(w.bottom, ...low) - r.bottom), size: r?.width, kb: window.__kb.slice(), hint: !!document.querySelector('.kb-hint') };
  });
  const fab = p.locator('.kb-fab button');
  step('Writer: mở tệp có sẵn thì khóa, chạm vào chữ có con trỏ mà không gọi bàn phím');
  await open('phone', 'd08_cong_van_nd30.docx');
  await p.locator('.body-ed p', { hasText: 'Kính gửi' }).first().tap(); await p.waitForTimeout(400);
  let s = await st(); expect.deepEqual([s.edit, s.mode, s.name, s.hint, s.kb.length], [true, 'none', 'Mở bàn phím', true, 0], JSON.stringify(s));
  expect.ok(s.gapR === 16 && s.gapB === 16 && s.size === 54, 'nút ở góc dưới bên phải: ' + JSON.stringify(s));
  step('Chạm nút: bàn phím mở, giữ nguyên con trỏ, gõ được; chạm lại: khóa');
  const pos = () => p.evaluate(() => { const g = getSelection(); return g.anchorNode?.textContent + '|' + g.anchorOffset; }); const p0 = await pos();
  await fab.tap(); await p.waitForTimeout(200); s = await st(); expect.deepEqual([s.edit, s.mode, s.name, s.kb.at(-1), s.hint], [true, null, 'Khóa bàn phím', true, false], JSON.stringify(s)); expect.equal(await pos(), p0);
  await p.keyboard.type('zq'); expect.ok((await p.locator('.body-ed').innerText()).includes('zq'));
  await fab.tap(); await p.waitForTimeout(200); s = await st(); expect.deepEqual([s.edit, s.mode, s.name, s.kb.at(-1)], [true, 'none', 'Mở bàn phím', false], JSON.stringify(s));
  step('Chạm chỗ giấy trắng dưới đoạn cuối (W125): khóa thì chỉ đặt con trỏ, không gọi bàn phím; mở khóa thì gõ được');
  for (const lock of [true, false]) {
    await open('phone', 'd08_cong_van_nd30.docx'); if (!lock) await fab.tap();
    await p.evaluate(() => { document.activeElement.blur?.(); getSelection().removeAllRanges(); });
    const pt = await p.evaluate(() => { const e = document.querySelector('.body-ed'), l = [...e.children].at(-1); l.scrollIntoView({ block: 'center' }); const r = l.getBoundingClientRect(), w = document.querySelector('.work-center').getBoundingClientRect(); for (let y = r.bottom + 6; y < w.bottom - 90; y += 6) if (document.elementFromPoint(r.left + 60, y)?.classList.contains('body-flow')) return [r.left + 60, y]; return null; });
    expect.ok(pt, 'có chỗ trắng để chạm'); await p.touchscreen.tap(...pt); await p.waitForTimeout(300);
    s = await st(); expect.deepEqual([s.edit, s.mode], [true, lock ? 'none' : null], JSON.stringify(s)); if (lock) expect.equal(s.kb.length, 0);
    else { await p.keyboard.type('zw'); expect.ok((await p.locator('.body-ed').innerText()).includes('zw')); }
  }
  step('Chưa chạm vào trang: mở bàn phím thì con trỏ vào chữ đang thấy, trang không cuộn');
  await open('phone', 'd08_cong_van_nd30.docx');
  await p.evaluate(() => { document.activeElement.blur?.(); getSelection().removeAllRanges(); }); const y0 = await p.locator('.writer-scroll').evaluate((e) => e.scrollTop);
  await fab.tap(); await p.waitForTimeout(300); s = await st(); expect.ok(s.edit && s.mode === null, JSON.stringify(s)); expect.equal(await p.locator('.writer-scroll').evaluate((e) => e.scrollTop), y0);
  step('Ô tìm kiếm không bị khóa');
  await fab.tap(); await p.locator('#dt-touch button[aria-label="Tìm"]').tap(); await p.waitForTimeout(500);
  s = await p.evaluate(() => [document.activeElement.tagName, document.activeElement.getAttribute('inputmode')]); expect.deepEqual(s, ['INPUT', null]);
  step('Đang mở khóa, vào Tệp rồi quay lại: con trỏ không tự vào trang nên bàn phím không tự bật lên');
  await open('phone', 'd08_cong_van_nd30.docx'); await p.locator('.body-ed p', { hasText: 'Kính gửi' }).first().tap(); await fab.tap(); await p.waitForTimeout(200); s = await st(); expect.ok(s.edit && s.mode === null, JSON.stringify(s)); const nk = s.kb.length;
  await p.locator('.m-bar button:visible', { hasText: /^Tệp$/ }).first().tap(); await p.waitForSelector('.backstage'); await p.waitForTimeout(200); await p.evaluate(() => document.activeElement.blur?.());
  await p.keyboard.press('Escape'); await p.waitForSelector('.backstage', { state: 'detached' }); await p.waitForTimeout(400); s = await st(); expect.deepEqual([s.edit, s.kb.length], [false, nk], JSON.stringify(s));
  step('Sheet: chạm hai lần vào ô khi khóa không gọi bàn phím; chạm nút thì sửa ngay ô đang chọn');
  await open('phone', 'x02_dinh_dang.xlsx'); s = await st(); expect.ok(s.name === 'Mở bàn phím' && s.gapB === 16 && s.gapR === 16, JSON.stringify(s));
  await fab.tap(); await p.waitForTimeout(400); s = await st(); expect.deepEqual([s.edit, s.mode, s.kb.at(-1)], [true, null, true], JSON.stringify(s));
  await fab.tap(); await p.waitForTimeout(200); s = await st(); expect.equal(s.mode, 'none', JSON.stringify(s));
  step('Slide: nút nằm trên ô ghi chú; chạm khung chữ khi khóa không gọi bàn phím');
  for (const ff of ['phone', 'tablet']) {
    await open(ff, 'p01_co_ban.pptx'); await p.locator('.slide-stage .rt').first().tap(); await p.waitForTimeout(200); await p.locator('.slide-stage .rt').first().tap(); await p.waitForTimeout(300);
    s = await st(); expect.ok(s.name === 'Mở bàn phím' && s.gapB >= 16 && s.gapB <= 24 && s.gapR === 16 && (!s.edit || s.mode === 'none'), ff + JSON.stringify(s));
  }
  step('Tệp mới tạo: mở sẵn. DeX: không có nút');
  await p.goto(baseURL + '?ff=phone'); await p.locator('button.launch.writer, .launch').filter({ hasText: /Writer/ }).first().tap(); await p.waitForTimeout(1200);
  const pick = p.locator('.tpl, .template-card').first(); if (await pick.isVisible().catch(() => false)) await pick.tap();
  await p.waitForTimeout(800); expect.equal((await st()).name, 'Khóa bàn phím');
  await open('desktop', 'd08_cong_van_nd30.docx'); expect.equal(await fab.count(), 0);
  await cx.close();
};
