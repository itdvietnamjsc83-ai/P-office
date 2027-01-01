/* 27/12/2026 – rà lại mọi góp ý bản di động từ 17/12: các tình huống trước đây chỉ sửa mã, chưa có kịch bản giữ.
   19/12 vuốt thanh lệnh sau khi đổi tệp không được phóng giao diện; 20/12, 26/12 vạch ranh giới theo đúng khổ trang; 26/12 ô ghi chú Slide không bị che;
   thu nhỏ rồi mở lại, gập mở nhiều lần thì bảng vẫn ngắt trang; cố định cả hàng lẫn cột khi vuốt; số đề mục như máy tính; hàng thẻ DeX không đè nhau. */
const { join } = require('node:path');
const { execFileSync } = require('node:child_process');
const H = '.doc-host:not([hidden]) ';
module.exports = async ({ browser, baseURL, expect, step, out, fixtures }) => {
  if (browser.browserType().name() !== 'chromium') { step('Chỉ có trên Android'); return; }
  const mk = (py, name) => { const f = join(out, name); execFileSync('python3', ['-I', join(fixtures, py), f]); return f; };
  const F = { orient: mk('make_pct_orient.py', 'orient.docx'), long: mk('make_long_table.py', 'long.docx'), num: mk('make_num_format_docx.py', 'num.docx'), frz: mk('make_freeze_merge_xlsx.py', 'frz.xlsx') };
  const VP = { phone: [412, 892], tablet: [712, 829] };
  const start = async (ff, hash = '') => {
    const ctx = ff === 'pc' ? await browser.newContext({ viewport: { width: 1366, height: 900 } }) : await browser.newContext({ viewport: { width: VP[ff][0], height: VP[ff][1] }, hasTouch: true, isMobile: true });
    const p = await ctx.newPage(); await p.goto(baseURL + (ff === 'pc' ? '' : '?ff=' + ff) + hash); return { ctx, p };
  };
  const open = async (p, ...fs) => { for (const f of fs) { if (await p.locator('.doc-tab:not(.home)').count()) { await p.locator('.doc-tab.home').tap(); await p.waitForTimeout(300); } const [ch] = await Promise.all([p.waitForEvent('filechooser'), p.locator('button.launch.open:visible').click()]); await ch.setFiles(f); await p.waitForSelector(H + (f.endsWith('xlsx') ? 'td[data-a="A1"]' : '.body-ed')); await p.waitForTimeout(1500); } };
  const touch = async (ctx, p) => { const cdp = await ctx.newCDPSession(p), T = (type, pts) => cdp.send('Input.dispatchTouchEvent', { type, touchPoints: pts }); return async (...fingers) => { await T('touchStart', fingers.map(([x, y], id) => ({ x, y, id }))); for (let i = 1; i <= 8; i++) { await T('touchMove', fingers.map(([x, y, dx, dy], id) => ({ x: x + dx * i / 8, y: y + dy * i / 8, id }))); await p.waitForTimeout(20); } await T('touchEnd', []); await p.waitForTimeout(500); }; };

  for (const ff of ['tablet', 'phone']) {
    step(ff + ': mở nhiều tệp, đổi qua lại – vuốt thanh lệnh vẫn là chọn lệnh, giao diện không phóng');
    const { ctx, p } = await start(ff); await open(p, F.orient, F.long, F.num); const go = await touch(ctx, p);
    const bar = ff === 'tablet' ? '.t-row .t-scroll:visible' : '.m-tabs:visible';
    const ui = () => p.evaluate((b) => { const vis = (q) => [...document.querySelectorAll(q)].find((x) => x.offsetParent), e = vis(b.replace(':visible', '')), s = vis('.statusbar, .m-bar').getBoundingClientRect(); return { vv: visualViewport.scale, h: Math.round(e.getBoundingClientRect().height), bottom: Math.round(innerHeight - s.bottom), left: e.scrollLeft }; }, bar);
    const n = await p.locator('.doc-tab:not(.home)').count(); expect.equal(n, 3, 'ba tệp');
    for (let k = 0; k < n; k++) {
      await p.locator('.doc-tab:not(.home)').nth(k).tap(); await p.waitForTimeout(700);
      if (!(await p.locator(bar).count())) continue;
      const a = await ui(), r = await p.locator(bar).boundingBox(), y = r.y + r.height / 2;
      await go([r.x + r.width - 60, y, -180, 0]); const b = await ui();
      expect.ok(b.vv === 1 && b.h === a.h && b.bottom === a.bottom, `tệp ${k + 1}: vuốt không phóng ${JSON.stringify([a, b])}`);
      if (ff === 'tablet') expect.ok(b.left > a.left + 60, `tệp ${k + 1}: hàng lệnh trượt ${a.left} → ${b.left}`);
      await go([r.x + 150, y, -60, 0], [r.x + 250, y, 60, 0]); const c = await ui();
      expect.ok(c.vv === 1 && c.h === a.h, `tệp ${k + 1}: hai ngón trên thanh lệnh không phóng giao diện`);
    }
    await ctx.close();
  }

  for (const ff of ['pc', 'tablet', 'phone']) {
    step(ff + ': vạch ranh giới đoạn dài hết vùng chữ của đúng trang đó, không ra ngoài trang');
    const { ctx, p } = await start(ff); await open(p, F.orient);
    const n = await p.locator(H + '.body-sec > .sheet').count(), kinds = new Set();
    for (let k = 0; k < n; k++) {
      await p.evaluate(([h, k]) => document.querySelectorAll(h + '.body-sec > .sheet')[k].scrollIntoView({ block: 'center' }), [H, k]); await p.waitForTimeout(350);
      const r = await p.evaluate(([h, k]) => { const s = document.querySelectorAll(h + '.body-sec > .sheet')[k].getBoundingClientRect(), z = s.width / (s.width > s.height ? 1122.5 : 793.7); return { land: s.width > s.height, w: s.width, z, l: [...document.querySelectorAll(h + '.bnd-ovl > i')].map((i) => i.getBoundingClientRect()).filter((b) => b.top > s.top && b.top < s.bottom).map((b) => [b.left - s.left, s.right - b.right].map((v) => Math.round(v / z))) }; }, [H, k]);
      if (r.l.length) kinds.add(r.land);
      expect.ok(r.l.every(([a, b]) => Math.abs(a - 113) <= 8 && Math.abs(b - 76) <= 8), `trang ${k + 1} ${r.land ? 'ngang' : 'dọc'}: ${JSON.stringify(r.l.slice(0, 3))} (lề 113, 76)`);
    }
    expect.ok(kinds.has(true) && kinds.has(false), 'có vạch ở cả trang ngang lẫn trang dọc');
    await ctx.close();
  }

  const rows = (p) => p.evaluate((h) => { const pg = [...document.querySelectorAll(h + '.body-sec > .sheet')].map((e) => e.getBoundingClientRect()); const out = []; const g = document.createRange();
    const w = document.createTreeWalker(document.querySelector(h + '.body-ed'), 4);
    for (let t = w.nextNode(); t; t = w.nextNode()) { if (!t.data.trim() || t.parentElement.closest('.pg-gap')) continue; g.selectNodeContents(t); for (const q of g.getClientRects()) if (q.width > 3 && q.height > 4 && !pg.some((s) => q.top >= s.top - 1 && q.bottom <= s.bottom + 1)) { out.push(t.data.slice(0, 30)); break; } }
    return { n: pg.length, bad: out }; }, H);
  for (const ff of ['tablet', 'phone']) {
    step(ff + ': thu nhỏ rồi mở lại, xoay và gập nhiều lần – bảng dài vẫn ngắt trang, số trang không đổi');
    const { ctx, p } = await start(ff); await open(p, F.long); const a = await rows(p); expect.ok(a.n >= 4, 'bảng nhiều trang: ' + a.n); expect.equal(a.bad.length, 0, 'lúc mở: ' + a.bad.slice(0, 3));
    for (let k = 0; k < 3; k++) {
      await p.evaluate(() => { Object.defineProperty(document, 'hidden', { configurable: true, get: () => true }); Object.defineProperty(document, 'visibilityState', { configurable: true, get: () => 'hidden' }); document.dispatchEvent(new Event('visibilitychange')); window.dispatchEvent(new Event('blur')); });
      await p.setViewportSize([{ width: 412, height: 500 }, { width: 829, height: 712 }, { width: 1000, height: 884 }][k]); await p.waitForTimeout(500);
      await p.evaluate(() => { delete document.hidden; delete document.visibilityState; document.dispatchEvent(new Event('visibilitychange')); window.dispatchEvent(new Event('focus')); });
      await p.setViewportSize({ width: VP[ff][0], height: VP[ff][1] }); await p.waitForTimeout(900);
      const b = await rows(p); expect.equal(b.bad.length, 0, `lần ${k + 1}: chữ nằm ngoài trang ${b.bad.slice(0, 3)}`); expect.equal(b.n, a.n, 'số trang');
    }
    await ctx.close();
  }

  step('Số đề mục, số danh sách ở màn trong và điện thoại đúng chỗ như máy tính');
  const nums = async (ff) => { const { ctx, p } = await start(ff); await open(p, F.num); const r = await p.evaluate((h) => { const s = document.querySelector(h + '.body-sec > .sheet').getBoundingClientRect(), z = s.width / 793.7, g = document.createRange(); return [...document.querySelectorAll(h + '.body-ed :is(h1,h2,h3,h4,p,li)')].map((e) => { g.selectNodeContents(e); const c = getComputedStyle(e, '::before'), q = g.getClientRects()[0]; return [Math.round(((q?.left ?? s.left) - s.left) / z), Math.round((e.getBoundingClientRect().left - s.left) / z), c.content, c.marginLeft, c.width, c.fontWeight].join('|'); }); }, H); await ctx.close(); return r; };
  const pc = await nums('pc'); expect.ok(pc.some((x) => /counter|"/.test(x)), 'có số tự động');
  for (const ff of ['tablet', 'phone']) { const m = await nums(ff), bad = pc.map((x, i) => { const a = x.split('|'), b = (m[i] ?? '').split('|'); return a.every((v, k) => v === b[k] || Math.abs(parseFloat(v) - parseFloat(b[k])) <= 1.01) ? '' : `${x} → ${m[i]}`; }).filter(Boolean); expect.equal(bad.length, 0, `${ff}: ${bad.slice(0, 3).join(' ; ')}`); }

  for (const ff of ['tablet', 'phone']) {
    step(ff + ': Sheet cố định hàng và cột, vuốt ngón tay – phần cố định đứng yên, phần còn lại chạy');
    const { ctx, p } = await start(ff); await open(p, F.frz); const go = await touch(ctx, p);
    const at = (a) => p.evaluate(([h, a]) => { const r = document.querySelector(`${h}td[data-a="${a}"]`)?.getBoundingClientRect(); return r ? [Math.round(r.left), Math.round(r.top)] : null; }, [H, a]);
    const a0 = await at('A5'), sc = await p.locator(H + '.sheet-scroll').boundingBox(), x = sc.x + sc.width - 40, y = sc.y + sc.height - 80;
    await go([x, y, 0, -250]); const a1 = await at('A5'); expect.equal(String(a1), String(a0), 'hàng cố định đứng yên khi vuốt dọc');
    await go([x, y, -220, 0]); expect.equal(String(await at('A5')), String(a0), 'cột cố định đứng yên khi vuốt ngang');
    const s = await p.evaluate((h) => { const e = document.querySelector(h + '.sheet-scroll'); return [e.scrollLeft, e.scrollTop]; }, H); expect.ok(s[0] > 80 && s[1] > 80, 'lưới có cuộn cả hai chiều: ' + s);
    await ctx.close();
  }

  for (const ff of ['tablet', 'phone']) {
    step(ff + ': Slide – ô ghi chú không bị nút nào che');
    const { ctx, p } = await start(ff, '#slide'); await p.waitForSelector('.thumb'); await p.waitForTimeout(600);
    const r = await p.evaluate(() => { const e = [...document.querySelectorAll('.notes, .notes-in, textarea')].find((x) => x.offsetParent && /ghi chú/i.test((x.placeholder ?? '') + (x.getAttribute('aria-label') ?? '') + x.className + 'notes')); if (!e) return null; const b = e.getBoundingClientRect(); const bad = []; for (const fx of [0.03, 0.25, 0.5, 0.75, 0.97]) for (const fy of [0.2, 0.5, 0.8]) { const t = document.elementFromPoint(b.left + b.width * fx, b.top + b.height * fy); if (!t || !(e === t || e.contains(t))) bad.push([fx, fy, t?.className]); } return { w: b.width, h: b.height, bad }; });
    if (ff === 'tablet') expect.ok(r, 'màn trong có ô ghi chú');
    if (r) expect.equal(r.bad.length, 0, 'ô ghi chú bị che: ' + JSON.stringify(r.bad.slice(0, 4)));
    await ctx.close();
  }

  step('DeX: hàng thẻ lệnh ở mọi bề rộng cửa sổ – không nút nào đè nút nào, Nhận xét bấm được');
  const ctx = await browser.newContext({ viewport: { width: 1600, height: 900 }, hasTouch: true });
  await ctx.addInitScript(() => { window.__poMobile = true; window.PoAndroid = { print() {}, takeIntentUri: () => null, isDesktopMode: () => true, density: () => 1 }; });
  const p = await ctx.newPage();
  for (const app of ['writer', 'sheet', 'slide']) {
    await p.goto('about:blank'); await p.goto(baseURL + '#' + app); await p.waitForSelector('.titlebar, nav.tabs'); await p.waitForTimeout(700);
    for (const w of [1000, 1100, 1200, 1245, 1300, 1366, 1440, 1536, 1600, 1700, 1720, 1920]) {
      await p.setViewportSize({ width: w, height: 900 }); await p.waitForTimeout(120);
      const bad = await p.evaluate(() => { const o = []; const t = document.querySelector('nav.tabs').getBoundingClientRect(); for (const b of document.querySelectorAll('button, input')) { const r = b.getBoundingClientRect(); if (!r.width || r.top < t.top - 4 || r.bottom > t.bottom + 4 || !b.checkVisibility({ visibilityProperty: true, opacityProperty: true })) continue; if (r.right > innerWidth + 1) { o.push('ra ngoài: ' + (b.title || b.textContent)); continue; } const e = document.elementFromPoint(r.left + r.width / 2, r.top + r.height / 2); if (e && !b.contains(e) && !e.contains(b)) o.push(`${b.title || b.textContent || b.placeholder} bị ${e.className || e.tagName} che`); } return o; });
      expect.equal(bad.length, 0, `${app} ${w}: ${bad.slice(0, 3).join('; ')}`);
    }
  }
  await ctx.close();
};
