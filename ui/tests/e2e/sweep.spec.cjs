/* Đợt 5: duyệt tự động MỌI lệnh trên Ribbon (kể cả menu thả xuống, thư viện, nút mở hộp thoại) và menu chuột phải
   của ba ứng dụng. Ghi nhận: lệnh còn báo "sẽ có trong bản dựng sau" (chỉ chấp nhận khi nhãn ghi (P2)/(P3)/bản cài đặt),
   hộp thoại/menu không đóng được bằng Esc, lỗi JavaScript, nút không bấm được. Báo cáo: tests/out/e2e/sweep-report.{json,md}. */
const { join } = require('node:path');
const { writeFileSync } = require('node:fs');
const APPS = {
  writer: { file: 'sample1.docx', ready: '.body-ed h1.title', ctx: ['.body-ed p', '.body-ed td', '.body-ed img'] },
  sheet: { file: 'sample1.xlsx', ready: 'td[data-a="A1"]', ctx: ['td[data-a="B2"]', '.sheet-tabs button', 'th:not(:empty):not(.hidc)'] },
  slide: { file: 'sample1.pptx', ready: '.thumb', ctx: ['.thumb', '.slide-stage'] },
};
const ALLOWED = /\(P[23]\)|bản cài đặt/;
module.exports = async ({ page, ctx, baseURL, expect, step, fixtures, out }) => {
  await ctx.addInitScript(() => {
    // ghi lại mọi thông báo nổi; chặn cửa sổ mới / in thật
    window.__toasts = [];
    new MutationObserver((ms) => ms.forEach((m) => m.addedNodes.forEach((n) => { if (n.nodeType === 1 && n.classList.contains('toast')) window.__toasts.push(n.textContent || ''); }))).observe(document, { childList: true, subtree: true });
    window.open = () => ({ closed: false, focus() {}, close() {}, document: { write() {}, close() {} } });
    window.print = () => {};
  });
  page.on('dialog', (d) => (d.type() === 'beforeunload' ? d.accept() : d.dismiss()).catch(() => {}));
  let cur = '';
  const errors = [];
  page.on('pageerror', (e) => errors.push({ where: cur, msg: e.message }));
  page.on('console', (m) => { if (m.type() === 'error' && !/multiple 'beforeunload' confirmation/.test(m.text())) errors.push({ where: cur, msg: m.text() }); });
  const report = { apps: {}, soon: [], stuck: [], clickFail: [], errors };
  const openApp = async (app) => {
    await page.goto(baseURL); await page.reload();
    const [chooser] = await Promise.all([page.waitForEvent('filechooser'), page.click('button.launch.open')]);
    await chooser.setFiles(join(fixtures, APPS[app].file));
    await page.waitForSelector(APPS[app].ready, { timeout: 15000 });
    await page.waitForTimeout(150);
  };
  const settle = async () => {
    for (let k = 0; k < 6; k++) {
      const open = await page.evaluate(() => !!document.querySelector('.dlg-backdrop, [role="menu"], .backstage, .slideshow, .show-root'));
      if (!open) break;
      await page.keyboard.press('Escape'); await page.waitForTimeout(50);
    }
    return page.evaluate(() => ({ dlg: !!document.querySelector('.dlg-backdrop'), menu: !!document.querySelector('[role="menu"]'), chrome: !!document.querySelector('nav.tabs') }));
  };
  const toasts = async () => page.evaluate(() => window.__toasts.splice(0));
  const note = async (where) => {
    const st = await settle();
    for (const t of await toasts()) if (/bản dựng sau/.test(t)) report.soon.push({ where, text: t, allowed: ALLOWED.test(t) });
    if (st.dlg || st.menu) report.stuck.push({ where, ...st });
    return st;
  };
  const MENU_ITEMS = '[role="menu"] [role="menuitem"]:not([disabled])';
  const labelOf = async (el) => ((await el.getAttribute('title')) || (await el.getAttribute('aria-label')) || (await el.textContent()) || '').trim().slice(0, 60);
  /** Bấm lần lượt các nút khớp selector; nút mở menu thì duyệt từng mục menu (mở lại menu trước mỗi mục). */
  const clickAll = async (where, selectorBtn, reopen, ensureTab) => {
    const labels = await page.$$eval(selectorBtn, (bs) => bs.map((b) => (b.getAttribute('title') || b.getAttribute('aria-label') || b.textContent || '').trim().slice(0, 60)));
    let count = 0;
    /** tìm lại nút thứ i theo nhãn đã ghi (ribbon có thể đổi tab/đổi nút sau một lệnh) */
    const find = async (i) => {
      for (let attempt = 0; attempt < 2; attempt++) {
        await ensureTab();
        const btns = await page.$$(selectorBtn);
        if (btns[i] && (await labelOf(btns[i])) === labels[i]) return btns[i];
        for (const b of btns) if ((await labelOf(b)) === labels[i]) return b;
        await reopen();
      }
      return null;
    };
    for (let i = 0; i < labels.length; i++) {
      const label = labels[i];
      cur = `${where} › ${label}`;
      const btn = await find(i);
      if (!btn) { report.clickFail.push({ where: cur, msg: 'không tìm lại được nút' }); continue; }
      try { await btn.click({ timeout: 1500, force: true }); count++; } catch (e) { report.clickFail.push({ where: cur, msg: e.message.split('\n')[0] }); continue; }
      await page.waitForTimeout(40);
      const menuN = await page.$$eval(MENU_ITEMS, (m) => m.length);
      if (!menuN) { const st = await note(cur); if (!st.chrome) await reopen(); continue; }
      for (let j = 0; j < menuN; j++) {
        const items = await page.$$(MENU_ITEMS);
        if (j >= items.length) break;
        cur = `${where} › ${label} › ${await labelOf(items[j])}`;
        try { await items[j].click({ timeout: 1500, force: true }); count++; } catch (e) { report.clickFail.push({ where: cur, msg: e.message.split('\n')[0] }); }
        await page.waitForTimeout(40);
        const st = await note(cur);
        if (!st.chrome) await reopen();
        if (j + 1 < menuN) {
          const again = await find(i); if (!again) break;
          try { await again.click({ timeout: 1500, force: true }); } catch { break; }
          await page.waitForTimeout(40);
          if (!(await page.$('[role="menu"]'))) break;
        }
      }
      await settle();
    }
    return count;
  };
  for (const app of Object.keys(APPS)) {
    step(`duyệt ${app}`);
    await openApp(app);
    const tabs = await page.$$eval('nav.tabs button.tab:not(.file)', (b) => b.map((x) => x.textContent.trim()));
    const stat = { tabs: {}, ctx: {}, total: 0 };
    for (const tab of tabs) {
      const ensureTab = async () => {
        const on = await page.$eval('nav.tabs button.tab.on', (b) => b.textContent.trim()).catch(() => '');
        if (on !== tab) { await page.click(`nav.tabs button.tab:text-is("${tab}")`).catch(() => {}); await page.waitForTimeout(60); }
      };
      const reopen = async () => { await openApp(app); await ensureTab(); };
      await reopen();
      const c = await clickAll(`${app} › ${tab}`, '.ribbon button:not([disabled])', reopen, ensureTab);
      stat.tabs[tab] = c; stat.total += c;
    }
    // menu chuột phải
    await openApp(app);
    for (const sel of APPS[app].ctx) {
      const el = await page.$(sel); if (!el) { stat.ctx[sel] = 'không có mục tiêu'; continue; }
      await el.click({ button: 'right', force: true }); await page.waitForTimeout(60);
      const n = await page.$$eval(MENU_ITEMS, (m) => m.length);
      let c = 0;
      for (let j = 0; j < n; j++) {
        const items = await page.$$(MENU_ITEMS); if (j >= items.length) break;
        cur = `${app} › chuột phải ${sel} › ${await labelOf(items[j])}`;
        try { await items[j].click({ timeout: 1500, force: true }); c++; } catch (e) { report.clickFail.push({ where: cur, msg: e.message.split('\n')[0] }); }
        await page.waitForTimeout(40);
        const st = await note(cur);
        if (!st.chrome) await openApp(app);
        if (j + 1 < n) { const again = await page.$(sel); if (!again) break; await again.click({ button: 'right', force: true }); await page.waitForTimeout(60); if (!(await page.$('[role="menu"]'))) break; }
      }
      await settle();
      stat.ctx[sel] = c; stat.total += c;
    }
    report.apps[app] = stat;
  }
  const bad = report.soon.filter((s) => !s.allowed);
  const md = [
    '# Báo cáo duyệt lệnh (Đợt 5)', '',
    ...Object.entries(report.apps).map(([a, s]) => `- **${a}**: ${s.total} lượt bấm · theo tab: ${Object.entries(s.tabs).map(([k, v]) => `${k} ${v}`).join(', ')} · chuột phải: ${Object.entries(s.ctx).map(([k, v]) => `${k} ${v}`).join(', ')}`),
    '', `## Lệnh còn "bản dựng sau" (${report.soon.length}; ngoài phạm vi P1 được chấp nhận: ${report.soon.length - bad.length})`,
    ...report.soon.map((s) => `- ${s.allowed ? '✓' : '✗'} ${s.where}: ${s.text}`),
    '', `## Hộp thoại/menu không đóng được (${report.stuck.length})`, ...report.stuck.map((s) => `- ${s.where}`),
    '', `## Lỗi JavaScript (${errors.length})`, ...errors.slice(0, 50).map((e) => `- ${e.where}: ${e.msg}`),
    '', `## Nút không bấm được (${report.clickFail.length})`, ...report.clickFail.map((e) => `- ${e.where}: ${e.msg}`),
  ].join('\n');
  writeFileSync(join(out, 'sweep-report.json'), JSON.stringify(report, null, 1));
  writeFileSync(join(out, 'sweep-report.md'), md);
  step(`tổng ${Object.values(report.apps).reduce((a, s) => a + s.total, 0)} lượt bấm; bản dựng sau: ${report.soon.length} (không hợp lệ ${bad.length}); kẹt: ${report.stuck.length}; lỗi JS: ${errors.length}; không bấm được: ${report.clickFail.length}`);
  expect.deepEqual(bad.map((b) => b.where + ': ' + b.text), []);
  expect.deepEqual(report.stuck.map((s) => s.where), []);
  expect.deepEqual(errors.map((e) => e.where + ': ' + e.msg).slice(0, 10), []);
};
