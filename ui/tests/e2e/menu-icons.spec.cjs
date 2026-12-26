/* Mọi mục menu thả xuống / chuột phải của Writer và Slide đều có biểu tượng minh họa (góp ý chạy thử 1.0.0:
   "bổ sung biểu tượng cho dễ hình dung"). Sheet: trừ danh sách hàm trong tab Công thức (như Excel). */
const { join } = require('node:path');
const APPS = {
  writer: { file: 'sample1.docx', ready: '.body-ed h1.title', ctx: ['.body-ed p', '.body-ed td', '.body-ed img'], ctxTabs: ['.body-ed td', '.body-ed img'] },
  sheet: { file: 'sample1.xlsx', ready: 'td[data-a="A1"]', ctx: ['td[data-a="B2"]', '.sheet-tabs button', 'th:not(:empty)'], ctxTabs: [] },
  slide: { file: 'sample1.pptx', ready: '.thumb', ctx: ['.thumb', '.slide-stage'], ctxTabs: [] },
};
module.exports = async ({ page, baseURL, expect, step, fixtures }) => {
  const openApp = async (app) => {
    await page.goto(baseURL); await page.reload();
    const [ch] = await Promise.all([page.waitForEvent('filechooser'), page.click('button.launch.open')]);
    await ch.setFiles(join(fixtures, APPS[app].file));
    await page.waitForSelector(APPS[app].ready, { timeout: 15000 }); await page.waitForTimeout(150);
  };
  const grab = () => page.evaluate(() => Array.from(document.querySelectorAll('[role="menu"] > .pm-item')).map((el) => ({
    lab: (el.querySelector('.pm-label,.pm-title,.pm-cap')?.textContent || el.textContent || '').trim(),
    ico: el.classList.contains('has-prev') || el.classList.contains('rich') || !!el.querySelector('.has-ico'),
  })));
  const auditTabs = async (app, skipTabs, miss, total) => {
    const tabs = await page.$$eval('nav.tabs button.tab:not(.file)', (b) => b.map((x) => x.textContent.trim()));
    for (const tab of tabs.filter((t) => !skipTabs.includes(t))) {
      await page.click(`nav.tabs button.tab:text-is("${tab}")`).catch(() => {}); await page.waitForTimeout(60);
      const n = await page.$$eval('.ribbon .rb-caret, .ribbon .has-menu', (x) => x.length);
      for (let i = 0; i < n; i++) {
        const btns = await page.$$('.ribbon .rb-caret, .ribbon .has-menu'); if (!btns[i]) break;
        const t = (await btns[i].getAttribute('title')) || '';
        try { await btns[i].click({ force: true, timeout: 1000 }); } catch { continue; }
        await page.waitForTimeout(50);
        for (const it of await grab()) {
          total.n++;
          if (!it.ico && !(app === 'sheet' && tab === 'Công thức')) miss.push(`${app} › ${tab} › ${t} › ${it.lab}`);
        }
        await page.keyboard.press('Escape'); await page.waitForTimeout(20);
      }
    }
    return tabs;
  };
  const report = [];
  for (const app of Object.keys(APPS)) {
    step(`menu ${app}`);
    await openApp(app);
    const miss = [], total = { n: 0 };
    const tabs = await auditTabs(app, [], miss, total);
    for (const sel of APPS[app].ctxTabs) {
      const el = await page.$(sel); if (!el) continue;
      await el.scrollIntoViewIfNeeded().catch(() => {}); await el.click({ force: true }).catch(() => {}); await page.waitForTimeout(120);
      await auditTabs(app, tabs, miss, total);
      await openApp(app);
    }
    for (const sel of APPS[app].ctx) {
      const el = await page.$(sel); if (!el) continue;
      await el.scrollIntoViewIfNeeded().catch(() => {});
      await el.click({ button: 'right', force: true }); await page.waitForTimeout(80);
      for (const it of await grab()) { total.n++; if (!it.ico) miss.push(`${app} › chuột phải ${sel} › ${it.lab}`); }
      await page.keyboard.press('Escape');
    }
    step(`${app}: ${total.n} mục menu, thiếu biểu tượng ${miss.length}`);
    report.push(...miss);
  }
  expect.deepEqual(report, []);
};
