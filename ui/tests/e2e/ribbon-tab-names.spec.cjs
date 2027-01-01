/* Góp ý 18/12/2026 ("tên lệnh trên Ribbon không được bị che hoặc cắt chữ") và 27/12/2026: cửa sổ hẹp, có thẻ ngữ cảnh (Bảng, Ảnh…) thì tên thẻ
   Ribbon còn "Trang đ…", "Ch…". Mọi bề rộng cửa sổ: tên thẻ hiện đủ chữ, nút bên phải không bị đẩy khuất (trừ khi hàng thẻ đã chuyển sang cuộn ngang). */
const { join } = require('node:path');
const APPS = {
  writer: { file: 'sample1.docx', ready: '.body-ed h1.title', ctx: '.body-ed td' },
  sheet: { file: 'sample1.xlsx', ready: 'td[data-a="A1"]', ctx: '.sh-chart' },
  slide: { file: 'sample1.pptx', ready: '.thumb', ctx: '.slide-stage .shape' },
};
module.exports = async ({ page, baseURL, expect, step, fixtures }) => {
  const bad = [];
  for (const app of Object.keys(APPS)) {
    step(`${app}: tên thẻ hiện đủ ở mọi bề rộng cửa sổ, có và không có thẻ ngữ cảnh`);
    await page.setViewportSize({ width: 1440, height: 800 });
    await page.goto('about:blank'); await page.goto(baseURL);
    const [ch] = await Promise.all([page.waitForEvent('filechooser'), page.click('button.launch.open')]);
    await ch.setFiles(join(fixtures, APPS[app].file)); await page.waitForSelector(APPS[app].ready, { timeout: 15000 });
    for (const ctx of [false, true]) {
      if (ctx) { await page.setViewportSize({ width: 1440, height: 800 }); const el = await page.$(APPS[app].ctx); if (!el) continue; await el.click(); await page.waitForSelector('nav.tabs .tab.ctx', { timeout: 5000 }); }
      for (const w of [1920, 1600, 1440, 1280, 1180, 1060, 960, 860, 760, 720, 690, 660, 612]) {
        await page.setViewportSize({ width: w, height: 800 }); await page.waitForTimeout(120);
        bad.push(...(await page.evaluate((where) => {
          const nav = [...document.querySelectorAll('nav.tabs.tb-merged')].find((n) => n.offsetParent); if (!nav) return [];
          const out = [...nav.querySelectorAll('.tab')].filter((b) => {
            // thiếu chưa tới 1 px cũng đủ hiện "…" (ảnh góp ý 27/12, cửa sổ nửa màn hình): đo khung chữ thật, không dùng scrollWidth làm tròn
            const r = b.getBoundingClientRect(), g = document.createRange(), cs = getComputedStyle(b); if (!r.width) return false; g.selectNodeContents(b);
            return g.getBoundingClientRect().width > r.width - (parseFloat(cs.paddingLeft) + parseFloat(cs.paddingRight)) * (nav.getBoundingClientRect().width / nav.offsetWidth) + 0.15;
          }).map((b) => `${where}: "${b.textContent}" bị cắt (mức ${nav.dataset.fit ?? 0})`);
          if (nav.dataset.fit !== '4' && nav.scrollWidth > nav.clientWidth + 1) out.push(`${where}: hàng thẻ tràn`);
          return out;
        }, `${app} ${w}px${ctx ? ' có thẻ ngữ cảnh' : ''}`)));
      }
    }
  }
  expect.deepEqual(bad.slice(0, 12), []);
};
