/* 28/12/2026 19:14 (C14) – nguyên tắc: nút trên Ribbon đã hiện là đứng yên, không nhảy chỗ, không mất chữ.
   1) Mọi thẻ của ba ứng dụng ở mọi bề rộng, từ cửa sổ hẹp tới màn hình 4K: chữ trên nút hiện đủ, nút không đè nhau, không tràn khỏi nhóm.
   2) Đưa con trỏ sang chỗ khác, rê chuột, bật tắt lệnh, gõ chữ: mọi nút giữ nguyên vị trí và kích thước. */
const { join } = require('node:path');
const APPS = {
  writer: { file: 'sample1.docx', ready: '.body-ed h1.title', ctx: ['.body-ed td', '.body-ed img'], spots: ['.body-ed h1', '.body-ed p >> nth=2', '.body-ed li', '.body-ed p >> nth=6', '.body-ed h2'] },
  sheet: { file: 'sample1.xlsx', ready: 'td[data-a="A1"]', ctx: ['.sh-pic', '.sh-chart'], spots: ['td[data-a="A1"]', 'td[data-a="B3"]', 'td[data-a="C5"]', 'td[data-a="D9"]', 'td[data-a="A2"]'] },
  slide: { file: 'sample1.pptx', ready: '.thumb', ctx: ['.slide-stage .shape', '.slide-stage table'], spots: ['.thumb >> nth=1', '.thumb >> nth=2', '.thumb >> nth=0'] },
};
const WIDTHS = [1024, 1180, 1280, 1366, 1536, 1920, 2560, 3840];
module.exports = async ({ page, baseURL, expect, step, fixtures }) => {
  const errors = []; page.on('pageerror', (e) => errors.push(e.message));
  /** chữ bị cắt, nút đè nhau hoặc tràn khỏi nhóm trên thẻ đang mở */
  const flaws = (where) => page.evaluate((where) => {
    const out = [], rb = [...document.querySelectorAll('.ribbon')].find((r) => r.offsetParent); if (!rb) return [`${where}: không có Ribbon`];
    const R = document.createRange(), name = (b) => (b.getAttribute('aria-label') || b.textContent || b.title || '').trim().slice(0, 40);
    for (const g of rb.querySelectorAll('.rb-group')) {
      const bb = g.querySelector('.rb-gbody').getBoundingClientRect(), G = g.getBoundingClientRect(), at = `${where} › ${g.querySelector('.rb-glabel').textContent.trim()}`;
      for (const l of g.querySelectorAll('.rb-label, .rb-glabel, .rb-step-l, .rb-sel-l > span')) {
        if (!l.offsetParent || !l.textContent.trim()) continue;
        R.selectNodeContents(l); const t = R.getBoundingClientRect(), box = l.classList.contains('rb-glabel') ? G : l.getBoundingClientRect(), cs = getComputedStyle(l);
        if (t.width > box.width + 0.6 || (cs.overflowY !== 'visible' && t.height > box.height + 2)) out.push(`${at}: "${l.textContent.trim()}" bị cắt chữ`);
      }
      for (const s of g.querySelectorAll('.gal-item')) { const x = s.firstElementChild; if (x && x.tagName === 'SPAN' && x.textContent === s.textContent && x.scrollWidth > s.clientWidth && !s.title) out.push(`${at}: mẫu "${s.textContent}" bị cắt mà không có gợi ý`); }
      const bs = [...g.querySelectorAll('.rb-btn, .rb-caret, .rb-select, .rb-input, .rb-step, .rb-gal-wrap')].filter((b) => b.offsetParent && !b.closest('.rb-gal-wrap .gal-item')), q = bs.map((b) => b.getBoundingClientRect());
      q.forEach((r, i) => {
        if (r.bottom > bb.bottom + 1 || r.right > G.right + 1 || r.left < G.left - 1) out.push(`${at}: "${name(bs[i])}" tràn khỏi nhóm`);
        for (let j = 0; j < i; j++) { const o = q[j]; if (!bs[i].contains(bs[j]) && !bs[j].contains(bs[i]) && Math.min(r.right, o.right) - Math.max(r.left, o.left) > 1 && Math.min(r.bottom, o.bottom) - Math.max(r.top, o.top) > 1) out.push(`${at}: "${name(bs[i])}" đè lên "${name(bs[j])}"`); }
      });
    }
    return out;
  }, where);
  /** vị trí, kích thước từng nút trên thẻ đang mở */
  const spots = () => page.evaluate(() => { const rb = [...document.querySelectorAll('.ribbon')].find((r) => r.offsetParent), o = [`cao ${rb.offsetHeight}`, `cuộn ${rb.scrollLeft}`]; rb.querySelectorAll('.rb-btn, .rb-select, .rb-input, .rb-step, .rb-gallery, .rb-launch').forEach((b) => { const r = b.getBoundingClientRect(); o.push(`${(b.getAttribute('aria-label') || b.querySelector('.rb-label')?.textContent || b.title || b.classList[0]).slice(0, 30)} @${Math.round(r.left)},${Math.round(r.top)} ${Math.round(r.width)}×${Math.round(r.height)}`); }); return o; });
  const bad = new Set(), moved = new Set();
  const tabNames = (ctx = true) => page.$$eval('nav.tabs button.tab', (bs, ctx) => bs.filter((b) => b.offsetParent && (ctx || !b.classList.contains('ctx'))).map((b) => b.textContent.trim()).filter((t) => t !== 'Tệp' && t !== 'File'), ctx);
  const go = async (t) => { await page.locator(`nav.tabs button.tab:text-is("${t}")`).locator('visible=true').first().click(); await page.waitForTimeout(50); };
  for (const app of Object.keys(APPS)) {
    const A = APPS[app];
    await page.setViewportSize({ width: 1920, height: 900 }); await page.goto('about:blank'); await page.goto(baseURL);
    const [ch] = await Promise.all([page.waitForEvent('filechooser'), page.click('button.launch.open')]); await ch.setFiles(join(fixtures, A.file)); await page.waitForSelector(A.ready, { timeout: 15000 }); await page.waitForTimeout(500);
    await page.addStyleTag({ content: '.phong-rong .ribbon :is(.rb-label, .rb-glabel, .rb-step-l) { letter-spacing: 0.5px; }' }); // giả phông của máy khác rộng hơn
    step(`${app}: chữ trên nút đủ, không đè nhau từ ${WIDTHS[0]} đến ${WIDTHS[WIDTHS.length - 1]} điểm`);
    const seen = new Set();
    for (const c of [null, ...A.ctx]) {
      if (c) { await page.setViewportSize({ width: 1920, height: 900 }); const el = page.locator(c).first(); if (!(await el.count())) continue; await el.scrollIntoViewIfNeeded(); await el.click(); await page.waitForTimeout(200); }
      for (const t of await tabNames()) { if (seen.has(t) || !(await tabNames()).includes(t)) continue; seen.add(t); await page.setViewportSize({ width: 1920, height: 900 }); await go(t); for (const w of WIDTHS) { await page.setViewportSize({ width: w, height: 900 }); await page.waitForTimeout(60); (await flaws(`${app} ${w} › ${t}`)).forEach((x) => bad.add(x)); }
        await page.evaluate(() => document.documentElement.classList.add('phong-rong')); (await flaws(`${app} phông rộng › ${t}`)).forEach((x) => bad.add(x)); await page.evaluate(() => document.documentElement.classList.remove('phong-rong')); }
      await page.keyboard.press('Escape');
    }
    step(`${app}: đổi chỗ con trỏ, rê chuột, bật tắt lệnh thì nút đứng yên`);
    await page.setViewportSize({ width: 1920, height: 900 }); await page.locator(A.spots[0]).first().click(); await page.waitForTimeout(150);
    const base = await tabNames(false); // thẻ ngữ cảnh tự ẩn hiện theo chỗ bấm, không xét ở phần này
    for (const w of [1366, 1920]) {
      await page.setViewportSize({ width: w, height: 900 });
      for (const t of base) {
        await page.locator(A.spots[0]).first().click(); if (!(await tabNames()).includes(t)) continue; await go(t); await page.waitForTimeout(120); const ref = await spots();
        const same = async (why) => { await page.waitForTimeout(60); const now = await spots(), d = now.filter((x, i) => x !== ref[i]); if (now.length !== ref.length || d.length) moved.add(`${app} ${w} › ${t}, ${why}: ${d.length} nút đổi, vd. ${d[0]} (trước: ${ref[now.indexOf(d[0])]})`); };
        for (const s of A.spots) { const l = page.locator(s).first(); if (!(await l.count())) continue; await l.scrollIntoViewIfNeeded(); await l.click(); if (await page.evaluate((t) => [...document.querySelectorAll('nav.tabs button.tab.on, nav.tabs button.tab.active, nav.tabs button.tab[aria-selected="true"]')].some((b) => b.offsetParent && b.textContent.trim() === t), t)) await same('con trỏ ở ' + s); else await go(t); }
        const rb = await page.locator('.ribbon >> visible=true').first().boundingBox(); for (let x = 20; x < w; x += 90) await page.mouse.move(x, rb.y + (x % 180 < 90 ? 20 : 50)); await same('rê chuột');
      }
      await go(base[0]); const ref = await spots();
      if (app !== 'slide') { await page.locator(A.spots[1]).first().click(); for (const k of ['b', 'i', 'u']) await page.keyboard.press('ControlOrMeta+' + k); await page.waitForTimeout(150); const now = await spots(); if (String(now) !== String(ref)) moved.add(`${app} ${w}: bật Đậm, Nghiêng, Gạch chân làm nút đổi chỗ: ${now.filter((x, i) => x !== ref[i]).slice(0, 2)}`); }
    }
  }
  if (process.env.LIST) console.log([...bad, ...moved].join('\n'));
  expect.deepEqual([...bad].slice(0, 15), []); expect.deepEqual([...moved].slice(0, 15), []); expect.deepEqual(errors, []);
};
