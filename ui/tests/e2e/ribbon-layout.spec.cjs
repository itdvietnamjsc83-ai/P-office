/* Góp ý 10:20 18/12/2026: nhóm "Dữ liệu" (tab Bố trí bảng) có 4 nút nhỏ chồng nhau, nút cuối tràn xuống thước, chữ bị cắt.
   Duyệt mọi tab Ribbon (kể cả tab ngữ cảnh: bảng, ảnh) của ba ứng dụng: mỗi nút phải nằm gọn trong thân nhóm của nó
   (không tràn xuống tên nhóm/thước) và nhãn nút nhỏ không bị cắt "…". */
const { join } = require('node:path');
const APPS = {
  writer: { file: 'sample1.docx', ready: '.body-ed h1.title', ctx: ['.body-ed td', '.body-ed img'] },
  sheet: { file: 'sample1.xlsx', ready: 'td[data-a="A1"]', ctx: ['.sh-pic', '.sh-chart'] },
  slide: { file: 'sample1.pptx', ready: '.thumb', ctx: ['.slide-stage .shape', '.slide-stage table'] },
};
module.exports = async ({ page, baseURL, expect, step, fixtures }) => {
  const bad = [];
  const check = (where) => page.evaluate((where) => {
    const out = [];
    const rb = [...document.querySelectorAll('.ribbon')].find((r) => r.offsetParent);
    if (!rb) return out;
    for (const g of rb.querySelectorAll('.rb-group')) {
      const body = g.querySelector('.rb-gbody'); if (!body) continue;
      const bb = body.getBoundingClientRect();
      const name = (g.querySelector('.rb-glabel')?.textContent || '').trim();
      for (const b of body.querySelectorAll('.rb-btn, .rb-select, .rb-split')) {
        if (!b.offsetParent) continue;
        const r = b.getBoundingClientRect();
        const lab = (b.textContent || b.getAttribute('title') || '').trim().slice(0, 40);
        if (r.bottom > bb.bottom + 1) out.push(`${where} › ${name} › "${lab}": tràn dưới ${Math.round(r.bottom - bb.bottom)}px`);
        const l = b.querySelector('.rb-label');
        if (l && (l.scrollWidth > l.clientWidth + 1 || l.scrollHeight > l.clientHeight + 1)) out.push(`${where} › ${name} › "${lab}": nhãn bị cắt`);
      }
    }
    return out;
  }, where);
  for (const app of Object.keys(APPS)) {
    step(`${app}: mọi tab Ribbon – nút nằm gọn trong nhóm, nhãn không bị cắt`);
    await page.goto('about:blank'); await page.goto(baseURL);
    const [chooser] = await Promise.all([page.waitForEvent('filechooser'), page.click('button.launch.open')]);
    await chooser.setFiles(join(fixtures, APPS[app].file));
    await page.waitForSelector(APPS[app].ready, { timeout: 15000 });
    await page.waitForTimeout(200);
    const seen = new Set();
    for (const ctxSel of [null, ...APPS[app].ctx]) {
      if (ctxSel) { const el = await page.$(ctxSel); if (!el) continue; await el.click(); await page.waitForTimeout(150); }
      const tabs = await page.$$eval('nav.tabs button.tab', (bs) => bs.filter((b) => b.offsetParent).map((b) => b.textContent.trim()));
      for (const t of tabs) {
        if (t === 'Tệp' || seen.has(t)) continue;
        seen.add(t);
        await page.click(`nav.tabs button.tab:text-is("${t}")`);
        await page.waitForTimeout(80);
        bad.push(...(await check(`${app} › ${t}`)));
        await page.keyboard.press('Escape').catch(() => {});
      }
    }
  }
  expect.equal(bad.length, 0, '\n' + bad.join('\n'));
};
