/* Góp ý 26/12/2026 (tệp BCĐXCT trên điện thoại): màn hình mật độ cao vẽ chữ theo phần lẻ điểm ảnh, ascent/descent làm tròn khác máy tính
   → mỗi dòng cao dôi một chút, trang đẩy sớm vài dòng. Cùng một tệp phải ngắt trang đúng một chỗ ở máy tính và điện thoại. */
const { join } = require('node:path');
const { execFileSync } = require('node:child_process');
module.exports = async ({ page, baseURL, expect, step, out, fixtures }) => {
  const f = join(out, 'strut.docx');
  execFileSync('python3', ['-I', join(fixtures, 'make_strut_docx.py'), f]);
  const read = async (p, url) => {
    await p.goto(url);
    const [ch] = await Promise.all([p.waitForEvent('filechooser'), p.click('button.launch.open')]);
    await ch.setFiles(f);
    await p.waitForFunction(() => /Đoạn 120\./.test(document.querySelector('.doc-host:not([hidden]) .body-ed')?.textContent || ''));
    await p.waitForTimeout(1500);
    return p.evaluate(() => {
      const H = document.querySelector('.doc-host:not([hidden])'), sh = [...H.querySelectorAll('.body-sec > .sheet')].map((s) => s.getBoundingClientRect());
      return { stf: H.querySelectorAll('[data-stf]').length, at: [...H.querySelectorAll('.body-ed > p')].map((e) => { const g = document.createRange(); g.selectNodeContents(e); const pg = (y) => sh.findIndex((r) => y >= r.top && y <= r.bottom) + 1, r = [...g.getClientRects()]; return `${pg(r[0].top)}-${pg(r[r.length - 1].top)}`; }) };
    });
  };
  step('Máy tính: ghi lại trang của từng đoạn');
  const a = await read(page, baseURL);
  expect.ok(a.at.length === 120 && +a.at[119].split('-')[1] >= 7, 'tài liệu nhiều trang: ' + a.at[119]);
  const browser = page.context().browser();
  for (const [ff, w, h, dpr] of [['phone', 412, 892, 2.625], ['tablet', 712, 829, 2.5]]) {
    step(`${ff} mật độ ${dpr}: mọi đoạn nằm đúng trang như máy tính`);
    const ctx = await browser.newContext({ viewport: { width: w, height: h }, deviceScaleFactor: dpr, isMobile: true, hasTouch: true, acceptDownloads: true });
    const p = await ctx.newPage();
    const b = await read(p, `${baseURL}?ff=${ff}`);
    const bad = a.at.map((x, i) => (x === b.at[i] ? '' : `đoạn ${i + 1}: ${x} → ${b.at[i]}`)).filter(Boolean);
    expect.equal(bad.length, 0, `lệch trang ${bad.length} đoạn: ${bad.slice(0, 4).join('; ')} (dấu dòng: ${b.stf})`);
    await ctx.close();
  }
};
