/* Góp ý 26/12/2026 (tệp BCĐXCT): Heading 3 nối danh sách căn số phải, nhưng mục 3.1, 3.2 tự đặt danh sách căn số trái
   → số phải bắt đầu ở lề trái như Word, không bị đẩy ra ngoài lề. Tệp: fixtures/make_heading_numjc_docx.py */
const { join } = require('node:path');
const { execFileSync } = require('node:child_process');
module.exports = async ({ page, baseURL, expect, step, out, fixtures }) => {
  const f = join(out, 'heading-numjc.docx');
  execFileSync('python3', ['-I', join(fixtures, 'make_heading_numjc_docx.py'), f]);
  for (const q of ['', '?ff=tablet', '?ff=phone']) {
    step(`Vị trí số đề mục ${q || 'bản máy tính'}`);
    await page.goto(baseURL + q);
    const [ch] = await Promise.all([page.waitForEvent('filechooser'), page.click('button.launch.open')]);
    await ch.setFiles(f);
    await page.waitForSelector('.doc-host:not([hidden]) .body-ed h3[data-sn]');
    await page.waitForTimeout(800);
    const r = await page.$$eval('.doc-host:not([hidden]) .body-ed h3', (hs) => {
      const d = hs[0].closest('.doc'), z = d.getBoundingClientRect().width / d.offsetWidth || 1, L = hs[0].closest('.body-ed').getBoundingClientRect().left;
      return hs.map((h) => { const g = document.createRange(); g.selectNodeContents(h); const b = getComputedStyle(h, '::before'); return { sn: h.dataset.sn, w: parseFloat(b.width), jc: b.justifyContent, disp: b.display, ti: parseFloat(getComputedStyle(h).textIndent) + parseFloat(getComputedStyle(h).marginLeft), text: (g.getClientRects()[0].left - L) / z }; });
    });
    const own = r.filter((x) => /^3\./.test(x.sn));
    expect.deepEqual(own.map((x) => x.sn), ['3.1.', '3.2.']);
    for (const x of own) {
      expect.ok(x.disp === 'inline-block' && Math.abs(x.w - 48) < 1.5, `${x.sn} căn trái, ô số rộng bằng thụt treo 36 pt: ${JSON.stringify(x)}`);
      expect.ok(Math.abs(x.ti) < 1 && Math.abs(x.text - 48) < 2, `${x.sn} bắt đầu ở lề trái, chữ ở 36 pt: ${JSON.stringify(x)}`);
    }
    const st = r.find((x) => x.sn && !/^3\./.test(x.sn));
    if (st) expect.ok(/end$/.test(st.jc) && st.w === 0, 'đề mục theo kiểu vẫn căn số phải: ' + JSON.stringify(st));
  }
};
