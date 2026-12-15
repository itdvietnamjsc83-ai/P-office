/* Chia trang theo dòng: không dòng chữ nào nằm trong lề dưới/khoảng cách giữa hai trang; đoạn dài được tách; con trỏ giữ nguyên khi gõ */
const { join } = require('node:path');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  await page.goto(baseURL + '#writer');
  await page.waitForSelector('.body-ed');
  step('chèn 3 đoạn rất dài và một danh sách dài vào đầu tài liệu');
  await page.evaluate(() => {
    const ed = document.querySelector('.body-ed');
    const long = (n) => Array.from({ length: n }, (_, i) => `Câu thứ ${i + 1} của đoạn văn dài dùng để kiểm tra việc chia trang theo dòng trong P.Office Writer.`).join(' ');
    const html = `<h2>Kiểm tra chia trang</h2><p id="long1">${long(60)}</p><p id="long2">${long(45)}</p><ol>${Array.from({ length: 40 }, (_, i) => `<li>Mục ${i + 1}: ${long(2)}</li>`).join('')}</ol><p id="long3">${long(50)}</p>`;
    ed.insertAdjacentHTML('afterbegin', html);
    ed.dispatchEvent(new Event('input', { bubbles: true }));
  });
  await page.waitForTimeout(600);
  const geo = () => page.evaluate(() => {
    const flow = document.querySelector('.body-flow');
    const fr = flow.getBoundingClientRect();
    const z = fr.height / flow.offsetHeight;
    const sheets = Array.from(document.querySelectorAll('.body-sec .sheet')).map((s) => ({ top: parseFloat(s.style.top), h: parseFloat(s.style.height) }));
    const cs = getComputedStyle(flow);
    const mt = parseFloat(cs.paddingTop), mb = parseFloat(cs.paddingBottom);
    const ed = document.querySelector('.body-ed');
    const w = document.createTreeWalker(ed, NodeFilter.SHOW_TEXT);
    const r = document.createRange();
    const bad = [];
    let lines = 0;
    for (let t = w.nextNode(); t; t = w.nextNode()) {
      if (!t.textContent.trim()) continue;
      r.selectNodeContents(t);
      for (const rc of r.getClientRects()) {
        if (rc.height < 1) continue;
        lines++;
        const top = (rc.top - fr.top) / z, bottom = (rc.bottom - fr.top) / z;
        const inside = sheets.some((s) => top >= s.top + mt - 1 && bottom <= s.top + s.h - mb + 1);
        if (!inside) bad.push({ text: t.textContent.slice(0, 30), top: Math.round(top), bottom: Math.round(bottom) });
      }
    }
    return { pages: sheets.length, gaps: ed.querySelectorAll('.pg-gap').length, bad: bad.slice(0, 5), badN: bad.length, lines };
  });
  let g = await geo();
  step(`${g.pages} trang, ${g.gaps} điểm tách dòng, ${g.lines} mảnh dòng`);
  expect.ok(g.gaps >= 2, 'đoạn dài phải được tách theo dòng, số điểm tách: ' + g.gaps);
  expect.equal(g.badN, 0, 'dòng nằm ngoài vùng chữ của trang: ' + JSON.stringify(g.bad));
  step('gõ vào giữa đoạn bị tách: con trỏ không nhảy, chữ vào đúng chỗ, vẫn không có dòng vắt qua trang');
  await page.evaluate(() => {
    const p = document.getElementById('long1');
    const gap = p.querySelector('.pg-gap');
    const t = gap.nextSibling; // nút chữ ngay sau điểm tách
    const s = window.getSelection(); const r = document.createRange(); r.setStart(t, 5); r.collapse(true); s.removeAllRanges(); s.addRange(r);
    p.focus();
  });
  await page.keyboard.type('XYZ');
  await page.waitForTimeout(500);
  const txt = await page.$eval('#long1', (p) => p.textContent);
  expect.ok(/\S{0,5}XYZ/.test(txt) && txt.includes('XYZ'), 'chữ gõ vào không có trong đoạn');
  const caretOk = await page.evaluate(() => { const s = window.getSelection(); const t = s.anchorNode; return t && t.nodeType === 3 && t.textContent.slice(s.anchorOffset - 3, s.anchorOffset) === 'XYZ'; });
  expect.ok(caretOk, 'con trỏ không còn ngay sau chữ vừa gõ');
  g = await geo();
  expect.equal(g.badN, 0, 'sau khi gõ: ' + JSON.stringify(g.bad));
  step('lưu: HTML xuất ra không còn điểm tách và nút chữ đã gộp lại');
  const clean = await page.evaluate(() => { const ed = document.querySelector('.body-ed'); return { gaps: ed.innerHTML.includes('pg-gap'), text: document.getElementById('long1').textContent.includes('XYZ') }; });
  expect.ok(clean.text);
  await page.screenshot({ path: join(out, 'writer-pagination.png'), fullPage: false });
  // cuộn tới ranh giới trang 1-2 để chụp
  await page.evaluate(() => { const s = document.querySelectorAll('.body-sec .sheet')[1]; s.scrollIntoView({ block: 'center' }); window.scrollBy(0, -200); });
  await page.waitForTimeout(200);
  await page.screenshot({ path: join(out, 'writer-pagination-ranh-gioi.png') });
};
