/* 26/12/2026 – Mục lục hiện chữ đen như Word dù tệp ghi kiểu ký tự Hyperlink; đổi màu chữ có tác dụng trên mục lục, liên kết và chữ mang kiểu ký tự riêng. */
const { execFileSync } = require('node:child_process');
const { join } = require('node:path');
const { tmpdir } = require('node:os');
const W = require('./lib/wedit.cjs');
module.exports = async ({ page, baseURL, expect, step }) => {
  for (const mode of ['dấu mở trường nằm ở đoạn tiêu đề', 'chỉ còn dòng liên kết']) {
  const f = join(tmpdir(), 'po-mucluc-mau.docx');
  execFileSync('python3', [join(__dirname, '..', 'fixtures', 'make_toc_link.py'), f, ...(mode[0] === 'c' ? ['x'] : [])]);
  step('Tệp ' + mode); await page.goto('about:blank');
  await W.openDocx(page, baseURL, f, /MỤC LỤC/); await W.settle(page);
  const look = (re) => page.evaluate((src) => { const out = []; for (const p of document.querySelectorAll('.body-ed p, .body-ed .toc-row')) { if (!new RegExp(src).test(p.textContent)) continue; const w = document.createTreeWalker(p, 4); for (let n = w.nextNode(); n; n = w.nextNode()) if (/\S/.test(n.data)) { let u = false; for (let e = n.parentElement; e && e !== p.parentElement; e = e.parentElement) u ||= getComputedStyle(e).textDecorationLine.includes('underline'); out.push(getComputedStyle(n.parentElement).color + (u ? ' gạch' : '')); } } return [...new Set(out)].join('|'); }, re);
  const color = async (re, name) => {
    await page.evaluate((src) => { const p = [...document.querySelectorAll('.body-ed p, .body-ed .toc-row')].filter((x) => new RegExp(src).test(x.textContent)); const r = document.createRange(); r.setStart(p[0], 0); const l = p[p.length - 1]; r.setEnd(l, l.childNodes.length); document.querySelector('.body-ed').focus(); const s = getSelection(); s.removeAllRanges(); s.addRange(r); }, re);
    await page.locator('.ribbon button[title^="Màu chữ"]').first().locator('xpath=../button[2]').click();
    await page.locator('.pop-menu button[title^="' + name + ' ("], .pop-menu button[aria-label^="' + name + ' ("]').first().click(); await page.waitForTimeout(300);
  };
  const TOC = '^[123]\\. .*1$', BL = 'rgb(0, 0, 0)';
  expect.equal(await page.locator('.body-ed .toc-row').count(), mode[0] === 'c' ? 0 : 3);
  // điểm dừng tab (16,5 cm) vượt lề phải: số trang vẫn nằm cùng dòng, sát lề phải
  expect.ok(await page.evaluate(() => [...document.querySelectorAll('.body-ed p, .body-ed .toc-row')].filter((p) => /^[123]\. .*1$/.test(p.textContent)).every((p) => p.getBoundingClientRect().height < 32)), 'mỗi mục một dòng');
  step('Mục lục chữ đen, không gạch chân'); expect.equal(await look(TOC), BL);
  step('Đổi sang đỏ rồi về đen'); await color(TOC, 'Xanh lá'); expect.equal(await look(TOC), 'rgb(0, 176, 80)'); await color(TOC, 'Đen'); expect.equal(await look(TOC), BL);
  step('Chữ mang kiểu ký tự riêng màu xanh đổi được sang đen'); expect.ok((await look('^Đoạn có')).includes('rgb(0, 0, 255)')); await color('^Đoạn có', 'Đen'); expect.equal(await look('^Đoạn có'), BL);
  step('Lưu: trường mục lục vẫn đủ cặp mở/đóng, chỉ một trường TOC');
  const out = join(tmpdir(), 'po-mucluc-luu.docx'); await W.saveDocx(page, out);
  const n = execFileSync('python3', ['-c', 'import zipfile,sys,re\nx=zipfile.ZipFile(sys.argv[1]).read("word/document.xml").decode()\nd=0;ok=1\nfor t in re.findall(r\'fldCharType="(\\w+)"\',x):\n d+={"begin":1,"end":-1}.get(t,0); ok=ok and d>=0\nprint(len(re.findall(r"instrText[^>]*> *TOC",x)),d,int(bool(ok)))', out]).toString().trim();
  expect.equal(n, (mode[0] === 'c' ? '0' : '1') + ' 0 1');
  }
};
