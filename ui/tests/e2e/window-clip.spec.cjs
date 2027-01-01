/* S-001..003, W-001..003, P-001..003 giữa HAI CỬA SỔ (31/12/2026): chép, cắt, dán giữa hai sổ, hai bài, hai văn bản mở ở hai cửa sổ khác nhau.
   Sheet giữ công thức, định dạng; công thức sang trang khác thành giá trị; Cắt thì ô gốc trống sau khi dán. Slide dán được cả trang chiếu, hình còn sửa được. */
const { execFileSync } = require('node:child_process'), { join } = require('node:path');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  const H = '.doc-host.act ', cx = page.context(), M = 'ControlOrMeta+'; await cx.grantPermissions(['clipboard-read', 'clipboard-write'], { origin: new URL(baseURL).origin }).catch(() => 0);
  const xa = join(out, 'chep-nguon.xlsx'), xb = join(out, 'chep-dich.xlsx'), da = join(out, 'chep-nguon.docx'), db = join(out, 'chep-dich.docx');
  execFileSync('python3', ['-I', '-c', `import openpyxl,docx,sys
from openpyxl.styles import Font,PatternFill
from openpyxl.workbook.defined_name import DefinedName
from docx.shared import Pt
b=openpyxl.Workbook(); s=b.active; s.title='Nguồn'
for i,v in enumerate((10,20,30),1): s['A%d'%i]=v; s['B%d'%i]='=A%d*2'%i
s['C1']='=SUM(Phu!A1:A2)'; s['C2']='=Thue*A2'; s['C3']='chữ'; s['B1'].font=Font(bold=True,color='C00000'); s['B1'].fill=PatternFill('solid',fgColor='FFFF00'); s.merge_cells('A5:B5'); s['A5']='Ô gộp'
t=b.create_sheet('Phu'); t['A1']=3; t['A2']=4; b.defined_names['Thue']=DefinedName('Thue',attr_text='Phu!$A$1'); b.save(sys.argv[1])
b=openpyxl.Workbook(); b.active.title='Đích'; b.active['H1']=1; b.save(sys.argv[2])
d=docx.Document(); d.styles['Normal'].font.size=Pt(12); st=d.styles.add_style('Riêng nguồn',1); st.font.size=Pt(22); d.add_paragraph('Dòng kiểu riêng',style='Riêng nguồn'); d.add_paragraph('Dòng thường nguồn'); d.save(sys.argv[3])
d=docx.Document(); d.add_paragraph('Đích đầu'); d.save(sys.argv[4])`, xa, xb, da, db]);
  const win = async (file, sel) => { const p = await cx.newPage(); p.on('pageerror', (e) => { throw e; }); await p.goto(baseURL); if (file) { const [c] = await Promise.all([p.waitForEvent('filechooser'), p.click('button.launch.open')]); await c.setFiles(file); } else await p.click('.launch-slide'); await p.waitForSelector(H + sel); await p.waitForTimeout(700); return p; };
  const go = async (p, a) => { await p.bringToFront(); const n = p.locator(H + 'input.namebox').first(); await n.click(); await n.fill(a); await n.press('Enter'); await p.waitForTimeout(150); };
  const look = async (p, a) => { await go(p, a); return p.evaluate((H) => { const t = document.querySelector(H + '.cells td.focus'), c = getComputedStyle(t); return { v: t.innerText.trim(), f: document.querySelector(H + '.fx-input, ' + H + '.fbar input, ' + H + '.fbar textarea')?.value ?? null, b: +c.fontWeight >= 600, bg: c.backgroundColor, cs: t.colSpan }; }, H); };
  const key = async (p, k) => { await p.keyboard.press(k); await p.waitForTimeout(450); };
  const mark = (p) => p.locator('.doc-tab.on:has-text("•")').count();

  step('Sheet: chép ở cửa sổ một, dán ở cửa sổ hai: giữ công thức, định dạng, ô gộp; công thức sang trang khác, tên vùng thành giá trị');
  const a = await win(xa, '.cells'), b = await win(xb, '.cells'); await go(a, 'A1:C5'); await key(a, M + 'c');
  await go(b, 'B2'); await key(b, M + 'v');
  const c2 = await look(b, 'C2'); expect.equal(c2.v, '20'); expect.ok(c2.b && c2.bg === 'rgb(255, 255, 0)', JSON.stringify(c2)); expect.equal((await look(b, 'D2')).v, '7'); expect.equal((await look(b, 'D3')).v, '60'); expect.equal((await look(b, 'B6')).cs, 2);
  await go(b, 'B2'); await b.keyboard.type('50'); await key(b, 'Enter'); expect.equal((await look(b, 'C2')).v, '100', 'công thức dán sang tính theo ô của sổ đích');
  expect.equal(await mark(a), 0, 'chép không làm sổ nguồn thành chưa lưu');

  step('Sheet: Dán đặc biệt › Dán giá trị ở cửa sổ hai');
  await go(a, 'B1:B3'); await key(a, M + 'c'); await go(b, 'F2'); await b.locator(H + '.ribbon .rb-caret[title^="Dán"]').first().click(); await b.locator('.pop-menu button:has-text("Dán giá trị")').first().click(); await b.waitForTimeout(300);
  expect.equal((await look(b, 'F4')).v, '60'); await go(b, 'B2'); expect.equal((await look(b, 'F2')).v, '20');

  step('Sheet: Cắt ở cửa sổ một, dán ở cửa sổ hai: ô gốc trống, sổ nguồn thành chưa lưu; Hoàn tác từng bên');
  await go(a, 'A3:B3'); await key(a, M + 'x'); await go(b, 'H5'); await key(b, M + 'v'); expect.equal((await look(b, 'I5')).v, '60'); await a.waitForTimeout(300);
  expect.equal((await look(a, 'A3')).v, ''); expect.equal((await look(a, 'B3')).v, ''); expect.equal(await mark(a), 1); await key(a, M + 'z'); expect.equal((await look(a, 'B3')).v, '60');
  step('Sheet: chép ở cửa sổ một rồi chép chữ khác ở nơi khác: dán ra chữ mới, không ra vùng cũ');
  await go(a, 'A1:A2'); await key(a, M + 'c'); await b.bringToFront(); await b.evaluate(() => navigator.clipboard.writeText('chữ mới chép')); await go(b, 'K1'); await key(b, M + 'v'); expect.equal((await look(b, 'K1')).v, 'chữ mới chép'); expect.equal((await look(b, 'K2')).v, '');
  step('Sheet: hai tab trong một cửa sổ cũng giữ công thức');
  { await a.bringToFront(); await a.click('.doc-tab.home'); const [c] = await Promise.all([a.waitForEvent('filechooser'), a.click('button.launch.open')]); await c.setFiles(xb); await a.waitForTimeout(900); const tab = (i) => a.locator('.doc-tab:not(.home)').nth(i).click(); await tab(0); await go(a, 'A1:B2'); await key(a, M + 'c'); await tab(1); await go(a, 'A1'); await key(a, M + 'v'); await go(a, 'A1'); await a.keyboard.type('7'); await key(a, 'Enter'); expect.equal((await look(a, 'B1')).v, '14'); await tab(0); }

  step('Sheet sang Writer ở cửa sổ khác: thành bảng; Writer sang Sheet: mỗi đoạn một ô');
  const w1 = await win(da, '.body-ed'), w2 = await win(db, '.body-ed'), end = async (p) => { await p.bringToFront(); await p.click(H + '.body-ed'); await p.keyboard.press(M + 'End'); await p.keyboard.press('Enter'); };
  await go(a, 'A1:B2'); await key(a, M + 'c'); await end(w2); await key(w2, M + 'v'); await w2.waitForFunction((H) => document.querySelector(H + '.body-ed table')?.innerText.replace(/\s+/g, ' ').includes('10 20'), H);
  step('Writer: chép, cắt ở cửa sổ một, dán ở cửa sổ hai: giữ kiểu riêng của nguồn');
  await w1.bringToFront(); await w1.click(H + '.body-ed'); await key(w1, M + 'a'); await key(w1, M + 'c'); await end(w2); await key(w2, M + 'v'); await w2.waitForTimeout(500);
  const st = await w2.evaluate((H) => [...document.querySelectorAll(H + '.body-ed > *')].filter((p) => /nguồn|riêng/.test(p.textContent) && p.tagName !== 'TABLE').map((p) => `${p.textContent.replace(/\u200b/g, '')}|${Math.round(parseFloat(getComputedStyle(p.querySelector('span') ?? p).fontSize) * 0.75)}`), H);
  expect.deepEqual(st, ['Dòng kiểu riêng|22', 'Dòng thường nguồn|11'], 'kiểu riêng của nguồn mang theo; kiểu Normal theo văn bản đích như Word');
  await go(b, 'M1'); await key(b, M + 'v'); expect.equal((await look(b, 'M1')).v, 'Dòng kiểu riêng'); expect.equal((await look(b, 'M2')).v, 'Dòng thường nguồn');
  await w1.bringToFront(); await w1.click(H + '.body-ed'); await key(w1, M + 'a'); await key(w1, M + 'x'); expect.equal((await w1.$eval(H + '.body-ed', (e) => e.textContent.replace(/[\u200b\s]/g, ''))), ''); await end(w2); await key(w2, M + 'v'); await w2.waitForTimeout(400); expect.equal((await w2.$eval(H + '.body-ed', (e) => e.textContent.match(/Dòng thường nguồn/g).length)), 2);

  step('Slide: chép cả trang chiếu, dán ở cửa sổ khác thành trang chiếu; chép hình thì thành hình sửa được');
  const s1 = await win(null, '.slide-stage'), s2 = await win(null, '.slide-stage'), n = (p) => p.locator(H + '.thumbs .thumb, ' + H + '.thumb').count();
  await s1.bringToFront(); await s1.locator(H + '.slide-stage .ph, ' + H + '.slide-stage [contenteditable]').first().click(); await s1.keyboard.type('Tiêu đề cửa sổ một'); await s1.keyboard.press('Escape'); await s1.keyboard.press('Escape'); await s1.locator(H + '.thumb').first().click(); await key(s1, M + 'c');
  await s2.bringToFront(); const n0 = await n(s2); await s2.locator(H + '.thumb').first().click(); await key(s2, M + 'v'); await s2.waitForTimeout(400); expect.equal(await n(s2), n0 + 1); expect.ok((await s2.locator(H + '.thumb').nth(1).innerText()).includes('Tiêu đề cửa sổ một'));
  await go(a, 'A1:B2'); await key(a, M + 'c'); await s2.bringToFront(); await s2.locator(H + '.thumb').nth(1).click(); await key(s2, M + 'v'); await s2.waitForTimeout(500); expect.equal(await n(s2), n0 + 1, 'chép ở Sheet sau đó: dán ra bảng, không ra trang chiếu cũ'); expect.ok(await s2.locator(H + '.slide-stage table').count() > 0);
  for (const p of [a, b, w1, w2, s1, s2]) await p.close();
};
