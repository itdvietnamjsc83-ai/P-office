const kb = require('./lib/kb.cjs'); const D = '/tmp/kb/d/', O = '/tmp/kb/out/', J = JSON.stringify;
module.exports = kb({
  c6a: async (t) => {
    const { page, H } = t; await page.goto(t.baseURL); const ids = await page.$$eval('.tpl[data-tpl]:not([data-tpl=""])', (l) => [...new Set(l.map((e) => e.dataset.tpl))]); t.ok(ids.length === 8, '8 mẫu', ids);
    for (const id of ids) { await page.goto(t.baseURL); await page.click(`.tpl[data-tpl="${id}"]`); await page.waitForSelector(H + ' .body-ed'); await t.wait(600); const st = () => page.evaluate((H) => { const ed = document.querySelector(H + ' .body-ed'); const f = new Set([...ed.querySelectorAll('p,td,span')].filter((e) => e.textContent.trim()).map((e) => getComputedStyle(e).fontFamily.split(',')[0].replace(/"/g, ''))); return { f: [...f], q: /CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM/.test(ed.textContent) && /Độc lập - Tự do - Hạnh phúc/.test(ed.textContent), pg: document.querySelectorAll(H + ' .body-sec .sheet').length }; }, H); const a = await st();
      const f = await t.save(O + 'nd-' + id + '.docx'); const m = JSON.parse(t.py(`import sys,json
from docx import Document
s=Document(sys.argv[1]).sections[0];print(json.dumps([round(x.mm,1) for x in (s.top_margin,s.bottom_margin,s.left_margin,s.right_margin,s.page_width,s.page_height)]))`, f)); const okm = m[0] >= 20 && m[0] <= 25 && m[1] >= 20 && m[1] <= 25 && m[2] >= 30 && m[2] <= 35 && m[3] >= 15 && m[3] <= 20 && m[4] === 210 && m[5] === 297; t.ok(okm && a.q && J(a.f) === '["Times New Roman"]', id + ': lề, phông, Quốc hiệu', [m, a]); if (id === ids[0] || id === ids[4]) await t.shot('-' + id); }
  },
  c6b: async (t) => {
    const { page, H } = t; t.py(`
import sys
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
d=Document()
for i in range(1,16):
    p=d.add_paragraph('Trang số %02d. '%i+'Nội dung '*30); 
    if i in (2,7,11):
        r=OxmlElement('w:ins'); r.set(qn('w:id'),str(900+i)); r.set(qn('w:author'),'Người A'); r.set(qn('w:date'),'2026-12-01T00:00:00Z'); q=OxmlElement('w:r'); x=OxmlElement('w:t'); x.text='CHÈN%d'%i; q.append(x); r.append(q); p._p.append(r)
        r=OxmlElement('w:del'); r.set(qn('w:id'),str(950+i)); r.set(qn('w:author'),'Người A'); r.set(qn('w:date'),'2026-12-01T00:00:00Z'); q=OxmlElement('w:r'); x=OxmlElement('w:delText'); x.text='BỎ%d'%i; q.append(x); r.append(q); p._p.append(r)
        d.add_comment(p.runs[0],text='Góp ý %d'%i,author='Người B')
    if i<15: d.add_page_break()
d.save(sys.argv[1])`, D + 'c06.docx'); await t.open(D + 'c06.docx', '.body-ed', 1200); const pick = async (a, l) => { await page.click(`.print-opts .vsel[aria-label="${a}"]`); await page.click(`.pop-menu .pm-item:has-text("${l}")`); };
    const pp = async () => page.evaluate(async () => { const L = [...document.querySelectorAll('.backstage .po-page, .backstage iframe')]; return { n: L.length, ins: L.some((e) => (e.contentDocument?.body ?? e).querySelector('ins,del')), cm: /Góp ý \d/.test(document.querySelector('.backstage').textContent) }; });
    await page.keyboard.press('Control+p'); await page.waitForSelector('.print-opts'); await t.wait(1200); t.note(await pp()); await t.shot('-kem'); const mk = page.locator('.backstage label:has-text("Đánh dấu") select').first(); await mk.selectOption('none'); await t.wait(900); const p2 = await pp(); t.note(p2); await t.shot('-sach'); t.ok(!p2.cm && p2.n === 15, 'không in đánh dấu: hết nhận xét, 15 trang', p2.n); 
    await page.fill('.print-opts input[placeholder^="vd"]', '1-3, 7, 10-12'); await pick('In một mặt hay hai mặt', 'lật theo cạnh ngắn'); await pick('In theo bộ', 'Không theo bộ'); await pick('Số trang trên một tờ', '2 trang'); await pick('Màu in', 'In đen trắng'); await page.locator('.print-opts input[type=number]').first().fill('2'); await t.wait(1200); await t.shot('-2'); t.note(await page.$eval('.print-preview', (e) => e.innerText.match(/\d+ trang[^\n]*/)?.[0]));
    await page.evaluate(() => { window.__poPrint = undefined; window.print = () => {}; }); await page.click('.big-print'); await page.waitForFunction(() => window.__poPrint, null, { timeout: 15000 }); const q = await page.evaluate(() => { const x = window.__poPrint; return { html: x.html, w: [x.wMm, x.hMm], n: x.pages, mono: x.html.slice(0, 300), cm: /Góp ý \d/.test(x.html) }; }); const p3 = await t.ctx.newPage(); await p3.goto(t.baseURL); await p3.setContent(q.html); await p3.waitForTimeout(500); await p3.pdf({ path: '/tmp/kb/out/c06.pdf', preferCSSPageSize: true, printBackground: true }); await p3.close(); const sides = t.sh('pdftotext', ['-layout', '/tmp/kb/out/c06.pdf', '-']).split('\f').slice(0, -1).map((x) => [...new Set((x.match(/Trang số \d+/g) ?? []).map((s) => +s.slice(-2)))].join('+')); t.note([sides, q.w, q.n]); t.ok(J(sides) === J(['1+2', '3+7', '1+2', '3+7', '10+11', '12', '10+11', '12']), 'thứ tự mặt giấy: 2 trang/tờ, hai mặt, 2 bộ không theo bộ', sides); t.sh('pdftoppm', ['-r', '60', '-png', '/tmp/kb/out/c06.pdf', '/tmp/kb/shot/c06p']); t.ok(/po-mono/.test(q.mono) && !q.cm, 'đen trắng, không nhận xét');
  },
});
