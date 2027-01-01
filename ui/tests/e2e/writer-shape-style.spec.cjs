/* Hình vẽ của Writer dùng chung thẻ Định dạng hình và bảng chuột phải với Sheet, Slide: tô bằng ảnh, bóng đổ, đổi hình, nét, mũi tên, cỡ (cm), nhóm; lưu DOCX, mở lại còn nguyên;
   hình của tệp Word: chỉ vá phần đã đổi; đổi cỡ hình đang tô ảnh không mất ảnh. */
const { execFileSync } = require('node:child_process'), { join } = require('node:path'), { readFileSync, writeFileSync } = require('node:fs'), JSZip = require('jszip'), W = require('./lib/wedit.cjs');
const zip = async (f) => JSZip.loadAsync(readFileSync(f)), xml = async (f) => (await zip(f)).file('word/document.xml').async('string');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  page.setDefaultTimeout(8000);
  const H = '.doc-host:not([hidden])', S = `${H} .body-ed .wsh`, f = join(out, 'wss.docx'), png = join(out, 'wss.png');
  execFileSync('python3', ['-c', `
import docx,sys,zlib,struct
d=docx.Document()
for i in range(6): d.add_paragraph('Đoạn %d của tài liệu thử hình vẽ'%i)
d.save(sys.argv[1])
def ch(t,b): return struct.pack('>I',len(b))+t+b+struct.pack('>I',zlib.crc32(t+b))
open(sys.argv[2],'wb').write(b'\\x89PNG\\r\\n\\x1a\\n'+ch(b'IHDR',struct.pack('>IIBBBBB',4,4,8,2,0,0,0))+ch(b'IDAT',zlib.compress(b''.join(b'\\0'+bytes([30,160,60])*4 for _ in range(4))))+ch(b'IEND',b''))`, f, png]);
  await W.openDocx(page, baseURL, f, /Đoạn 5/);
  const tick = (n = 250) => page.waitForTimeout(n), tab = (t) => page.locator(`${H} nav.tabs button:text-is("${t}")`).first().click(), rb = async (l) => { await page.locator(`${H} .ribbon button:visible`).filter({ hasText: l }).first().click(); await tick(150); };
  const it = (l) => page.locator('.pop-menu button:visible', { hasText: l }).last(), ws = (n = 0) => page.locator(S).nth(n).evaluate((e) => JSON.parse(e.dataset.ws)), shot = async (n) => { if (process.env.SHOT) await page.screenshot({ path: `${process.env.SHOT}-${n}.png` }); };
  const labels = () => page.locator('.pop-menu .pm-label').allInnerTexts(), ctx = async (n = 0, dx = 12, dy = 12) => { const b = await page.locator(S).nth(n).boundingBox(); await page.mouse.click(b.x + dx, b.y + dy, { button: 'right' }); await page.waitForSelector('.pop-menu'); };
  const pics = (n = 0) => page.locator(S).nth(n).locator('pattern image').count();

  step('Chèn từ thư viện hình; tô bằng ảnh, bóng đổ, nét đứt, đổi hình ngay trên thẻ Định dạng hình');
  await W.caretAt(page, /^Đoạn 1/, 'end'); await tab('Chèn'); await rb('Hình khối'); await page.click('.pm-item[title="Hình chữ nhật"]'); await page.keyboard.press('Enter'); await tick(400); await tab('Định dạng hình'); await shot(1);
  const pick = async () => { const [c] = await Promise.all([page.waitForEvent('filechooser'), it('Chọn ảnh từ máy').click()]); await c.setFiles(png); await tick(400); };
  await rb('Tô bằng ảnh'); await pick(); expect.equal(await pics(), 1); expect.ok(!(await page.locator(S).first().getAttribute('data-ws')).includes('base64'), 'ảnh không được nằm lặp trong data-ws');
  await rb('Bóng đổ'); await it('Dưới bên phải').click(); await tick(); expect.match((await ws()).sh, /drop-shadow/); expect.match(await page.locator(S + ' svg.wsh-g').first().getAttribute('style'), /drop-shadow/);
  await rb('Đường viền'); await it('Nét đứt').click(); await tick(120); await it('Gạch dài').click(); await tick(); expect.equal((await ws()).ln.dn, 'lgDash');
  await rb('Đổi hình'); await page.click('.pm-item[title="Lục giác"]'); await tick(); expect.equal((await ws()).prst, 'hexagon'); expect.equal(await pics(), 1, 'đổi hình giữ ảnh tô');

  step('Nhập Cao, Rộng; kéo đổi cỡ: ảnh tô, bóng còn; Hoàn tác từng bước');
  const cm = page.locator(`${H} .ribbon input`).filter({ hasNot: page.locator('x') }); const at = async (v) => { for (const e of await cm.all()) if (await e.inputValue() === v) return e; throw new Error('không thấy ô ' + v); };
  const w0 = await ws(), c = (v) => (v / (96 / 2.54)).toFixed(2).replace('.', ','); const iw = await at(c(w0.w)); await iw.fill('6'); await iw.press('Enter'); await tick(400); expect.ok(Math.abs((await ws()).w - 6 * 96 / 2.54) < 1, JSON.stringify(await ws())); expect.equal(await pics(), 1);
  const b = await page.locator('.obj-h.br').boundingBox(); await page.mouse.move(b.x + 4, b.y + 4); await page.mouse.down(); await page.mouse.move(b.x + 34, b.y + 30, { steps: 4 }); await page.mouse.up(); await tick(400); expect.equal(await pics(), 1, 'kéo đổi cỡ mất ảnh tô'); await shot(2);
  await page.keyboard.press('Control+z'); await tick(400); expect.ok(Math.abs((await ws()).w - 6 * 96 / 2.54) < 1); expect.equal(await pics(), 1);

  step('Chuột phải: đủ lệnh của hình theo bản đã duyệt, thêm chữ; lưu DOCX');
  await ctx(0, 60, 30); const m = await labels(); await shot(3);
  for (const x of ['Thêm chữ vào hình', 'Tô màu hình', 'Tô chuyển màu', 'Tô bằng ảnh…', 'Độ trong suốt', 'Bỏ màu nền', 'Đường viền hình', 'Bóng đổ', 'Đổi hình', 'Cắt', 'Sao chép', 'Thứ tự lớp', 'Xoay, lật', 'Chữ quanh hình', 'Kích thước…', 'Xóa hình']) expect.ok(m.includes(x), `thiếu ${x}: ${m}`);
  await it('Thêm chữ vào hình').click(); await tick(); await page.keyboard.type('Sơ đồ'); await tick(300);
  const s1 = await W.saveDocx(page, join(out, 'wss1.docx')), x1 = await xml(s1); for (const r of [/prst="hexagon"/, /<a:blipFill/, /<a:outerShdw/, /prstDash val="lgDash"/, /Sơ đồ/]) expect.match(x1, r); expect.ok(Object.keys((await zip(s1)).files).some((n) => /^word\/media\//.test(n))); expect.equal(W.loPages(s1, out), 1);

  step('Mở lại: ảnh tô, bóng, nét còn; bỏ bóng, đổi sang hình thoi, tô màu: XML gốc được vá đúng phần');
  await W.openDocx(page, baseURL, s1, /Đoạn 5/); let q = await ws(); expect.equal(await pics(), 1); expect.match(q.sh, /drop-shadow/); expect.equal(q.prst, 'hexagon');
  const s0 = await W.saveDocx(page, join(out, 'wss0.docx')), spr = (x) => x.match(/<wps:spPr[\s\S]*?<\/wps:spPr>/)[0].replace(/<(a:\w+)([^>]*)><\/\1>/g, '<$1$2/>'); expect.equal(spr(await xml(s0)), spr(x1), 'không sửa thì giữ nguyên XML');
  await ctx(0, 60, 14); await it('Bóng đổ').click(); await it('Không có bóng').click(); await tick(); await ctx(0, 60, 14); await it('Đổi hình').click(); await tick(150); await page.locator('.pm-item[title="Hình thoi"]').last().click(); await tick();
  const x2 = await xml(await W.saveDocx(page, join(out, 'wss2.docx'))); expect.ok(/prst="diamond"/.test(x2) && !/outerShdw/.test(x2) && /<a:blipFill/.test(x2) && /Sơ đồ/.test(x2) && !/hexagon/.test(x2), x2.match(/<wps:spPr[\s\S]*?<\/wps:spPr>/)[0]);
  await ctx(0, 70, 30); await it('Tô màu hình').click(); await page.locator('.pop-menu [title*="#FFC000"]:visible').last().click(); await tick(); expect.equal(await pics(), 0); await page.keyboard.press('Control+z'); await tick(400); expect.equal(await pics(), 1);

  step('Hai hình, một đường: nhóm rồi tô, thêm bóng cả nhóm; đường có mũi tên');
  await page.keyboard.press('Escape'); await W.caretAt(page, /^Đoạn 4/, 'end'); await tab('Chèn'); await rb('Hình khối'); await page.click('.pm-item[title="Đường thẳng"]'); await page.keyboard.press('Enter'); await tick(400); await tab('Định dạng hình');
  await rb('Mũi tên'); await it('Mũi tên hai đầu').click(); await tick(); let l = await ws(1); expect.equal(l.ln.head + l.ln.tail, 'triangletriangle'); await ctx(1, 40, 0); const lm = await labels(); expect.ok(lm.includes('Mũi tên') && !lm.includes('Tô màu hình') && !lm.some((x) => /chữ vào hình|Đổi hình/.test(x)), String(lm)); await page.keyboard.press('Escape');
  const d = await page.locator(S).nth(0).boundingBox(); await page.keyboard.down('Shift'); await page.mouse.click(d.x + 60, d.y + 12); await page.keyboard.up('Shift'); await tick(); await rb('Nhóm hình'); await it('Nhóm các ảnh').click(); await tick(300); expect.equal(await page.locator(`${H} .obj-group .wsh`).count(), 2);
  await rb('Tô màu hình'); await page.locator('.pop-menu [title*="#00B050"]:visible').last().click(); await tick(); await rb('Bóng đổ'); await it('Phía dưới').click(); await tick(); await shot(4); const g = [await ws(0), await ws(1)]; expect.ok(g.every((x) => /drop-shadow/.test(x.sh)) && g.some((x) => x.fill?.c === '#00B050'), JSON.stringify(g));
  const x3 = await xml(await W.saveDocx(page, join(out, 'wss3.docx'))); expect.ok(/<wpg:wgp/.test(x3) && (x3.match(/outerShdw /g) ?? []).length === 2 && /00B050/.test(x3) && /headEnd type="triangle"/.test(x3));
};
