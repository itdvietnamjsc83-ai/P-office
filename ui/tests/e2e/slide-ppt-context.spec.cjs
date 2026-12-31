/* Slide vận hành như PowerPoint (góp ý chung 5–6): nhóm Phông chữ/Đoạn văn theo ngữ cảnh (chọn cả khung hay chữ đang sửa),
   phím tắt của PowerPoint, phím tắt đối tượng, chuyển trang, menu chuột phải, thanh trạng thái, Hoàn tác khi đang gõ,
   Đặt lại trang chiếu → Ctrl+S → python-pptx đọc lại */
const { join } = require('node:path');
const { execFileSync } = require('node:child_process');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  await page.goto(baseURL + '#slide');
  await page.waitForSelector('.slide-stage .slide');
  const st = '.slide-stage .slide';
  const shp = `${st} .sl-shape`;
  const statusText = () => page.$eval('.statusbar', (e) => e.textContent);
  const fs = (sel) => page.$$eval(sel, (els) => els.map((e) => getComputedStyle(e).fontSize));
  const boldOf = (sel) => page.$$eval(sel, (els) => els.filter((e) => +getComputedStyle(e).fontWeight >= 600).map((e) => e.textContent));
  const tick = () => page.waitForTimeout(120);
  /** đặt con trỏ/vùng chọn trong khung chữ đang sửa trên trang: đoạn thứ pi, ký tự a..b (tính trong chữ của đoạn) */
  const caret = async (key, pi, a, b = a) => {
    await page.evaluate(({ st, key, pi, a, b }) => {
      const host = document.querySelector(`${st} [data-ph="${key}"]`);
      const ed = host.querySelector('.rt') ?? host; ed.focus();
      const par = ed.classList.contains('rt') ? ed.querySelectorAll('.rt-p')[pi] : ed;
      const at = (o) => { const w = document.createTreeWalker(par, NodeFilter.SHOW_TEXT); let acc = 0, last = null; for (let t = w.nextNode(); t; t = w.nextNode()) { if (o <= acc + t.data.length) return [t, o - acc]; acc += t.data.length; last = t; } return last ? [last, last.data.length] : [par, 0]; };
      const [an, ao] = at(a), [fn, fo] = at(b);
      getSelection().setBaseAndExtent(an, ao, fn, fo);
    }, { st, key, pi, a, b });
    await page.waitForTimeout(40);
  };

  step('mở bản trình chiếu: nút Hoàn tác/Làm lại mờ khi chưa có thao tác');
  expect.equal(await page.$eval('.qat button[title^="Hoàn tác"]', (e) => e.disabled), true);
  expect.equal(await page.$eval('.qat button[title^="Làm lại"]', (e) => e.disabled), true);
  await page.click('.thumbs .thumb >> nth=1');
  await page.waitForFunction(() => /Trang chiếu 2\//.test(document.querySelector('.statusbar')?.textContent ?? ''));

  step('bấm vào tiêu đề rồi Esc = chọn cả khung; Cỡ phông 38 → chọn 44 → Ctrl+Shift+> 48 → Ctrl+] 54 (cả tiêu đề)');
  await page.click(`${st} [data-ph="title"]`);
  await page.keyboard.press('Escape');
  expect.ok(!(await page.evaluate(() => document.activeElement?.isContentEditable)), 'Esc chưa thoát sửa chữ');
  expect.match(await page.$eval(`${st} [data-ph="title"]`, (e) => e.className), /\bsel\b/);
  expect.equal(await page.$eval('select[aria-label="Cỡ phông"]', (e) => e.value), '38');
  await page.selectOption('select[aria-label="Cỡ phông"]', '44'); await tick();
  expect.deepEqual(await fs(`${st} [data-ph="title"] .rt span`), ['44px']);
  await page.keyboard.press('ControlOrMeta+Shift+Period'); await tick();
  await page.keyboard.press('ControlOrMeta+BracketRight'); await tick();
  expect.deepEqual(await fs(`${st} [data-ph="title"] .rt span`), ['54px']);
  expect.equal(await page.$eval('select[aria-label="Cỡ phông"]', (e) => e.value), '54');
  expect.equal(await page.$eval('.qat button[title^="Hoàn tác"]', (e) => e.disabled), false);

  step('nội dung: con trỏ giữa từ “giao” + Ctrl+B → cả từ đậm, dấu đầu dòng giữ nguyên, con trỏ ở chỗ cũ và gõ tiếp được');
  await page.evaluate((st) => {
    const el = document.querySelector(`${st} [data-ph="body"]`); el.focus();
    const w = document.createTreeWalker(el, NodeFilter.SHOW_TEXT);
    for (let t = w.nextNode(); t; t = w.nextNode()) { const i = t.data.indexOf('giao'); if (i >= 0) { getSelection().setBaseAndExtent(t, i + 2, t, i + 2); break; } }
  }, st);
  await page.waitForTimeout(40);
  await page.keyboard.press('ControlOrMeta+b'); await tick();
  expect.deepEqual(await boldOf(`${st} [data-ph="body"] .rt span`), ['giao']);
  expect.deepEqual(await page.$$eval(`${st} [data-ph="body"] .rt-p`, (els) => els.map((e) => e.getAttribute('data-bu'))), ['•', '•', '•']);
  expect.deepEqual(await page.evaluate(() => { const s = getSelection(); return [s.anchorNode?.textContent, s.anchorOffset, s.isCollapsed, document.activeElement?.className]; }), ['giao', 2, true, 'rt']);
  expect.equal(await page.$eval('.ribbon button[title^="Đậm"]', (e) => e.classList.contains('active')), true);
  await page.keyboard.type('X');
  expect.equal(await page.$eval(`${st} [data-ph="body"] .rt-p`, (e) => e.textContent), 'Hoàn thành khung giXao diện Ribbon');

  step('Ctrl+Z khi đang gõ: hoàn tác chữ vừa gõ trước, rồi hoàn tác định dạng; Ctrl+Y làm lại');
  await page.keyboard.press('ControlOrMeta+z'); await tick();
  expect.equal(await page.$eval(`${st} [data-ph="body"] .rt-p`, (e) => e.textContent), 'Hoàn thành khung giao diện Ribbon');
  await page.keyboard.press('ControlOrMeta+z'); await tick();
  expect.deepEqual(await boldOf(`${st} [data-ph="body"] .rt span`), []);
  expect.match(await page.$eval(`${st} [data-ph="body"]`, (e) => e.textContent), /^Hoàn thành khung giao/);
  await page.keyboard.press('ControlOrMeta+y'); await tick();
  expect.deepEqual(await boldOf(`${st} [data-ph="body"] .rt span`), ['giao']);

  step('bôi đen “Writer, Sheet” → ô Phông đổi phông, Màu phông đỏ, Gạch ngang chữ – chỉ phần đã bôi đen');
  await caret('body', 1, 0, 13);
  const cur = await page.$eval('select[aria-label="Phông"]', (e) => e.value);
  const other = await page.$eval('select[aria-label="Phông"]', (e, cur) => [...e.options].map((o) => o.value).find((v) => v && v !== cur && /Georgia|Courier New|Times New Roman|Verdana/.test(v)) ?? [...e.options].map((o) => o.value).find((v) => v && v !== cur), cur);
  await page.selectOption('select[aria-label="Phông"]', other); await tick();
  await page.click('.ribbon button[title^="Màu phông"]'); await tick();
  await page.click('.ribbon button[title^="Gạch ngang chữ"]'); await tick();
  const p1 = await page.$$eval(`${st} [data-ph="body"] .rt-p:nth-child(2) span`, (els) => els.map((e) => [e.textContent, getComputedStyle(e).fontFamily.split(',')[0].replace(/"/g, ''), getComputedStyle(e).color, getComputedStyle(e).textDecorationLine]));
  expect.deepEqual(p1[0], ['Writer, Sheet', other, 'rgb(192, 0, 0)', 'line-through']);
  expect.ok(p1[1] && p1[1][1] !== other && p1[1][3] === 'none', 'phần sau vùng chọn bị đổi: ' + JSON.stringify(p1[1]));
  expect.equal(await page.$eval('select[aria-label="Phông"]', (e) => e.value), other);

  step('Tab ở đầu đoạn 3 hạ cấp danh sách, Shift+Tab nâng cấp, Alt+Shift+→ hạ cấp; Tab giữa đoạn chèn ký tự tab');
  const pad = () => page.$$eval(`${st} [data-ph="body"] .rt-p`, (els) => els.map((e) => e.style.paddingLeft));
  const pad0 = await pad();
  await caret('body', 2, 0);
  await page.keyboard.press('Tab'); await tick();
  const pad1 = await pad();
  expect.ok(parseFloat(pad1[2]) > parseFloat(pad0[2]), `Tab chưa hạ cấp: ${pad0} → ${pad1}`);
  await page.keyboard.press('Shift+Tab'); await tick();
  expect.equal((await pad())[2], pad0[2]);
  await page.keyboard.press('Alt+Shift+ArrowRight'); await tick();
  expect.equal((await pad())[2], pad1[2]);
  await caret('body', 0, 4);
  await page.keyboard.press('Tab');
  expect.equal(await page.$eval(`${st} [data-ph="body"] .rt-p`, (e) => e.textContent), 'Hoàn\t thành khung giao diện Ribbon');
  await page.keyboard.press('ControlOrMeta+z');
  expect.equal(await page.$eval(`${st} [data-ph="body"] .rt-p`, (e) => e.textContent), 'Hoàn thành khung giao diện Ribbon');

  step('Giãn dòng 1,5 và Căn đều (Ctrl+J) cho đoạn đang có con trỏ');
  await caret('body', 0, 2);
  await page.click('.ribbon button[title^="Giãn dòng"]');
  await page.click('.pop-menu .pm-item:has-text("1,5")'); await tick();
  await page.keyboard.press('ControlOrMeta+j'); await tick();
  const p0 = await page.$eval(`${st} [data-ph="body"] .rt-p`, (e) => [e.style.lineHeight, getComputedStyle(e).textAlign]);
  expect.deepEqual(p0, ['1.8', 'justify']);
  expect.equal(await page.$eval(`${st} [data-ph="body"] .rt-p:nth-child(2)`, (e) => getComputedStyle(e).textAlign), 'left');
  expect.equal(await page.$eval('.ribbon button[title^="Căn đều"]', (e) => e.classList.contains('active')), true);

  step('hình chữ nhật: mũi tên dịch 6 px, Ctrl+mũi tên 1 px, Shift+→ rộng thêm, Alt+→ xoay 15°, Ctrl+Z bỏ xoay (hình vẫn được chọn)');
  await page.keyboard.press('Escape');
  await page.click(shp);
  const geo = () => page.$eval(shp, (e) => [e.style.left, e.style.top, e.style.width, e.style.rotate]);
  expect.deepEqual(await geo(), ['600px', '300px', '260px', '']);
  await page.keyboard.press('ArrowRight'); await page.keyboard.press('ControlOrMeta+ArrowDown'); await page.keyboard.press('Shift+ArrowRight');
  expect.deepEqual(await geo(), ['606px', '301px', '266px', '']);
  await page.keyboard.press('Alt+ArrowRight');
  expect.equal((await geo())[3], '15deg');
  await page.keyboard.press('ControlOrMeta+z'); await tick();
  expect.deepEqual(await geo(), ['606px', '301px', '266px', '']);
  expect.match(await page.$eval(shp, (e) => e.className), /\bsel\b/);

  step('chọn cả hình: Ctrl+B, Ctrl+Shift+>, Ctrl+L áp cho toàn bộ chữ trong hình; Căn văn bản › Dưới');
  await page.keyboard.press('ControlOrMeta+b'); await tick();
  await page.keyboard.press('ControlOrMeta+Shift+Period'); await tick();
  await page.keyboard.press('ControlOrMeta+l'); await tick();
  expect.deepEqual(await page.$$eval(`${shp} .rt span`, (els) => els.map((e) => [e.textContent, getComputedStyle(e).fontWeight, getComputedStyle(e).fontSize])), [['Ảnh · Bảng · Biểu đồ', '700', '20px']]);
  expect.equal(await page.$eval(`${shp} .rt-p`, (e) => e.style.textAlign), 'left');
  await page.click('.ribbon button[title^="Căn văn bản"]');
  await page.click('.pop-menu .pm-item:has-text("Dưới")'); await tick();
  expect.equal(await page.$eval(`${shp} .rt-box`, (e) => e.style.justifyContent), 'flex-end');

  step('Ctrl+D nhân bản hình (lệch 20 px, chọn bản mới); Ctrl+Shift+[ đưa xuống một lớp; Delete xóa bản sao');
  await page.keyboard.press('ControlOrMeta+d'); await tick();
  const dupd = await page.$$eval(shp, (els) => els.map((e) => [e.style.left, e.classList.contains('sel')]));
  expect.deepEqual(dupd, [['606px', false], ['626px', true]]);
  await page.keyboard.press('ControlOrMeta+Shift+BracketLeft'); await tick();
  expect.deepEqual(await page.$$eval(shp, (els) => els.map((e) => e.style.left)), ['626px', '606px']);
  await page.keyboard.press('Delete'); await tick();
  expect.deepEqual(await page.$$eval(shp, (els) => els.map((e) => e.style.left)), ['606px']);

  step('Tab/Shift+Tab chọn lần lượt tiêu đề → nội dung → hình; Enter sửa chữ của hình (bôi đen hết); Esc về chọn hình, Esc nữa bỏ chọn');
  const selIds = () => page.$$eval(`${st} .sel`, (els) => els.map((e) => e.dataset.ph ?? 'shape'));
  await page.keyboard.press('Tab'); expect.deepEqual(await selIds(), ['title']);
  await page.keyboard.press('Tab'); expect.deepEqual(await selIds(), ['body']);
  await page.keyboard.press('Tab'); expect.deepEqual(await selIds(), ['shape']);
  await page.keyboard.press('Shift+Tab'); expect.deepEqual(await selIds(), ['body']);
  await page.keyboard.press('Tab');
  await page.keyboard.press('Enter'); await tick();
  expect.deepEqual(await page.evaluate(() => [document.activeElement?.className, getSelection().toString().replace(/\n+$/, '')]), ['rt', 'Ảnh · Bảng · Biểu đồ']);
  await page.keyboard.press('Escape');
  expect.ok(!(await page.evaluate(() => document.activeElement?.isContentEditable)), 'Esc chưa thoát sửa chữ của hình');
  expect.deepEqual(await selIds(), ['shape']);
  await page.keyboard.press('Escape');
  expect.deepEqual(await selIds(), []);

  step('menu chuột phải của hình và của trang theo PowerPoint, mục nào cũng có biểu tượng');
  await page.click(shp, { button: 'right' });
  const m1 = await page.$$eval('.pop-menu .pm-item', (els) => els.map((e) => [e.querySelector('.pm-label')?.textContent ?? e.textContent, !!e.querySelector('.pm-check svg, .pm-check i')]));
  for (const want of ['Cắt', 'Sao chép', 'Sửa chữ trong hình', 'Thứ tự lớp', 'Đổi hình', 'Bóng đổ', 'Liên kết…', 'Ẩn hình', 'Xóa hình', 'Nhận xét mới']) expect.ok(m1.some(([l]) => l === want), 'menu hình thiếu ' + want);
  expect.ok(m1.every(([, ic]) => ic), 'mục thiếu biểu tượng: ' + m1.filter(([, ic]) => !ic).map(([l]) => l).join(', '));
  await page.hover('.pop-menu .pm-item:has-text("Thứ tự lớp")');
  await page.waitForSelector('.pop-menu .pm-item:has-text("Đưa lên một lớp")');
  await page.keyboard.press('Escape'); await page.keyboard.press('Escape');
  const box = await page.locator(st).boundingBox();
  await page.mouse.click(box.x + 8, box.y + box.height - 8, { button: 'right' });
  const m2 = await page.$$eval('.pop-menu .pm-item', (els) => els.map((e) => e.querySelector('.pm-label')?.textContent ?? e.textContent));
  for (const want of ['Bố cục', 'Đặt lại trang chiếu', 'Lưới và đường căn', 'Định dạng nền', 'Trang mới', 'Nhân bản trang chiếu', 'Xóa trang chiếu', 'Nhận xét mới']) expect.ok(m2.includes(want), 'menu trang thiếu ' + want);
  await page.keyboard.press('Escape');

  step('PageDown/PageUp chuyển trang; ở ngăn hình thu nhỏ: ↓, End, Home, Delete xóa trang, Ctrl+Z trả lại');
  await page.keyboard.press('PageDown'); expect.match(await statusText(), /Trang chiếu 3\/5/);
  await page.keyboard.press('PageUp'); expect.match(await statusText(), /Trang chiếu 2\/5/);
  await page.click('.thumbs .thumb >> nth=1');
  await page.keyboard.press('ArrowDown'); expect.match(await statusText(), /Trang chiếu 3\/5/);
  await page.keyboard.press('End'); expect.match(await statusText(), /Trang chiếu 5\/5/);
  await page.keyboard.press('Home'); expect.match(await statusText(), /Trang chiếu 1\/5/);
  await page.keyboard.press('End');
  await page.keyboard.press('Delete'); await tick();
  expect.equal(await page.$$eval('.thumbs .thumb', (e) => e.length), 4);
  await page.keyboard.press('ControlOrMeta+z'); await tick();
  expect.equal(await page.$$eval('.thumbs .thumb', (e) => e.length), 5);

  step('thanh trạng thái: Ghi chú ẩn/hiện ngăn ghi chú; Nhận xét mở/đóng ngăn nhận xét');
  expect.equal(await page.$$eval('.notes-pane .notes', (e) => e.length), 1);
  await page.click('.statusbar button:has-text("Ghi chú")');
  expect.equal(await page.$$eval('.notes-pane .notes', (e) => e.length), 0);
  await page.click('.statusbar button:has-text("Ghi chú")');
  expect.equal(await page.$$eval('.notes-pane .notes', (e) => e.length), 1);
  await page.click('.statusbar button:has-text("Nhận xét")');
  expect.match(await page.$eval('.statusbar button:has-text("Nhận xét")', (e) => e.className), /\bon\b/);
  await page.click('.statusbar button:has-text("Nhận xét")');

  step('Ctrl+S → python-pptx: tiêu đề 54 pt, “giao” đậm, “Writer, Sheet” đỏ gạch ngang, đoạn 3 cấp 1, dấu •, giãn dòng 1,5, căn đều; hình: chữ đậm 20 pt căn trái, neo dưới');
  await page.click('.thumbs .thumb >> nth=1');
  const [dl] = await Promise.all([page.waitForEvent('download'), page.keyboard.press('ControlOrMeta+s')]);
  const saved = join(out, 'slide-ppt-context.pptx'); await dl.saveAs(saved);
  const j = JSON.parse(execFileSync('python3', ['-I', '-c', `
import sys, json
from pptx import Presentation
p = Presentation(sys.argv[1]); s = p.slides[1]
title = s.shapes.title
body = [sh for sh in s.shapes if sh.has_text_frame and 'Hoàn thành' in sh.text_frame.text][0]
rect = [sh for sh in s.shapes if sh.has_text_frame and 'Biểu đồ' in sh.text_frame.text][0]
sz = lambda r: r.font.size.pt if r.font.size else None
col = lambda r: str(r.font.color.rgb) if r.font.color and r.font.color.type == 1 else None
A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
idx = body.placeholder_format.idx
lay = [q for q in s.slide_layout.placeholders if q.placeholder_format.idx == idx][0]._element
mst = p.slide_master._element.find('.//{http://schemas.openxmlformats.org/presentationml/2006/main}bodyStyle')
# dấu đầu dòng: đặt ở đoạn, hoặc kế thừa từ cấp tương ứng của bố cục, bản cái
has = lambda q: (q._p.pPr is not None and q._p.pPr.find(A + 'buChar') is not None) or any(e.find(A + 'buChar') is not None for src in (lay, mst) for e in src.iter(A + 'lvl%dpPr' % (q.level + 1)))
print(json.dumps({
  'tsz': [sz(r) for q in title.text_frame.paragraphs for r in q.runs],
  'body': [{'lvl': q.level, 'algn': str(q.alignment), 'ln': q.line_spacing, 'bu': has(q),
            'runs': [[r.text, r.font.bold, col(r), r.font._rPr.get('strike'), r.font.name] for r in q.runs]} for q in body.text_frame.paragraphs],
  'rect': [[r.text, r.font.bold, sz(r)] for q in rect.text_frame.paragraphs for r in q.runs],
  'ralgn': str(rect.text_frame.paragraphs[0].alignment), 'ranchor': rect.text_frame._bodyPr.get('anchor'),
}, ensure_ascii=False))
`, saved], { encoding: 'utf8' }));
  expect.deepEqual(j.tsz, [54]);
  expect.equal(j.body.length, 3);
  expect.deepEqual(j.body.map((q) => q.lvl), [0, 0, 1]);
  expect.ok(j.body.every((q) => q.bu), 'thiếu dấu đầu dòng buChar');
  expect.equal(j.body[0].ln, 1.5);
  expect.match(j.body[0].algn, /JUSTIFY/);
  expect.deepEqual(j.body[0].runs.filter((r) => r[1]).map((r) => r[0]), ['giao']);
  const ws = j.body[1].runs.find((r) => r[0] === 'Writer, Sheet');
  expect.ok(ws && ws[2] === 'C00000' && ws[3] === 'sngStrike' && ws[4] === other, 'đoạn 2: ' + JSON.stringify(j.body[1].runs));
  expect.deepEqual(j.rect, [['Ảnh · Bảng · Biểu đồ', true, 20]]);
  expect.match(j.ralgn, /LEFT/);
  expect.equal(j.ranchor, 'b');

  step('Đặt lại trang chiếu: tiêu đề và nội dung về định dạng của bố cục, nội dung giữ nguyên');
  await page.click('.tabs button:text-is("Trang đầu")');
  await page.click('.ribbon button:has-text("Đặt lại")'); await tick();
  expect.deepEqual(await fs(`${st} [data-ph="title"] .rt span`), ["38px"]);
  expect.deepEqual(await page.$$eval(`${st} [data-ph="body"] .rt-p`, (els) => els.map((e) => e.getAttribute('data-bu') + ' ' + e.textContent)), ['• Hoàn thành khung giao diện Ribbon', '• Writer, Sheet, Slide dùng chung nền tảng', '– Gõ tiếng Việt ổn định']);
  await page.keyboard.press('ControlOrMeta+z'); await tick();
  expect.deepEqual(await fs(`${st} [data-ph="title"] .rt span`), ['54px']);
};
