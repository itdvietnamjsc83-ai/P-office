/* Hình vẽ của Word (W13, góp ý 17/12/2026): "bản gốc có 2 đường kẻ, nhưng trên P.o không thể hiện được đường kẻ này";
   lưu thành tệp mới rồi mở lại trên Word thì mất định dạng. Tệp mẫu thể thức NĐ 30 có đủ loại hình Word hay dùng:
   đường kẻ DrawingML (kèm VML dự phòng) neo trong ô bảng, đường VML kiểu cũ, connector Word 2003, hộp văn bản căn phải
   theo lề, hộp VML "DỰ THẢO", nhóm hình, hình chữ nhật/elip/mũi tên, hình nội dòng, con dấu nằm sau chữ.
   Kiểm: vị trí trên trang đúng như Word (mm), lưu ngay giữ nguyên XML gốc từng hình, chọn/kéo/Hoàn tác/Làm lại,
   gõ chữ trong hộp văn bản, chèn hình + tô màu + đổi cỡ, chèn hộp văn bản, lưu → mở lại đúng vị trí, LibreOffice dựng 1 trang. */
const { join } = require('node:path');
const { readFileSync, mkdirSync } = require('node:fs');
const { execFileSync } = require('node:child_process');
const JSZip = require('jszip');
const W = require('./lib/wedit.cjs');

const MARK = /QUYẾT ĐỊNH/;
const docXml = async (f) => (await JSZip.loadAsync(readFileSync(f))).file('word/document.xml').async('string');
/** vị trí mọi hình so với mép trang 1 (mm) */
const geo = (page) => page.evaluate(() => {
  const pg = document.querySelector('.sheet-ov').getBoundingClientRect(); const k = 210 / pg.width;
  return Array.from(document.querySelectorAll('.body-ed .wsh, .body-ed img[data-anc]')).map((e) => {
    const r = e.getBoundingClientRect();
    return { name: e.classList.contains('wsh') ? JSON.parse(e.dataset.ws).prst ?? JSON.parse(e.dataset.ws).k : 'img', wrap: e.dataset.wrap ?? '', x: +((r.left - pg.left) * k).toFixed(2), y: +((r.top - pg.top) * k).toFixed(2), w: +(r.width * k).toFixed(2), h: +(r.height * k).toFixed(2), tx: e.querySelector('.wsh-tx')?.textContent ?? '' };
  });
});
const near = (a, b, tol = 0.6) => Math.abs(a - b) <= tol;

module.exports = async ({ page, baseURL, expect, step, out }) => {
  const f = join(out, 'shapes.docx');
  execFileSync('python3', [join(__dirname, '..', 'fixtures', 'make_shapes_docx.py'), f]);
  const lo = join(out, 'lo-shapes'); mkdirSync(lo, { recursive: true });
  const errs = []; page.on('pageerror', (e) => errs.push(String(e)));

  step('Mở tệp: mọi hình hiện đúng chỗ như Word (hộp "Mẫu số 01" căn phải theo lề, cách mép trên 8 mm; hộp DỰ THẢO cách lề 300 pt; con dấu sau chữ)');
  await W.openDocx(page, baseURL, f, MARK);
  const g0 = await geo(page);
  expect.ok(g0.length >= 12, `đủ hình (${g0.length})`);
  const mau = g0.find((s) => /Mẫu số 01/.test(s.tx));
  expect.ok(mau && near(mau.x + mau.w, 195) && near(mau.y, 8) && near(mau.w, 30), `Mẫu số 01 ở góc phải trên: ${JSON.stringify(mau)}`);
  const du = g0.find((s) => /DỰ THẢO/.test(s.tx));
  expect.ok(du && near(du.x, 30 + 300 * 25.4 / 72) && near(du.w, 90 * 25.4 / 72), `DỰ THẢO cách lề trái 300 pt: ${JSON.stringify(du)}`);
  const lines = g0.filter((s) => s.name === 'line' || /Connector/.test(s.name));
  expect.ok(lines.length >= 4 && lines.every((s) => s.w > 10 && s.h < 2), `đường kẻ nằm ngang, thấy được: ${JSON.stringify(lines)}`);
  const seal = g0.find((s) => s.name === 'img');
  expect.equal(seal?.wrap, 'behind', 'con dấu nằm sau chữ');
  // đường kẻ dưới Tiêu ngữ: neo vào đoạn "Độc lập - Tự do - Hạnh phúc" trong ô phải (layoutInCell), cách mép trái vùng chữ
  // của ô 900000 EMU (25 mm; lề trong ô mặc định của Word 1,9 mm), cách đầu đoạn 228600 EMU (6,35 mm)
  const tn = await page.evaluate(() => { const pg = document.querySelector('.sheet-ov').getBoundingClientRect(); const k = 210 / pg.width; const p = Array.from(document.querySelectorAll('.body-ed td p')).find((x) => /Độc lập/.test(x.textContent)); const td = p.closest('td').getBoundingClientRect(); return { x: (td.left - pg.left) * k + 1.9 + 25, y: (p.getBoundingClientRect().top - pg.top) * k + 6.35 }; });
  const tnl = lines.find((s) => near(s.x, tn.x, 0.8) && near(s.y, tn.y, 0.8) && near(s.w, 60));
  expect.ok(tnl, `có đường kẻ dưới Tiêu ngữ đúng chỗ (mong đợi ${JSON.stringify(tn)}; có ${JSON.stringify(lines)})`);

  step('Lưu ngay (Ctrl+S): XML từng hình giữ nguyên như tệp gốc; LibreOffice dựng 1 trang');
  const s0 = await W.saveDocx(page, join(out, 'shapes-saved0.docx'));
  const x0 = await docXml(f); const x1 = await docXml(s0);
  // so sánh sau khi bỏ khai báo không gian tên (đoạn XML giữ nguyên được ghi kèm xmlns – cùng nghĩa với tệp gốc)
  const norm = (x) => x.replace(/ xmlns:\w+="[^"]*"/g, '').replace(/<([\w:]+)([^>]*)><\/\1>/g, '<$1$2/>');
  const drawings = (x) => (norm(x).match(/<wp:(anchor|inline)\b[\s\S]*?<\/wp:\1>/g) || []);
  const n1 = norm(x1);
  const lost = drawings(x0).filter((d) => !n1.includes(d));
  expect.equal(lost.length, 0, `hình bị viết lại khi chưa sửa: ${lost.map((d) => (/name="([^"]*)"/.exec(d) || [])[1]).join(', ')}`);
  for (const t of ['<v:line', '#_x0000_t32', '<v:rect', 'behindDoc="1"', 'layoutInCell="1"']) expect.ok(x1.includes(t), `giữ ${t}`);
  expect.equal(W.loPages(s0, lo), 1, 'LibreOffice: 1 trang');

  step('Bấm chọn đường kẻ dưới Tiêu ngữ → khung chọn + tab Định dạng hình; kéo 40 px → vị trí neo đổi; Hoàn tác/Làm lại');
  const lineAt = () => page.evaluate((y) => { const pg = document.querySelector('.sheet-ov').getBoundingClientRect(); const k = 210 / pg.width; const e = Array.from(document.querySelectorAll('.body-ed .wsh')).find((x) => JSON.parse(x.dataset.ws).prst === 'line' && Math.abs((x.getBoundingClientRect().top - pg.top) * k - y) < 3); const r = e.getBoundingClientRect(); return { anc: JSON.parse(e.dataset.anc), x: r.left, y: r.top, w: r.width }; }, tnl.y);
  const a0 = await lineAt();
  await page.mouse.click(a0.x + a0.w / 2, a0.y + 0.5); await W.settle(page);
  const box = await page.evaluate(() => { const r = document.querySelector('.obj-box')?.getBoundingClientRect(); return r && { x: r.left, y: r.top, w: r.width, h: r.height }; });
  expect.ok(box && box.h >= 6, 'khung chọn đường kẻ (cao tối thiểu để bấm được)');
  expect.ok(await page.locator('.tabs button:text-is("Định dạng hình"):visible').count(), 'tab ngữ cảnh Định dạng hình');
  await page.mouse.move(box.x + box.w / 2, box.y + box.h / 2); await page.mouse.down();
  await page.mouse.move(box.x + box.w / 2 + 20, box.y + box.h / 2 + 5, { steps: 4 }); await page.mouse.move(box.x + box.w / 2 + 40, box.y + box.h / 2 + 10, { steps: 4 }); await page.mouse.up();
  await W.settle(page, 500);
  const a1 = await page.evaluate(() => { const e = document.querySelector('.obj-box'); return e && document.querySelectorAll('.body-ed .wsh').length; });
  const moved = await page.evaluate((x0) => Array.from(document.querySelectorAll('.body-ed .wsh[data-anc]')).map((e) => JSON.parse(e.dataset.anc)).find((a) => a.hr === x0.hr && Math.abs(a.x - x0.x - 40) < 1.5), a0.anc);
  expect.ok(a1 && moved, `kéo đường kẻ: x neo ${a0.anc.x} → ${moved?.x}`);
  await page.keyboard.press('Escape');
  await page.keyboard.press('ControlOrMeta+z'); await W.settle(page, 500);
  const u = await lineAt(); expect.ok(near(u.anc.x, a0.anc.x, 0.05) && near(u.anc.y, a0.anc.y, 0.05) && near(u.x, a0.x, 1), 'Hoàn tác: đường kẻ về chỗ cũ');
  await page.keyboard.press('ControlOrMeta+y'); await W.settle(page, 500);
  expect.ok(await page.evaluate((x0) => Array.from(document.querySelectorAll('.body-ed .wsh[data-anc]')).some((e) => { const a = JSON.parse(e.dataset.anc); return a.hr === x0.hr && Math.abs(a.x - x0.x - 40) < 1.5; }), a0.anc), 'Làm lại: đường kẻ dời lại');

  step('Gõ chữ trong hộp văn bản "Mẫu số 01" → "Mẫu số 01a"');
  const tb = await page.evaluate(() => { const t = Array.from(document.querySelectorAll('.body-ed .wsh-tx')).find((x) => /Mẫu số 01/.test(x.textContent)); const r = t.getBoundingClientRect(); return { x: r.left, y: r.top, w: r.width, h: r.height }; });
  await page.mouse.click(tb.x + tb.w - 12, tb.y + tb.h / 2);
  await page.keyboard.press('End'); await page.keyboard.type('a'); await W.settle(page, 400);
  expect.ok(await page.evaluate(() => Array.from(document.querySelectorAll('.body-ed .wsh-tx')).some((x) => x.textContent.trim() === 'Mẫu số 01a')), 'chữ gõ vào hộp văn bản');

  step('Chèn › Hình dạng › Hình chữ nhật ở cuối đoạn "Theo đề nghị…" → tô đỏ, kéo tay cầm đổi cỡ; Chèn › Hộp văn bản rồi gõ chữ');
  await page.keyboard.press('Escape');
  await W.caretAt(page, /^Theo đề nghị/, 'end');
  await page.locator('.tabs button:text-is("Chèn"):visible').first().click();
  await page.click('button:has-text("Hình khối")');
  await page.locator('.pop-menu .pm-item[title="Hình chữ nhật"]').first().click(); await page.keyboard.press('Enter'); await W.settle(page, 500);
  const ins = await page.evaluate(() => { const e = Array.from(document.querySelectorAll('.body-ed .wsh')).find((x) => !x.dataset.kobj); return e && { par: e.closest('p')?.textContent.slice(0, 20), anc: JSON.parse(e.dataset.anc) }; });
  expect.ok(ins && /^Theo đề nghị/.test(ins.par) && ins.anc.vr === 'paragraph', `hình neo vào đoạn có con trỏ (${JSON.stringify(ins)})`);
  expect.ok(await page.locator('.obj-box').count(), 'hình mới được chọn sẵn');
  await page.locator('.tabs button:text-is("Định dạng hình"):visible').first().click();
  await page.click('button:has-text("Tô màu hình")');
  await page.locator('.pop-menu .pm-sw[title^="Đỏ"]').first().click(); await W.settle(page);
  const fill = await page.evaluate(() => JSON.parse(Array.from(document.querySelectorAll('.body-ed .wsh')).find((x) => !x.dataset.kobj).dataset.ws).fill);
  expect.ok(fill && /^#c00000$/i.test(fill.c), `tô màu đỏ (${JSON.stringify(fill)})`);
  const h = await page.evaluate(() => { const r = document.querySelector('.obj-h.br')?.getBoundingClientRect(); return r && { x: r.left + r.width / 2, y: r.top + r.height / 2 }; });
  const w0 = await page.evaluate(() => JSON.parse(Array.from(document.querySelectorAll('.body-ed .wsh')).find((x) => !x.dataset.kobj).dataset.ws).w);
  await page.mouse.move(h.x, h.y); await page.mouse.down(); await page.mouse.move(h.x + 40, h.y + 20, { steps: 5 }); await page.mouse.up(); await W.settle(page, 400);
  const sz = await page.evaluate(() => JSON.parse(Array.from(document.querySelectorAll('.body-ed .wsh')).find((x) => !x.dataset.kobj).dataset.ws));
  expect.ok(near(sz.w, w0 + 40, 2), `đổi cỡ: rộng ${w0} → ${sz.w}`);
  await page.keyboard.press('Escape');
  await W.caretAt(page, /^Căn cứ Luật/, 'end');
  await page.locator('.tabs button:text-is("Chèn"):visible').first().click();
  await page.click('button:has-text("Hộp văn bản")'); await page.keyboard.press('Enter'); await W.settle(page, 500);
  await page.keyboard.type('Ghi chú mới'); await W.settle(page, 400);
  expect.ok(await page.evaluate(() => Array.from(document.querySelectorAll('.body-ed .wsh-tx')).some((x) => /Ghi chú mới/.test(x.textContent))), 'gõ chữ ngay vào hộp văn bản vừa chèn');
  await page.keyboard.press('Escape'); await page.keyboard.press('Escape');

  step('Lưu → mở lại: mọi hình đúng vị trí, cỡ như trước khi lưu; hình mới ghi DrawingML Word 2010; LibreOffice dựng 1 trang');
  const g1 = await geo(page);
  const s1 = await W.saveDocx(page, join(out, 'shapes-saved1.docx'));
  const x2 = await docXml(s1);
  expect.ok(/<a:prstGeom prst="rect">[\s\S]{0,80}<a:solidFill><a:srgbClr val="C00000"/.test(x2), 'hình chữ nhật mới tô đỏ');
  expect.ok(x2.includes('Mẫu số 01a') && x2.includes('Ghi chú mới'), 'chữ trong hộp văn bản');
  expect.ok(/<mc:Choice Requires="wps">/.test(x2), 'hình mới trong mc:AlternateContent như Word');
  expect.equal(W.loPages(s1, lo), 1, 'LibreOffice: 1 trang');
  await W.openDocx(page, baseURL, s1, MARK);
  const g2 = await geo(page);
  expect.equal(g2.length, g1.length, 'đủ số hình sau khi mở lại');
  const bad = [];
  for (const a of g1) {
    const b = g2.find((s) => s.name === a.name && s.tx === a.tx && near(s.x, a.x) && near(s.y, a.y));
    if (!b || !near(b.w, a.w) || !near(b.h, a.h)) bad.push(`${a.name}${a.tx ? ` “${a.tx}”` : ''} ${a.x},${a.y} ${a.w}×${a.h}`);
  }
  expect.equal(bad.length, 0, `hình lệch sau khi mở lại: ${bad.join('; ')}`);
  expect.equal(errs.length, 0, `lỗi trang: ${errs.slice(0, 3).join(' | ')}`);
};
