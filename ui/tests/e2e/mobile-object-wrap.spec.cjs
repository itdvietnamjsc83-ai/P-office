/* L40-04, L40-05, L40-06 (01/01/2027): sơ đồ, hình khối, ảnh bằng ngón tay.
   Khung chọn phải trùng hình ở mọi kiểu bố trí; chạm vào chữ trong hình là chọn cả hình; Căn trái, giữa, phải dời cả hình, không đổi chữ bên trong;
   chữ không chui dưới hình; thu nhỏ sơ đồ thì chữ co theo; hộp Bố trí áp dụng đúng ô minh họa; lưu rồi mở lại còn nguyên. */
const { join } = require('node:path'), { execFileSync } = require('node:child_process'), { kit } = require('./lib/focus.cjs'), W = require('./lib/wedit.cjs');
const PY = `
import sys, io, zlib, struct
from docx import Document
from docx.shared import Cm
def png(w, h):
    raw = b''.join(b'\\0' + b'\\x30\\x80\\xc0' * w for _ in range(h))
    c = lambda t, b: struct.pack('>I', len(b)) + t + b + struct.pack('>I', zlib.crc32(t + b)); return b'\\x89PNG\\r\\n\\x1a\\n' + c(b'IHDR', struct.pack('>IIBBBBB', w, h, 8, 2, 0, 0, 0)) + c(b'IDAT', zlib.compress(raw)) + c(b'IEND', b'')
d = Document(); d.add_heading('Tiêu đề', 1)
for i in range(6):
    if i == 1 and sys.argv[2] == '1': d.add_picture(io.BytesIO(png(200, 100)), width=Cm(6))
    d.add_paragraph('Đoạn %d: ' % (i + 1) + 'chữ chạy quanh hình để xem dòng có tránh hình hay không, ' * 7)
d.save(sys.argv[1])`;
const ST = (H) => {
  const ed = document.querySelector(H + '.body-ed'), g = [...ed.querySelectorAll('.obj-group, .wsh, img')].find((x) => !x.parentElement.closest('.obj-group, .wsh')); if (!g) return null;
  const R = (x) => x.getBoundingClientRect(), r = R(g), e = R(ed), b = document.querySelector(H + '.obj-box'), k = b && R(b), cs = getComputedStyle(ed), z = e.width / ed.offsetWidth, L = e.left + parseFloat(cs.paddingLeft) * z, Q = e.right - parseFloat(cs.paddingRight) * z;
  const over = Math.max(0, ...[...g.querySelectorAll('svg, .wsh-tx')].map(R).filter((q) => q.width).map((q) => Math.max(r.left - q.left, r.top - q.top, q.right - r.right, q.bottom - r.bottom)));
  let hid = 0, lf = 0, rt = 0; const w = document.createTreeWalker(ed, 4);
  for (let n; (n = w.nextNode());) { if (g.contains(n) || !n.data.trim()) continue; const q = document.createRange(); q.selectNodeContents(n); for (const c of q.getClientRects()) { if (c.width < 3 || c.bottom < r.top + 3 || c.top > r.bottom - 3) continue; if (c.right <= r.left + 3) lf++; else if (c.left >= r.right - 3) rt++; else hid++; } }
  const n = getSelection().anchorNode, at = n && (n.nodeType === 1 ? n : n.parentElement);
  return { wrap: g.dataset.wrap ?? 'inline', frame: k ? Math.round(Math.max(Math.abs(k.left - r.left), Math.abs(k.top - r.top), Math.abs(k.right - r.right), Math.abs(k.bottom - r.bottom))) : -1, over: Math.round(over), L: Math.round(r.left - L), R: Math.round(Q - r.right), y: Math.round(r.top - e.top), w: Math.round(r.width), h: Math.round(r.height), hid, lf, rt,
    al: [...g.querySelectorAll('.wsh-tx [data-b="p"]')].map((x) => getComputedStyle(x).textAlign).join(), inTx: !!at?.closest('.wsh-tx'), tall: [...g.querySelectorAll('.wsh-tx')].filter((t) => t.textContent.trim() && t.scrollHeight > t.clientHeight + 3).length };
};
module.exports = async ({ page, baseURL, expect, step, out }) => {
  if (page.context().browser().browserType().name() !== 'chromium') { step('Cần CDP để phát chạm thật'); return; }
  const f0 = join(out, 'mow-0.docx'), f1 = join(out, 'mow-1.docx'); execFileSync('python3', ['-I', '-c', PY, f0, '0']); execFileSync('python3', ['-I', '-c', PY, f1, '1']);
  const { cx, p, errs, H, T, drag, open } = await kit({ page, baseURL }); p.setDefaultTimeout(8000);
  const st = () => p.evaluate(ST, H), tab = async (n) => { await p.locator(':is(.m-tabs, .t-tabs) button:visible', { hasText: n }).first().tap(); await p.waitForTimeout(250); };
  const cmd = async (n) => { const l = p.locator(':is(.t-bar, .t-dock, .m-sheet) button:visible', { hasText: n }).first(); await l.scrollIntoViewIfNeeded(); await l.tap(); await p.waitForTimeout(250); };
  const alignTo = async (n) => { await tab(/^Trang đầu$/); const l = p.locator(`button[title*="${n}"]:visible`).first(); await l.scrollIntoViewIfNeeded(); await l.tap(); await p.waitForTimeout(400); };
  const layout = async (card, more) => { await tab(/^Định dạng hình$/); await cmd(/^Bố trí$/); await p.locator('.wrap-opt', { hasText: card }).tap(); if (more) await more(); await p.locator('.dlg button', { hasText: /^OK$/ }).tap(); await p.waitForTimeout(600); };
  const fit = (s, who) => { expect.ok(s.frame >= 0 && s.frame <= 1, `${who}: khung chọn lệch hình ${JSON.stringify(s)}`); expect.ok(s.over <= 6, `${who}: hình con rời khung ${JSON.stringify(s)}`); if (!/front|behind/.test(s.wrap)) expect.equal(s.hid, 0, `${who}: hình che chữ ${JSON.stringify(s)}`); };
  const put = { 'sơ đồ': async () => { await tab(/^Chèn$/); await cmd('SmartArt'); await p.locator('.sma-grid [title="Tỏa tròn"]').tap(); await p.locator('.dlg button', { hasText: 'Đồng ý' }).tap(); await p.waitForTimeout(700); },
    'hình khối': async () => { await tab(/^Chèn$/); await cmd(/^Hình khối$/); await p.locator('.pop-menu .pm-item[title="Đám mây"]').last().tap(); await p.waitForTimeout(600); },
    'ảnh': async () => { const b = await p.locator(H + '.body-ed img').boundingBox(); await p.touchscreen.tap(b.x + b.width / 2, b.y + b.height / 2); await p.waitForTimeout(400); } };
  const start = async (kind, w, h) => { await p.goto('about:blank'); await open(w, h, '', kind === 'ảnh' ? f1 : f0); const q = await p.locator(H + '.body-ed p').nth(1).boundingBox(); await p.touchscreen.tap(q.x + 40, q.y + 12); await p.waitForTimeout(400); await put[kind](); return st(); };
  const tapText = async () => { // bỏ chọn rồi chạm đúng vào chữ (hoặc giữa hình)
    const q = await p.evaluate((H) => { const g = [...document.querySelectorAll(H + '.body-ed :is(.obj-group, .wsh, img)')].find((x) => !x.parentElement.closest('.obj-group, .wsh')), r = g.getBoundingClientRect(), t = [...g.querySelectorAll('.wsh-tx [data-b] span')].find((x) => x.textContent.trim())?.getBoundingClientRect() ?? r; return { r: [r.top, r.bottom], t: [t.left + t.width / 2, t.top + t.height / 2] }; }, H);
    const e = await p.evaluate(([H, a, b]) => { for (const x of document.querySelectorAll(H + '.body-ed > p')) for (const c of x.getClientRects()) { const y = c.bottom - 12; if (y > 200 && y < innerHeight - 130 && (y < a - 15 || y > b + 15) && x.textContent.length > 50) return [c.left + 30, y]; } return null; }, [H, ...q.r]); expect.ok(e, 'không có chỗ để bỏ chọn');
    await p.touchscreen.tap(...e); await p.waitForTimeout(700); expect.equal((await st()).frame, -1, 'chưa bỏ chọn'); await p.touchscreen.tap(...q.t); await p.waitForTimeout(500); return q.t; };
  for (const kind of (process.env.K ? [process.env.K] : ['sơ đồ', 'hình khối', 'ảnh'])) {
    step(`${kind}: bố trí theo từng ô minh họa, khung khớp, chữ nằm đúng chỗ`);
    let s0 = await start(kind, 712, 829); fit(s0, kind + ' vừa chèn');
    await tab(/^Định dạng hình$/); await cmd(/^Bố trí$/); await p.locator('.dlg .field', { hasText: 'Rộng' }).locator('input').fill('60'); await p.locator('.dlg button', { hasText: /^OK$/ }).tap(); await p.waitForTimeout(600);
    let s = await st(); fit(s, kind + ' thu nhỏ'); expect.equal(s.tall, 0, 'chữ tràn khỏi ô khi thu nhỏ'); const y0 = s.y;
    await layout('Hình bên trái'); s = await st(); fit(s, 'bên trái'); expect.ok(Math.abs(s.L) < 4 && s.rt > 2 && !s.lf, 'bên trái ' + JSON.stringify(s));
    await layout('Hình bên phải'); s = await st(); fit(s, 'bên phải'); expect.ok(Math.abs(s.R) < 4 && s.lf > 2 && !s.rt, 'bên phải ' + JSON.stringify(s));
    await layout('Chữ ở trên'); s = await st(); fit(s, 'trên dưới'); expect.ok(!s.lf && !s.rt, 'trên dưới ' + JSON.stringify(s)); const y1 = s.y;
    for (const [a, ok] of [['Căn phải', (x) => Math.abs(x.R) < 4], ['Căn giữa', (x) => Math.abs(x.L - x.R) < 5], ['Căn trái', (x) => Math.abs(x.L) < 4]]) { await alignTo(a); s = await st(); fit(s, 'trên dưới, ' + a); expect.ok(ok(s), `${a} sai chỗ ${JSON.stringify(s)}`); expect.ok(Math.abs(s.y - y1) < 5, `${a} làm hình nhảy dọc ${y1} → ${s.y}`); expect.equal(s.al, s0.al, a + ' đổi cả chữ trong hình'); }
    await layout('sau chữ'); s = await st(); fit(s, 'sau chữ'); expect.ok(s.hid > 2 && Math.abs(s.y - y1) < 30, 'sau chữ ' + JSON.stringify(s));
    await layout('che lên'); s = await st(); fit(s, 'che lên'); expect.equal(s.wrap, 'front');
    await layout('Cùng dòng'); s = await st(); fit(s, 'cùng dòng'); expect.equal(s.wrap, 'inline'); expect.ok(Math.abs(s.y - y0) < 30, `cùng dòng không về chỗ cũ ${y0} → ${s.y}`);

    step(`${kind}: chạm vào chữ bên trong chọn cả hình; căn và chạm giữ tác động cả hình`);
    await layout('Hình bên trái'); const t = await tapText(); s = await st(); fit(s, 'chạm chọn'); expect.ok(!s.inTx, 'con trỏ rơi vào chữ trong hình');
    await alignTo('Căn phải'); s = await st(); fit(s, 'căn phải'); expect.ok(Math.abs(s.R) < 4 && s.lf > 2, 'căn phải ' + JSON.stringify(s)); expect.equal(s.al, s0.al);
    await alignTo('Căn trái'); await T('touchStart', [t]); await p.waitForTimeout(1750); await T('touchEnd', []); await p.waitForTimeout(400);
    const m = await p.locator('.pop-menu').first().innerText(); expect.match(m, /Chữ quanh|Bố trí|Xóa/); expect.ok(!/Phông chữ…|Đoạn văn…/.test(m), m); s = await st(); expect.ok(!s.inTx && s.frame <= 1, 'chạm giữ làm mất chọn hình'); for (let i = 0; i < 4 && await p.locator('.pop-menu').count(); i++) { await p.keyboard.press('Escape'); await p.waitForTimeout(150); }

    step(`${kind}: lưu, mở lại còn nguyên bố trí`);
    await alignTo('Căn phải'); const a = await st(), f = join(out, `mow-${kind === 'ảnh' ? 'anh' : kind === 'sơ đồ' ? 'sodo' : 'hinh'}.docx`), dl = p.waitForEvent('download'); await p.evaluate(() => { delete window.showSaveFilePicker; }); await p.keyboard.press('Control+s'); await (await dl).saveAs(f);
    await p.goto('about:blank'); await open(712, 829, '', f); await p.waitForTimeout(500); s = await st(); expect.equal(s.wrap, a.wrap); expect.ok(Math.abs(s.R - a.R) < 4 && Math.abs(s.w - a.w) < 4 && Math.abs(s.y - a.y) < 8 && !s.hid && s.lf > 2, `mở lại ${JSON.stringify(a)} → ${JSON.stringify(s)}`);
    await tapText(); s = await st(); fit(s, 'mở lại, chạm chọn'); expect.ok(!s.inTx); await alignTo('Căn trái'); s = await st(); fit(s, 'mở lại, căn trái'); expect.ok(Math.abs(s.L) < 4, 'mở lại, căn trái ' + JSON.stringify(s));
    if (kind === 'sơ đồ') { const b = await p.locator(H + '.obj-h.br').boundingBox(); await drag(b.x + b.width / 2, b.y + b.height / 2, b.x - 60, b.y - 50); s = await st(); fit(s, 'mở lại, kéo nhỏ'); expect.equal(s.tall, 0, 'mở lại: chữ không co theo khung'); }
  }
  step('màn ngoài: bảng minh họa nằm gọn, nút OK luôn thấy'); await start('sơ đồ', 384, 832); await tab(/^Định dạng hình$/); await cmd(/^Bố trí$/);
  const d = await p.evaluate(() => { const R = (s) => document.querySelector(s).getBoundingClientRect(), g = [...document.querySelectorAll('.wrap-opt')]; return { n: g.length, cut: g.filter((x) => x.scrollWidth > x.clientWidth + 1 || x.getBoundingClientRect().right > innerWidth).length, dlg: R('.dlg').right <= innerWidth + 1 && R('.dlg').bottom <= innerHeight + 1 }; }); expect.equal(d.n, 8); expect.equal(d.cut, 0, 'ô minh họa bị cắt'); expect.ok(d.dlg, 'hộp tràn màn hình');
  expect.deepEqual(errs, []); await cx.close();
};
