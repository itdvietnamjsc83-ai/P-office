/* L41-01, L41-02 (01/01/2027): một ô trong sơ đồ bằng ngón tay.
   Chạm lần đầu chọn cả sơ đồ, chạm tiếp vào một ô chọn riêng ô đó: Đổi hình, Tô màu, căn chữ, kéo, xóa chỉ tác động ô ấy; bỏ nhóm thì các ô đứng yên; đúng cả với sơ đồ mở lại từ tệp. */
const { join } = require('node:path'), { execFileSync } = require('node:child_process'), { kit } = require('./lib/focus.cjs');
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
module.exports = async ({ page, baseURL, expect, step, out }) => {
  if (page.context().browser().browserType().name() !== 'chromium') { step('Cần CDP để phát chạm thật'); return; }
  const f0 = join(out, 'msp-0.docx'); execFileSync('python3', ['-I', '-c', PY, f0, '0']);
  const { cx, p, errs, H, T, drag, open } = await kit({ page, baseURL }); p.setDefaultTimeout(8000);
  const tab = async (n) => { await p.locator(':is(.m-tabs, .t-tabs) button:visible', { hasText: n }).first().tap(); await p.waitForTimeout(250); };
  const cmd = async (n) => { const l = p.locator(':is(.t-bar, .t-dock, .m-sheet) button:visible', { hasText: n }).first(); await l.scrollIntoViewIfNeeded(); await l.tap(); await p.waitForTimeout(250); };
  const shapes = () => p.evaluate((H) => { const ed = document.querySelector(H + '.body-ed'), z = ed.getBoundingClientRect().width / ed.offsetWidth, e = ed.getBoundingClientRect(), o = {}; for (const x of ed.querySelectorAll('.wsh')) { const t = x.textContent.trim(), w = JSON.parse(x.dataset.ws); if (!t || w.k !== 'sp') continue; const r = x.getBoundingClientRect(), b = x.querySelector('[data-b]'); o[t] = { prst: w.prst, fill: w.fill?.c, al: b && getComputedStyle(b).textAlign, x: Math.round((r.left - e.left) / z), y: Math.round((r.top - e.top) / z), w: Math.round(r.width / z), at: [r.left + r.width / 2, r.top + r.height / 2] }; } return o; }, H);
  const sel = () => p.evaluate((H) => { const b = [...document.querySelectorAll(H + '.obj-box')].map((x) => x.getBoundingClientRect()), n = getSelection().anchorNode; return { n: b.length, w: b[0] && Math.round(b[0].width), x: b[0]?.left, y: b[0]?.top, inTx: !!(n && (n.nodeType === 1 ? n : n.parentElement).closest('.wsh-tx')) }; }, H);
  const at = async (name) => { const q = await p.evaluate(([H, n]) => { const x = [...document.querySelectorAll(H + '.body-ed .wsh-tx [data-b]')].find((e) => e.textContent.trim() === n).getBoundingClientRect(); return [x.left + x.width / 2, x.top + x.height / 2]; }, [H, name]); await p.touchscreen.tap(...q); await p.waitForTimeout(650); return q; };
  const only = (a, b, who, f) => { for (const k of Object.keys(a)) if (k !== who) for (const v of ['prst', 'fill', 'al', 'x', 'y', 'w']) expect.ok(a[k][v] === b[k]?.[v] || (typeof a[k][v] === 'number' && Math.abs(a[k][v] - b[k][v]) <= 1), `${f}: "${k}" cũng đổi ${v} ${a[k][v]} → ${b[k]?.[v]}`); };
  const start = async () => { await p.goto('about:blank'); await open(712, 829, '', f0); const q = await p.locator(H + '.body-ed p').nth(1).boundingBox(); await p.touchscreen.tap(q.x + 40, q.y + 12); await p.waitForTimeout(400); await tab(/^Chèn$/); await cmd('SmartArt'); await p.locator('.sma-grid [title="Danh sách khối cơ bản"]').tap(); await p.locator('.dlg button', { hasText: 'Đồng ý' }).tap(); await p.waitForTimeout(800); };
  const wrap = async (n) => { await tab(/^Định dạng hình$/); await cmd(/^Chữ quanh hình$/); await p.locator('.pop-menu button:visible').filter({ hasText: n }).first().tap(); await p.waitForTimeout(600); };
  const A = 'Ý thứ hai', B = 'Ý thứ tư';
  const work = async (who) => {
    let g = await sel(); await at(A); let s = await sel(); expect.ok(s.n === 1 && s.w < g.w * 0.6 && !s.inTx, `${who}: chạm tiếp chưa chọn riêng ô ${JSON.stringify([g, s])}`);
    let a = await shapes(); await tab(/^Định dạng hình$/); await cmd(/^Đổi hình$/); await p.locator('.pop-menu .pm-item[title="Hình thoi"]').first().tap(); await p.waitForTimeout(600);
    let b = await shapes(); expect.equal(b[A].prst, 'diamond', who + ': chưa đổi hình'); only(a, b, A, who + ', Đổi hình'); s = await sel(); expect.equal(s.n, 1, 'mất chọn ô sau khi đổi hình');
    await at(B); a = await shapes(); await tab(/^Định dạng hình$/); await cmd(/^Tô màu hình$/); await p.locator('.pop-menu button:visible').nth(12).tap(); await p.waitForTimeout(600); b = await shapes(); expect.ok(b[B].fill !== a[B].fill, who + ': chưa tô màu'); only(a, b, B, who + ', Tô màu');
    a = b; await tab(/^Trang đầu$/); const r = p.locator('button[title*="Căn phải"]:visible').first(); await r.scrollIntoViewIfNeeded(); await r.tap(); await p.waitForTimeout(500); b = await shapes(); expect.equal(b[B].al, 'right'); only(a, b, B, who + ', Căn phải'); expect.ok(Math.abs(a[B].x - b[B].x) <= 1, 'căn phải dời cả ô');
    const u = p.locator('button[title^="Hoàn tác"]:visible').first(); await u.tap(); await p.waitForTimeout(600); b = await shapes(); expect.equal(b[B].al, a[B].al, who + ': Hoàn tác'); expect.equal(b[A].prst, 'diamond');
  };
  for (const w of ['cùng dòng', 'trên và dưới', 'nằm trước chữ']) {
    step(`sơ đồ ${w}: chọn riêng một ô, Đổi hình, Tô màu, căn chữ chỉ tác động ô đó`); await start(); if (w !== 'cùng dòng') await wrap(w); await work(w);
    if (w === 'nằm trước chữ') break;
    step(`sơ đồ ${w}: lưu, mở lại, chọn riêng một ô`); const a = await shapes(), f = join(out, 'msp-1.docx'), dl = p.waitForEvent('download'); await p.evaluate(() => { delete window.showSaveFilePicker; }); await p.keyboard.press('Control+s'); await (await dl).saveAs(f);
    await p.goto('about:blank'); await open(712, 829, '', f); await p.waitForTimeout(500); await at('Ý thứ ba'); let s = await sel(); expect.equal(s.n, 1); const W0 = s.w; await at('Ý thứ ba'); s = await sel(); expect.ok(s.w < W0 * 0.6, 'mở lại: chưa chọn riêng ô');
    let b = await shapes(); for (const k of Object.keys(a)) { expect.equal(b[k].prst, a[k].prst, k); expect.equal(b[k].fill, a[k].fill, k); expect.ok(Math.abs(b[k].x - a[k].x) < 4 && Math.abs(b[k].y - a[k].y) < 8, `${k} lệch chỗ ${JSON.stringify([a[k], b[k]])}`); }
    await tab(/^Định dạng hình$/); await cmd(/^Đổi hình$/); await p.locator('.pop-menu .pm-item[title="Hình elip"]').first().tap(); await p.waitForTimeout(600); const c = await shapes(); expect.equal(c['Ý thứ ba'].prst, 'ellipse'); only(b, c, 'Ý thứ ba', 'mở lại, Đổi hình');
  }
  step('kéo đổi cỡ một ô ra ngoài, xóa một ô: các ô khác đứng yên'); await start(); await at('Ý thứ năm'); let a = await shapes(); let h = await p.locator(H + '.obj-h.br').boundingBox(); await drag(h.x + h.width / 2, h.y + h.height / 2, h.x + 70, h.y + 60); let b = await shapes(); expect.ok(b['Ý thứ năm'].w > a['Ý thứ năm'].w + 30, 'ô chưa to ra'); only(a, b, 'Ý thứ năm', 'đổi cỡ');
  await at(A); a = await shapes(); await p.keyboard.press('Delete'); await p.waitForTimeout(500); b = await shapes(); expect.ok(!b[A] && Object.keys(b).length === 4, 'xóa ô'); delete a[A]; only(a, b, '', 'xóa');
  for (const w of ['cùng dòng', 'hình vuông', 'nằm trước chữ']) {
    step(`bỏ nhóm sơ đồ ${w}: các ô đứng yên`); await start(); if (w !== 'cùng dòng') await wrap(w); a = await shapes(); await tab(/^Định dạng hình$/); await cmd(/^Nhóm hình$/); await p.locator('.pop-menu button:visible').filter({ hasText: /Bỏ nhóm/ }).first().tap(); await p.waitForTimeout(700); b = await shapes(); expect.equal(await p.locator(H + '.body-ed .obj-group').count(), 0); only(a, b, '', 'bỏ nhóm ' + w);
  }
  expect.deepEqual(errs, []); await cx.close();
};
