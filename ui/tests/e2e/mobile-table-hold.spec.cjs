/* 01/01/2027 (L40-01, L40-02, L40-03): bôi đen cả bảng bằng nút góc trên trái rồi
   - chạm giữ nút đó, giữa ô, chữ trong ô, sát đường cột: luôn ra menu của bảng, bảng vẫn bôi đen, không bôi đen chữ, không mở menu đường kẻ;
   - Căn trái, giữa, phải nhiều lần liền: dời cả bảng, chữ trong ô giữ nguyên, kể cả bảng qua trang có hàng tiêu đề lặp và bảng rộng hơn vùng chữ. */
const { execFileSync } = require('node:child_process'); const { join } = require('node:path'); const { kit } = require('./lib/focus.cjs');
const PY = `import sys,docx
from docx.oxml import OxmlElement
from docx.shared import Cm
f,rows,w=sys.argv[1],int(sys.argv[2]),float(sys.argv[3])
d=docx.Document();d.add_paragraph('Mở đầu');t=d.add_table(rows,3);t.style='Table Grid';t.autofit=False
for i in range(rows):
  for c in range(3): x=t.cell(i,c);x.text=f'hàng {i} cột {c}';x.width=Cm(w)
t.rows[0]._tr.get_or_add_trPr().append(OxmlElement('w:tblHeader'))
d.add_paragraph('cuối');d.save(f)`;
module.exports = async ({ page, baseURL, expect, step, out }) => {
  if (page.context().browser().browserType().name() !== 'chromium') { step('Cần CDP để phát chạm thật'); return; }
  const mk = (n, rows, w) => { const f = join(out, n); execFileSync('python3', ['-I', '-c', PY, f, String(rows), String(w)]); return f; };
  const short = mk('bang-ngan.docx', 5, 3.4), wide = mk('bang-rong.docx', 5, 7.5), long = mk('bang-qua-trang.docx', 90, 3.4), lwide = mk('bang-rong-qua-trang.docx', 90, 7.5);
  const { cx, p, errs, H, T, shot, open } = await kit({ page, baseURL });
  const st = () => p.evaluate((H) => {
    const t = document.querySelector(H + '.body-ed table'), r = t.getBoundingClientRect(), b = t.parentElement.getBoundingClientRect(), z = b.width / t.parentElement.offsetWidth, cs = [...t.rows].filter((x) => !x.classList.contains('pg-gap')).flatMap((x) => [...x.cells]);
    return { l: (r.left - b.left) / z, r: (b.right - r.right) / z, all: cs.length, on: cs.filter((c) => c.classList.contains('tsel')).length, txt: getSelection().toString(), al: [...new Set(cs.map((c) => getComputedStyle(c.querySelector('p') ?? c).textAlign))].join() };
  }, H);
  const box = (i) => p.locator(H + '.body-ed td').nth(i).boundingBox();
  const sel = async (w, h, f) => {
    await p.goto('about:blank'); await open(w, h, '', f); await p.waitForSelector(H + '.body-ed table'); await p.waitForTimeout(900);
    const c = await box(4); await p.touchscreen.tap(c.x + 12, c.y + c.height / 2); await p.waitForTimeout(450); await p.locator(H + '.tt-handle').tap(); await p.waitForTimeout(450);
  };
  const near = (a, b, m) => expect.ok(Math.abs(a - b) <= 2, `${m}: ${a} ≈ ${b}`);
  for (const [who, w, h] of [['màn ngoài', 384, 832], ['màn trong', 712, 829]]) {
    for (const [n, f] of [['bảng ngắn', short], ['bảng qua trang', long]]) await step(`${who}, ${n}: chạm giữ ở đâu trên bảng đang bôi đen cũng ra menu của bảng`, async () => {
      await sel(w, h, f); const hd = await p.locator(H + '.tt-handle').boundingBox(), c = await box(4);
      for (const [at, x, y] of [['nút chọn bảng', hd.x + 7, hd.y + 7], ['chữ trong ô', c.x + 12, c.y + c.height / 2], ['chỗ trống trong ô', c.x + c.width - 9, c.y + c.height / 2], ['đường cột', c.x + c.width, c.y + c.height / 2], ['đường hàng', c.x + c.width / 2, c.y + c.height]]) {
        await T('touchStart', [[x, y]]); await p.waitForTimeout(800);
        // điện thoại Android tự bôi đen chữ dưới ngón tay khi giữ
        if (at === 'chữ trong ô') await p.evaluate((H) => { const r = document.createRange(); r.selectNodeContents(document.querySelectorAll(H + '.body-ed td')[4]); getSelection().removeAllRanges(); getSelection().addRange(r); }, H);
        await p.waitForTimeout(900); await T('touchEnd', []); await p.waitForTimeout(450);
        const m = await p.evaluate(() => [...document.querySelectorAll('.pop-menu')].map((e) => e.textContent).join('|')), s = await st(); await shot(`giu-${w}-${at}`);
        expect.ok(/Thuộc tính bảng/.test(m) && /Chèn hàng, cột/.test(m), `${at}: menu của bảng (${m.slice(0, 80)})`); expect.ok(!/Kiểu nét|Phông chữ|Liên kết/.test(m), `${at}: lẫn lệnh khác (${m.slice(0, 200)})`);
        expect.equal(s.on, s.all, at + ': bảng vẫn bôi đen trọn'); expect.equal(s.txt, '', at + ': không bôi đen chữ');
        await p.keyboard.press('Escape'); await p.waitForTimeout(250); expect.equal((await st()).on, s.all, at + ': đóng menu vẫn còn chọn bảng');
      }
    });
    for (const [n, f] of [['bảng ngắn', short], ['bảng qua trang', long], ['bảng rộng', wide], ['bảng rộng qua trang', lwide]]) await step(`${who}, ${n}: Căn trái, giữa, phải dời cả bảng`, async () => {
      await sel(w, h, f); const al = (await st()).al;
      for (const c of ['Căn phải', 'Căn giữa', 'Căn trái', 'Căn phải']) {
        if (w < 600) { await p.locator('.m-tabs button:visible', { hasText: /^Trang đầu$/ }).tap(); await p.waitForTimeout(300); }
        const b = p.locator(`button[title*="${c}"]:visible, button[aria-label*="${c}"]:visible`).first(); await b.scrollIntoViewIfNeeded(); await b.tap(); await p.waitForTimeout(700);
        const s = await st(); await shot(`can-${w}-${n}-${c}`); expect.equal(s.al, al, `${c}: chữ trong ô giữ nguyên`); expect.equal(s.on, s.all, `${c}: bảng vẫn bôi đen`);
        if (c === 'Căn phải') near(s.r, 0, `${c}: mép phải bảng`); else if (c === 'Căn trái') near(s.l, 0, `${c}: mép trái bảng`); else near(s.l, s.r, `${c}: hai bên đều nhau`);
      }
    });
  }
  expect.deepEqual(errs, []); await cx.close();
};
