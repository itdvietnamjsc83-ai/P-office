/* 31/12/2026 (S86, W174 bằng ngón tay): kéo hẹp cột chỉ cột đó đổi (S99); giữ ngón trên tên cột, tên hàng → Độ rộng cột…, Chiều cao hàng… mở hộp vừa màn hình;
   Writer: kéo đường kẻ bảng trăm trang bằng ngón tay đi đúng theo ngón, thả ra không sót dấu tạm, trang vẫn đủ. */
const { execFileSync } = require('node:child_process'); const { join } = require('node:path'); const { kit } = require('./lib/focus.cjs');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  const f = join(out, 'long-table-touch.docx'), x = join(out, 'co-hang-cot.xlsx');
  execFileSync('python3', ['-I', join(__dirname, '../fixtures/make_long_table_doc.py'), f, '260']);
  execFileSync('python3', ['-I', '-c', 'import sys,openpyxl\nb=openpyxl.Workbook();s=b.active\ns["A1"]=123456789;s["B1"]="Máy chủ cơ sở dữ liệu và thiết bị lưu trữ dự phòng";s["B2"]="hai"\nb.save(sys.argv[1])', x]);
  const { cx, p, errs, H, T, drag, shot, open } = await kit({ page, baseURL });
  const mid = async (s, i = 0) => { const r = await p.locator(H + s).nth(i).boundingBox(); return { x: r.x + r.width / 2, y: r.y + r.height / 2, w: r.width, h: r.height }; };
  const tap = async (q) => { await p.touchscreen.tap(q.x, q.y); await p.waitForTimeout(350); };
  const hold = async (q) => { await T('touchStart', [[q.x, q.y]]); await p.waitForTimeout(1700); await T('touchEnd', []); await p.waitForTimeout(400); };
  const near = (a, b, tol, m) => expect.ok(Math.abs(a - b) <= tol, `${m}: ${a} ≈ ${b}`);
  for (const [who, w, h] of [['Điện thoại', 384, 832], ['Màn trong', 712, 829]]) {
    await step(`${who}: kéo hẹp cột bằng ngón tay: cột theo đúng ngón, cột khác giữ nguyên`, async () => {
      await p.goto('about:blank'); await open(w, h, '', x); await p.waitForSelector(H + 'td[data-a="A1"]');
      await tap(await mid('thead th', 1)); const q = await mid('.tsel-h.rsz i'), w1 = (await mid('thead th', 1)).w, w2 = (await mid('thead th', 2)).w; await drag(q.x, q.y, q.x - 45, q.y); await p.waitForTimeout(300);
      await shot('hep-' + w); near((await mid('thead th', 1)).w, w1 - 45, 4, 'cột A theo ngón tay'); near((await mid('thead th', 2)).w, w2, 1, 'cột B giữ nguyên');
    });
    for (const [head, item, val, get] of [['thead th', 'Độ rộng cột', 'Độ rộng cột', async () => (await mid('thead th', 2)).w], ['tr[data-r="1"] > th', 'Chiều cao hàng', 'Chiều cao hàng', async () => (await mid('tr[data-r="1"] > th')).h]]) {
      await step(`${who}: giữ ngón trên tên → ${item}…: hộp vừa màn hình, đặt 3 cm, Hủy trả lại, OK giữ`, async () => {
        const i = head === 'thead th' ? 2 : 0, was = await get();
        const dlg = async () => { await tap(await mid(head, i)); await hold(await mid(head, i)); await shot('menu-' + w + item); await p.locator('.pop-menu button:visible', { hasText: item }).first().tap(); await p.waitForSelector('.dlg .rc-size'); await p.waitForTimeout(300); };
        await dlg();
        const r = await p.evaluate(() => { const d = document.querySelector('.dlg').getBoundingClientRect(), b = document.querySelector('.dlg-body'); const cut = [...document.querySelectorAll('.dlg button, .dlg select, .dlg input:not([type=checkbox])')].filter((e) => { const q = e.getBoundingClientRect(); return q.left < 0 || q.right > innerWidth + 0.5 || (e.tagName === 'BUTTON' && e.scrollWidth > e.clientWidth + 1); }).map((e) => e.textContent.slice(0, 30)); return { l: d.left, r: innerWidth - d.right, b: innerHeight - d.bottom, over: b.scrollWidth - b.clientWidth, cut }; });
        await shot(`co-${w}-${item}`); expect.ok(r.l >= 0 && r.r >= 0 && r.b >= 0 && r.over <= 1 && !r.cut.length, JSON.stringify(r));
        await p.locator('.dlg select[aria-label="Đơn vị"]').selectOption('cm'); await p.locator(`.dlg input[aria-label="${val}"]`).fill('3'); await p.locator('.dlg button', { hasText: /^Hủy$/ }).tap(); await p.waitForTimeout(300); near(await get(), was, 1, 'Hủy trả lại');
        await dlg(); await p.locator(`.dlg input[aria-label="${val}"]`).fill('3'); await p.locator('.dlg button', { hasText: /^OK$/ }).tap(); await p.waitForTimeout(300); expect.ok((await get()) > was + 15, `đổi cỡ (${was} → ${await get()})`);
      });
    }
    await step(`${who}: kéo đường cột của bảng trăm trang theo ngón tay`, async () => {
      await p.goto('about:blank'); await open(w, h, '', f); await p.waitForSelector(H + '.body-ed table'); await p.waitForTimeout(2500);
      const st = () => p.evaluate((H) => { const t = document.querySelector(H + '.body-ed table'), rows = [...t.rows].filter((r) => !r.classList.contains('pg-gap')); const lv = document.querySelector(H + '.po-live > table'), seen = lv ? [...lv.rows].filter((r) => !r.classList.contains('pg-gap')).pop() : rows[8]; /* đang kéo: bảng đóng thế (writer/table-fold.ts) */ return { w: seen.cells[1].getBoundingClientRect().width, shown: rows.filter((r) => r.getClientRects().length).length, all: rows.length, drag: t.outerHTML.includes('po-drag') || !!lv, pages: document.querySelectorAll(H + '.body-sec > .sheet').length }; }, H);
      const c = '.body-ed table tr:nth-child(9) td'; await p.locator(H + c).nth(1).scrollIntoViewIfNeeded(); await p.waitForTimeout(400); await tap(await mid(c, 1)); const a = await st(), cell = await mid(c, 1), edge = cell.x + cell.w / 2;
      const bars = await p.$$eval(H + '.tt-colresize', (l) => l.map((e) => { const r = e.getBoundingClientRect(); return r.left + r.width / 2; })); const bx = bars.sort((m, n) => Math.abs(m - edge) - Math.abs(n - edge))[0]; expect.ok(bx !== undefined && Math.abs(bx - edge) < 6, 'có tay nắm ở đường cột ' + bars);
      const y = cell.y, dx = -28; await T('touchStart', [[bx, y]]); for (let i = 1; i <= 7; i++) { await T('touchMove', [[bx + (dx * i) / 7, y]]); await p.waitForTimeout(30); } await p.waitForTimeout(250); await shot("keo-" + w); const m = await st(); near(m.w - a.w, dx, 3, 'đang kéo');
      await T('touchEnd', []); await p.waitForTimeout(2500); const b = await st(); near(b.w - a.w, dx, 3, 'thả ra'); expect.equal(b.drag, false, 'còn dấu tạm'); expect.equal(b.shown, b.all, 'thiếu hàng'); expect.ok(Math.abs(b.pages - a.pages) <= a.pages * 0.3, `số trang ${a.pages} → ${b.pages}`);
    });
  }
  expect.deepEqual(errs, []); await cx.close();
};
