/* Sổ kịch bản vận hành thử của người dùng (31/12/2026), ca P0 Sheet trên sổ trống tạo theo mô tả: KB-019 Mac xóa vùng có ô khóa, KB-023 chép giữa hai sổ,
   KB-114 ngày cộng số, KB-125 số kiểu Việt Nam, KB-131 thiếu ngoặc, KB-206 định dạng mặc định của cột qua hai vòng lưu, KB-223 danh sách lọc xếp theo trị số,
   KB-232 trỏ ô rồi gõ nhanh, KB-351 nền trắng khác ô không tô. */
const kb = require('./lib/kb.cjs'), ks = require('./lib/kbs.cjs');
const mac = (t) => t.page.addInitScript(() => Object.defineProperty(navigator, 'platform', { get: () => 'MacIntel' }));
const parts = (t, f, ...names) => JSON.parse(t.py(`import zipfile,json,sys; z=zipfile.ZipFile(sys.argv[1]); n=z.namelist(); print(json.dumps({k:(z.read(k).decode('utf8','replace') if k in n else None) for k in sys.argv[2:]}))`, f, ...names));
const fmtMenu = async (t, item) => { const { page, H } = t; await t.tab('Trang đầu'); await page.locator(`${H} .ribbon button:has-text("Định dạng"):visible`).last().click(); await page.waitForSelector('.pop-menu'); await page.locator('.pop-menu button', { hasText: item }).first().click(); await page.waitForTimeout(250); };
module.exports = kb({
  KB019: async (t) => {
    const { page } = t, s = ks(t); await mac(t); await t.go('sheet'); for (let r = 2; r <= 4; r++) await s.row('B' + r, [r * 10 + 1, r * 10 + 2, r * 10 + 3]);
    await s.go('B2:D4'); await fmtMenu(t, 'Khóa ô'); await s.go('C3'); await fmtMenu(t, 'Khóa ô'); await fmtMenu(t, 'Bảo vệ trang tính…'); await page.waitForSelector('.dlg'); await s.ok(); await page.waitForTimeout(200);
    const all = async () => { const v = []; for (const r of [2, 3, 4]) for (const c of 'BCD') v.push(await s.see(c + r)); return v; };
    const v0 = await all(); await s.go('B2:D4'); await s.key('Backspace'); await page.waitForTimeout(300); const v1 = await all(), toast = await t.toast();
    t.ok(v1[4] === v0[4], 'ô khóa C3 không đổi', v1); t.ok(v1.every((x, i) => x === v0[i]) || v1.filter((x, i) => i !== 4).every((x) => x === ''), 'hoặc từ chối cả vùng (không xóa dở) hoặc xóa đúng các ô không khóa', { v0, v1, toast });
    t.note('kết quả: ' + (v1.every((x, i) => x === v0[i]) ? 'từ chối cả vùng' : 'xóa ô không khóa') + ' | ' + toast.join(' '));
    await fmtMenu(t, 'Bỏ bảo vệ trang tính…'); if (await page.locator('.dlg').count()) await s.ok(); for (let r = 2; r <= 4; r++) await s.row('B' + r, [r * 10 + 1, r * 10 + 2, r * 10 + 3]);
    await s.go('B2:D4'); await s.key('Backspace'); await page.waitForTimeout(300); const v2 = await all(); t.ok(v2.every((x) => x === ''), 'bỏ bảo vệ, điền lại, xóa cả vùng: đủ 9 ô trống', v2);
  },
  KB023: async (t) => {
    const { page, H } = t, s = ks(t); await t.go('sheet'); await s.put('B2', '8'); await s.put('C2', '=B2*2'); const src = await page.locator('.doc-tab.on .dt-name').innerText();
    await page.locator('.doc-tab.home').click(); await page.click('.launch-sheet'); await page.waitForSelector(H + ' td[data-a]'); await page.waitForTimeout(400); await s.put('D2', '5'); const dst = await page.locator('.doc-tab.on .dt-name').innerText();
    const to = (n) => page.locator('.doc-tab:not(.home)').filter({ has: page.locator('.dt-name', { hasText: n }) }).first().click().then(() => page.waitForTimeout(300));
    await to(src); await s.go('C2'); await s.key('Control+c'); await to(dst); await s.go('E2'); await s.key('Control+v'); await page.waitForTimeout(250);
    await to(src); await s.go('C2'); await s.key('Control+c'); await to(dst); await s.go('F2'); await s.td('F2').click({ button: 'right' }); await page.waitForTimeout(150); await page.locator('.pop-menu button[title="Dán giá trị"], .pop-menu button:has-text("Dán giá trị")').first().click(); await page.waitForTimeout(250);
    await s.put('D2', '9'); await page.waitForTimeout(200); const e2 = await s.txt('E2'), ef = await s.raw('E2'), f2 = await s.txt('F2'); await to(src); const c2 = await s.txt('C2');
    t.ok(ef === '=D2*2' && e2 === '18', 'E2 tham chiếu D2 cho 18', [ef, e2]); t.ok(f2 === '16', 'F2 giữ giá trị 16', f2); t.ok(c2 === '16', 'C2 ở sổ nguồn giữ 16', c2);
  },
  KB114: async (t) => {
    const s = ks(t); await t.go('sheet'); await s.put('I9', '14/10/2026'); await s.put('I10', '65'); await s.put('I11', '=i9+i10'); const v = await s.txt('I11'), f = await s.raw('I11');
    t.ok(v === '18/12/2026', 'hiện 18/12/2026, không hiện số sê-ri', v); t.ok(f.toUpperCase() === '=I9+I10', 'công thức đúng', f);
  },
  KB125: async (t) => {
    const s = ks(t); await t.go('sheet'); await s.put('A1', '1.234,5'); await s.put('A2', '12,5%'); await s.put('B1', '=A1*2'); await s.put('B2', '=A2*2');
    const a = [await s.txt('A1'), await s.txt('A2'), await s.txt('B1'), await s.txt('B2')]; t.note(a.join(' | ')); t.ok(/^2\.469(,0+)?$/.test(a[2]), '1.234,5 × 2 = 2.469', a[2]); t.ok(/^25(,0+)?%$/.test(a[3]), '12,5% × 2 = 25%', a[3]);
    t.ok((await s.css('A1', 'textAlign')) === 'right' || (await s.css('A1', 'justifyContent')) !== 'flex-start', '1.234,5 là số (căn phải)', await s.css('A1', 'textAlign'));
  },
  KB131: async (t) => {
    const s = ks(t); await t.go('sheet'); for (const [r, v] of [[2, 3], [3, 5], [4, 7], [5, 9]]) await s.put('A' + r, String(v)); await s.put('A6', '=SUM(A2:A5');
    t.ok((await s.raw('A6')) === '=SUM(A2:A5)' && (await s.txt('A6')) === '24', 'bổ sung ngoặc đúng, ra tổng 4 ô', [await s.raw('A6'), await s.txt('A6')]);
  },
  KB206: async (t) => {
    const { page, H } = t, s = ks(t); await t.go('sheet'); await page.locator(`${s.G} .cells thead th`).filter({ hasText: /^F$/ }).first().click(); await page.waitForTimeout(150);
    await page.locator(`${H} .ribbon select[aria-label="Phông"]`).first().selectOption('Arial');
    const z = page.locator(`${H} .ribbon input[aria-label="Cỡ (gõ số)"]`).first(); await z.click(); await z.fill('14'); await z.press('Enter'); await s.key('Control+b'); await page.locator(`${H} .ribbon [aria-label="Căn giữa"]`).first().click(); await page.waitForTimeout(200);
    await s.put('A1', 'mốc'); let f = ''; for (const k of [1, 2]) { f = `/tmp/kb/out/kb206-${k}-${process.pid}.xlsx`; await t.save(f); await t.open(f, 'td[data-a="A1"]'); await page.waitForTimeout(400); }
    await s.put('F20', 'gõ mới'); const st = await s.td('F20').evaluate((e) => { const c = getComputedStyle(e.querySelector('span,div') ?? e); return { f: c.fontFamily.split(',')[0].replace(/"/g, ''), z: Math.round(parseFloat(c.fontSize) * 0.75), b: +c.fontWeight >= 600, al: getComputedStyle(e).textAlign }; });
    t.ok(st.f === 'Arial' && st.z === 14 && st.b && st.al === 'center', 'ô chưa định dạng ở cột F nhận kiểu mặc định của cột sau hai vòng lưu', st);
    const x = parts(t, f, 'xl/worksheets/sheet1.xml')['xl/worksheets/sheet1.xml'], cols = x.match(/<cols>.*?<\/cols>/)?.[0] ?? ''; t.ok((cols.match(/<col /g) ?? []).length <= 4 && /min="6" max="6"/.test(cols), 'tệp ghi một mục cột F, không thành 2.000 dòng', cols.slice(0, 300));
  },
  KB223: async (t) => {
    const { page, H } = t, s = ks(t); await t.go('sheet'); await s.put('A1', 'Số'); await s.put('A2', '10'); await s.put('A3', '2'); await s.put('A4', '1'); await s.go('A1:A4'); await s.key('Control+Shift+l'); await page.waitForTimeout(300);
    await page.locator(`${H} td[data-a="A1"] .flt-btn, ${H} td[data-a="A1"] button, ${H} td[data-a="A1"] .filter-btn`).first().click(); await page.waitForTimeout(300);
    const l = await page.$$eval('.flt-pop label, .filter-pop label, .pop-menu label, .flt-list label', (b) => b.map((e) => e.textContent.trim()).filter((x) => /^\d+$/.test(x))); t.ok(l.join() === '1,2,10', 'danh sách lọc xếp 1, 2, 10 theo trị số', l);
  },
  KB232: async (t) => {
    const { page } = t, s = ks(t); await t.go('sheet'); await s.put('E8', '4'); await s.go('F8'); await page.keyboard.type('='); await s.td('E8').click(); await page.keyboard.type('*25', { delay: 0 }); await page.keyboard.press('Enter'); await page.waitForTimeout(250);
    t.ok((await s.raw('F8')) === '=E8*25' && (await s.txt('F8')) === '100', 'đúng =E8*25 và 100', [await s.raw('F8'), await s.txt('F8')]);
  },
  KB351: async (t) => {
    const { page, H } = t, s = ks(t); await t.go('sheet'); await s.put('B2', 'nền trắng'); await s.put('B3', 'không tô'); await s.go('B2'); await page.locator(`${H} .ribbon button[title="Màu nền – tùy chọn"]`).first().click(); await page.waitForTimeout(150);
    await page.locator('.pop-menu button[title^="Trắng ("]').first().click(); await page.waitForTimeout(200); let f = ''; for (const k of [1, 2]) { f = `/tmp/kb/out/kb351-${k}-${process.pid}.xlsx`; await t.save(f); await t.open(f, 'td[data-a="A1"]'); await page.waitForTimeout(400); }
    const p = parts(t, f, 'xl/styles.xml', 'xl/worksheets/sheet1.xml'), sx = (a) => +(p['xl/worksheets/sheet1.xml'].match(new RegExp(`<c r="${a}"[^>]*?s="(\\d+)"`))?.[1] ?? 0);
    const xfs = p['xl/styles.xml'].match(/<cellXfs[^>]*>(.*?)<\/cellXfs>/s)[1].match(/<xf\b[^>]*\/?>/g), fills = p['xl/styles.xml'].match(/<fills[^>]*>(.*?)<\/fills>/s)[1].match(/<fill>.*?<\/fill>|<fill\/>/gs);
    const fillOf = (a) => fills[+(xfs[sx(a)].match(/fillId="(\d+)"/)?.[1] ?? 0)];
    t.ok(/FFFFFFFF|"FFFFFF"/i.test(fillOf('B2')) && /solid/.test(fillOf('B2')), 'B2 còn nền trắng tô đặc', fillOf('B2')); t.ok(!/solid/.test(fillOf('B3')), 'B3 vẫn không tô', fillOf('B3'));
    const bg = (a) => s.td(a).evaluate((e) => getComputedStyle(e).backgroundColor); t.note(`${await bg('B2')} / ${await bg('B3')}`);
  },
});
