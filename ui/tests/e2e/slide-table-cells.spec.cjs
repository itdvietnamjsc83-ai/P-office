/* 31/12/2026 20:46, 20:49 (P18): "các ô trong slide… chọn tất cả các ô mà chọn nút xóa là phải xóa"; "tác động vào đối tượng nào thì chỉ thay đổi đối tượng đấy thôi".
   Bảng trên trang chiếu: kéo chuột chọn nhiều ô; phím xóa (Delete và phím delete của Mac), đậm, cỡ, màu, căn, tô nền chỉ đổi các ô đó; con trỏ trong ô thì đổi chữ của ô;
   nút trên thanh lệnh theo đúng phần đang chọn; ô ngoài vùng giữ nguyên; Hoàn tác trả đủ; lưu rồi mở lại như cũ. Bảng kiểu mặc định và bảng tự trình bày của tệp PowerPoint. */
const { execFileSync } = require('node:child_process'), { join } = require('node:path');
module.exports = async ({ page, baseURL, expect, step, out, fixtures }) => {
  const f = join(out, 'bang-slide.pptx'), g = join(out, 'bang-slide-luu.pptx'); execFileSync('python3', ['-I', join(fixtures, 'make_slide_tables.py'), f]);
  await page.addInitScript(() => Object.defineProperty(navigator, 'platform', { get: () => 'MacIntel' })); await page.setViewportSize({ width: 1500, height: 900 });
  const open = async (x) => { await page.goto('about:blank'); await page.goto(baseURL); await page.waitForSelector('button.launch.open'); const [ch] = await Promise.all([page.waitForEvent('filechooser'), page.locator('button.launch.open:visible').first().click()]); await ch.setFiles(x); await page.waitForSelector('.slide-stage .sl-tbl td'); await page.waitForTimeout(500); };
  const T = '.slide-stage .sl-tbl ', snap = () => page.evaluate((T) => Object.fromEntries([...document.querySelectorAll(T + 'td')].map((d) => { const r = d.getBoundingClientRect(), x = getComputedStyle(d), bg = (e) => { const c = getComputedStyle(e).backgroundColor; return c === 'rgba(0, 0, 0, 0)' && e.tagName !== 'TABLE' ? bg(e.parentElement) : c; };
    const w = document.createTreeWalker(d, 4), t = []; let n; while ((n = w.nextNode())) { const s = getComputedStyle(n.parentElement); t.push([n.data, s.fontWeight, s.fontStyle, s.fontSize, s.color, s.fontFamily.split(',')[0].replace(/"/g, ''), getComputedStyle(n.parentElement.closest('.rt-p') ?? d).textAlign.replace('start', 'left')].join('/')); }
    return [d.dataset.rc, { t: t.join(' + '), bg: bg(d), va: x.verticalAlign, bd: [x.borderTop, x.borderRight, x.borderBottom, x.borderLeft].join(' '), box: [r.x, r.y, r.width, r.height].map((v) => Math.round(v)).join() }]; })), T);
  const bad = [], cell = (r, c) => page.locator(`${T}td[data-rc="${r},${c}"]`), key = async (k) => { await page.keyboard.press(k); await page.waitForTimeout(130); };
  const drag = async (a, b) => { const p = await cell(...a).boundingBox(), q = await cell(...b).boundingBox(); await page.mouse.move(p.x + 14, p.y + p.height / 2); await page.mouse.down(); await page.mouse.move((p.x + q.x) / 2 + 10, (p.y + q.y) / 2 + 8, { steps: 3 }); await page.mouse.move(q.x + q.width / 2, q.y + q.height / 2, { steps: 3 }); await page.mouse.up(); await page.waitForTimeout(100); };
  const st = () => page.evaluate(() => { const v = (l) => [...document.querySelectorAll(`.ribbon [aria-label="${l}"]`)].find((x) => x.offsetParent), on = (l) => { const b = v(l); return !!b && (b.classList.contains('active') || b.getAttribute('aria-pressed') === 'true'); }, val = (l) => { const e = v(l); return e ? String(e.value ?? e.querySelector('input, select')?.value ?? e.textContent).trim() : '?'; };
    return [['Căn trái', 'Căn giữa', 'Căn phải', 'Căn đều'].filter(on).join('+'), ['Đậm', 'Nghiêng', 'Gạch chân'].filter(on).map((x) => x[0]).join(''), val('Phông'), val('Cỡ phông')].join(' | '); });
  const is = async (n, want) => { await page.locator('.doc-host:not([hidden]) nav.tabs button', { hasText: /^Trang đầu$/ }).first().click(); await page.waitForTimeout(120); const a = await st(), x = a.split(' | '); if (want.split(' | ').some((v, i) => v !== '*' && v !== x[i])) bad.push(`${n}: nút hiện "${a}", đúng là "${want}"`); if (process.env.LOG) console.log('     ', n, '→', a); };
  /** chỉ các ô trong want đổi; ô khác giữ nguyên mọi thứ (kể cả vị trí khi box = true) */
  const only = async (n, was, cells, box = true) => { const now = await snap(), ch = Object.keys(was).filter((k) => ['t', 'bg', 'va', 'bd', ...(box ? ['box'] : [])].some((q) => was[k][q] !== now[k]?.[q])); const w = cells.map((x) => x.join()); if (ch.sort().join(' ') !== w.sort().join(' ')) bad.push(`${n}: ô đổi [${ch.join(' ')}], đúng là [${w.join(' ')}]` + (ch.find((k) => !w.includes(k)) ? ' ' + JSON.stringify([was, now].map((o) => o[ch.find((k) => !w.includes(k))])) : '')); return now; };
  const sel = () => page.$$eval(T + 'td.csel', (l) => l.map((e) => e.dataset.rc).join(' '));
  const fresh = {};
  await open(f);
  for (const i of [0, 1]) {
    const name = i ? 'bảng tự trình bày' : 'bảng kiểu mặc định';
    await page.locator('.thumbs .thumb').nth(i).click(); await page.waitForTimeout(400); const v0 = await snap(); const Q = [[1, 1], [1, 2], [0, 1], [0, 2]];
    step(`${name}: kéo chọn 2 × 2 ô, phím delete của Mac và Delete xóa đủ bốn ô, ô khác giữ nguyên, bảng còn; Hoàn tác trả đủ`);
    for (const k of ['Backspace', 'Delete']) { await drag([0, 1], [1, 2]); expect.equal(await sel(), '0,1 0,2 1,1 1,2'); await key(k); const n = await only(`${name}: ${k}`, v0, Q, false); expect.ok(Q.every((q) => !n[q.join()].t.trim()), 'ô chưa trống ' + JSON.stringify(n)); await key('ControlOrMeta+z'); await only(`${name}: Hoàn tác ${k}`, v0, []); await key('Escape'); }

    step(`${name}: xóa rồi gõ lại: chữ mới giữ kiểu cũ`);
    await drag([1, 1], [1, 2]); await key('Backspace'); await cell(1, 1).click(); await page.keyboard.type('Ô 22'); await key('Escape'); { const n = await snap(); if (n['1,1'].t !== v0['1,1'].t) bad.push(`${name}: gõ lại ${n['1,1'].t}, trước là ${v0['1,1'].t}`); } await key('ControlOrMeta+z'); await key('ControlOrMeta+z'); await only(`${name}: Hoàn tác gõ lại`, v0, []);

    step(`${name}: đậm, nghiêng, cỡ, căn, tô nền trên vùng ô; nút theo vùng`);
    await drag([1, 1], [2, 2]); const V = i ? [[1, 1], [1, 2], [2, 0], [2, 2], [1, 0]] : [[1, 1], [1, 2], [2, 1], [2, 2]]; // ô gộp 3,1–3,2: vùng nới ra cho đủ
    expect.equal(await sel(), V.map((x) => x.join()).sort().join(' ')); await is(`${name}: vùng ô`, i ? ' |  | Arial | ' : 'Căn trái |  | Calibri | 18');
    await key('ControlOrMeta+i'); await only(`${name}: nghiêng`, v0, V); await is(`${name}: nghiêng`, '* | N | * | *'); await key('ControlOrMeta+z'); await only(`${name}: Hoàn tác nghiêng`, v0, []);
    await key('ControlOrMeta+r'); await is(`${name}: căn phải`, 'Căn phải | * | * | *'); await only(`${name}: căn phải`, v0, V.filter((x) => !(i && x[1] === 2))); await key('ControlOrMeta+z');
    await key('ControlOrMeta+b'); await is(`${name}: đậm`, `* | Đ | * | *`); await key('ControlOrMeta+z'); await only(`${name}: Hoàn tác đậm`, v0, []);
    await page.locator('.doc-host:not([hidden]) nav.tabs button', { hasText: /^Thiết kế bảng$/ }).first().click(); await page.locator('.ribbon button[title^="Tô nền ô"], .ribbon button:has-text("Tô nền ô")').first().click(); await page.locator('.pop-menu .sw, .pop-menu button').nth(5).click(); await page.waitForTimeout(150); await only(`${name}: tô nền`, v0, V); await key('ControlOrMeta+z'); await only(`${name}: Hoàn tác tô nền`, v0, []);

    step(`${name}: con trỏ trong ô: nút theo ô đó; đậm chỉ đổi chữ tại con trỏ; phím xóa xóa một ký tự`);
    await key('Escape'); await cell(1, 3).dblclick(); await page.waitForTimeout(150); await is(`${name}: chữ ô 2,4`, i ? 'Căn trái | N | Calibri | 14' : 'Căn trái |  | Calibri | 18');
    await cell(1, 3).click(); await key('End'); await key('Backspace'); await key('Escape'); { const n = await only(`${name}: xóa một ký tự`, v0, [[1, 3]]); if (!i && !/^Ô 2\//.test(n['1,3'].t)) bad.push(n['1,3'].t); if (i && !/ đ\/.*rgb\(192, 0, 0\)/.test(n['1,3'].t)) bad.push('mất định dạng khi gõ: ' + n['1,3'].t); } await key('ControlOrMeta+z');
    { const p = await cell(1, 0).evaluate((d) => { const w = document.createTreeWalker(d, 4), n = w.nextNode(), r = document.createRange(); r.setStart(n, 0); r.setEnd(n, 1); const b = r.getBoundingClientRect(); return [b.x + b.width / 2, b.y + b.height / 2]; }); await page.mouse.dblclick(...p); await page.waitForTimeout(100); } await key('ControlOrMeta+b'); await only(`${name}: đậm từ trong ô`, v0, [[1, 0]]); await is(`${name}: đậm trong ô`, '* | Đ | * | *'); await key('Escape'); await key('ControlOrMeta+z'); await only(`${name}: Hoàn tác đậm trong ô`, v0, []);

    step(`${name}: bấm Đậm tại con trỏ cuối chữ rồi không gõ: ô như cũ, lần sau nút không báo đậm`);
    await cell(2, 3).click(); await key('End'); { const a = await st(); await key('ControlOrMeta+b'); await key('Escape'); await key('Escape'); await only(`${name}: đậm chờ gõ`, v0, []); await cell(2, 3).click(); await key('End'); await page.waitForTimeout(150); const n = await st(); if (n !== a) bad.push(`${name}: sau đậm chờ gõ nút hiện "${n}", trước là "${a}"`); await key('Escape'); await key('Escape'); }

    step(`${name}: chọn cả bảng bằng khung: nút theo cả bảng, căn giữa mọi ô`);
    await cell(0, 0).click(); await key('Escape'); expect.equal(await sel(), ''); await is(`${name}: cả bảng`, i ? ' |  |  | ' : 'Căn trái |  | Calibri | 18'); await key('ControlOrMeta+e'); await is(`${name}: cả bảng căn giữa`, 'Căn giữa | * | * | *'); await key('ControlOrMeta+z'); await only(`${name}: Hoàn tác căn cả bảng`, v0, []);

    step(`${name}: Shift + mũi tên nới vùng; Chọn hàng; sao chép, dán vùng ô; cắt`);
    await drag([3, 0], [3, 1]); await key('Shift+ArrowRight'); expect.equal(await sel(), '3,0 3,1 3,2'); await key('ControlOrMeta+x'); { const n = await snap(); expect.ok(['3,0', '3,1', '3,2'].every((k) => !n[k].t.trim())); } await key('ControlOrMeta+z'); await only(`${name}: Hoàn tác cắt`, v0, []);
    await key('Escape');

    // để lại thay đổi rồi lưu
    await drag([1, 1], [1, 2]); await key('ControlOrMeta+b'); await key('ControlOrMeta+u'); await key('ControlOrMeta+e'); await drag([3, 2], [3, 3]); await key('Backspace'); await key('Escape'); await cell(0, 0).click(); await key('End'); await page.keyboard.type(' thêm'); await key('Escape'); await key('Escape'); await page.waitForTimeout(200); fresh[i] = await snap();
    await page.screenshot({ path: join(out, `slide-table-cells-${i}.png`) });
  }
  step('Lưu rồi mở lại: từng ô giữ nguyên chữ, định dạng, nền, viền, vị trí');
  const [dl] = await Promise.all([page.waitForEvent('download'), page.keyboard.press('ControlOrMeta+s')]); await dl.saveAs(g); await open(g);
  for (const i of [0, 1]) { await page.locator('.thumbs .thumb').nth(i).click(); await page.waitForTimeout(400); await only(`lưu mở lại bảng ${i + 1}`, fresh[i], []); }
  expect.ok(!bad.length, '\n' + bad.join('\n'));
};
