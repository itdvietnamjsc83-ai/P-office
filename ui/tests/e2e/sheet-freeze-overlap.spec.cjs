/* Góp ý 18/12/2026 12:34–12:44 (sổ dự toán, cố định 5 hàng × 3 cột): như Excel, phần không cố định khi cuộn phải chìm bên dưới
   phần cố định – ô gộp cuộn lên không đè hàng tiêu đề; ô gộp vắt qua đường cố định cột (tiêu đề A1:H1) tách thành phần đứng yên
   ở ngăn cố định và phần chạy theo ngăn cuộn; khung vùng in và đường ngắt trang không vẽ đè lên ngăn cố định. */
const { join } = require('node:path');
const { execFileSync } = require('node:child_process');
module.exports = async ({ page, baseURL, expect, step, out, fixtures }) => {
  const f = join(out, 'freeze-merge.xlsx');
  execFileSync('python3', ['-I', join(fixtures, 'make_freeze_merge_xlsx.py'), f]);
  await page.goto(baseURL);
  const [ch] = await Promise.all([page.waitForEvent('filechooser'), page.click('button.launch.open')]);
  await ch.setFiles(f);
  await page.waitForSelector('.cells td[data-a="A1"]'); await page.waitForSelector('.work-loading', { state: 'detached' }); await page.waitForTimeout(500);
  const SC = '.doc-host:not([hidden]) .sheet-scroll:not(.pane)';
  const scroll = async (l, t) => { await page.evaluate(([s, l, t]) => { const e = document.querySelector(s); e.scrollLeft = l; e.scrollTop = t; }, [SC, l, t]); await page.waitForTimeout(250); };
  const rect = (a) => page.$eval(`${SC} td[data-a="${a}"]`, (e) => { const r = e.getBoundingClientRect(); return { l: r.left, t: r.top, r: r.right, b: r.bottom }; });
  /** ô (data-a) đang thấy ở điểm (x, y) – lớp trên cùng */
  const hit = (x, y) => page.evaluate(([x, y]) => { const e = document.elementFromPoint(x, y); return e?.closest('td')?.dataset.a ?? e?.className ?? null; }, [x, y]);

  step('Chữ dài trong hàng cố định (A3 ở cả hai ngăn cố định, D3 ở hàng cố định) hiện tràn trên các ô trống bên phải, không bị ô bên cạnh che');
  { await page.addStyleTag({ content: '.ov-span { pointer-events: auto !important; }' }); // để elementFromPoint thấy lớp chữ tràn
    const b3 = await rect('B3'), e3 = await rect('E3');
    const x = await hit(b3.l + 6, (b3.t + b3.b) / 2), y = await hit(e3.l + 6, (e3.t + e3.b) / 2);
    expect.ok(x === 'A3', `điểm đầu B3 thuộc chữ tràn của A3 (thấy ${x})`);
    expect.ok(y === 'D3', `điểm đầu E3 thuộc chữ tràn của D3 (thấy ${y})`);
    const cp = await page.$eval(`${SC} td[data-a="A3"]`, (e) => getComputedStyle(e).clipPath + '|' + getComputedStyle(e).overflowX);
    expect.ok(/^none\|visible$/.test(cp), 'ô cố định có chữ tràn không bị cắt (WebKit dùng clip-path): ' + cp);
    await page.addStyleTag({ content: '.ov-span { pointer-events: none !important; }' }); }

  step('Cuộn xuống: các hàng gộp B47:G47… đi qua vùng 5 hàng cố định thì chìm bên dưới (điểm trong ô D4 vẫn là ô hàng cố định)');
  const d4 = await rect('D4'), c4 = await rect('B4');
  for (const top of [700, 760, 820, 880]) {
    await scroll(0, top);
    const x = await hit((d4.l + d4.r) / 2, (d4.t + d4.b) / 2), y = await hit((c4.l + c4.r) / 2, (c4.t + c4.b) / 2);
    expect.ok(/^[A-H][1-5]$/.test(x ?? ''), `cuộn ${top}: điểm giữa D4 là ${x}`);
    expect.ok(/^[A-H][1-5]$/.test(y ?? ''), `cuộn ${top}: điểm giữa B4 là ${y}`);
  }

  step('Cuộn ngang: tiêu đề gộp A2:H2 – phần ở ngăn cố định đứng yên (bản sao), phần ở ngăn cuộn chạy theo');
  await scroll(0, 0);
  const c2 = await rect('C4');
  await scroll(700, 0);
  const fz = await page.$eval(`${SC} td[data-a="A2"] .mg-fz`, (e) => { const r = e.getBoundingClientRect(); return { l: r.left, r: r.right, txt: e.textContent }; });
  expect.ok(Math.abs(fz.r - c2.r) <= 3, `bản sao tiêu đề kết thúc ở đường cố định (${fz.r} ≈ ${c2.r})`);
  expect.ok(/Dự án/.test(fz.txt), 'bản sao có chữ tiêu đề');

  step('Chữ dài ở ô B4 (ngăn cố định) hiện tiếp qua đường cố định như Excel; cuộn ngang thì phần đó chạy theo ngăn cuộn, chìm dưới ngăn cố định');
  const set = async (a, t) => { await page.fill('.namebox', a); await page.press('.namebox', 'Enter'); await page.keyboard.type(t); await page.keyboard.press('Enter'); await page.waitForTimeout(150); };
  await scroll(0, 0); await set('B4', 'Chữ dài ở ngăn cố định tràn qua cột C sang các cột D, E, F và G của ngăn cuộn'); await scroll(0, 0);
  const pass = () => page.$eval(`${SC} td[data-a="B4"]`, (e) => { const n = e.nextElementSibling.nextElementSibling, w = n.querySelector('.ov-pass').getBoundingClientRect(), t = n.querySelector('.ov-pass .ov-span > span').getBoundingClientRect(), f = e.querySelector(':scope > .ov-span > span').getBoundingClientRect(); return { l: w.left, r: w.right, t: t.left, tr: t.right, f: f.left }; });
  const p0 = await pass(); expect.ok(Math.abs(p0.l - c2.r) <= 2 && p0.tr > c2.r + 40, `phần tràn bắt đầu ở đường cố định (${p0.l} ≈ ${c2.r}), chữ còn tiếp tới ${p0.tr}`); expect.ok(Math.abs(p0.t - p0.f) < 1, 'hai phần chữ khớp nhau');
  await scroll(60, 0); const p1 = await pass(); expect.ok(Math.abs(p1.f - p0.f) < 1.5 && Math.abs(p0.t - p1.t - 60) < 1.5 && Math.abs(p0.l - p1.l - 60) < 1.5, 'cuộn 60: phần cố định đứng yên, phần tràn dời 60: ' + JSON.stringify([p0, p1]));
  await scroll(0, 500);
  expect.equal(await page.locator(`${SC} td[data-a="D39"] .ov-pass`).count(), 0, 'D39 có số: chữ B39 dừng trước D39');

  step('Sửa một ô khi đang cuộn ngang: cột cố định không nhảy chỗ; chữ tràn và khung ô chọn của ngăn cuộn chìm dưới cột cố định');
  await scroll(0, 0); const a6 = await rect('A6');
  await set('J38', 'Chữ dài trong ngăn cuộn tràn sang các ô trống bên phải, khi cuộn ngang phải nằm dưới cột cố định'); await scroll(900, 500);
  const a39 = await rect('A39'), b38 = await rect('B38'); expect.ok(Math.abs(a39.l - a6.l) <= 1.5, `cột A đứng yên (${a39.l} ≈ ${a6.l})`);
  await page.addStyleTag({ content: '.ov-span { pointer-events: auto !important; }' });
  for (const x of [b38.l + 20, (b38.l + b38.r) / 2, b38.r - 10]) expect.equal(await hit(x, (b38.t + b38.b) / 2), 'B38', 'ô cố định nằm trên');
  await page.addStyleTag({ content: '.ov-span { pointer-events: none !important; }' });

  step('Xem ngắt trang, cuộn ngang: khung vùng in A1:H37 phần ở ngăn cố định đứng yên đúng mép cột A, không vẽ đè lên ngăn cố định');
  await scroll(0, 0);
  await page.locator('button.st-view[title="Xem ngắt trang"]').first().click();
  await page.waitForSelector('.pb-area');
  await scroll(0, 0);
  const a1 = await rect('A1');
  await scroll(600, 0);
  const areas = await page.$$eval(`${SC} .pb-pane`, (qs) => qs.map((q) => { const r = q.querySelector('.pb-area').getBoundingClientRect(), b = q.getBoundingClientRect(); return { l: r.left, pr: b.right, pos: getComputedStyle(q).position }; }));
  const fixed = areas.filter((x) => Math.abs(x.l - a1.l) <= 3);
  expect.ok(fixed.length >= 1 && fixed.every((x) => x.pos === 'sticky'), `mép trái khung vùng in ở ngăn cố định đúng cột A: ${JSON.stringify(areas)} ≈ ${a1.l}`);
  const zs = await page.evaluate((SC) => { const S = document.querySelector(SC); return [+getComputedStyle(S.querySelector('.pb-q')).zIndex, +getComputedStyle(S.querySelector('td[data-a="A6"]')).zIndex]; }, SC);
  expect.ok(zs[0] < zs[1], 'lớp khung của ngăn cuộn nằm dưới ô cố định: ' + zs);

  step('Cố định đến cột rồi đến hàng (và ngược lại): giữ cả hai; Bỏ cố định ngăn bỏ hết');
  await page.goto('about:blank'); await page.goto(baseURL + '#sheet'); await page.waitForSelector('td[data-a="A1"]'); await page.waitForTimeout(400);
  const menu = async (t) => { await page.locator('[role=tab]:text-is("Xem"), .tabs button:text-is("Xem")').first().click(); await page.locator('.ribbon button:has-text("Cố định ngăn")').first().click(); await page.locator(`.pop-menu button:has-text("${t}")`).first().click(); await page.waitForTimeout(250); };
  for (const [x, y] of [['Cố định đến cột B', 'Cố định đến hàng 2'], ['Cố định hàng trên cùng', 'Cố định cột đầu tiên']]) {
    await scroll(0, 0); await page.fill('.namebox', 'B2'); await page.press('.namebox', 'Enter'); const o = await rect('A1');
    await menu(x); await menu(y); await scroll(500, 300); const n = await rect('A1');
    expect.ok(Math.abs(n.l - o.l) <= 1.5 && Math.abs(n.t - o.t) <= 1.5, `${x} + ${y}: A1 đứng yên (${JSON.stringify([o, n])})`);
    await menu('Bỏ cố định ngăn'); expect.equal(await page.locator(`${SC} td.frz`).count(), 0);
  }

  step('27/12/2026: ô gộp có tô nền vắt qua đường cố định cột – phần ở ngăn cố định cùng màu nền, không thành ô trắng');
  await page.goto('about:blank'); await page.goto(baseURL); await page.waitForSelector('button.launch.open');
  const [fc] = await Promise.all([page.waitForEvent('filechooser'), page.locator('button.launch.open:visible').first().click()]); await fc.setFiles(require('node:path').join(__dirname, '../fixtures/compat/x02_dinh_dang.xlsx'));
  await page.waitForSelector('td[data-a="A1"] .mg-fz');
  const [base, copy] = await page.$eval('td[data-a="A1"]', (e) => [e, e.querySelector('.mg-fz')].map((x) => getComputedStyle(x).backgroundColor));
  expect.equal(copy, base); expect.notEqual(base, 'rgb(255, 255, 255)');
};
