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
  await page.waitForSelector('.cells td[data-a="A1"]'); await page.waitForTimeout(500);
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

  step('Chữ dài ở ô B39 (ngăn cố định) không lọt sang ngăn cuộn');
  await scroll(0, 500);
  const ov = await page.$eval(`${SC} td[data-a="B39"]`, (e) => { const s = e.querySelector('.ov-span'); const r = (s ?? e).getBoundingClientRect(); return r.right; });
  expect.ok(ov <= c2.r + 2, `chữ tràn dừng ở đường cố định (${ov} ≤ ${c2.r})`);

  step('Xem ngắt trang, cuộn ngang: khung vùng in A1:H37 phần ở ngăn cố định đứng yên đúng mép cột A, không vẽ đè lên ngăn cố định');
  await scroll(0, 0);
  await page.locator('button.st-view[title="Xem ngắt trang"]').first().click();
  await page.waitForSelector('.pb-area');
  await scroll(0, 0);
  const a1 = await rect('A1');
  await scroll(600, 0);
  const areas = await page.$$eval(`${SC} .pb-q`, (qs) => qs.map((q) => { const a = q.querySelector('.pb-area'); if (!a) return null; const r = a.getBoundingClientRect(); return { l: r.left, r: r.right, clip: getComputedStyle(q).clipPath, tf: getComputedStyle(q).transform }; }));
  const fixed = areas.filter((x) => x && x.tf !== 'none' && /matrix\(1, 0, 0, 1, [1-9]/.test(x.tf));
  expect.ok(fixed.length >= 1, 'có lớp khung cho ngăn cố định: ' + JSON.stringify(areas));
  expect.ok(fixed.every((x) => Math.abs(x.l - a1.l) <= 3), `mép trái khung vùng in ở ngăn cố định đúng cột A (${fixed.map((x) => x.l)} ≈ ${a1.l})`);
  const scrolling = areas.find((x) => x && x.tf === 'none');
  expect.ok(scrolling && /polygon\(/.test(scrolling.clip), 'lớp ngăn cuộn bị cắt tại đường cố định');
};
