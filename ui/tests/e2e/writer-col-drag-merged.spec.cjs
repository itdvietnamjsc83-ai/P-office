/* 28/12/2026 (W139) – Kéo đường kẻ cột ở bảng có hàng gộp ô ("Tổng số"): chỉ hai cột kề đường đó đổi, bảng không tự giãn; kể cả khi lưới cột của
   tệp có cột thừa không ô nào bắt đầu ở đó, hoặc mép ô hàng tổng lệch 1–2 px so với hàng trên (thường gặp ở tệp Word). */
const W = require('./lib/wedit.cjs');
module.exports = async ({ page, baseURL, expect, step }) => {
  const H = '.doc-host:not([hidden]) ';
  await page.goto(baseURL + '#writer'); await page.waitForSelector(H + '.body-ed');
  const B = 'border:1px solid #000';
  // spans: số cột lưới của từng cột nhìn thấy; tot: cột lưới của hai ô hàng Tổng số
  const make = async (ws, spans, tot) => {
    await page.evaluate(([H, ws, spans, tot, B]) => {
      const row = (v) => '<tr>' + v.map((x, i) => `<td colspan="${spans[i]}" style="${B}"><p style="text-align:center">${x}</p></td>`).join('') + '</tr>';
      const h = `<table id="t1" style="border-collapse:collapse;table-layout:fixed;width:${ws.reduce((a, b) => a + b, 0)}px"><colgroup>${ws.map((w) => `<col style="width:${w}px">`).join('')}</colgroup><tbody>`
        + row(['STT', 'Nội dung công việc', 'Đơn vị tính', 'Số lượng', 'Đơn giá', 'Thành tiền']) + row(['1', 'Tư vấn thẩm định hồ sơ yêu cầu', 'Gói', '1', '116.883.000', '116.883.000'])
        + `<tr><td colspan="${tot[0]}" style="${B}"><p>Tổng số</p></td><td colspan="${tot[1]}" style="${B}"><p>116.883.000</p></td></tr></tbody></table>`;
      const ed = document.querySelector(H + '.body-ed'); ed.innerHTML = '<p>Đầu.</p>' + h + '<p>Cuối.</p>'; ed.dispatchEvent(new Event('input', { bubbles: true })); ed.querySelector('p').scrollIntoView({ block: 'center' });
    }, [H, ws, spans, tot, B]);
    await page.click(H + '.body-ed > p'); await W.settle(page, 300);
  };
  const cols = () => page.evaluate((H) => { const t = document.querySelector(H + '#t1'), z = t.getBoundingClientRect().width / t.offsetWidth; return [...[...t.rows[0].cells].map((c) => Math.round(c.getBoundingClientRect().width / z)), Math.round(t.getBoundingClientRect().width / z), Math.round(t.rows[2].cells[1].getBoundingClientRect().left / z - t.rows[0].cells[5].getBoundingClientRect().left / z)]; }, H);
  const drag = async (k, dx) => {
    const b = await page.locator(H + `#t1 tr:first-child td:nth-child(${k})`).boundingBox(), x = b.x + b.width, y = b.y + b.height / 2;
    await page.mouse.move(x - 12, y); await page.waitForTimeout(80); await page.mouse.move(x, y); await page.waitForTimeout(60); await page.mouse.down(); await page.mouse.move(x + dx / 2, y, { steps: 4 }); await page.mouse.move(x + dx, y, { steps: 4 });
    await page.waitForTimeout(60); /* kéo vẽ theo khung hình */ const live = await cols(); await page.mouse.up(); await W.settle(page, 500); return live;
  };
  const near = (a, b, m) => a.forEach((v, i) => expect.ok(Math.abs(v - b[i]) <= 2, `${m}: ${a} ≈ ${b}`));
  for (const [name, ws, spans, tot] of [
    ['bảng thường', [50, 180, 70, 60, 130, 110], [1, 1, 1, 1, 1, 1], [5, 1]],
    ['lưới có cột thừa', [50, 180, 70, 60, 90, 40, 110], [1, 1, 1, 1, 2, 1], [6, 1]],
    ['mép hàng tổng lệch 2 px', [50, 180, 70, 60, 128, 2, 110], [1, 1, 1, 1, 1, 2], [6, 1]],
  ]) {
    step(`${name}: kéo đường giữa Đơn giá và Thành tiền, rồi giữa Nội dung và Đơn vị tính, rồi cạnh phải`);
    await make(ws, spans, tot); let c = await cols();
    for (const [k, dx] of [[5, -40], [5, 25], [2, -30], [4, 20], [6, 30], [6, -45]]) {
      const w = c.slice(); w[k - 1] += dx; if (k < 6) w[k] -= dx; else w[6] += dx;
      near(await drag(k, dx), w, `đang kéo cột ${k} ${dx}`); c = await cols(); near(c, w, `thả cột ${k} ${dx}`);
    }
    await page.keyboard.press('ControlOrMeta+z'); await W.settle(page, 400); const u = await cols(); near([u[5], u[6]], [c[5] + 45, c[6] + 45], 'hoàn tác');
  }
  step('nút góc dưới phải: kéo ngang thì hàng giữ nguyên chiều cao, cột giữ tỉ lệ; kéo dọc thì cột giữ nguyên, hàng cao theo tỉ lệ');
  await make([50, 180, 70, 60, 90, 40, 110], [1, 1, 1, 1, 2, 1], [6, 1]);
  const hs = () => page.evaluate((H) => [...document.querySelector(H + '#t1').rows].map((r) => Math.round(r.getBoundingClientRect().height)), H);
  const corner = async (dx, dy) => {
    const t = await page.locator(H + '#t1').boundingBox(); await page.mouse.move(t.x + t.width - 30, t.y + t.height - 8); await page.waitForTimeout(80);
    const b = await page.locator('.tt-size').boundingBox(), x = b.x + b.width / 2, y = b.y + b.height / 2; await page.mouse.move(x, y); await page.mouse.down(); await page.mouse.move(x + dx / 2, y + dy / 2, { steps: 3 }); await page.mouse.move(x + dx, y + dy, { steps: 3 }); await page.mouse.up(); await W.settle(page, 500);
  };
  const c0 = await cols(), h0 = await hs(); await corner(60, 1); const c1 = await cols();
  near(c1.slice(0, 6), c0.slice(0, 6).map((v) => v * (c0[6] + 60) / c0[6]), 'kéo ngang'); expect.deepEqual(await hs(), h0);
  await corner(1, 45); near(await cols(), c1, 'kéo dọc'); const h1 = await hs(), k = (h0.reduce((a, b) => a + b, 0) + 45) / h0.reduce((a, b) => a + b, 0); near(h1, h0.map((v) => v * k), 'chiều cao hàng theo tỉ lệ');

  step('chọn cột ở mép trên, chèn cột ở bảng có cột lưới thừa: đúng cột nhìn thấy');
  await make([50, 180, 70, 60, 90, 40, 110], [1, 1, 1, 1, 2, 1], [6, 1]);
  const b = await page.locator(H + '#t1 tr:first-child td:nth-child(6)').boundingBox(); await page.mouse.move(b.x + b.width / 2, b.y + 6); await page.waitForTimeout(80); await page.mouse.click(b.x + b.width / 2, b.y - 5); await page.waitForTimeout(80);
  expect.deepEqual(await page.evaluate((H) => [...document.querySelectorAll(H + '#t1 .tsel')].map((x) => x.textContent), H), ['Thành tiền', '116.883.000', '116.883.000']);
};
