/* Sổ kịch bản vận hành thử (31/12/2026), ca P1 chưa có kịch bản riêng: KB-224 nhãn trục biểu đồ dài trong biểu đồ nhỏ không đè trục, không đè nhau;
   KB-375 viền ô 0,5 và 2,25 pt trong bảng Writer phân biệt rõ (chạy cả WebKit). */
const kb = require('./lib/kb.cjs'), kp = require('./lib/kbp.cjs'), kw = require('./lib/kbw.cjs');
const O = '/tmp/kb/out/';
module.exports = kb({
  KB224: async (t) => {
    const { page } = t, p = kp(t), f = O + 'kb224-' + process.pid + '.pptx';
    t.py(`from pptx import Presentation\nfrom pptx.chart.data import CategoryChartData\nfrom pptx.enum.chart import XL_CHART_TYPE\nfrom pptx.util import Cm\nimport sys\np=Presentation();s=p.slides.add_slide(p.slide_layouts[6])\nd=CategoryChartData();d.categories=['Hạng mục thiết bị phần cứng số %d' % i for i in range(1,6)];d.add_series('Giá trị',(12,30,18,25,9))\ns.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED,Cm(2),Cm(2),Cm(11),Cm(7),d);p.save(sys.argv[1])`, f);
    await p.open(f); await t.wait(500);
    const r = await page.$eval(p.ST + ' .sl-chart svg', (svg) => {
      const R = (e) => e.getBoundingClientRect(), tx = [...svg.querySelectorAll('text')].map((e) => ({ s: e.textContent, b: R(e) })).filter((x) => x.s.trim() && x.b.width);
      const cats = tx.filter((x) => /Hạng mục/.test(x.s) || /^(Hạng|mục|thiết|bị|phần|cứng|số|\d)/.test(x.s) && x.b.top > R(svg).top + R(svg).height * 0.6);
      const lines = [...svg.querySelectorAll('line,path,rect')].map(R).filter((b) => b.height < 2 && b.width > R(svg).width * 0.4);
      const axisY = lines.length ? Math.max(...lines.map((b) => b.top)) : null;
      const hit = (a, b) => a.left < b.right - 0.5 && b.left < a.right - 0.5 && a.top < b.bottom - 0.5 && b.top < a.bottom - 0.5;
      let over = 0; for (let i = 0; i < cats.length; i++) for (let j = i + 1; j < cats.length; j++) if (hit(cats[i].b, cats[j].b)) over++;
      return { n: cats.length, txt: cats.map((x) => x.s).join('/').slice(0, 200), axisY, minTop: Math.min(...cats.map((x) => x.b.top)), over, inBox: cats.every((x) => x.b.bottom <= R(svg).bottom + 1 && x.b.left >= R(svg).left - 1 && x.b.right <= R(svg).right + 1) };
    });
    t.note(JSON.stringify(r)); t.ok(r.n >= 5, 'có đủ nhãn trục', r.n); t.ok(r.over === 0, 'nhãn không đè nhau', r.over); t.ok(r.axisY === null || r.minTop >= r.axisY - 1, 'nhãn nằm dưới trục, không đè trục', [r.minTop, r.axisY]); t.ok(r.inBox, 'nhãn nằm trong khung biểu đồ'); await t.shot('-c');
  },
  KB375: async (t) => {
    const { page } = t, w = kw(t), f = O + 'kb375-' + process.pid + '.docx';
    t.py(`import docx,sys\nfrom docx.oxml import parse_xml\nfrom docx.oxml.ns import nsdecls\nd=docx.Document();tb=d.add_table(rows=1,cols=2)\nfor c,sz,tx in ((tb.cell(0,0),4,'mảnh'),(tb.cell(0,1),18,'dày')):\n  c.text=tx;c._tc.get_or_add_tcPr().append(parse_xml('<w:tcBorders %s>%s</w:tcBorders>'%(nsdecls('w'),''.join('<w:%s w:val="single" w:sz="%d" w:color="000000"/>'%(k,sz) for k in ('top','left','bottom','right')))))\nd.save(sys.argv[1])`, f);
    await t.open(f, '.body-ed', 600); for (const z of [100, 150, 200]) {
      const zi = page.locator(t.H + ' input[aria-label="Thu phóng"]'); if (await zi.count()) { await zi.fill(String(z)); await zi.press('Enter'); await t.wait(400); }
      const b = await page.$$eval(w.E + ' td', (l) => l.map((e) => { const r = e.getBoundingClientRect(), c = getComputedStyle(e); return [parseFloat(c.borderBottomWidth), r.width]; }));
      // vạch thật trên màn hình: chụp vùng đáy ô đếm số hàng điểm ảnh tối
      const px = await page.evaluate((E) => [...document.querySelectorAll(E + ' td')].map((e) => { const r = e.getBoundingClientRect(); return [Math.round(r.left + r.width / 2), Math.round(r.bottom)]; }), w.E);
      const buf = await page.screenshot(); const { PNG } = (() => { try { return require('pngjs'); } catch { return {}; } })(); let dark = null;
      if (PNG) { const im = PNG.sync.read(buf); dark = px.map(([x, y]) => { let n = 0; for (let yy = y - 8; yy <= y + 8; yy++) { const i = (yy * im.width + x) * 4; if (im.data[i] + im.data[i + 1] + im.data[i + 2] < 300) n++; } return n; }); }
      t.note(z + '%: css ' + JSON.stringify(b.map((x) => x[0])) + ' điểm ảnh tối ' + JSON.stringify(dark));
      t.ok(b[1][0] > b[0][0] * 2, z + '%: viền dày lớn hơn viền mảnh rõ rệt (CSS)', b.map((x) => x[0]));
      if (dark) t.ok(dark[1] > dark[0], z + '%: trên màn hình viền dày nhiều điểm ảnh hơn', dark);
    }
  },
});
