/* 24/12/2026: dấu cách liền nhau ở nhiều run, khổ giấy đúng twip, biểu đồ tròn 3 chiều có nhãn "tên; giá trị; %" như Word */
import { describe, expect, it } from 'vitest';
import { keepSpaces } from '../../src/apps/writer/docx-read';
import { DEFAULT_SETUP_BASE, pageSize, type PageSetup } from '../../src/apps/writer/layout';
import { chartXml, readChart } from '../../src/apps/ooxml/chart-xml';
import { DEFAULT_CHART, chartSvg } from '../../src/apps/writer/chart';

describe('Dấu cách liền nhau', () => {
  it('ở nhiều run: dấu cách đứng sau dấu cách thành U+00A0, không đụng dấu cách lẻ và phần khóa', () => {
    expect(keepSpaces('<span>những </span><span> </span><b> hacker</b>')).toBe('<span>những </span><span>&nbsp;</span><b> hacker</b>');
    expect(keepSpaces('<b>một </b>hai ba')).toBe('<b>một </b>hai ba');
    expect(keepSpaces('một <br> hai')).toBe('một <br> hai');
    expect(keepSpaces('a <img src="x"> b')).toBe('a <img src="x"> b');
  });
});
describe('Khổ giấy', () => {
  it('lệch vài phần trăm mm so với A4 thì lấy đúng số trong tệp; khổ có tên không ghi custom thì lấy số chuẩn', () => {
    const s = { ...DEFAULT_SETUP_BASE, paper: 'A4', landscape: false } as PageSetup;
    expect(pageSize({ ...s, custom: undefined } as unknown as PageSetup)).toEqual([210, 297]);
    expect(pageSize({ ...s, custom: [210.03, 297.02] })).toEqual([210.03, 297.02]);
  });
});
describe('Biểu đồ tròn theo tệp', () => {
  const NS = 'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
  const lit = (t: string, v: string[], f = '') => `<c:${t}>${f}<c:ptCount val="${v.length}"/>${v.map((x, i) => `<c:pt idx="${i}"><c:v>${x}</c:v></c:pt>`).join('')}</c:${t}>`;
  const xml = `<c:chartSpace ${NS}><c:chart><c:title><c:tx><c:rich><a:bodyPr/><a:p><a:pPr><a:defRPr sz="1440" b="0"><a:solidFill><a:schemeClr val="tx1"><a:lumMod val="65000"/><a:lumOff val="35000"/></a:schemeClr></a:solidFill><a:latin typeface="Times New Roman"/></a:defRPr></a:pPr><a:r><a:t>Cơ cấu</a:t></a:r></a:p></c:rich></c:tx></c:title><c:view3D><c:rotX val="30"/></c:view3D><c:plotArea><c:layout><c:manualLayout><c:x val="0.15"/><c:y val="0.37"/><c:w val="0.7"/><c:h val="0.58"/></c:manualLayout></c:layout><c:pie3DChart><c:varyColors val="1"/><c:ser><c:idx val="0"/><c:order val="0"/><c:dLbls><c:dLbl><c:idx val="1"/><c:layout><c:manualLayout><c:x val="0.1"/><c:y val="-0.1"/></c:manualLayout></c:layout></c:dLbl><c:spPr><a:solidFill><a:sysClr val="window" lastClr="FFFFFF"/></a:solidFill></c:spPr><c:dLblPos val="outEnd"/><c:showVal val="1"/><c:showCatName val="1"/><c:showPercent val="1"/></c:dLbls><c:cat>${lit('strLit', ['Một', 'Hai'])}</c:cat><c:val>${lit('numLit', ['4', '12'], '<c:formatCode>0" DA"</c:formatCode>')}</c:val></c:ser></c:pie3DChart></c:plotArea></c:chart></c:chartSpace>`;
  it('đọc tiêu đề, khối 3 chiều, vùng vẽ và nhãn; vẽ đủ tên, giá trị theo mã số, phần trăm', () => {
    const s = readChart(xml, ['#5B9BD5', '#ED7D31'])!;
    expect(s.fx?.tilt).toBe(30); expect(s.fx?.plot).toEqual([0.15, 0.37, 0.7, 0.58]);
    expect(s.fx?.tt).toMatchObject({ font: 'Times New Roman' }); expect(s.fx?.tt?.fs).toBeCloseTo(19.2); expect(s.fx?.tt?.b).toBeFalsy();
    expect(s.fx?.lbl).toMatchObject({ cat: true, val: true, pct: true, out: true, fmt: '0" DA"', off: [null, [0.1, -0.1]] });
    const txt = [...chartSvg({ ...s, w: 900, h: 300 }).matchAll(/<text [^>]*>([^<]*)<\/text>/g)].map((m) => m[1]);
    expect(txt).toContain('Một; 4 DA; 25%'); expect(txt).toContain('Hai; 12 DA; 75%');
  });
  it('biểu đồ tròn của P.Office: nhãn phần trăm ghi ra và đọc lại vẫn là phần trăm', () => {
    const s = { ...DEFAULT_CHART, type: 'pie' as const, labels: true }, x = chartXml(s, '#3C81B5');
    expect(x).toContain('<c:showVal val="0"/>'); expect(x).toContain('<c:showPercent val="1"/>');
    const r = readChart(x)!; expect(r.labels).toBe(true);
    expect(chartSvg(r)).toMatch(/>\d+%<\/text>/);
  });
});
