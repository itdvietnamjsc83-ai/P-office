import { describe, expect, it } from 'vitest';
import { fromR1C1, withFormulas } from '../../src/apps/sheet/xmlss';
import { outClip } from '../../src/apps/sheet/paste';
import { shiftFormula } from '../../src/apps/formula';
describe('công thức của vùng chép từ Excel', () => {
  it('R1C1 → A1', () => {
    expect(fromR1C1('=RC[-2]*RC[-1]', 4, 4)).toBe('=C5*D5');
    expect(fromR1C1('=SUM(R[-3]C:R[-1]C)/R1C2', 4, 4)).toBe('=SUM(E2:E4)/$B$1');
    expect(fromR1C1('=SUM(C[-1])+LOG10(RC1)&"R1C1"', 0, 2)).toBe('=SUM(B:B)+LOG10($A1)&"R1C1"');
    expect(fromR1C1("='Bảng 2'!RC", 0, 0)).toBeNull();
  });
  it('ghép công thức vào vùng chép', () => {
    const c = outClip({ merges: [], cells: [[{ v: '2' }, { v: '3' }, { v: '6' }], [{ v: 'a' }, undefined, { v: '1' }]] }, { name: 'Calibri', size: 11 });
    const x = (n: string) => `<?xml version="1.0"?><Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet" xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet"><Worksheet ss:Name="S"><Table><Row><Cell><Data ss:Type="Number">2</Data></Cell><Cell ss:Index="3" ss:Formula="=RC[-2]*RC[-1]"><Data ss:Type="Number">6</Data></Cell></Row>${n}</Table></Worksheet></Workbook>\0`;
    const f = withFormulas(c, x(''))!; expect(shiftFormula(f.cells[0][2]!.v, 9 - c.rows[0], 4 - c.cols[2])).toBe('=C10*D10'); expect(f.cells[1][2]!.v).toBe('1');
    expect(withFormulas(c, x('<Row/><Row ss:Index="9"><Cell/></Row>'))).toBeNull(); expect(withFormulas(c, '')).toBeNull();
  });
});
