/* Tên hàm trong tệp XLSX: hàm có từ Excel 2010 trở đi được ghi kèm tiền tố _xlfn. (FILTER, SORT kèm thêm _xlws.).
   Thiếu tiền tố thì Excel mở tệp ra báo #NAME?; trong ứng dụng thì luôn dùng tên trần. */
const NEW = new Set(`
  ACOT ACOTH AGGREGATE ANCHORARRAY ARABIC ARRAYTOTEXT BASE BETA.DIST BETA.INV BINOM.DIST BINOM.DIST.RANGE BINOM.INV BITAND BITLSHIFT BITOR BITRSHIFT
  BITXOR BYCOL BYROW CEILING.MATH CEILING.PRECISE CHISQ.DIST CHISQ.DIST.RT CHISQ.INV CHISQ.INV.RT CHISQ.TEST CHOOSECOLS CHOOSEROWS COMBINA CONCAT
  CONFIDENCE.NORM CONFIDENCE.T COT COTH COVARIANCE.P COVARIANCE.S CSC CSCH DAYS DECIMAL DROP ENCODEURL ERF.PRECISE ERFC.PRECISE EXPAND EXPON.DIST F.DIST
  F.DIST.RT F.INV F.INV.RT F.TEST FILTERXML FLOOR.MATH FLOOR.PRECISE FORECAST.ETS FORECAST.LINEAR FORMULATEXT GAMMA GAMMA.DIST GAMMA.INV GAMMALN.PRECISE
  GAUSS GROUPBY HSTACK HYPGEOM.DIST IFNA IFS IMAGE ISFORMULA ISOMITTED ISOWEEKNUM LAMBDA LET LOGNORM.DIST LOGNORM.INV MAKEARRAY MAP MAXIFS MINIFS
  MODE.MULT MODE.SNGL MUNIT NEGBINOM.DIST NORM.DIST NORM.INV NORM.S.DIST NORM.S.INV NUMBERVALUE PDURATION PERCENTILE.EXC PERCENTILE.INC PERCENTOF
  PERCENTRANK.EXC PERCENTRANK.INC PERMUTATIONA PHI PIVOTBY POISSON.DIST QUARTILE.EXC QUARTILE.INC RANDARRAY RANK.AVG RANK.EQ REDUCE REGEXEXTRACT
  REGEXREPLACE REGEXTEST RRI SCAN SEC SECH SEQUENCE SHEET SHEETS SINGLE SKEW.P SORTBY STDEV.P STDEV.S SWITCH T.DIST T.DIST.2T T.DIST.RT T.INV T.INV.2T
  T.TEST TAKE TEXTAFTER TEXTBEFORE TEXTJOIN TEXTSPLIT TOCOL TOROW TRIMRANGE UNICHAR UNICODE UNIQUE VAR.P VAR.S VSTACK WEBSERVICE WEIBULL.DIST WRAPCOLS
  WRAPROWS XLOOKUP XMATCH XOR Z.TEST`.trim().split(/\s+/));
const WS = new Set(['FILTER', 'SORT']);
const CALL = /(^|[^\wÀ-ỹ.])([A-Z][A-Z0-9]*(?:\.[A-Z0-9]+)*)(?=\s*\()/gi;
/** chỉ sửa phần ngoài chuỗi "…" và tên trang '…' */
const outside = (f: string, fn: (s: string) => string) => f.split(/("(?:[^"]|"")*"|'(?:[^']|'')*')/).map((s, i) => (i % 2 ? s : fn(s))).join('');

/** công thức của ứng dụng → công thức ghi vào XLSX (không kèm dấu =) */
export const toXlfn = (f: string): string => (f.includes('(') ? outside(f, (s) => s.replace(CALL, (m, pre: string, n: string) => {
  const u = n.toUpperCase(); return NEW.has(u) ? `${pre}_xlfn.${u}` : WS.has(u) ? `${pre}_xlfn._xlws.${u}` : m;
})) : f);

/** công thức đọc từ XLSX → tên hàm trần. LET, LAMBDA mang tên biến _xlpm. chưa tính được: để nguyên cho lần ghi lại không đổi */
export const fromXlfn = (f: string): string => (!f.includes('_xl') || f.includes('_xlpm.') ? f : outside(f, (s) => s.replace(/_xlfn\.(?:_xlws\.)?(?=[A-Z])|_xlws\.(?=[A-Z])/gi, '')));
