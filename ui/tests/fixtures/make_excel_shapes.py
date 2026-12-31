"""Trang tính Excel có hình vẽ đủ kiểu: đường kẻ dưới tên công ty, đường lật, nét đứt, nét đôi, hộp chữ, nhóm, tự vẽ, nét bút, hình trong AlternateContent.
   Cách dùng: python3 make_excel_shapes.py <tệp ra>"""
import sys, zipfile, io, openpyxl
A = 'http://schemas.openxmlformats.org/drawingml/2006/main'; X = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing'; R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'; REL = R + '/'
w = openpyxl.Workbook(); s = w.active; s.title = 'Bao gia'; s['A1'] = 'CÔNG TY CỔ PHẦN MẪU'; s['A2'] = 'Số: 01/BG'; s['F1'] = 'CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM'; s['F2'] = 'Độc lập - Tự do - Hạnh phúc'
for r in range(5, 30): s.cell(r, 1, r - 4)
b = io.BytesIO(); w.save(b)
n = 1
def mk(c, r): return f'<xdr:col>{c[0]}</xdr:col><xdr:colOff>{c[1]}</xdr:colOff><xdr:row>{r[0]}</xdr:row><xdr:rowOff>{r[1]}</xdr:rowOff>'
def anc(c1, r1, c2, r2, body, ea=''): return f'<xdr:twoCellAnchor{ea}><xdr:from>{mk(c1, r1)}</xdr:from><xdr:to>{mk(c2, r2)}</xdr:to>{body}<xdr:clientData/></xdr:twoCellAnchor>'
STL = '<xdr:style><a:lnRef idx="{i}"><a:schemeClr val="{c}"/></a:lnRef><a:fillRef idx="{f}"><a:schemeClr val="{c}"/></a:fillRef><a:effectRef idx="0"><a:schemeClr val="{c}"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="{t}"/></a:fontRef></xdr:style>'
def cxn(name, x, y, w, h, prst='line', ln='', flip='', st=STL.format(i=1, c='accent1', f=0, t='tx1')):
    global n; n += 1
    return f'<xdr:cxnSp macro=""><xdr:nvCxnSpPr><xdr:cNvPr id="{n}" name="{name}"/><xdr:cNvCxnSpPr/></xdr:nvCxnSpPr><xdr:spPr><a:xfrm{flip}><a:off x="{x}" y="{y}"/><a:ext cx="{w}" cy="{h}"/></a:xfrm><a:prstGeom prst="{prst}"><a:avLst/></a:prstGeom>{ln}</xdr:spPr>{st}</xdr:cxnSp>'
def sp(name, x, y, w, h, prst='rect', fill='', ln='', text='', tb='', geom=None, st=STL.format(i=2, c='accent1', f=1, t='lt1')):
    global n; n += 1
    g = geom or f'<a:prstGeom prst="{prst}"><a:avLst/></a:prstGeom>'
    t = f'<xdr:txBody><a:bodyPr vertOverflow="clip" horzOverflow="clip" rtlCol="0" anchor="ctr"/><a:lstStyle/><a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="vi-VN" sz="1100"/><a:t>{text}</a:t></a:r></a:p></xdr:txBody>' if text else ''
    return f'<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="{n}" name="{name}"/><xdr:cNvSpPr{tb}/></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{w}" cy="{h}"/></a:xfrm>{g}{fill}{ln}</xdr:spPr>{st}{t}</xdr:sp>'
C, H = 609600, 190500
blk = '<a:ln w="9525"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln>'
out = [
  anc((0, 200000), (2, 60000), (2, 300000), (2, 60000), cxn('Straight Connector 1', 200000, 2 * H + 60000, 2 * C + 100000, 0, ln=blk)),
  anc((6, 0), (2, 60000), (9, 0), (2, 60000), cxn('Straight Connector 2', 6 * C, 2 * H + 60000, 3 * C, 0, prst='straightConnector1', ln='<a:ln w="19050"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln>')),
  anc((2, 0), (5, 0), (4, 0), (9, 0), cxn('Đường chéo lật', 2 * C, 5 * H, 2 * C, 4 * H, ln='<a:ln w="12700"><a:prstDash val="dash"/><a:tailEnd type="triangle"/></a:ln>', flip=' flipV="1"')),
  anc((5, 0), (5, 0), (8, 0), (9, 0), sp('Hộp chữ 1', 5 * C, 5 * H, 3 * C, 4 * H, fill='<a:solidFill><a:schemeClr val="lt1"/></a:solidFill>', ln='<a:ln w="38100" cmpd="dbl"><a:solidFill><a:srgbClr val="7030A0"/></a:solidFill></a:ln>', text='Ghi chú báo giá', tb=' txBox="1"', st=STL.format(i=0, c='accent1', f=0, t='dk1'))),
  anc((2, 0), (11, 0), (6, 0), (16, 0), f'<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="50" name="Nhóm 1"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr><a:xfrm><a:off x="{2*C}" y="{11*H}"/><a:ext cx="{4*C}" cy="{5*H}"/><a:chOff x="0" y="0"/><a:chExt cx="{4*C}" cy="{5*H}"/></a:xfrm></xdr:grpSpPr>' + sp('Sao', 0, 0, C, 2 * H, 'star5') + sp('Mây', 2 * C, H, 2 * C, 4 * H, 'cloud', text='Mây') + '</xdr:grpSp>'),
  anc((8, 0), (11, 0), (10, 0), (16, 0), sp('Tự vẽ', 8 * C, 11 * H, 2 * C, 5 * H, geom='<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/><a:pathLst><a:path w="100" h="100"><a:moveTo><a:pt x="0" y="100"/></a:moveTo><a:cubicBezTo><a:pt x="20" y="0"/><a:pt x="80" y="0"/><a:pt x="100" y="100"/></a:cubicBezTo><a:close/></a:path></a:pathLst></a:custGeom>')),
  '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" Requires="a14">' + anc((2, 0), (18, 0), (5, 0), (21, 0), sp('Phương trình', 2 * C, 18 * H, 3 * C, 3 * H, 'roundRect', text='Trong khối lựa chọn')) + '</mc:Choice><mc:Fallback/></mc:AlternateContent>',
]
xml = f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><xdr:wsDr xmlns:xdr="{X}" xmlns:a="{A}">' + ''.join(out) + '</xdr:wsDr>'
z = zipfile.ZipFile(b); o = zipfile.ZipFile(sys.argv[1], 'w', zipfile.ZIP_DEFLATED)
for i in z.namelist():
    d = z.read(i)
    if i == '[Content_Types].xml': d = d.replace(b'</Types>', b'<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>')
    if i == 'xl/worksheets/sheet1.xml': d = d.replace(b'</worksheet>', f'<drawing xmlns:r="{R}" r:id="rId1"/></worksheet>'.encode())
    o.writestr(i, d)
o.writestr('xl/drawings/drawing1.xml', xml); o.writestr('xl/worksheets/_rels/sheet1.xml.rels', f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{REL}drawing" Target="../drawings/drawing1.xml"/></Relationships>'); o.close()
