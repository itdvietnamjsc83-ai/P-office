"""SmartArt trong tệp Word, Excel, PowerPoint: dữ liệu sơ đồ kèm bản vẽ đã xếp chỗ (dsp:drawing) như Office ghi.
   Cách dùng: python3 make_smartart.py <thư mục ra> → smart.docx, smart.xlsx, smart.pptx"""
import sys, zipfile, io, re
import docx, openpyxl, pptx
from pptx.util import Emu
out = sys.argv[1]
W, H = 5486400, 1828800
A = 'http://schemas.openxmlformats.org/drawingml/2006/main'; D = 'http://schemas.openxmlformats.org/drawingml/2006/diagram'; R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/'; MS = 'http://schemas.microsoft.com/office/2007/relationships/diagramDrawing'
names = ['Khảo sát', 'Lập hồ sơ', 'Trình duyệt']
def pt(i, t): return f'<dgm:pt modelId="{i}"><dgm:prSet/><dgm:spPr/><dgm:t><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="vi-VN"/><a:t>{t}</a:t></a:r></a:p></dgm:t></dgm:pt>'
def data(rid):
    return f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><dgm:dataModel xmlns:dgm="{D}" xmlns:a="{A}"><dgm:ptLst><dgm:pt modelId="0" type="doc"><dgm:prSet loTypeId="urn:microsoft.com/office/officeart/2005/8/layout/process1"/><dgm:spPr/></dgm:pt>' + ''.join(pt(i + 1, n) for i, n in enumerate(names)) + '</dgm:ptLst><dgm:cxnLst>' + ''.join(f'<dgm:cxn modelId="{10+i}" srcId="0" destId="{i+1}" srcOrd="{i}" destOrd="0"/>' for i in range(3)) + f'</dgm:cxnLst><dgm:bg/><dgm:whole/><dgm:extLst><a:ext uri="http://schemas.microsoft.com/office/drawing/2008/diagram"><dsp:dataModelExt xmlns:dsp="http://schemas.microsoft.com/office/drawing/2008/diagram" relId="{rid}" minVer="http://schemas.openxmlformats.org/drawingml/2006/diagram"/></a:ext></dgm:extLst></dgm:dataModel>'
def style(fill, font='lt1'): return f'<dsp:style><a:lnRef idx="2"><a:scrgbClr r="0" g="0" b="0"/></a:lnRef><a:fillRef idx="1"><a:scrgbClr r="0" g="0" b="0"/></a:fillRef><a:effectRef idx="0"><a:scrgbClr r="0" g="0" b="0"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="{font}"/></a:fontRef></dsp:style>'
def sp(i, prst, x, y, w, h, clr, text='', tx=None, rot=0):
    r = f' rot="{rot}"' if rot else ''
    body = f'<dsp:txBody><a:bodyPr spcFirstLastPara="0" vert="horz" wrap="square" lIns="45720" tIns="45720" rIns="45720" bIns="45720" numCol="1" anchor="ctr" anchorCtr="0"><a:noAutofit/></a:bodyPr><a:lstStyle/><a:p><a:pPr marL="0" lvl="0" indent="0" algn="ctr" defTabSz="800100"><a:buNone/></a:pPr>' + (f'<a:r><a:rPr lang="vi-VN" sz="1400" kern="1200"/><a:t>{text}</a:t></a:r>' if text else '<a:endParaRPr lang="vi-VN" sz="1400"/>') + '</a:p></dsp:txBody>'
    t = tx or (x, y, w, h)
    return f'<dsp:sp modelId="{{{i}}}"><dsp:nvSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvSpPr/></dsp:nvSpPr><dsp:spPr><a:xfrm{r}><a:off x="{x}" y="{y}"/><a:ext cx="{w}" cy="{h}"/></a:xfrm><a:prstGeom prst="{prst}"><a:avLst/></a:prstGeom><a:solidFill><a:schemeClr val="{clr}"/></a:solidFill><a:ln w="12700"><a:solidFill><a:schemeClr val="lt1"/></a:solidFill></a:ln></dsp:spPr>{style(clr)}{body}<dsp:txXfrm><a:off x="{t[0]}" y="{t[1]}"/><a:ext cx="{t[2]}" cy="{t[3]}"/></dsp:txXfrm></dsp:sp>'
bw, bh = 1400000, 900000
shapes = ''
for i, n in enumerate(names):
    x = 100000 + i * 1950000
    shapes += sp(i, 'roundRect', x, 460000, bw, bh, f'accent{i+1}', n, (x + 26000, 486000, bw - 52000, bh - 52000))
    if i < 2: shapes += sp(20 + i, 'rightArrow', x + bw + 120000, 760000, 300000, 300000, 'accent5')
drawing = f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><dsp:drawing xmlns:dgm="{D}" xmlns:dsp="http://schemas.microsoft.com/office/drawing/2008/diagram" xmlns:a="{A}"><dsp:spTree><dsp:nvGrpSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvGrpSpPr/></dsp:nvGrpSpPr><dsp:grpSpPr/>{shapes}</dsp:spTree></dsp:drawing>'
layout = f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><dgm:layoutDef xmlns:dgm="{D}" xmlns:a="{A}" uniqueId="urn:microsoft.com/office/officeart/2005/8/layout/process1"><dgm:title val=""/><dgm:desc val=""/><dgm:catLst/><dgm:layoutNode name="Name0"><dgm:alg type="lin"/><dgm:shape><dgm:adjLst/></dgm:shape><dgm:presOf/><dgm:constrLst/><dgm:ruleLst/></dgm:layoutNode></dgm:layoutDef>'
qs = f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><dgm:styleDef xmlns:dgm="{D}" xmlns:a="{A}" uniqueId="urn:microsoft.com/office/officeart/2005/8/quickstyle/simple1"><dgm:title val=""/><dgm:desc val=""/><dgm:catLst/></dgm:styleDef>'
cs = f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><dgm:colorsDef xmlns:dgm="{D}" xmlns:a="{A}" uniqueId="urn:microsoft.com/office/officeart/2005/8/colors/accent1_2"><dgm:title val=""/><dgm:desc val=""/><dgm:catLst/></dgm:colorsDef>'
PARTS = [('data', 'diagramData', 'application/vnd.openxmlformats-officedocument.drawingml.diagramData+xml'), ('layout', 'diagramLayout', 'application/vnd.openxmlformats-officedocument.drawingml.diagramLayout+xml'), ('quickStyle', 'diagramQuickStyle', 'application/vnd.openxmlformats-officedocument.drawingml.diagramStyle+xml'), ('colors', 'diagramColors', 'application/vnd.openxmlformats-officedocument.drawingml.diagramColors+xml'), ('drawing', None, 'application/vnd.ms-office.drawingml.diagramDrawing+xml')]
GRAPHIC = f'<a:graphic xmlns:a="{A}"><a:graphicData uri="{D}"><dgm:relIds xmlns:dgm="{D}" xmlns:r="{R}" r:dm="rId91" r:lo="rId92" r:qs="rId93" r:cs="rId94"/></a:graphicData></a:graphic>'
def inject(src, dst, root, relpath, edits, extra={}):
    z = zipfile.ZipFile(io.BytesIO(src)); o = zipfile.ZipFile(dst, 'w', zipfile.ZIP_DEFLATED); body = dict(data=data('rId95'), layout=layout, quickStyle=qs, colors=cs, drawing=drawing)
    up = '../' if root != 'word' else ''
    rels = ''.join(f'<Relationship Id="rId{91+i}" Type="{REL + t if t else MS}" Target="{up}diagrams/{n}1.xml"/>' for i, (n, t, _) in enumerate(PARTS))
    files = {n: z.read(n) for n in z.namelist()}; files.update({k: v.encode() for k, v in extra.items()})
    old = files.get(relpath, b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>').decode()
    files[relpath] = (old.replace('</Relationships>', rels + '</Relationships>') if '</Relationships>' in old else old.replace('/>', '>' + rels + '</Relationships>')).encode()
    ct = files['[Content_Types].xml'].decode(); ov = ''.join(f'<Override PartName="/{root}/diagrams/{n}1.xml" ContentType="{t}"/>' for n, _, t in PARTS) + extra.get('ct', '')
    files.pop('ct', None); files['[Content_Types].xml'] = ct.replace('</Types>', ov + '</Types>').encode()
    for n, _, _ in PARTS: files[f'{root}/diagrams/{n}1.xml'] = body[n].encode()
    for p, fn in edits.items(): files[p] = fn(files[p].decode()).encode()
    for n, v in files.items(): o.writestr(n, v)
    o.close()
# Word: SmartArt nằm cùng dòng chữ
d = docx.Document(); d.add_paragraph('Quy trình thực hiện'); d.add_paragraph('CHO_SO_DO'); d.add_paragraph('Đoạn sau sơ đồ'); b = io.BytesIO(); d.save(b)
wd = f'<w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" distT="0" distB="0" distL="0" distR="0"><wp:extent cx="{W}" cy="{H}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:docPr id="7" name="Sơ đồ 7"/><wp:cNvGraphicFramePr/>{GRAPHIC}</wp:inline></w:drawing>'
inject(b.getvalue(), f'{out}/smart.docx', 'word', 'word/_rels/document.xml.rels', {'word/document.xml': lambda s: re.sub(r'<w:t[^>]*>CHO_SO_DO</w:t>', lambda _: wd, s)})
# PowerPoint
p = pptx.Presentation(); s = p.slides.add_slide(p.slide_layouts[6]); b = io.BytesIO(); p.save(b)
gf = f'<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="4" name="Sơ đồ 3" descr="Ba bước"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="1000000" y="1500000"/><a:ext cx="{W}" cy="{H}"/></p:xfrm>{GRAPHIC}</p:graphicFrame>'
inject(b.getvalue(), f'{out}/smart.pptx', 'ppt', 'ppt/slides/_rels/slide1.xml.rels', {'ppt/slides/slide1.xml': lambda s: s.replace('</p:spTree>', gf + '</p:spTree>')})
# Excel
w = openpyxl.Workbook(); w.active['A1'] = 'Quy trình'; b = io.BytesIO(); w.save(b)
X = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing'
dr = f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><xdr:wsDr xmlns:xdr="{X}" xmlns:a="{A}"><xdr:oneCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="{W}" cy="{H}"/><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Sơ đồ 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>{GRAPHIC}</xdr:graphicFrame><xdr:clientData/></xdr:oneCellAnchor></xdr:wsDr>'
inject(b.getvalue(), f'{out}/smart.xlsx', 'xl', 'xl/drawings/_rels/drawing1.xml.rels', {'xl/worksheets/sheet1.xml': lambda s: s.replace('</worksheet>', f'<drawing xmlns:r="{R}" r:id="rId1"/></worksheet>')}, {
    'xl/drawings/drawing1.xml': dr, 'xl/worksheets/_rels/sheet1.xml.rels': f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{REL}drawing" Target="../drawings/drawing1.xml"/></Relationships>', 'ct': '<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>'})
