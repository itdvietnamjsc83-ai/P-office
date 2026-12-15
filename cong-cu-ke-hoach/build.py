import re, shutil, sys
from xml.sax.saxutils import escape as E
SRC='/tmp/un/word/document.xml'
d=open(SRC,encoding='utf-8').read()
head=d[:d.index('<w:body>')+len('<w:body>')]
sect=d[d.rindex('<w:sectPr'):]
X=[]
def P(t,style=None,jc=None,b=False,i=False,color=None,sz=None,after=None):
    pp=''
    if style: pp+=f'<w:pStyle w:val="{style}"/>'
    if after is not None: pp+=f'<w:spacing w:after="{after}"/>'
    if jc: pp+=f'<w:jc w:val="{jc}"/>'
    rp=('<w:b/>' if b else '')+('<w:i/>' if i else '')+(f'<w:color w:val="{color}"/>' if color else '')+(f'<w:sz w:val="{sz}"/>' if sz else '')
    X.append(f'<w:p>{"<w:pPr>"+pp+"</w:pPr>" if pp else ""}<w:r>{"<w:rPr>"+rp+"</w:rPr>" if rp else ""}<w:t xml:space="preserve">{E(t)}</w:t></w:r></w:p>')
def RP(runs,style=None,after=None):
    pp=(f'<w:pStyle w:val="{style}"/>' if style else '')+(f'<w:spacing w:after="{after}"/>' if after is not None else '')
    s=''
    for t,b in runs: s+=f'<w:r>{"<w:rPr><w:b/></w:rPr>" if b else ""}<w:t xml:space="preserve">{E(t)}</w:t></w:r>'
    X.append(f'<w:p>{"<w:pPr>"+pp+"</w:pPr>" if pp else ""}{s}</w:p>')
def H1(t): P(t,'Heading1')
def H2(t): P(t,'Heading2')
def B(t):
    # "Nhãn: nội dung" -> bold label
    if ': ' in t and len(t.split(': ')[0])<45:
        a,b=t.split(': ',1); RP([(a+': ',True),(b,False)],'ListBullet',40)
    else: P(t,'ListBullet',after=40)
def BL(lst):
    for t in lst: B(t)
def CAP(t): P(t,jc='center',i=True,color='64748B',sz=16)
did=[10]
def IMG(rid,name,cy):
    did[0]+=1;n=did[0]
    X.append(f'<w:p><w:pPr><w:keepNext/><w:jc w:val="center"/></w:pPr><w:r><w:drawing><wp:inline xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><wp:extent cx="6217920" cy="{cy}"/><wp:docPr id="{n}" name="Picture {n}"/><wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="{name}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="{rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="6217920" cy="{cy}"/></a:xfrm><a:prstGeom prst="rect"/></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>')
RUN='<w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:eastAsia="Arial"/>'
def cell(t,w,hdr=False,fill=None):
    sh=f'<w:shd w:val="clear" w:color="auto" w:fill="{"1F4E79" if hdr else fill}"/>' if (hdr or fill) else ''
    rp=RUN+('<w:b/><w:color w:val="FFFFFF"/><w:sz w:val="18"/>' if hdr else '<w:b w:val="0"/><w:sz w:val="17"/>')
    return f'<w:tc><w:tcPr><w:tcW w:type="dxa" w:w="{w}"/>{sh}<w:vAlign w:val="center"/></w:tcPr><w:p><w:pPr><w:spacing w:after="0"/></w:pPr><w:r><w:rPr>{rp}</w:rPr><w:t xml:space="preserve">{E(t)}</w:t></w:r></w:p></w:tc>'
def T(hdr,rows,ws):
    s=f'<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:type="dxa" w:w="{sum(ws)}"/><w:jc w:val="center"/><w:tblLayout w:type="fixed"/><w:tblCellMar><w:top w:w="40" w:type="dxa"/><w:left w:w="90" w:type="dxa"/><w:bottom w:w="40" w:type="dxa"/><w:right w:w="90" w:type="dxa"/></w:tblCellMar><w:tblLook w:firstColumn="1" w:firstRow="1" w:lastColumn="0" w:lastRow="0" w:noHBand="0" w:noVBand="1" w:val="04A0"/></w:tblPr><w:tblGrid>'+''.join(f'<w:gridCol w:w="{w}"/>' for w in ws)+'</w:tblGrid>'
    s+='<w:tr><w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>'+''.join(cell(h,w,True) for h,w in zip(hdr,ws))+'</w:tr>'
    for k,r in enumerate(rows):
        s+='<w:tr><w:trPr><w:cantSplit/></w:trPr>'+''.join(cell(c,w,fill=('F2F6FA' if k%2 else None)) for c,w in zip(r,ws))+'</w:tr>'
    s+='</w:tbl>'
    X.append(s); X.append('<w:p><w:pPr><w:spacing w:after="20"/></w:pPr></w:p>')
def PB(): X.append('<w:p><w:r><w:br w:type="page"/></w:r></w:p>')
CY=3464270

exec(open('/tmp/work/content.py',encoding='utf-8').read())

out=head+''.join(X)+sect
open(SRC,'w',encoding='utf-8').write(out)
print('ok',len(out))
