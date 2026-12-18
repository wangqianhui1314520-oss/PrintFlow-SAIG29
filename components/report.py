"""Measured, batch-specific proof sheet. Two A4 pages per ten items."""
from datetime import datetime
from pathlib import Path
from reportlab.pdfgen.canvas import Canvas
from reportlab.pdfbase import pdfmetrics as pm
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.lib.units import mm
from reportlab.lib.colors import HexColor
from reportlab.lib.utils import ImageReader
from PIL import Image
import os
def _fonts():
    for alias,fn in [('Z','msyh.ttc'),('H','msyhbd.ttc')]:
        pm.registerFont(TTFont(alias,str(Path(os.environ['WINDIR'])/'Fonts'/fn),subfontIndex=0))
def _lines(value, width, size, bold=False, max_lines=3):
    """Fit by measured width; never lose characters in a printed filename."""
    value = str(value).replace('\r',' ').replace('\n',' ').replace('\t',' ')
    font = 'H' if bold else 'Z'
    widths = [pm.stringWidth(ch,font,1) for ch in value]
    # Compress modestly to avoid a trailing line made of only “.pdf”.
    total=sum(widths)
    if total*size<=1.095*width:
        return [value], min(size,width/max(1,total))
    size = min(size, width*max_lines/max(1,total+max_lines-1))
    while True:
        lines=[]; start=0; used=0
        for i,w in enumerate(widths):
            if used+w*size>width and i>start:
                lines.append(value[start:i]);start=i;used=0
            used+=w*size
        lines.append(value[start:])
        if len(lines)<=max_lines:
            # Even out the last two lines without splitting a file extension.
            if len(lines)>1:
                pair=lines[-2]+lines[-1]
                old=len(lines[-2])
                lengths=widths[-len(pair):]
                limit=sum(lengths)/2
                cut=old
                for j in range(old-1,0,-1):
                    if sum(lengths[j:])*size>width:break
                    cut=j
                    if sum(lengths[:j])<=limit:break
                lines[-2:]=[pair[:cut],pair[cut:]]
            return lines, size
        size*=.97

def _proof(c, path, x,y,w,h,res):
    with Image.open(path) as im:
        im.thumbnail((res,res),Image.Resampling.LANCZOS)
        scale=min(w/im.width,h/im.height)
        iw,ih=im.width*scale,im.height*scale
        c.drawImage(ImageReader(im),(x+(w-iw)/2)*mm,(297-y-(h+ih)/2)*mm,iw*mm,ih*mm)

def make_report(path,rows):
    _fonts()
    c=Canvas(str(path),pagesize=(210*mm,297*mm),initialFontName='Z',pageCompression=1)
    c.setTitle('PrintFlow / 印前质检报告')
    c.setAuthor('PrintFlow · 本机生成')
    N='#14253A';T='#465C72';V='#4445D9';G='#02786B';Q='#EBF5F3';F='#F0F3F8';B='#DFE5EC';W='#FFFFFF'
    date=datetime.now().strftime('%Y.%m.%d   %H:%M')
    def label(x,y,s,sz=3.32,color=N,bold=False,w=180,align=0):
        font='H' if bold else 'Z'
        s=str(s).replace('\n',' ').replace('\r',' ').replace('\t',' ');sz=min(sz,w/max(.01,pm.stringWidth(s,font,1)))
        c.setFillColor(HexColor(color));c.setFont(font,sz*mm)
        c.drawString((x-align*pm.stringWidth(s,font,sz))*mm,(297-y)*mm,s)
    def summary(text,w,bold=False):
        # The adjacent overview and workbook carry unabridged metadata.
        # Do not let verbose material descriptions shrink to illegible fine print.
        font='H' if bold else 'Z'
        text=str(text)
        if pm.stringWidth(text,font,2.75)<=w:return text
        while len(text)>1 and pm.stringWidth(text+'…',font,2.75)>w:text=text[:-1]
        return text+'…'
    def box(x,y,w,h,col):
        c.setFillColor(HexColor(col));c.rect(x*mm,(297-y-h)*mm,w*mm,h*mm,stroke=0,fill=1)
    def line(y):box(13,y,184,.24,B)
    def header(k,title):
        box(13,12,4.4,4.4,V);label(20,16,'PrintFlow    /    印前助手',3.67,N,True)
        label(197,16,date,3.25,T,align=1);line(21)
        label(13,34,title,7.3,N,True)
        label(197,33,f'共 {len(rows)} 件   ·   {sum(bool(j["warnings"]) for j in rows)} 件含提示',3.45,G,True,align=1)
        line(280);label(13,287,'本机回读已生成的 PDF   /   尺寸单位 mm   ·   颜色与工艺按印厂要求复核',3,T)
        label(197,287,f'{k:02d}    /    {((len(rows)+9)//10)*2:02d}',3.2,N,True,align=1)
    size=lambda vals:' × '.join(f'{v:g}' for v in vals)
    for start in range(0,len(rows),10):
        page=rows[start:start+10]
        header(start//5+1,'印前质检报告')
        label(13,43,'下表为 PDF 实测值。每一行均核对文件名、成品框、四边出血、裁切线、标注位置及最低有效 PPI。',3.48,T)
        cols=[15,48,77,106,132,153,173]; widths=[31,27,27,23,19,18,22]
        box(13,50,184,10,N)
        for x,t in zip(cols,['物料 / 材质','成品尺寸','含出血尺寸','单边出血','最低 PPI','标记','结果']):label(x,56.6,t,3.38,W,True)
        for i,j in enumerate(page):
            y=60+17.1*i
            if not i%2:box(13,y,184,17.1,F)
            p=j['ppi'];b=j['bleeds']
            A=[j['id'],size(j['trim']),size(j['bleedbox']),f'{b[0]:g} mm × 4',f'{p:.1f}' if p!=None else '矢量',str(j['marks'])+' 条','含提示' if j['warnings'] else '通过']
            C=[j['material'],j['name'],j['strategy'],'四边核对',str(int(j['minppi']))+' 门槛' if p!=None else '无位图','已标注',j['color']]
            for k,(x,w) in enumerate(zip(cols,widths)):
                label(x,y+6.7,summary(A[k],w,k in (0,6)),3.35,G if k==6 else N,k in (0,6),w)
                label(x,y+12.6,summary(C[k],w),3.02,T,False,w)
        line(231.3)
        box(13,238,184,34,Q)
        label(17,246,'怎么看这张表？',3.9,G,True)
        label(17,253,'成品框是裁切后的尺寸；含出血框在四边外扩。另留的裁切线和材质标注区不计入成品尺寸。',3.45,N,w=175)
        label(17,260,'有效 PPI 取图像像素与实际放置英寸数之比的最小值。纯矢量无需检查像素密度。',3.45,N,w=175)
        label(17,267,'下一页可按编号比对图样、嵌入字体数和文件指纹。图像边缘与裁掉的内容仍需目视确认。',3.45,N,w=175)
        c.showPage()
        header(start//5+2,'逐件图样与文件核验')
        label(13,43,'下列文件名对应本批成品，指纹采用 SHA-256。原稿指纹及各项实测值见物料清单的「质检实测」页。',3.4,T,w=184)
        for k,j in enumerate(page):
            y=49+k*22.8
            if not k%2:box(13,y,184,22.8,F)
            box(15,y+2,17,18.8,W)
            _proof(c,j['proof'],15.5,y+2.5,16,17.8,230)
            names,sz=_lines(j['output'],158,3.35,True,2)
            warning='；'.join(j['warnings'])
            top=4.55 if len(names)>1 or warning else 6.1
            for i,part in enumerate(names):label(36,y+top+4.05*i,part,sz,N,True,158)
            extra=(len(names)-1)*4.05
            meta=top+extra+(4.05 if warning else 5.35)
            label(36,y+meta,summary(j['id']+'    '+j['name'],61),3.09,T,False,61)
            label(100,y+meta,'整页  '+size(j['media'])+' mm',3.02,T,w=41)
            label(144,y+meta,f'嵌入字体 {j["embedded"]}/{j["fonts"]}   ·   位图 {j["images"]} 个',3.02,T,w=50)
            base=meta+(4.05 if warning else 5.35)
            label(36,y+base,'SHA-256',2.81,G,True,15)
            label(53,y+base,j['ohash'],2.83,T,w=141)
            if warning:
                content=warning if len(warning)<=54 else warning[:44]+'… 详见物料清单'
                label(36,y+base+4.05,content,2.84,'#9A5000',True,158)
        c.showPage()
    c.save()
