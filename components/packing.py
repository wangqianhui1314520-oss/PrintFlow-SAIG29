"""Produce self-contained production paperwork inside each local PrintFlow batch."""
from datetime import datetime
from math import ceil
from pathlib import Path
import unicodedata

from openpyxl import Workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.page import PageMargins
from reportlab.pdfgen.canvas import Canvas
from reportlab.lib.units import mm
from reportlab.lib.colors import HexColor
from reportlab.pdfbase import pdfmetrics as pm
from report import _fonts, _proof, _lines

INK='14253A'; MUTED='465C72'; IRIS='4445D9'; TEAL='02786B'; AMBER='925000'
WASH='F0F3F8'; MINT='E9F6F3'; HONEY='FFF3DC'; WHITE='FFFFFF'; LINE='DAE3ED'


def _text(v):
    return ILLEGAL_CHARACTERS_RE.sub('',str(v)).replace('\r',' ').replace('\n',' ').replace('\t',' ')


def _length(s):
    return sum(2 if unicodedata.east_asian_width(c) in 'WFA' else 1 for c in str(s))


def _put(cell,v,fg=INK,bg=WHITE,sz=10,bold=False,align='left',wrap=True,link=False):
    # Excel may interpret strings beginning with "=" as formulas, or "#N/A" as errors.
    # Store every untrusted string literally (including leading zeroes).
    if isinstance(v,str):
        cell.value=_text(v)
        cell.data_type='s'
        cell.number_format='@'
    else:cell.value=v
    cell.font=Font(name='Microsoft YaHei',size=sz,color='FF'+fg,bold=bold,underline='single' if link else None)
    cell.fill=PatternFill('solid',fgColor='FF'+bg)
    cell.alignment=Alignment(horizontal=align,vertical='center',indent=int(align=='left'),
                             wrap_text=wrap,shrink_to_fit=not wrap)
    return cell


def _sheet(ws,project,rows,stamp,headers,widths,detail=False):
    last=get_column_letter(1+len(headers))
    end=5+len(rows)
    ws.sheet_view.showGridLines=False
    ws.sheet_view.zoomScale=85
    ws.sheet_properties.pageSetUpPr.fitToPage=True
    ws.sheet_properties.tabColor='FF'+(TEAL if detail else IRIS)
    ws.page_setup.orientation='landscape'
    ws.page_setup.paperSize=ws.PAPERSIZE_A3 if detail else ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth=3 if detail else 1
    ws.page_setup.fitToHeight=0
    ws.page_margins=PageMargins(left=.3,right=.3,top=.44,bottom=.48,header=.2,footer=.22)
    ws.print_title_rows='2:5'
    if detail:ws.print_title_cols='A:B'
    ws.oddFooter.left.text='PrintFlow   /   '+ws.title
    ws.oddFooter.right.text='&P   /   &N'
    ws.print_area=f'B2:{last}{end}'
    ws.freeze_panes='D6'
    ws.auto_filter.ref=f'B5:{last}{end}'
    ws.column_dimensions['A'].width=3
    for k,width in enumerate(widths,2):ws.column_dimensions[get_column_letter(k)].width=width
    for k,h in enumerate((8,34,25,7,28),1):ws.row_dimensions[k].height=h
    def band(ref,text,*args):
        ws.merge_cells(ref)
        _put(ws[ref.split(':')[0]],text,*args,wrap=False)
    title_end='C' if detail else 'E'
    info_start='D' if detail else 'F'
    info_end='F' if detail else last
    band('B2:'+title_end+'2',ws.title,WHITE,INK,16,True)
    band(info_start+'2:'+info_end+'2',project,WHITE,INK,13,True)
    band('B3:'+title_end+'3',f'PrintFlow    /    {stamp}    ·    {len(rows)} 件',TEAL,MINT,10,True)
    if detail:
        hint='尺寸单位为 mm。最低实测 PPI 为空表示无位图。文件指纹用于核对原稿与成品是否发生变化。'
    else:
        hint='单击文件名打开 PDF。成品尺寸不含出血。印刷数量留空时，请与委托方确认。'
    band(info_start+'3:'+info_end+'3',hint,MUTED,WASH,10)
    for k,t in enumerate(headers,2):
        _put(ws.cell(5,k),t,WHITE,TEAL if detail else IRIS,10,True,'left',False)


def _target(name):
    if Path(name).name!=name or not name.lower().endswith('.pdf') or any(c in name for c in '\\/:*?"<>|'):
        raise ValueError('请检查成品文件名')
    return '01_印刷成品/'+name.replace('%','%25').replace('#','%23')


def make_list(path,rows,project):
    """One Excel order sheet plus the unrounded audit values and full SHA-256 digests."""
    main=['物料编号','物料名称','成品宽 (mm)','成品高 (mm)','单边出血 (mm)','材质','印刷数量','输出文件名','质检结果']
    mw=[17,19,16,16,18,21,14,62,14]
    extra=['物料编号','源文件','输出文件名','原稿 SHA-256','成品 SHA-256','要求 PPI','最低实测 PPI',
           '位图数量','嵌入字体数','字体总数','裁切线数','标注核验','色彩空间','出血方式',
           '成品宽','成品高','含出血宽','含出血高','整页宽','整页高','左出血','上出血','右出血','下出血','核对提示']
    ew=[17,30,58,48,48,14,17,14,15,14,14,14,19,20]+[14]*10+[53]
    stamp=datetime.now().strftime('%Y.%m.%d  %H:%M')
    wb=Workbook()
    wb.properties.creator='PrintFlow'
    wb.properties.title='印刷物料清单'
    order=wb.active
    order.title='印刷物料清单'
    audit=wb.create_sheet('质检实测')
    _sheet(order,project,rows,stamp,main,mw)
    _sheet(audit,project,rows,stamp,extra,ew,True)
    for i,j in enumerate(rows,6):
        warn='；'.join(j['warnings'])
        item=(j['id'],j['name'],j['w'],j['h'],j['bleed'],j['material'],j.get('qty') or None,j['output'],
              '含提示' if warn else '通过')
        check=(j['id'],j['file'],j['output'],j['hash'],j['ohash'],j['minppi'],j['ppi'],j['images'],
               j['embedded'],j['fonts'],j['marks'],bool(j['label']),j['color'],j['strategy'],
               *j['trim'],*j['bleedbox'],*j['media'],*j['bleeds'],warn or None)
        for ws,values,widths,link_col in ((order,item,mw,9),(audit,check,ew,4)):
            lines=2
            for k,(v,width) in enumerate(zip(values,widths),2):
                fg=INK; bg=WASH if i%2 else WHITE
                if k==link_col:fg=IRIS
                elif ws is order and k==10:fg,bg=(AMBER,HONEY) if warn else (TEAL,MINT)
                elif ws is audit and k==26 and warn:fg,bg=AMBER,HONEY
                align='left' if isinstance(v,str) else 'center'
                if ws is order and k in (8,10):align='center'
                if isinstance(v,str):
                    lines=max(lines,ceil(_length(v)/max(1,(width-4)*.86)))
                c=_put(ws.cell(i,k),v,fg,bg,10,k==2 or (ws is order and k==10),align,
                       wrap=isinstance(v,str),link=k==link_col)
                if k==link_col:c.hyperlink=_target(j['output'])
            ws.row_dimensions[i].height=min(405,lines*16+7)
    wb.save(path)
    wb.close()


def make_overview(path,rows,project):
    """A4 contact sheets. Fit original page aspect ratios and wrap all printed names."""
    _fonts()
    c=Canvas(str(path),pagesize=(210*mm,297*mm),initialFontName='Z',pageCompression=1)
    c.setTitle('PrintFlow / 成品缩略图总览')
    c.setAuthor('PrintFlow · 本机生成')
    def bar(x,y,w,h,color):
        c.setFillColor(HexColor('#'+color))
        c.rect(x*mm,(297-y-h)*mm,w*mm,h*mm,stroke=0,fill=1)
    def txt(x,y,v,sz=3.4,col=INK,bold=False,w=184,right=False):
        v=_text(v)
        font='H' if bold else 'Z'
        sz=min(sz,w/max(.01,pm.stringWidth(v,font,1)))
        c.setFillColor(HexColor('#'+col))
        c.setFont(font,sz*mm)
        if right:c.drawRightString(x*mm,(297-y)*mm,v)
        else:c.drawString(x*mm,(297-y)*mm,v)
    total=len(rows)
    pages=(total+5)//6
    for p in range(pages):
        offset=p*6
        subset=rows[offset:offset+6]
        bar(13,12,4.4,4.4,IRIS)
        txt(20,16,'PrintFlow    /    印前助手',3.67,INK,True)
        txt(197,16,project,3.65,TEAL,True,118,True)
        bar(13,21,184,.24,LINE)
        txt(13,33.5,'成品缩略图总览',7.2,INK,True)
        txt(197,33,f'{offset+1:02d} – {offset+len(subset):02d}    /    共 {total} 件',3.7,MUTED,True,75,True)
        bar(13,280,184,.24,LINE)
        txt(13,287,'缩略图按页面比例展示。成品尺寸不含出血，印刷请使用「01_印刷成品」内的 PDF。',2.97,MUTED)
        txt(197,287,f'{p+1:02d}    /    {pages:02d}',3.2,INK,True,32,True)
        cols=1 if len(subset)==1 else 2
        bands=ceil(len(subset)/cols)
        h=(237-5*(bands-1))/bands
        w=184 if cols==1 else 89.5
        for k,j in enumerate(subset):
            x=13+(k%cols)*(w+5)
            y=40+(k//cols)*(h+5)
            title,ts=_lines(j['id']+'    '+j['name'],w-.8,3.76,True,4)
            spec=(f'{j["w"]:g} × {j["h"]:g} mm    /    出血 {j["bleed"]:g} mm    /    '+j['material'])
            details,ds=_lines(spec,w-.8,3.07,False,3)
            filenames,fs=_lines(j['output'],w-.8,3.03,False,4)
            title_lh=ts+1.07; detail_lh=ds+1.09; file_lh=fs+.96
            block=(len(title)*title_lh+len(details)*detail_lh+len(filenames)*file_lh+4.6)
            image_h=h-block
            bar(x,y,w,image_h,WASH)
            _proof(c,j['proof'],x+2,y+1.75,w-4,image_h-3.5,900 if bands==1 else 632)
            pos=y+image_h+1.3
            for s in title:
                pos+=title_lh
                txt(x,pos,s,ts,INK,True,w)
            for s in details:
                pos+=detail_lh
                txt(x,pos,s,ds,MUTED,False,w)
            pos+=.45
            for s in filenames:
                pos+=file_lh
                txt(x,pos,s,fs,IRIS,False,w)
        c.showPage()
    c.save()
