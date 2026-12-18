"""Read-only measurements for the Spectrum demonstration."""
import hashlib, math, re, sys, zipfile
from xml.etree import ElementTree as ET
from pathlib import Path
import pymupdf as fitz

TOL=.05
def require(test,message):
    if not test:
        raise ValueError(message)


def sha(path):
    with Path(path).open("rb") as stream:
        return hashlib.file_digest(stream,"sha256").hexdigest()


def near(actual,expected):
    return len(actual)==len(expected) and all(abs(x-y)<TOL for x,y in zip(actual,expected))


def reread(path,j):
    code=j["id"]
    w,h,b=(j[k] for k in ("w","h","bleed"))
    mm=25.4/72
    require(sha(path)==j["ohash"],code+" 导出后哈希异常")
    with fitz.open(path) as doc:
        require(len(doc)==1 and not doc.needs_pass,code+" 不是可读单页 PDF")
        p=doc[0]
        t,a,m=p.trimbox,p.bleedbox,p.mediabox
        require(not p.rotation and all(doc.xref_get_key(p.xref,k)[0]=="array" for k in ("MediaBox","BleedBox","TrimBox")),code+" 缺少独立页面框或有旋转")
        for label,rect,expected in [("trim",t,[w,h]),("bleedbox",a,[w+2*b,h+2*b]),
                                     ("media",m,[w+2*b+20,h+2*b+20])]:
            measured=[rect.width*mm,rect.height*mm]
            require(near(measured,expected) and near(measured,j[label]),code+" 页面尺寸异常 "+label)
        edges=[(t.x0-a.x0)*mm,(t.y0-a.y0)*mm,(a.x1-t.x1)*mm,(a.y1-t.y1)*mm]
        require(near(edges,[b]*4) and near(edges,j["bleeds"]),code+" 四边出血异常")
        label="".join("".join(r[4] for r in p.get_text("blocks") if r[6]==0 and
                              r[1]>=a.y1 and m.contains(fitz.Rect(r[:4]))).split())
        for expected in (code,j["name"],"材质"+j["material"],f"成品{w:g}×{h:g}mm",f"四边出血{b:g}mm"):
            require("".join(expected.split()) in label,code+" 缺标注 "+expected+"；实测："+label)
        fonts=set(f[0] for f in p.get_fonts(full=True))
        require(fonts and all(doc.extract_font(x)[3] for x in fonts),code+" 字体未全部嵌入")
        targets=[]
        for x,sx in [(t.x0*mm,-1),(t.x1*mm,1)]:
            for y,sy in [(t.y0*mm,-1),(t.y1*mm,1)]:
                targets += [(x+sx*(b+1.5),y,x+sx*(b+6.5),y),(x,y+sy*(b+1.5),x,y+sy*(b+6.5))]
        for d in p.get_drawings():
            if d["type"]!="s" or abs(d["width"]-.25)>.01:
                continue
            for item in d["items"]:
                if item[0]!="l": continue
                v=[coord*mm for point in item[1:3] for coord in point]
                for target in targets:
                    if near(v,target) or near(v[2:]+v[:2],target):
                        targets.remove(target)
                        break
        require(not targets,code+" 裁切线位置或条数不符")
        ppis=[]
        for im in p.get_image_info():
            ax,ay,bx,by,_,_=im["transform"]
            ppis.append(min(im["width"]*72/math.hypot(ax,ay),im["height"]*72/math.hypot(bx,by)))
        require(len(ppis)==j["images"],code+" 位图计数不一致")
        if not ppis:
            require(j["ppi"] is None,code+" 纯矢量 PPI 记录异常")
        if ppis:
            require(min(ppis)+.01>=j["minppi"] and abs(min(ppis)-j["ppi"])<.1,code+" 实测 PPI 异常")
        require(j["embedded"]==j["fonts"]==len(fonts),code+" 字体计数不一致")
        return len(fonts)




def compact(v):
    return ''.join(v.split())


def inputs(art):
    books=list(art.glob('*.xlsx'))
    require(len(books)==1,'需且仅需一份 Excel 尺寸表')
    book=books[0]
    prefix='SP'
    require(book.name=='光谱设计节_尺寸表.xlsx','请指定光谱设计节生成的案例文件夹')
    with zipfile.ZipFile(book) as archive:
        strings=[]
        if 'xl/sharedStrings.xml' in archive.namelist():
            for si in ET.fromstring(archive.read('xl/sharedStrings.xml')):
                strings.append(''.join(t.text or '' for t in si.iterfind('.//{*}t')))
        table=ET.fromstring(archive.read('xl/worksheets/sheet1.xml'))
        refs={}
        for row in table.iterfind('.//{*}row'):
            cols={}
            for cell in row.iterfind('{*}c'):
                col=re.sub(r'\d+','',cell.get('r'))
                val=cell.findtext('{*}v','')
                if cell.get('t')=='s':
                    val=strings[int(val)]
                if cell.get('t')=='inlineStr':
                    val=''.join(t.text or '' for t in cell.iterfind('.//{*}t'))
                cols[col]=val.strip()
            code=cols.get('B','')
            if not re.fullmatch(r'SP-\d{3}',code):
                continue
            require(code not in refs,'编号重复 '+code)
            rec=dict(zip(('id','name','file','w','h','bleed','material','minppi'),(cols[k] for k in 'BCDEFGHI')))
            for key in ('w','h','bleed','minppi'):
                rec[key]=float(rec[key])
            require(rec['file']==Path(rec['file']).name and rec['material'],'源文件或材质异常')
            refs[code]=rec
    require(set(refs)=={f'{prefix}-{i:03}' for i in range(1,11)},'表格编号异常')
    files={record['file'] for record in refs.values()}
    require(len(files)==10 and {x.name for x in art.iterdir()}==files|{book.name},'素材集文件名不全或含多余文件')
    require(all(p.is_file() and not p.is_symlink() for p in art.iterdir()),'素材集须为平铺原件')
    return refs
