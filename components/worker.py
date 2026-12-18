"""PrintFlow • isolated local batch processor. Emits one UTF-8 JSON result per event."""
import csv, datetime, hashlib, json, logging, math, os, re, shutil, sys, traceback, zipfile
from pathlib import Path
import pypdfium2 as pdfium
from PIL import Image, ImageOps
from openpyxl import load_workbook
from engine import compose
from audit import audit
from report import make_report
from contextlib import redirect_stdout
from packing import make_list, make_overview

logging.disable(logging.CRITICAL)
pipe=sys.stdout
def emit(event,**values):
    print(json.dumps(dict(event=event,**values),ensure_ascii=True,allow_nan=False),file=pipe,flush=True)
def digest(p):
    with p.open('rb') as f:return hashlib.file_digest(f,'sha256').hexdigest()
def readable(p):
    if str(p).startswith(('\\\\','//')):raise ValueError('请先将文件放到本机文件夹，不支持共享地址')
    return Path(p)
def excel(book):
    if book.suffix.lower()=='.csv':
        try: text=book.read_text(encoding='utf-8-sig')
        except UnicodeError:text=book.read_text(encoding='gb18030')
        yield from csv.reader(text.splitlines())
        return
    with zipfile.ZipFile(book) as z:
        if sum(q.file_size for q in z.infolist())>96<<20:raise ValueError('尺寸表过大，请仅保留物料数据')
    wb=load_workbook(book,data_only=True,read_only=True,keep_links=False)
    try:
        sheet=wb['物料尺寸'] if '物料尺寸' in wb.sheetnames else wb.active
        yield from sheet.iter_rows(values_only=False,max_col=48,max_row=5001)
    finally:wb.close()
def formatted_id(cell):
    # Excel may store numeric 1 with a custom format of 000, rendering as 001.
    # Only the ID column receives mask formatting; physical dimensions remain numeric.
    value=getattr(cell,'value',cell)
    if type(value) in (int,float) and value>=0 and value==int(value):
        mask=getattr(cell,'number_format','') or ''
        if re.fullmatch('0+',mask):
            return str(int(value)).zfill(min(len(mask),57))  # >56: reject using existing ID validation.
    return string(value)

def string(value):
    value=getattr(value,'value',value)
    return '' if value is None else str(value).strip()
def norm(x):
    return re.sub(r'[\s（）()_\-/]|mm|毫米|cm|厘米','',string(x).lower())
aliases={'id':['物料编号','编号','物料编码','物料号','id','sku','code'],'name':['物料名称','名称','品名','name'],'file':['源文件','源文件名','设计稿','设计稿文件名','设计稿文件','文件名','文件','file','filename','source'],
'w':['成品宽','成品宽度','宽','宽度','w','width'],'h':['成品高','成品高度','高','高度','h','height'],'bleed':['单边出血','四边出血','出血','出血量','bleed'],
'size':['尺寸','规格','成品尺寸','成品规格','宽×高','尺寸宽×高','size','wxh'],
'material':['材质','材料','印刷材质','材质标注','material'],'minppi':['最低ppi','分辨率','ppi','dpi','最低dpi','minppi'],
'given':['输出文件名','导出文件名','成品文件名','指定文件名','输出文件名称','输出名','pdf文件名','输出pdf文件名','导出名','output','outputname','outputfile','outputfilename','exportfilename','pdfname','pdffilename','given'],
'qty':['印刷数量','制作数量','印数','份数','数量','印量','印刷份数','数量份','数量张','数量件','qty','quantity','printquantity','printqty','copies'],
'version':['版本号','版本','稿件版本','设计版本','文件版本','ver','version','versionno','versionnumber','revision'],
'project':['项目名','项目名称','项目','工程名称','活动名称','project','projectname','jobname']}
def millimetres(s,head):
    if not s:return ''
    hit=re.fullmatch(r'\s*(\d+(?:\.\d+)?)\s*(mm|毫米|cm|厘米)?\s*',s,re.I)
    if not hit: return s
    return round(float(hit[1])* (10 if re.search('cm|厘米',hit[2] or str(head),re.I) else 1),5)
def jobs(book):
    keys=None
    try:
        for n,row in enumerate(excel(book),1):
            if not keys:
                if n>40:break
                found={k:i for i,t in enumerate(row) for k,a in aliases.items() if norm(t) in a}
                if {'id','file','bleed','material'}<=set(found) and ('size' in found or {'w','h'}<=set(found)):
                    keys=found
                    headings={k:string(row[i]) for k,i in keys.items()}
                continue
            raw={k:string(row[i]) if len(row)>i else '' for k,i in keys.items()}
            if not any(raw.get(k) for k in ('id','name','file','w','h','material')):continue
            if len(row)>keys['id']:raw['id']=formatted_id(row[keys['id']])
            for optional in ('given','qty','version','project'):raw.setdefault(optional,'')
            if 'size' in keys and not {'w','h'}<=set(keys):
                pair=re.split('[×xX*＊✕]',raw['size'])
                unit=re.search(r'(cm|厘米|mm|毫米)\s*$',raw['size'],re.I)
                for k,v in zip(['w','h'],pair if len(pair)==2 else ['','']):
                    raw[k]=millimetres(v,unit[1] if unit else headings['size'])
            else:
                for k in ('w','h'):raw[k]=millimetres(raw[k],headings[k])
            raw['bleed']=millimetres(raw['bleed'],headings['bleed'])
            if not raw.get('name'):raw['name']=Path(raw['file']).stem
            raw.update(row=n,mode='auto')
            yield raw
    except (PermissionError,FileNotFoundError):raise ValueError('尺寸表被占用或已移走，请保存并关闭表格后重试')
    except ValueError:raise
    except Exception:raise ValueError('尺寸表读取失败，请另存为 .xlsx 或 UTF-8 CSV')
    if keys is None:raise ValueError('没找到表头。请使用模板中的物料编号、源文件、成品宽、成品高、单边出血、材质等字段。')
def reserved(component):
    # Windows device names are reserved even when followed by an extension.
    head=component.partition('.')[0].rstrip(' ')
    return bool(re.fullmatch(r'(?:CON|PRN|AUX|NUL|CONIN\$|CONOUT\$|CLOCK\$|(?:COM|LPT)[0-9¹²³])',head,re.I))

def validate(j):
    err=[]
    for k,title,lo,hi in [('w','宽度',15,5000),('h','高度',15,5000),('bleed','单边出血',0,50),('minppi','最低 PPI',30,2400)]:
        try:
            v=float(string(j.get(k)) or ('300' if k=='minppi' else ''))
            if not lo<=v<=hi:raise ValueError()
            j[k]=v
        except (TypeError,ValueError):
            err.append(f'{title}请填 {lo}–{hi} 的数字');j[k]=0.0
    ident=j['id']
    if not re.fullmatch(r'[\w\-][\w.\- ]{0,55}',ident) or ident.endswith('.') or reserved(ident):
        err.append('请使用有效的唯一物料编号（中文、数字、字母或短横线）')
    if not j['material'] or not j['name']:err.append('请补齐物料名称与材质')
    if max(len(j['name']),len(j['material']))>60:err.append('名称或材质过长，请缩短至 60 字以内')
    if Path(j['file']).name!=j['file'] or any(c in j['file'] for c in '\\/:*?"<>|') or Path(j['file']).suffix.lower() not in ('.pdf','.png','.jpg','.jpeg'):
        err.append('请在源文件列填写单个文件名（PDF/PNG/JPG）')
    return err

def render(path,dest,maximum):
    if path.suffix.lower()=='.pdf':
        with pdfium.PdfDocument(path) as doc:
            page=doc[0]
            scale=maximum/max(page.get_size())
            bmp=page.render(scale=min(18,scale))
            image=bmp.to_pil().convert('RGB')
            bmp.close();page.close()
    else:
        with Image.open(path) as im:
            im.draft('RGB',(maximum,maximum))
            im=ImageOps.exif_transpose(im)
            im.thumbnail((maximum,maximum))
            if 'A' in im.getbands():
                image=Image.new('RGB',im.size,'white');image.paste(im,mask=im.getchannel('A'))
            else:image=im.convert('RGB')
    image.save(dest,'PNG',compress_level=1)
    return image

def prepare(j,folder,tmp,index):
    info=dict(strategy='',scale=0,crop=0,ppi=None,images=0,fonts=0,embedded=0,color='—',marks=0,label=False,
              trim=[0,0],bleedbox=[0,0],media=[0,0],bleeds=[0]*4)
    warnings=[];err=j.pop('errors',[])
    try:
        if not err:
            src=folder/j['file']
            if not src.is_file():raise ValueError('未找到 '+j['file']+'，请核对文件名或设计稿目录')
            if src.is_symlink() or src.stat().st_size>450*1024*1024:raise ValueError('请使用 450 MB 以内的本地原文件')
            datahash=digest(src)
            itemdir=tmp/str(index); itemdir.mkdir(exist_ok=True)
            out=itemdir/(j['id']+'.pdf')
            orig=itemdir/'original.png'
            proof=itemdir/'print.png'
            thumb=itemdir/'thumb.png'
            extra=compose(src,out,j)
            warnings+=extra.pop('warnings',[])
            info.update(extra)
            results=audit(out,j)
            err+=results.pop('errors',[])
            warnings+=results.pop('warnings',[])
            info.update(results)
            if info['crop']>10 and not warnings:warnings.append('画面裁去较多，请核对贴边内容或改用镜像出血')
            if info['ppi'] is not None and info['ppi']+0.01<j['minppi'] and not any(('ppi' in s.lower() or '分辨率' in s) for s in err):
                err.append('分辨率不足，请换清晰原稿或缩小印刷尺寸')
            if digest(src)!=datahash:raise ValueError('处理时原稿有改动，请刷新')
            img=render(out,proof,1750)
            img=render(src,orig,1280);img.thumbnail((120,120));img.save(thumb)
            info.update(orig=str(orig),proof=str(proof),thumb=str(thumb),pdf=str(out),
                        src=str(src),hash=datahash,ohash=digest(out))
    except (FileNotFoundError,PermissionError):err.append('请检查文件是否存在、可读，且电脑安装了微软雅黑')
    except ValueError as e:err.append(str(e)[:200])
    except Exception as e:
        traceback.print_exc()
        err.append('文件处理失败，请另存为未加密的单页 PDF 或清晰图片（'+type(e).__name__+'）')
    j.update(info,errors=list(dict.fromkeys(err)),warnings=list(dict.fromkeys(warnings)))
    return j
def scan(req,temp):
    book=readable(req['book']);folder=readable(req['folder'])
    if not folder.is_dir():raise ValueError('请选择有效的本地设计稿文件夹')
    rows=list(jobs(book))
    if not rows:raise ValueError('尺寸表没有数据，请检查列名和所在工作表')
    if len(rows)>200:raise ValueError('单批支持最多 200 件物料，请拆分尺寸表')
    overrides=req.get('overrides',{})
    for j in rows:
        for k,v in overrides.get(str(j['row']),{}).items():
            if k in ('w','h','minppi','bleed','mode','material'):j[k]=str(v).strip()
    ids={}
    for j in rows:
        ids.setdefault(j['id'].casefold(),[]).append(str(j['row']))
    stamp=digest(book)
    emit('count',total=len(rows))
    results=[]
    for i,j in enumerate(rows):
        j['errors']=validate(j)
        same=ids[j['id'].casefold()]
        if j['id'] and len(same)>1:
            j['errors'].append('编号重复：'+j['id']+'（尺寸表第 '+'、'.join(same)+' 行），请为每件物料设置唯一编号')
        result=prepare(j,folder,temp,i)
        results.append(result);emit('item',item=result)
    (temp/'batch.json').write_text(json.dumps(dict(items=results,book=str(book),bookhash=stamp),ensure_ascii=False),encoding='utf8')
    emit('done',total=len(results))
def units(text):
    return len(str(text).encode('utf-16-le'))//2

def check_name(name,title,limit,pdf=False):
    # Treat request data as untrusted even when the UI already previewed it.
    if not isinstance(name,str) or not name.strip():
        raise ValueError(title+'不能为空，请检查命名规则')
    if re.search(r'[\x00-\x1f\x7f-\x9f<>:"/\\|?*\u202a-\u202e\u2066-\u2069\ud800-\udfff]',name):
        raise ValueError(title+'含非法字符或路径分隔符，请使用纯名称')
    if units(name)>limit:
        raise ValueError(f'{title}超过 {limit} 个字符，请缩短命名或精简字段')
    if pdf and not name.lower().endswith('.pdf'):
        raise ValueError(title+'须以 .pdf 结尾')
    stem=name[:-4] if pdf else name
    if not stem or stem!=stem.strip() or stem.startswith('.') or stem.endswith('.') or reserved(stem):
        raise ValueError(title+'为空、使用系统保留名或含首尾空格或句点，请修改')

def bind_names(req,results):
    names=req.get('outputs')
    if not isinstance(names,list) or len(names)!=len(results):
        raise ValueError('输出文件名数量与预检清单不一致，请重新预检')
    project=req.get('project')
    check_name(project,'项目名',40)
    seen={}
    for item,name in zip(results,names):
        row=item['row']
        check_name(name,f'尺寸表第 {row} 行文件名',120,True)
        folded=name.casefold()
        if folded in seen:
            raise ValueError(f'输出文件名重复：尺寸表第 {seen[folded]}、{row} 行。请调整命名规则或指定名称')
        seen[folded]=row
        item['output']=name
    return project

FOLDER='01_印刷成品'
LIST='02_印刷物料清单.xlsx'
REPORT='03_印前质检报告.pdf'
OVERVIEW='04_成品缩略图总览.pdf'

def destination(base,tag,results):
    for n in range(1,10001):
        dest=base/(tag if n==1 else tag+'_'+str(n))
        # Use Win32-compatible path lengths so the exported files open in Explorer.
        if max(units(dest/title) for title in (LIST,REPORT,OVERVIEW))>259 or units(dest/FOLDER)>247:
            raise ValueError('导出路径过长，请缩短项目名或选择更靠近盘符的本地目录')
        for j in results:
            if units(dest/FOLDER/j['output'])>259:
                raise ValueError(f"尺寸表第 {j['row']} 行的导出路径过长，请缩短文件名或改选较短的导出目录")
        if not os.path.lexists(dest):return dest
    raise ValueError('同名批次过多，请更换导出目录或稍后再试')

def export(req,tmp):
    data=json.loads((tmp/'batch.json').read_text(encoding='utf8'))
    results=data['items']
    if any(r['errors'] for r in results) or not results:raise ValueError('请修正全部异常后再出片')
    if digest(Path(data['book']))!=data['bookhash']:raise ValueError('尺寸表已变化，请重新预检')
    project=bind_names(req,results)
    base=readable(req['dest'])
    if not base.is_absolute():raise ValueError('请选择完整的本机导出目录')
    base=readable(base.resolve())
    tag=project+'_印刷交付_'+datetime.datetime.now().strftime('%Y%m%d_%H%M%S')
    dest=destination(base,tag,results)
    for j in results:
        src=Path(j['src'])
        if not src.is_file() or digest(src)!=j['hash']:raise ValueError(j['id']+' 原稿已变化，请重新预检')
        if digest(Path(j['pdf']))!=j['ohash']:raise ValueError('预览文件已变化，请重新预检')
    base.mkdir(parents=True,exist_ok=True)
    staging=base/('.生成中_'+os.urandom(6).hex());staging.mkdir()
    try:
        files=staging/FOLDER;files.mkdir()
        for i,j in enumerate(results):
            out=files/j['output']
            try:
                with Path(j['pdf']).open('rb') as source,out.open('xb') as sink:
                    shutil.copyfileobj(source,sink,1<<20)
            except FileExistsError:
                raise ValueError(f"尺寸表第 {j['row']} 行的输出文件名重复，请修改")
            if digest(out)!=j['ohash']:raise ValueError('文件校验异常，输出已中止')
            emit('progress',index=i+1,total=len(results))
        make_list(staging/LIST,results,project)
        make_report(staging/REPORT,results)
        make_overview(staging/OVERVIEW,results,project)
        # Publishing the completed directory is atomic on Windows. If another
        # instance committed this second's name first, allocate a fresh suffix.
        for attempt in range(100):
            if os.path.lexists(dest):dest=destination(base,tag,results)
            try:
                staging.rename(dest)
                break
            except FileExistsError:
                dest=destination(base,tag,results)
        else:
            raise ValueError('有其他任务正在交付同名批次，请稍后重试')
    except Exception:
        if staging.parent==base and staging.name.startswith('.生成中_'):shutil.rmtree(staging,ignore_errors=True)
        raise
    emit('exported',path=str(dest))
if __name__=='__main__':
    with redirect_stdout(sys.stderr):
        try:
            req=json.loads(Path(sys.argv[1]).read_text(encoding='utf-8-sig'))
            tmp=Path(req['tmp'])
            if req['action']=='scan':scan(req,tmp)
            elif req['action']=='export':export(req,tmp)
            else:raise ValueError('未知任务，请重新预检')
        except Exception as e:
            traceback.print_exc()
            if getattr(e,'winerror',None)==206:
                emit('error',message='导出路径过长，请缩短文件名或选择较短的本地目录')
            else:
                emit('error',message='请检查目录读写权限，并将文件放到本机可写位置' if isinstance(e,OSError) else str(e)[:280])
            sys.exit(1)
