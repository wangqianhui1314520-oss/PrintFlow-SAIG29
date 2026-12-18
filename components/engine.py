"""PrintFlow · local imposition of one PDF page or bitmap. All geometry in points."""
from __future__ import annotations

import io
import math
import os
from pathlib import Path
from threading import RLock

from PIL import Image, ImageOps
from pypdf import PageObject, PdfReader, PdfWriter
from pypdf.generic import DecodedStreamObject, NameObject, RectangleObject
from reportlab.lib.units import mm
from reportlab.lib.utils import ImageReader
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen.canvas import Canvas

_FONT = "PFLabel"
_LOCK = RLock()  # ReportLab keeps its dynamic font registry process-wide.
_OUTER = 10 * mm
_MODES = ("auto", "cover", "mirror", "preserve")


def _register():
    if _FONT in pdfmetrics.getRegisteredFontNames():
        return
    fonts = Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts"
    for font in ("msyh.ttc", "Deng.ttf", "simhei.ttf", "simsun.ttc"):
        try:
            pdfmetrics.registerFont(TTFont(_FONT, str(fonts / font), subfontIndex=0))
            return
        except Exception:
            continue
    raise ValueError("未找到可嵌入的中文字体，请安装微软雅黑或等线。")


def _mirror_bitmap(image, w, h, b):
    """Join edge reflections once at native resolution, avoiding viewer tile seams."""
    if image.mode not in ("RGB","RGBA","L","LA","CMYK"):
        image = image.convert("RGBA" if "transparency" in image.info else "RGB")
    f = max(w/image.width, h/image.height)
    cw = min(image.width, math.ceil(w/f))
    ch = min(image.height, math.ceil(h/f))
    x, y = (image.width-cw)//2, (image.height-ch)//2
    pad = min(cw, ch, math.ceil(b/f) + 1)
    if (cw+pad*2)*(ch+pad*2)>120_000_000:
        raise ValueError("镜像后画幅过大，请减少出血或改用等比铺满。")
    canvas = Image.new(image.mode, (cw+2*pad,ch+2*pad))
    canvas.paste(image.crop((x,y,x+cw,y+ch)), (pad,pad))
    for left, dest in ((pad,0),(cw,cw+pad)):
        strip = canvas.crop((left,pad,left+pad,pad+ch))
        canvas.paste(ImageOps.mirror(strip), (dest,pad))
    for top, dest in ((pad,0),(ch,ch+pad)):
        strip = canvas.crop((0,top,canvas.width,top+pad))
        canvas.paste(ImageOps.flip(strip), (0,dest))
    return canvas


def _read_art(src, alerts, mode, width, height, bleed):
    kind = src.suffix.lower()
    if kind == ".pdf":
        reader = PdfReader(src, strict=False)
        if reader.is_encrypted:
            raise ValueError("请先在本机另存为无密码 PDF。")
        if len(reader.pages) != 1:
            raise ValueError("只接受单页 PDF，请先将每页分别导出。")
        pg = reader.pages[0]
        if pg.rotation % 90:
            raise ValueError("原稿页面旋转角度异常，请旋正后另存。")
        if pg.rotation:
            pg.transfer_rotation_to_content()
        if pg.get("/Annots"):
            alerts.append("原稿含批注或表单，仅输出页面图文；请确认需要的内容已扁平化。")
        return pg, None
    if kind not in (".png", ".jpg", ".jpeg"):
        raise ValueError("请选择单页 PDF、PNG 或 JPG。")
    data = io.BytesIO(src.read_bytes())
    with Image.open(data) as im:
        if im.format not in ("JPEG", "PNG") or getattr(im, "n_frames", 1) > 1:
            raise ValueError("请使用静态 JPG 或 PNG。")
        if im.width * im.height > 120_000_000:
            raise ValueError("单图超过 1.2 亿像素，请换用矢量 PDF。")
        if "A" in im.getbands() or "transparency" in im.info:
            alerts.append("原图含透明通道，请确认出血边缘和底色。")
        orig = im.size
        if (mode=="mirror" and bleed) or im.getexif().get(274, 1) != 1:
            oriented = ImageOps.exif_transpose(im)
            orig = oriented.size
            if mode=="mirror" and bleed:
                oriented = _mirror_bitmap(oriented, width, height, bleed)
            art = ImageReader(oriented)
        else:
            data.seek(0)
            art = ImageReader(data)  # use original JPEG stream, without JPEG re-encoding
        w, h = art.getSize()
        buf = io.BytesIO()
        c = Canvas(buf, pagesize=(w, h), pageCompression=1, invariant=True,
                   initialFontName=_FONT)
        c.drawImage(art, 0, 0, w, h, mask="auto")
        c.showPage()
        c.save()
    buf.seek(0)
    return PdfReader(buf).pages[0], orig


def _rectangle(rect, media):
    x0, y0, x1, y1 = map(float, rect)
    x0, y0 = max(x0, float(media.left)), max(y0, float(media.bottom))
    x1, y1 = min(x1, float(media.right)), min(y1, float(media.top))
    if not all(map(math.isfinite, (x0,y0,x1,y1))) or x1 <= x0 or y1 <= y0:
        raise ValueError("原稿页面框无效，请重新导出。")
    return x0, y0, x1, y1


def _marks(code, title, mat, w, h, b, W, H):
    """Keep both tick marks and typesetting strictly outside the BleedBox."""
    first = f"{code}  /  {title}"
    dims = f"成品 {w:g} × {h:g} mm"
    bleed = f"四边出血 {b:g} mm"
    stock = f"材质 {mat}"
    caption = "    |    ".join((first, dims, bleed, stock))
    if any(ord(t) not in pdfmetrics.getFont(_FONT).face.charToGlyph for t in caption):
        raise ValueError("物料信息包含字体缺失的字符，请将特殊字符换为常用文字。")
    options = [(caption,), (first+"   |   "+dims, bleed+"   |   "+stock),
               (first+"   |   "+stock, dims+"   |   "+bleed)]
    def fit(lines, width):
        return min(9., (width - 3*mm) / max(pdfmetrics.stringWidth(t,_FONT,1)
                                               for t in lines))
    horizontal = True
    size = fit(options[0], w*mm)
    lines = options[0]
    if size < 7.5:
        size, lines = max((fit(lines,w*mm), lines) for lines in options)
    if size < 5.5:
        size, lines = max((fit(lines,h*mm), lines) for lines in options)
        horizontal = False
    if size < 5.5:
        raise ValueError("物料信息过长，标注区放不下，请缩短物料名称或材质。")
    buf = io.BytesIO()
    c = Canvas(buf, pagesize=(W, H), pageCompression=1, invariant=True,
               initialFontName=_FONT)
    c.setLineWidth(.25)
    c.setLineCap(0)
    c.setStrokeColorCMYK(0,0,0,1)
    d = (10+b)*mm
    for x, dx in ((d, -1), (W-d, 1)):
        for y, dy in ((d, -1), (H-d, 1)):
            c.line(x+dx*(b+1.5)*mm, y, x+dx*(b+6.5)*mm, y)
            c.line(x, y+dy*(b+1.5)*mm, x, y+dy*(b+6.5)*mm)
    c.setFillColorCMYK(0,0,0,1)
    c.setFont(_FONT, size)
    if not horizontal:
        c.translate(0,H)
        c.rotate(-90)
    for line, y in zip(lines, (4.15,) if len(lines)==1 else (6.18,2.32)):
        c.drawCentredString((W if horizontal else H)/2, y*mm, line)
    c.showPage()
    c.save()
    buf.seek(0)
    return PdfReader(buf).pages[0], caption


def _artwork(pg, bitmap, mode, tw, th, b, alerts):
    """Plan in target coordinates, not in source pixels. Never stretch either axis."""
    has_trim = "/TrimBox" in pg
    has_bleed = "/BleedBox" in pg
    trim = pg.trimbox if has_trim else pg.cropbox
    x0,y0,x1,y1 = _rectangle(trim, pg.mediabox)
    sw,sh = bitmap if bitmap else (x1-x0,y1-y0)
    cx,cy = (x0+x1)/2, (y0+y1)/2
    bw,bh = tw+2*b,th+2*b
    ox,oy = _OUTER+bw/2, _OUTER+bh/2
    basis = max(tw/sw, th/sh)
    equal_aspect = abs(tw*sh/(th*sw)-1) <= .0025
    retained = False
    if has_trim and has_bleed and equal_aspect:
        a,d,e,f = _rectangle(pg.bleedbox, pg.mediabox)
        # Some design tools round page coordinates to hundredths of a point.
        retained = min((cx-a)*basis-bw/2,(e-cx)*basis-bw/2,
                       (cy-d)*basis-bh/2,(f-cy)*basis-bh/2) >= -.01*mm
    if mode == "auto":
        if retained and b:
            mode = "preserve"
        else:
            mode = "cover"
            if b and has_trim and has_bleed:
                alerts.append("原稿出血不足或成品比例变动，已从原成品框重新铺满。")
    if mode == "preserve":
        if retained:
            # Include any sub-0.01 mm rounding shortfall in the scaling.
            factor = max(basis, bw/2/min(cx-a,e-cx), bh/2/min(cy-d,f-cy))
        elif not has_trim and abs(bw*sh/(bh*sw)-1) <= .0025:
            factor = max(bw/sw,bh/sh)
            alerts.append("原稿没有明确成品框，按已含出血的整幅画面放置，请核对。")
        else:
            raise ValueError("原稿缺少足量原生出血或比例不符，请改选自动或镜像。")
        strategy = "保留原有出血"
    elif mode == "mirror":
        factor = basis
        strategy = "镜像延伸"
        if b:
            alerts.append("请检查紧贴边缘的文字、线条是否被镜像重复。")
    else:
        factor = max(bw/sw,bh/sh)
        strategy = "等比铺满"
    if not b:
        strategy = "等比适配"
    crop = 100*max(0,1-tw/(factor*sw),1-th/(factor*sh))
    if mode == "preserve" and not has_trim:
        crop = 100*max(0,1-bw/(factor*sw),1-bh/(factor*sh))
    if crop > 8:
        alerts.append(f"成品框最多裁去一轴 {crop:.1f}% 的画面，请检查主体和文字。")
    # Unit of a bitmap page is one pixel. Report its magnification relative to
    # the same bitmap fitted to the finished (unbled) page, not a fake 72 DPI.
    scale = 100*factor/(basis if bitmap else float(pg.user_unit))
    contents = pg.get_contents()
    if contents is None or not (art := contents.get_data()).strip():
        raise ValueError("PDF 无页面图文。")
    # Intersect each reflected tile with its output region. Retain the original
    # content stream and resources, including vectors, fonts and plate colours.
    chunks = []
    def axis(C, T):
        lo, hi = C-T/2, C+T/2
        if bitmap or mode != "mirror" or b == 0:
            return [(lo-b,hi+b,C,1)]
        return [(lo-b,lo,C-T,-1),(hi,hi+b,C+T,-1),(lo,hi,C,1)]
    for l,r,X,sx in axis(ox,tw):
        for bottom,top,Y,sy in axis(oy,th):
            ax,ay = sx*factor,sy*factor
            tx,ty = X-ax*cx,Y-ay*cy
            chunks.append((f"q {l:.8f} {bottom:.8f} {r-l:.8f} {top-bottom:.8f} re W n "
                           f"{ax:.12f} 0 0 {ay:.12f} {tx:.9f} {ty:.9f} cm\n").encode("ascii"))
            chunks.extend((art,b"\nQ\n"))
    return b"".join(chunks), strategy, scale, crop


def _build(src, job):
    _register()
    w,h,b = (float(job[k]) for k in ("w","h","bleed"))
    if not all(map(math.isfinite,(w,h,b))) or min(w,h)<=0 or b<0 or b>min(w,h):
        raise ValueError("宽高须大于零，单边出血须在 0 至短边尺寸之间。")
    code,title,mat = (" ".join(str(job[k] or "").split()) for k in ("id","name","material"))
    if not code or not title or not mat:
        raise ValueError("缺少物料编号、名称或材质。")
    mode = job.get("mode", "auto")
    if mode not in _MODES:
        raise ValueError("出血模式无效。")
    W,H = (w+2*b+20)*mm, (h+2*b+20)*mm
    if max(W,H)>14400.01:
        raise ValueError("含标记的页面长边超出 5080 mm，请联系印厂确认缩放比例。")
    alerts = []
    marks,caption = _marks(code,title,mat,w,h,b,W,H)
    pg,bitmap = _read_art(src,alerts,mode,w,h,b)
    stream,strategy,scale,crop = _artwork(pg,bitmap,mode,w*mm,h*mm,b*mm,alerts)
    dest = PageObject.create_blank_page(width=W,height=H)
    for key in ("/Resources","/Group"):
        if key in pg:
            dest[NameObject(key)] = pg[key]
    cs = DecodedStreamObject()
    cs.set_data(stream)
    dest[NameObject("/Contents")] = cs
    dest.merge_page(marks)
    dest.bleedbox = RectangleObject((_OUTER,_OUTER,W-_OUTER,H-_OUTER))
    d = _OUTER+b*mm
    dest.trimbox = RectangleObject((d,d,W-d,H-d))
    dest.cropbox = RectangleObject((0,0,W,H))
    writer = PdfWriter()
    writer.pdf_header = max("%PDF-1.7",pg.pdf.pdf_header)
    result = writer.add_page(dest,excluded_keys=("/Annots",))
    result.compress_content_streams()
    writer.add_metadata({"/Title":code+" / "+title,"/Subject":caption,"/Creator":"PrintFlow"})
    buf = io.BytesIO()
    writer.write(buf)
    return buf.getvalue(), {"strategy":strategy,"scale":round(scale,4),
                            "warnings":alerts,"crop":round(crop,4)}


def compose(src: Path, out: Path, job: dict) -> dict:
    """Compose one physical page. Never overwrite source or use network I/O."""
    src,out = Path(src), Path(out)
    if not src.is_file():
        raise ValueError("原稿不存在，请核对设计稿文件夹和文件名。")
    if src.resolve()==out.resolve() or (out.exists() and src.samefile(out)):
        raise ValueError("输出文件与原稿同名同路径，请换一个目录。")
    try:
        with _LOCK:
            data, meta = _build(src,job)
        out.parent.mkdir(parents=True, exist_ok=True)
        out.write_bytes(data)
        return meta
    except ValueError:
        raise
    except PermissionError as exc:
        raise ValueError("文件正在使用或没有访问权限，请关闭后重试。") from exc
    except Exception as exc:
        raise ValueError("文件解析或排版失败，请确认原稿完整并另存为单页 PDF、PNG 或 JPG。") from exc
