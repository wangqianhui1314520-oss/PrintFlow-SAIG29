"""Local-only PDF postflight for PrintFlow. PDFium calls run on one thread."""
from __future__ import annotations

import ctypes as ct
from io import BytesIO
from math import hypot, isfinite
from pathlib import Path
import unicodedata

import pypdfium2 as pdfium
import pypdfium2.raw as raw
from pypdf import PdfReader
from pypdf.generic import ContentStream

PT = 72 / 25.4
EPS = 0.05   # physical tolerance in mm (never rounded before comparing)
COLOR_IDS = {
    raw.FPDF_COLORSPACE_DEVICECMYK: "CMYK",
    raw.FPDF_COLORSPACE_DEVICERGB: "RGB",
    raw.FPDF_COLORSPACE_CALRGB: "RGB",
    raw.FPDF_COLORSPACE_DEVICEGRAY: "灰度",
    raw.FPDF_COLORSPACE_CALGRAY: "灰度",
    raw.FPDF_COLORSPACE_ICCBASED: "ICC",
    raw.FPDF_COLORSPACE_INDEXED: "索引色",
    raw.FPDF_COLORSPACE_LAB: "Lab",
    raw.FPDF_COLORSPACE_DEVICEN: "DeviceN",
    raw.FPDF_COLORSPACE_SEPARATION: "专色",
}
COLOR_NAMES = {
    "/DeviceCMYK": "CMYK", "/DeviceRGB": "RGB", "/DeviceGray": "灰度",
    "/CalRGB": "RGB", "/CalGray": "灰度", "/ICCBased": "ICC",
    "/Lab": "Lab", "/DeviceN": "DeviceN", "/Separation": "专色",
    "/Indexed": "索引色", "/Pattern": "图案",
}


def _vector_colors(reader, page):
    """Read vector color operators from page and invoked Form content."""
    done = set()
    colors = set()
    def walk(stream, resources, depth=0):
        if stream is None or depth >= 40:
            return
        for values, op in stream.operations:
            if op in (b"k", b"K"):
                colors.add("CMYK")
            elif op in (b"rg", b"RG"):
                colors.add("RGB")
            elif op in (b"g", b"G"):
                colors.add("灰度")
            elif op in (b"cs", b"CS") and values:
                name = values[0]
                if name not in COLOR_NAMES and "/ColorSpace" in resources:
                    mapped = resources["/ColorSpace"].get(name)
                    if mapped is not None:
                        mapped = mapped.get_object()
                        name = mapped[0] if isinstance(mapped, list) else mapped
                if str(name) in COLOR_NAMES:
                    colors.add(COLOR_NAMES[str(name)])
            elif op == b"Do" and values and "/XObject" in resources:
                ref = resources["/XObject"].get(values[0])
                if ref is None:
                    continue
                obj = ref.get_object()
                if obj.get("/Subtype") == "/Form" and id(obj) not in done:
                    done.add(id(obj))
                    walk(ContentStream(obj, reader), obj.get("/Resources", resources).get_object(), depth+1)
    walk(page.get_contents(), page["/Resources"])
    return colors


def _normalize(s):
    return "".join(unicodedata.normalize("NFKC", str(s)).split())


def _hidden_by_clip(obj):
    # The source is clipped to the bleed rectangle. PDFium can still return its
    # old text and crop marks outside that clip. Our printer's marks are top-level.
    if obj.level:
        return True
    path = raw.FPDFPageObj_GetClipPath(obj)
    return bool(path and raw.FPDFClipPath_CountPaths(path) > 0)


def _label_in_margin(page, media, box, job):
    """Check the identifying text itself and the bounds of the complete label."""
    textpage = page.get_textpage()
    try:
        x0, y0, x1, y1 = media
        left, bottom, right, top = box
        lines = []
        for obj in page.get_objects(filter=[raw.FPDF_PAGEOBJ_TEXT], max_depth=1, textpage=textpage):
            a,b,c,d = obj.get_bounds()
            if not (a >= x0 and b >= y0 and c <= x1 and d <= y1):
                continue
            if not (c <= left or a >= right or d <= bottom or b >= top):
                continue
            if _hidden_by_clip(obj):
                continue
            # Identical overlapping text may be deduplicated by PDFium.
            value = obj.extract() or textpage.get_text_bounded(a,b,c,d)
            lines.append(_normalize(value))
        key = _normalize(job["id"]) + "/"
        stock = "材质" + _normalize(job["material"])
        return (any(s.startswith(key) for s in lines) and
                any(s.endswith("|"+stock) for s in lines))
    finally:
        textpage.close()


def _mark(obj, matrix, trim, bleed, hits):
    """Match each stroked segment once by side and cut-axis intersection."""
    n = raw.FPDFPath_CountSegments(obj)
    if n < 2 or n > 32 or _hidden_by_clip(obj):
        return
    fill, stroke = ct.c_int(), ct.c_int()
    if not raw.FPDFPath_GetDrawMode(obj, fill, stroke) or not stroke.value:
        return
    rgba = [ct.c_uint() for _ in range(4)]
    if raw.FPDFPageObj_GetStrokeColor(obj, *rgba):
        if rgba[3].value < 100 or min(v.value for v in rgba[:3]) > 238:
            return
    prev = None
    tol = EPS * PT
    for i in range(n):
        seg = raw.FPDFPath_GetPathSegment(obj, i)
        a, b = ct.c_float(), ct.c_float()
        if not seg or not raw.FPDFPathSegment_GetPoint(seg, a, b):
            prev = None
            continue
        x, y = matrix.on_point(a.value, b.value)
        if prev is not None and raw.FPDFPathSegment_GetType(seg) == raw.FPDF_SEGMENT_LINETO:
            x0, y0 = prev
            if abs(x-x0) <= tol and abs(y-y0) >= PT:
                for side in (0, 2):
                    if max(abs(x-trim[side]),abs(x0-trim[side])) <= tol:
                        if max(y,y0) <= bleed[1]+tol:
                            hits.add(("V", side, 1))
                        elif min(y,y0) >= bleed[3]-tol:
                            hits.add(("V", side, 3))
            elif abs(y-y0) <= tol and abs(x-x0) >= PT:
                for side in (1, 3):
                    if max(abs(y-trim[side]),abs(y0-trim[side])) <= tol:
                        if max(x,x0) <= bleed[0]+tol:
                            hits.add(("H", side, 0))
                        elif min(x,x0) >= bleed[2]-tol:
                            hits.add(("H", side, 2))
        prev = (x, y)


def _inspect_objects(page, trim, bleed, result, colors):
    """Respect nested CTMs, rotations and reflections. Never use file DPI tags."""
    fonts, hits, ppis = {}, set(), []
    matrices = {0: pdfium.PdfMatrix()}
    for obj in page.get_objects(max_depth=40):
        if obj.type == raw.FPDF_PAGEOBJ_TEXT:
            font = raw.FPDFTextObj_GetFont(obj)
            if font:
                key = ct.cast(font, ct.c_void_p).value
                if key not in fonts:
                    fonts[key] = raw.FPDFFont_GetIsEmbedded(font) == 1
            continue
        if obj.type not in (raw.FPDF_PAGEOBJ_FORM, raw.FPDF_PAGEOBJ_IMAGE, raw.FPDF_PAGEOBJ_PATH):
            continue
        # get_matrix() includes page-level cm operators, but not enclosing forms.
        m = obj.get_matrix().multiply(matrices[obj.level])
        if obj.type == raw.FPDF_PAGEOBJ_FORM:
            if obj.level >= 39:
                raise ValueError("PDF 嵌套过深，请重新导出源文件")
            matrices[obj.level+1] = m
        elif obj.type == raw.FPDF_PAGEOBJ_IMAGE:
            px, py = obj.get_px_size()
            dx, dy = hypot(m.a, m.b), hypot(m.c, m.d)
            if min(dx, dy, px, py) <= 0 or not isfinite(dx+dy):
                raise ValueError("有位图缺少有效尺寸，无法复核清晰度")
            ppis.append(min(px * 72.0 / dx, py * 72.0 / dy))
            try:
                color = COLOR_IDS.get(obj.get_metadata().colorspace)
                if color:
                    colors.add(color)
            except pdfium.PdfiumError:
                pass
        else:
            _mark(obj, m, trim, bleed, hits)
    result.update(marks=len(hits), fonts=len(fonts), embedded=sum(fonts.values()),
                  images=len(ppis), ppi=round(min(ppis), 2) if ppis else None)
    return min(ppis) if ppis else None


def _white_band(page, media, trim, bleed):
    """Conservative heuristic: an all-white bleed next to a mostly inked trim edge.
    White art is legitimate, so the finding is advisory, never a failed check.
    """
    if min(abs(a-b) for a, b in zip(trim, bleed)) < PT:
        return ""
    scale = min(3.2/PT, 1800.0/max(page.get_size()))
    if min(abs(a-b) for a,b in zip(trim,bleed))*scale < 3:
        return ""
    bitmap = page.render(scale=scale, grayscale=True, draw_annots=False)
    try:
        image = bitmap.to_pil()
        w,h = image.size
        sx = w/(media[2]-media[0])
        sy = h/(media[3]-media[1])
        def ink(x,y):
            i=max(0,min(w-1,int((x-media[0])*sx)))
            j=max(0,min(h-1,int((media[3]-y)*sy)))
            return image.getpixel((i,j))
        sides=[]
        for side,name in enumerate(("左","下","右","上")):
            off=1-(side%2)
            inside=1 if side<2 else -1
            d=abs(bleed[side]-trim[side])
            def sample(v):
                axis=trim[side]+inside*v
                coords=(trim[off]+(k+.5)*(trim[off+2]-trim[off])/100 for k in range(100))
                return [ink(axis,t) if off else ink(t,axis) for t in coords]
            if (sum(i>=252 for i in sample(-d*.55))>=99 and
                    sum(i<230 for i in sample(min(PT, d/2)))>=85):
                sides.append(name)
        return "、".join(sides)
    finally:
        bitmap.close()


def _physical(page, result, job, data):
    errors,warnings = result["errors"],result["warnings"]
    media,trim,bleed = page.get_mediabox(False),page.get_trimbox(False),page.get_bleedbox(False)
    if not media or not trim or not bleed:
        raise ValueError("PDF 缺少明确的成品框、出血框或整页框")
    if page.get_rotation() or any(abs(x-y)>EPS*PT for x,y in zip(page.get_cropbox(),media)):
        errors.append("输出旋转或显示框异常，可能隐藏印刷标记")
    reader = PdfReader(BytesIO(data))
    source = reader.pages[0]
    if abs(float(source.get("/UserUnit",1))-1)>1e-6:
        raise ValueError("输出的 PDF 长度单位异常")
    def size(rect):
        return ((rect[2]-rect[0])/PT, (rect[3]-rect[1])/PT)
    def rounded(nums):
        return [round(v,3) for v in nums]
    widths = [(trim[0]-bleed[0])/PT,(bleed[3]-trim[3])/PT,
              (bleed[2]-trim[2])/PT,(trim[1]-bleed[1])/PT]
    result.update(trim=rounded(size(trim)), bleedbox=rounded(size(bleed)),
                  media=rounded(size(media)), bleeds=rounded(widths))
    target=(float(job["w"]),float(job["h"]))
    desired=float(job["bleed"])
    if max(abs(a-b) for a,b in zip(size(trim),target))>EPS:
        errors.append("成品框尺寸与尺寸表不符")
    if (max(abs(x-desired) for x in widths)>EPS or
            max(abs(a-b-2*desired) for a,b in zip(size(bleed),target))>EPS):
        errors.append("出血框尺寸或四边出血与尺寸表不符")
    if not (media[0]<bleed[0]<=trim[0]<trim[2]<=bleed[2]<media[2] and
            media[1]<bleed[1]<=trim[1]<trim[3]<=bleed[3]<media[3]):
        errors.append("成品、出血、标记范围嵌套错误")
    result["label"]=_label_in_margin(page,media,bleed,job)
    if not result["label"]:
        errors.append("出血框外缺少匹配的物料编号或材质标注")
    colors=set()
    ppi=_inspect_objects(page,trim,bleed,result,colors)
    try:
        colors.update(_vector_colors(reader,source))
    except Exception:
        warnings.append("矢量色彩空间需人工核对")
    result["color"]=" + ".join(sorted(colors)) if colors else "未识别"
    if result["marks"]!=8:
        errors.append(f"已识别 {result['marks']}/8 条对齐裁切线，请核查四角")
    if result["embedded"]<result["fonts"]:
        warnings.append("有字体未嵌入，建议嵌入或转曲后重导")
    if ppi is not None and ppi+1e-3<float(job["minppi"]):
        errors.append(f"有效分辨率 {ppi:.2f} PPI，低于 {float(job['minppi']):g} PPI，请更换高清原稿")
    if not errors:
        try:
            sides=_white_band(page,media,trim,bleed)
            if sides:
                warnings.append(f"{sides}侧出血区疑似白边，请放大确认")
        except Exception:
            warnings.append("请人工检查出血区画面覆盖")


def audit(out: Path, job: dict) -> dict:
    """Postflight a single generated print page. Does not modify its input."""
    result=dict(ppi=None,images=0,fonts=0,embedded=0,color="未识别",
                trim=[],bleedbox=[],media=[],bleeds=[],marks=0,label=False,
                warnings=[],errors=[])
    try:
        data=Path(out).read_bytes()
        with pdfium.PdfDocument(data) as doc:
            if len(doc)!=1:
                raise ValueError("每件物料应为单页 PDF")
            page=doc[0]
            try:
                _physical(page,result,job,data)
            finally:
                page.close()
    except ValueError as exc:
        result["errors"].append(str(exc))
    except Exception as exc:
        result["errors"].append("PDF 回读失败，请检查文件完整性："+str(exc)[:100])
    return result
