"""Verify the 10 Spectrum samples using PyMuPDF, independently of the app."""
import re
import sys
import zipfile
from datetime import datetime
from pathlib import Path
from urllib.parse import unquote
from xml.etree import ElementTree as XML

import pymupdf as fitz

from verify import compact, inputs, require, reread, sha

FILES = '01_印刷成品'
LIST = '02_印刷物料清单.xlsx'
REPORT = '03_印前质检报告.pdf'
GALLERY = '04_成品缩略图总览.pdf'
MODES = ('pro', 'simple', 'id')


def filename(row, mode):
    parts = [row['id']]
    if mode != 'id':
        parts.extend((row['name'], f"{row['w']:g}x{row['h']:g}mm"))
    if mode == 'pro':
        parts.extend((row['material'], f"出血{row['bleed']:g}mm"))
    return '_'.join(parts) + '.pdf'


def xlsx(path):
    """Parse values and hyperlink relationships independently of the writer."""
    pages, links = [], {}
    with zipfile.ZipFile(path) as z:
        require(not z.testzip(), '清单压缩包损坏')
        shared = []
        if 'xl/sharedStrings.xml' in z.namelist():
            for node in XML.fromstring(z.read('xl/sharedStrings.xml')):
                shared.append(''.join(x.text or '' for x in node.iterfind('.//{*}t')))
        for idx in (1, 2):
            root = XML.fromstring(z.read(f'xl/worksheets/sheet{idx}.xml'))
            require(not root.findall('.//{*}f'), '清单应以静态值导出，存在公式')
            cells = {}
            for elm in root.iterfind('.//{*}c'):
                value = elm.findtext('{*}v', '') or ''
                kind = elm.get('t')
                if kind == 'inlineStr':
                    value = ''.join(x.text or '' for x in elm.iterfind('.//{*}t'))
                elif kind == 's':
                    value = shared[int(value)]
                require(kind != 'e', '清单包含错误单元格 ' + elm.get('r'))
                cells[elm.get('r')] = value
            pages.append(cells)
            rels = XML.fromstring(z.read(f'xl/worksheets/_rels/sheet{idx}.xml.rels'))
            targets = {r.get('Id'): r.get('Target') for r in rels
                       if r.get('Type', '').endswith('/hyperlink')}
            rel_id = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id'
            for h in root.iterfind('.//{*}hyperlink'):
                links[idx, h.get('ref')] = targets[h.get(rel_id)]
    return pages[0], pages[1], links


def read_list(book, refs, names, art):
    page, measured, links = xlsx(book)
    records = {}
    require(len(links) == 20, '清单与实测表应各含 10 条 PDF 相对链接')
    for i, (key, ref) in enumerate(refs.items(), 6):
        def v(col, sheet=page):
            return sheet.get(f'{col}{i}', '')
        def q(col):
            return v(col, measured)
        require(v('B') == q('B') == key, f'清单或实测表第 {i} 行编号不符')
        require(v('C') == ref['name'] and v('G') == ref['material'] and q('C') == ref['file'],
                key + ' 原稿文件名、物料名称或材质与源表不一致')
        require([float(v(k)) for k in 'DEF'] == [ref[k] for k in ('w', 'h', 'bleed')],
                key + ' 成品尺寸或单边出血与源表不一致')
        require(v('I') == q('D') == names[key], key + ' 两张表的 PDF 文件名与预期不符')
        for ref_cell in ((1, f'I{i}'), (2, f'D{i}')):
            link = links.get(ref_cell, '').replace('\\', '/')
            require(unquote(link) == FILES + '/' + names[key], key + ' 实际超链接不符：' + link)
        require(float(q('G')) == ref['minppi'], key + ' 阈值与源表不符')
        require(v('J') == '通过' and q('L') == '8' and q('M') in ('1', 'True', '是', '已标注'),
                key + ' 清单中的质检、标注或裁切线状态不正确')
        require(q('E').lower() == sha(art / ref['file']), key + ' 源稿 SHA-256 不符')
        def numbers(cols):
            return [float(q(c)) for c in cols]
        records[key] = dict(ref, ohash=q('F').lower(), ppi=float(q('H')) if q('H') else None,
                            images=int(q('I')), embedded=int(q('J')), fonts=int(q('K')),
                            trim=numbers('PQ'), bleedbox=numbers('RS'), media=numbers('TU'),
                            bleeds=numbers('VWXY'))
    return records


def proof(path, names):
    """Check complete PDF-name labels, even when wrapped, and all ten previews."""
    text, count = [], 0
    with fitz.open(path) as pdf:
        require(not pdf.needs_pass and len(pdf), path.name + ' 为空或需密码')
        for p in pdf:
            text.append(p.get_text())
            count += len(p.get_image_info())
    full = compact(''.join(text))
    for name in names.values():
        require(compact(name) in full, path.name + ' 缺失完整 PDF 名称 ' + name)
    require(count >= 10, f'{path.name} 仅含 {count} 张缩略图')
    return text


def check(batch, art, mode='pro'):
    require(mode in MODES, '模式仅限 pro、simple 或 id')
    require(batch.is_dir() and art.is_dir(), '批次或素材目录不存在')
    refs = inputs(art)
    project = next(art.glob('*.xlsx')).stem.removesuffix('_尺寸表')
    hit = re.fullmatch(re.escape(project) + r'_印刷交付_(\d{8}_\d{6})(?:_\d+)?', batch.name)
    require(hit, '项目、时间戳或批次目录命名不符：' + batch.name)
    datetime.strptime(hit.group(1), '%Y%m%d_%H%M%S')
    require({p.name for p in batch.iterdir()} == {FILES, LIST, REPORT, GALLERY},
            '交付目录应仅有印刷成品、清单、报告和总览四项')
    files = batch / FILES
    names = {key: filename(ref, mode) for key, ref in refs.items()}
    actual = {p.name for p in files.iterdir()}
    require(actual == set(names.values()) and all(p.is_file() and not p.is_symlink() for p in files.iterdir()),
            'PDF 数量或命名不符，缺少：' + repr(sorted(set(names.values()) - actual))
            + '；多出：' + repr(sorted(actual - set(names.values()))))
    rows = read_list(batch / LIST, refs, names, art)
    report = proof(batch / REPORT, names)
    proof(batch / GALLERY, names)
    lines = [compact(v) for v in report[0].splitlines() if compact(v)]
    nfonts, ppis = 0, []
    for key, j in rows.items():
        name = names[key]
        n = reread(files / name, j)
        nfonts += n
        w, h, b = j['w'], j['h'], j['bleed']
        require(j['ohash'] in compact(''.join(report[1:])).lower(), key + ' 报告中的成品 SHA-256 不符')
        require(lines.count(key) == 1, key + ' 缺失或重复的报告明细')
        start = lines.index(key) + 1
        section = lines[start:start+13]
        expected = [f'{w:g}×{h:g}', f'{w+2*b:g}×{h+2*b:g}', compact(j['name']),
                    compact(j['material']), f'{b:g}mm×4', '8条', '已标注', '通过',
                    f"{j['ppi']:.1f}" if j['images'] else '矢量']
        for value in expected:
            require(value in section, f'{key} 质检报告与实测不符：{value}')
        if j['images']:
            ppis.append(j['ppi'])
        info = f"{j['ppi']:.2f} PPI" if j['images'] else '矢量'
        print(f'{name} | {w:g}×{h:g} mm | 四边 {b:g} mm | {j["material"]} | {info} | '
              f'裁切线 8/8 | 字体 {n}/{n} | 源稿与成品 SHA-256 匹配')
    print(f'PASS {art.name} / {mode} | 命名 10/10 | 出血 40/40 | 裁切线 80/80 | '
          f'字体 {nfonts}/{nfonts} | 含位图 {len(ppis)} 件 {ppis} | SHA-256 20/20 | '
          '清单、质检、总览全名一致 | 两表链接 20/20')


if __name__ == '__main__':
    if len(sys.argv) not in (3, 4):
        raise SystemExit('用法：python -B -X utf8 tests/verify_case.py 批次目录 素材目录 [pro|simple|id]')
    try:
        check(Path(sys.argv[1]), Path(sys.argv[2]), *sys.argv[3:])
    except Exception as exc:
        print('FAIL:', type(exc).__name__, str(exc), file=sys.stderr)
        raise SystemExit(1)
