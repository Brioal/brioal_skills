#!/usr/bin/env python3
"""开发版：将约定的 Markdown 报告转换为 Word，并在 Word 中更新编号域。"""
import argparse
import copy
import re
import subprocess
import tempfile
from pathlib import Path

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor
from docx.text.run import Run

CAPTION = re.compile(r'^(图|表)题 \{#((?:fig|tab)-[A-Za-z0-9-]+)\} (.+)$')
REF = re.compile(r'\{\{ref:((?:fig|tab)-[A-Za-z0-9-]+)\}\}')
TOKEN = re.compile(r'REPORTREF([0-9]+)END')


def element(tag, **attrs):
    e = OxmlElement('w:' + tag)
    for key, value in attrs.items():
        e.set(qn('w:' + key), str(value))
    return e


def field(instruction, result='0'):
    f = element('fldSimple', instr=instruction)
    r = element('r')
    t = element('t')
    t.text = result
    r.append(t)
    f.append(r)
    return f


def font(style, east, size, bold=False):
    style.font.name = 'Times New Roman'
    style.font.size = Pt(size)
    style.font.bold = bold
    style.font.color.rgb = RGBColor(0, 0, 0)
    fonts = style._element.get_or_add_rPr().get_or_add_rFonts()
    for attr in ('asciiTheme', 'hAnsiTheme', 'eastAsiaTheme', 'cstheme', 'csTheme'):
        fonts.attrib.pop(qn('w:' + attr), None)
    fonts.set(qn('w:eastAsia'), east)


def prepare(markdown, root):
    lines = markdown.splitlines()
    if not lines or not re.match(r'^#\s+\S', lines[0]):
        raise ValueError('首行必须是文档名称（Markdown 一级标题）')
    title = lines[0][2:].strip()
    ids = {}
    refs = []
    result = []
    fenced = False
    for index, line in enumerate(lines):
        if re.match(r'^\s*(`{3,}|~{3,})', line):
            fenced = not fenced
            continue
        if not fenced and '|' in line and '-' in line and re.fullmatch(r'[\s|:\-]+', line):
            previous = next((x for x in reversed(lines[:max(0, index-1)]) if x.strip()), '')
            if not previous.startswith('表题 {#tab-'):
                raise ValueError(f'第 {index+1} 行：表格缺少相邻表题')
    fenced = False
    for i, line in enumerate(lines[1:], 2):
        if re.match(r'^\s*(`{3,}|~{3,})', line):
            fenced = not fenced
            result.append(line)
            continue
        if fenced:
            result.append(line)
            continue
        match = CAPTION.fullmatch(line)
        if match:
            kind, key, desc = match.groups()
            if (kind == '图') != key.startswith('fig-') or key in ids:
                raise ValueError(f'第 {i} 行：题注标识重复或类型不匹配：{key}')
            if kind == '图':
                previous = next((x for x in reversed(lines[:i-1]) if x.strip()), '')
                if not previous.lstrip().startswith('!['):
                    raise ValueError(f'第 {i} 行：图题前缺少相邻图片：{key}')
            else:
                following = next((x for x in lines[i:] if x.strip()), '')
                if not following.lstrip().startswith('|'):
                    raise ValueError(f'第 {i} 行：表题后缺少相邻 Markdown 表格：{key}')
            ids[key] = (kind, desc)
            result.append(f'REPORTCAP{len(ids)-1}END')
            continue
        for path in re.findall(r'!\[[^\]]*\]\((?:<([^>]+)>|([^ )]+))', line):
            file = next(x for x in path if x)
            if not (root / file).is_file():
                raise ValueError(f'第 {i} 行：图片不存在：{file}')
            following = next((x for x in lines[i:] if x.strip()), '')
            if not following.startswith('图题 {#fig-'):
                raise ValueError(f'第 {i} 行：图片后缺少相邻图题：{file}')
        def replace(m):
            refs.append((m.group(1), i))
            return f'REPORTREF{len(refs)-1}END'
        result.append(REF.sub(replace, line))
    for key, i in refs:
        if key not in ids:
            raise ValueError(f'第 {i} 行：图表引用不存在：{key}')
    return title, '\n'.join(result) + '\n', ids, refs


def numbering(d, number_style='chinese'):
    nums = d.part.numbering_part.element
    aid = max((int(x.get(qn('w:abstractNumId'))) for x in nums.findall(qn('w:abstractNum'))), default=-1) + 1
    nid = max((int(x.get(qn('w:numId'))) for x in nums.findall(qn('w:num'))), default=0) + 1
    ab = element('abstractNum', abstractNumId=aid)
    ab.append(element('multiLevelType', val='multilevel'))
    levels = [(0, 'chineseCounting', '%1、'), (1, 'chineseCounting', '（%2）'), (2, 'decimal', '%3.')]
    if number_style == 'decimal':
        levels = [(0, 'decimal', '%1'), (1, 'decimal', '%1.%2'), (2, 'decimal', '%1.%2.%3')]
    for i, typ, text in levels:
        lvl = element('lvl', ilvl=i)
        for tag, value in [('start', '1'), ('numFmt', typ), ('pStyle', d.styles[f'Heading {i+1}'].style_id), ('suff', 'space'), ('lvlText', text), ('lvlJc', 'left')]:
            lvl.append(element(tag, val=value))
        ab.append(lvl)
    nums.find(qn('w:num')).addprevious(ab)
    n = element('num', numId=nid)
    n.append(element('abstractNumId', val=aid))
    nums.append(n)
    for i in range(3):
        ppr = d.styles[f'Heading {i+1}']._element.get_or_add_pPr()
        old = ppr.find(qn('w:numPr'))
        if old is not None:
            ppr.remove(old)
        np = element('numPr')
        np.extend([element('ilvl', val=i), element('numId', val=nid)])
        ppr.insert_element_before(np, 'w:suppressLineNumbers', 'w:pBdr', 'w:shd', 'w:tabs', 'w:spacing', 'w:ind', 'w:jc', 'w:outlineLvl', 'w:rPr', 'w:sectPr', 'w:pPrChange')


def format_document(d, ids, refs, number_style='chinese'):
    sec = d.sections[0]
    sec.page_width, sec.page_height = Cm(21), Cm(29.7)
    sec.top_margin, sec.bottom_margin, sec.left_margin, sec.right_margin = Cm(3.2), Cm(3), Cm(2.8), Cm(2.6)
    sec.header_distance = sec.footer_distance = Cm(1.27)
    sec.gutter = Cm(0)
    for name, east, size, bold in [('Normal', '宋体', 12, False), ('Heading 1', '黑体', 16, True), ('Heading 2', '楷体', 14, True), ('Heading 3', '宋体', 12, True)]:
        s = d.styles[name]
        font(s, east, size, bold)
        if name == 'Normal':
            s.paragraph_format.first_line_indent = Pt(24)
            s.paragraph_format.line_spacing = 1.5
            s.paragraph_format.space_before = s.paragraph_format.space_after = Pt(0)
        else:
            s.paragraph_format.keep_with_next = True
            before, after = {'Heading 1': (12, 6), 'Heading 2': (8, 4), 'Heading 3': (6, 3)}[name]
            s.paragraph_format.space_before = Pt(before)
            s.paragraph_format.space_after = Pt(after)
    for name in ('Body Text', 'First Paragraph'):
        s = d.styles[name]
        font(s, '宋体', 12)
        s.paragraph_format.first_line_indent = Pt(24)
        s.paragraph_format.line_spacing = 1.5
        s.paragraph_format.space_before = s.paragraph_format.space_after = Pt(0)
    for name, east, bold in [('报告图题', '宋体', False), ('报告表题', '宋体', False)]:
        style = d.styles[name] if name in d.styles else d.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
        style.base_style = d.styles['Normal']
        font(style, east, 10.5, bold)
        style.paragraph_format.first_line_indent = Pt(0)
    for level in range(1, 4):
        name = f'toc {level}'
        style = d.styles[name] if name in d.styles else d.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
        style._element.set(qn('w:styleId'), f'TOC{level}')
        font(style, '宋体', 14)
        style.paragraph_format.left_indent = Cm((level - 1) * 0.6)
        style.paragraph_format.first_line_indent = Pt(0)
        style.paragraph_format.line_spacing = 1.2
        style.paragraph_format.space_before = style.paragraph_format.space_after = Pt(0)
        style.paragraph_format.tab_stops.add_tab_stop(Cm(15.5), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
    numbering(d, number_style)
    for shape in d.inline_shapes:
        if shape.width > Cm(15):
            shape.height = int(shape.height * Cm(15) / shape.width)
            shape.width = Cm(15)
    captions = list(ids.items())
    seen = set()
    chapter = 0
    counts = {'图': 0, '表': 0}
    bookmarks = {key: f'_Report{i}' for i, key in enumerate(ids)}
    for p in list(d.paragraphs):
        if p.style.name == 'Image Caption':
            p._element.getparent().remove(p._element)
            continue
        if p._p.xpath('.//w:drawing'):
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.first_line_indent = Pt(0)
            p.paragraph_format.keep_with_next = True
        if p.style.name == 'Heading 1':
            chapter += 1
            counts = {'图': 0, '表': 0}
            counter = field(' SEQ ReportChapter \\h ', str(chapter))
            props = element('rPr')
            props.append(element('vanish'))
            counter.find(qn('w:r')).insert(0, props)
            p._p.insert(1, counter)
        if p.style.name in ('Heading 1', 'Heading 2', 'Heading 3'):
            before, after = {'Heading 1': (12, 6), 'Heading 2': (8, 4), 'Heading 3': (6, 3)}[p.style.name]
            p.paragraph_format.space_before = Pt(before)
            p.paragraph_format.space_after = Pt(after)
            east, size = {'Heading 1': ('黑体', 16), 'Heading 2': ('楷体', 14), 'Heading 3': ('宋体', 12)}[p.style.name]
            for run in p.runs:
                if run.text:
                    run.font.name = 'Times New Roman'
                    run.font.size = Pt(size)
                    run.bold = True
                    fonts = run._element.get_or_add_rPr().get_or_add_rFonts()
                    for attr in ('asciiTheme', 'hAnsiTheme', 'eastAsiaTheme', 'cstheme', 'csTheme'):
                        fonts.attrib.pop(qn('w:' + attr), None)
                    fonts.set(qn('w:eastAsia'), east)
        m = re.fullmatch(r'REPORTCAP(\d+)END', p.text)
        if m:
            index = int(m.group(1))
            key, (kind, desc) = captions[index]
            if chapter == 0:
                raise ValueError(f'图表题注出现在首个章节之前：{key}')
            seen.add(key)
            counts[kind] += 1
            for child in list(p._p):
                if child.tag != qn('w:pPr'):
                    p._p.remove(child)
            p.style = d.styles['报告表题' if kind == '表' else '报告图题']
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.first_line_indent = Pt(0)
            p.paragraph_format.keep_with_next = kind == '表'
            bs = element('bookmarkStart', id=1000 + index, name=bookmarks[key])
            be = element('bookmarkEnd', id=1000 + index)
            p._p.append(bs)
            p.add_run(kind)
            p._p.append(field(' SEQ ReportChapter \\c \\* Arabic \\* CHARFORMAT ', str(chapter)))
            p.add_run('-')
            p._p.append(field(f' SEQ {kind} \\s 1 \\* CHARFORMAT ', str(counts[kind])))
            p._p.append(be)
            p.add_run(' ' + desc)
            for run_element in p._p.iter(qn('w:r')):
                run = Run(run_element, p)
                run.font.name = 'Times New Roman'
                run.font.size = Pt(10.5)
                run.bold = False
                run._element.get_or_add_rPr().get_or_add_rFonts().set(qn('w:eastAsia'), '宋体')
            continue
        for run in list(p.runs):
            matches = list(TOKEN.finditer(run.text))
            if not matches:
                continue
            text = run.text
            after = run._r
            pos = 0
            for m in matches:
                before = copy.deepcopy(run._r)
                for ch in list(before):
                    if ch.tag != qn('w:rPr'):
                        before.remove(ch)
                t = element('t'); t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve'); t.text = text[pos:m.start()]
                before.append(t); after.addprevious(before)
                key = refs[int(m.group(1))][0]
                after.addprevious(field(f' REF {bookmarks[key]} \\h ', ids[key][0] + '?'))
                pos = m.end()
            run.text = text[pos:]
    if seen != set(ids):
        raise ValueError('题注标记未能完整转换')
    if any('REPORTREF' in p.text or 'REPORTCAP' in p.text for p in d.paragraphs):
        raise ValueError('Word 中仍有未转换的图表标记')
    for table in d.tables:
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        table.autofit = False
        table_width = round(Cm(15.6).twips)
        tblpr = table._tbl.tblPr
        tblw = tblpr.find(qn('w:tblW'))
        tblw.set(qn('w:type'), 'dxa')
        tblw.set(qn('w:w'), str(table_width))
        old_widths = [int(col.get(qn('w:w'))) for col in table._tbl.tblGrid.gridCol_lst]
        widths = [round(w * table_width / sum(old_widths)) for w in old_widths]
        widths[-1] += table_width - sum(widths)
        for col, width in zip(table._tbl.tblGrid.gridCol_lst, widths):
            col.set(qn('w:w'), str(width))
        borders = tblpr.find(qn('w:tblBorders'))
        if borders is not None:
            tblpr.remove(borders)
        borders = element('tblBorders')
        for edge in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
            borders.append(element(edge, val='single', sz='4', color='808080'))
        tblpr.insert_element_before(borders, 'w:shd', 'w:tblLayout', 'w:tblCellMar', 'w:tblLook', 'w:tblCaption', 'w:tblDescription', 'w:tblPrChange')
        margins = tblpr.find(qn('w:tblCellMar'))
        if margins is not None:
            tblpr.remove(margins)
        margins = element('tblCellMar')
        for edge in ('top', 'bottom'):
            margins.append(element(edge, w='57', type='dxa'))
        tblpr.insert_element_before(margins, 'w:tblLook', 'w:tblCaption', 'w:tblDescription', 'w:tblPrChange')
        for i, row in enumerate(table.rows):
            column = 0
            for tc in row._tr.tc_lst:
                tcpr = tc.get_or_add_tcPr()
                span = tcpr.find(qn('w:gridSpan'))
                count = int(span.get(qn('w:val'))) if span is not None else 1
                tcw = tcpr.find(qn('w:tcW'))
                if tcw is None:
                    tcw = element('tcW')
                    tcpr.insert(0, tcw)
                tcw.set(qn('w:type'), 'dxa')
                tcw.set(qn('w:w'), str(sum(widths[column:column + count])))
                column += count
            if i == 0:
                row._tr.get_or_add_trPr().append(element('tblHeader', val='true'))
            row._tr.get_or_add_trPr().append(element('cantSplit'))
            for cell in row.cells:
                cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
                if i == 0:
                    tcpr = cell._tc.get_or_add_tcPr()
                    shd = tcpr.find(qn('w:shd'))
                    if shd is not None:
                        tcpr.remove(shd)
                    tcpr.insert_element_before(element('shd', val='clear', fill='E7E6E6'), 'w:noWrap', 'w:tcMar', 'w:textDirection', 'w:tcFitText', 'w:vAlign', 'w:hideMark', 'w:headers', 'w:cellIns', 'w:cellDel', 'w:cellMerge', 'w:tcPrChange')
                for p in cell.paragraphs:
                    p.paragraph_format.first_line_indent = Pt(0)
                    p.paragraph_format.line_spacing = 1.25
                    p.paragraph_format.space_before = p.paragraph_format.space_after = Pt(0)
                    if i == 0:
                        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    for run in p.runs:
                        run.font.size = Pt(10.5)
                        run.bold = i == 0


def cover(d, project, name, unit, date):
    first = d.paragraphs[0]
    before = first.insert_paragraph_before()
    before.alignment = WD_ALIGN_PARAGRAPH.CENTER
    before.paragraph_format.first_line_indent = Pt(0)
    before.paragraph_format.space_before = Pt(150)
    if name.startswith(project):
        name = name[len(project):].strip()
    for text in [project, name]:
        r = before.add_run(text)
        r.bold = True; r.font.size = Pt(22); r.font.name = 'Times New Roman'
        r._element.get_or_add_rPr().get_or_add_rFonts().set(qn('w:eastAsia'), '黑体')
        if text == project:
            r.add_break()
    p = first.insert_paragraph_before()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Pt(0)
    p.paragraph_format.space_before = Pt(200)
    for i, text in enumerate([unit, date]):
        if i:
            p.add_run().add_break()
        r = p.add_run(text); r.bold = True; r.font.size = Pt(16)
        r._element.get_or_add_rPr().get_or_add_rFonts().set(qn('w:eastAsia'), '仿宋')
    p.add_run().add_break(__import__('docx').enum.text.WD_BREAK.PAGE)
    toc = first.insert_paragraph_before('目 录')
    toc.alignment = WD_ALIGN_PARAGRAPH.CENTER
    toc.paragraph_format.first_line_indent = Pt(0)
    for run in toc.runs:
        run.bold = True
        run.font.size = Pt(16)
        run._element.get_or_add_rPr().get_or_add_rFonts().set(qn('w:eastAsia'), '黑体')
    toc_body = first.insert_paragraph_before()
    toc_body.paragraph_format.first_line_indent = Pt(0)
    toc_body._p.append(field(' TOC \\o "1-3" \\h \\z \\u ', '目录请在 Word 中更新'))
    toc_body.add_run().add_break(__import__('docx').enum.text.WD_BREAK.PAGE)
    footer = d.sections[0].footer.paragraphs[0]
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    footer._p.append(field(' PAGE ', '1'))


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument('markdown', type=Path)
    ap.add_argument('output', type=Path)
    ap.add_argument('--project', required=True)
    ap.add_argument('--unit', required=True)
    ap.add_argument('--date', required=True)
    ap.add_argument('--numbering', choices=('chinese', 'decimal'), default='chinese', help='章节编号；decimal 用于 1、1.1、1.1.1 样式')
    ap.add_argument('--仅生成', action='store_true', help='只生成测试稿，不调用 Word 更新域')
    args = ap.parse_args()
    if args.output.exists():
        ap.error(f'输出已存在：{args.output}')
    root = args.markdown.resolve().parent
    title, text, ids, refs = prepare(args.markdown.read_text(encoding='utf-8'), root)
    with tempfile.TemporaryDirectory() as tmp:
        md, doc = Path(tmp) / 'input.md', Path(tmp) / 'output.docx'
        md.write_text(text, encoding='utf-8')
        template = Path(__file__).resolve().parent.parent / 'assets' / 'reference.docx'
        subprocess.run(['pandoc', str(md), '-f', 'markdown+tex_math_dollars', '-t', 'docx', '--shift-heading-level-by=-1', '--reference-doc', str(template), '--resource-path', str(root), '-o', str(doc)], check=True)
        d = Document(doc)
        format_document(d, ids, refs, args.numbering)
        cover(d, args.project, title, args.unit, args.date)
        d.save(args.output)
    if not args.仅生成:
        updater = Path(__file__).with_name('更新Word域.applescript')
        subprocess.run(['/usr/bin/osascript', str(updater), str(args.output.resolve())], check=True)
    print(f'开发版已生成 {args.output}；目录需在 Word 中手动更新，尚未通过正式验收。')


if __name__ == '__main__':
    main()
