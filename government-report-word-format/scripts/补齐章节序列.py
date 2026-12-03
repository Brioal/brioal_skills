#!/usr/bin/env python3
"""为报告副本中的一级标题补充章节序列域；运行后须在 Word 更新全部域。"""
import argparse
import subprocess
from pathlib import Path
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn


def repair(doc):
    inserted = 0
    for p in doc.paragraphs:
        if p.style.name != 'Heading 1':
            continue
        fields = [f for f in p._p.xpath('.//w:fldSimple') if 'SEQ ReportChapter' in (f.get(qn('w:instr')) or '')]
        if len(fields) > 1:
            raise ValueError(f'一级标题存在重复章节序列：{p.text}')
        if not fields:
            f = OxmlElement('w:fldSimple')
            f.set(qn('w:instr'), ' SEQ ReportChapter \\h ')
            r = OxmlElement('w:r'); props = OxmlElement('w:rPr'); props.append(OxmlElement('w:vanish')); r.append(props)
            t = OxmlElement('w:t'); t.text = '0'; r.append(t); f.append(r)
            p._p.insert(1, f)
            inserted += 1
            fields = [f]
        for r in fields[0].iter(qn('w:r')):
            props = r.find(qn('w:rPr'))
            if props is None:
                props = OxmlElement('w:rPr')
                r.insert(0, props)
            if props.find(qn('w:vanish')) is None:
                props.append(OxmlElement('w:vanish'))
    return inserted


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('source', type=Path)
    parser.add_argument('output', type=Path)
    parser.add_argument('--仅生成', action='store_true', help='只生成测试副本，不调用 Word 更新域')
    args = parser.parse_args()
    if args.output.exists():
        parser.error(f'输出已存在：{args.output}')
    document = Document(args.source)
    count = repair(document)
    document.save(args.output)
    if not args.仅生成:
        updater = Path(__file__).with_name('更新Word域.applescript')
        subprocess.run(['/usr/bin/osascript', str(updater), str(args.output.resolve())], check=True)
    print(f'补充 {count} 处章节序列：{args.output}；目录需在 Word 中手动更新。')

if __name__ == '__main__':
    main()
