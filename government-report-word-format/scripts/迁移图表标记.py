#!/usr/bin/env python3
"""将 v1.15 样式的图表锚点迁移到不含手写编号的 Markdown 工作副本。"""
import argparse
import re
from pathlib import Path

ANCHOR = re.compile(r'^<a id="((?:fig|tab)-\d+-\d+)"></a>\s*$')
CAPTION = re.compile(r'^(图|表)(\d+)[-－](\d+)\s+(.+?)\s*$')
REF = re.compile(r'\[(图|表)(\d+)[-－](\d+)\]\(#((?:fig|tab)-\d+-\d+)\)')
RAW = re.compile(r'(?<![A-Za-z0-9_/])(图|表)(\d+)[-－](\d+)(?!\d)')


def migrate(source: str) -> tuple[str, int, int]:
    lines = source.splitlines(keepends=True)
    captions = {}
    caption_lines = {}
    for i, line in enumerate(lines):
        anchor = ANCHOR.fullmatch(line.rstrip('\n'))
        if not anchor:
            continue
        if i + 1 >= len(lines):
            raise ValueError(f'第 {i+1} 行：锚点后缺少题注')
        match = CAPTION.fullmatch(lines[i + 1].rstrip('\n'))
        if not match:
            raise ValueError(f'第 {i+2} 行：锚点后不是带编号的题注')
        kind, chapter, number, title = match.groups()
        key = ('fig' if kind == '图' else 'tab') + f'-{chapter}-{number}'
        if anchor.group(1) != key or key in captions:
            raise ValueError(f'第 {i+1} 行：锚点不匹配或重复：{anchor.group(1)}')
        label = f'{kind}{chapter}-{number}'
        captions[key] = label
        caption_lines[i] = (key, kind, title)
    if not captions:
        raise ValueError('没有发现可迁移的图表锚点')
    labels = {v: k for k, v in captions.items()}
    out = []
    references = 0
    i = 0
    while i < len(lines):
        if i in caption_lines:
            key, kind, title = caption_lines[i]
            out.append(f'{kind}题 {{#{key}}} {title}\n')
            i += 2
            continue
        line = lines[i]
        if line.lstrip().startswith('!['):
            out.append(line)
            i += 1
            continue
        def linked(m):
            nonlocal references
            kind, chapter, number, key = m.groups()
            if captions.get(key) != f'{kind}{chapter}-{number}':
                raise ValueError(f'第 {i+1} 行：引用目标不匹配：{m.group(0)}')
            references += 1
            return '{{ref:' + key + '}}'
        line = REF.sub(linked, line)
        def raw(m):
            nonlocal references
            label = m.group(0).replace('－', '-')
            if label not in labels:
                raise ValueError(f'第 {i+1} 行：未找到图表引用目标：{label}')
            references += 1
            return '{{ref:' + labels[label] + '}}'
        line = RAW.sub(raw, line)
        out.append(line)
        i += 1
    return ''.join(out), len(captions), references


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('source', type=Path)
    parser.add_argument('destination', type=Path)
    args = parser.parse_args()
    if args.destination.exists():
        parser.error(f'输出文件已存在：{args.destination}')
    text, captions, references = migrate(args.source.read_text(encoding='utf-8'))
    args.destination.write_text(text, encoding='utf-8')
    print(f'已迁移题注 {captions} 处、正文引用 {references} 处：{args.destination}')


if __name__ == '__main__':
    main()
