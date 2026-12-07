# -*- coding: utf-8 -*-
"""
check_enum_bold.py — 校验/补齐既有 docx 的“一是/二是/…”序号加粗

用法：
    <python> check_enum_bold.py <file.docx>            # 只检查，不修改
    <python> check_enum_bold.py <file.docx> --fix      # 定点补齐，不改文字与段落格式

规则来源：docx-formatter/references/document-standard.md
- 全文所有“一是/二是/…/十是”分点序号均须加粗，包含“先总述、再一是……”的段内并列；
- 只认分点，不把“第一是”“统一是”等词语误判为分点；
- 不改文字、字号、字体、颜色、行距、缩进、表格列宽，只改 bold。

退出码：0 = 已全覆盖（或 --fix 后全覆盖）；1 = 仍有未加粗项；2 = 参数/读取错误。
"""
import sys
import re
import copy
from docx import Document

ENUM_RE = re.compile(r'[一二三四五六七八九十]+是')
ENUM_BOUNDARY = '。；！？，、：\n （(”」』'


def boundary_ok(text, start):
    return start == 0 or text[start - 1] in ENUM_BOUNDARY


def scan(doc):
    """返回 [(paragraph_index, paragraph, [(start, end, token), ...]), ...]"""
    hits = []
    for i, p in enumerate(doc.paragraphs):
        t = p.text
        if not t.strip():
            continue
        first = p.runs[0] if p.runs else None
        if first is not None and first.font.size and first.font.size.pt >= 12:
            continue
        if re.match(r'^表\d', t.strip()):
            continue
        spans = [(m.start(), m.end(), m.group()) for m in ENUM_RE.finditer(t)
                 if boundary_ok(t, m.start())]
        if spans:
            hits.append((i, p, spans))
    return hits


def bold_status(p):
    chars, flags = [], []
    for r in p.runs:
        for ch in r.text:
            chars.append(ch)
            flags.append(bool(r.bold))
    return chars, flags


def report(doc):
    total = bold = 0
    missing = []
    for i, p, spans in scan(doc):
        chars, flags = bold_status(p)
        if len(chars) != len(p.text):
            missing.append((i, p.text[:40], '结构复杂，跳过'))
            total += len(spans)
            continue
        for s, e, token in spans:
            total += 1
            if all(flags[s:e]):
                bold += 1
            else:
                missing.append((i, p.text[max(0, s - 12):e + 12], token))
    return total, bold, missing


def fix(doc):
    """只重建含未加粗序号的段落，按字符保留原 rPr，仅改 bold。"""
    changed = 0
    for i, p, spans in scan(doc):
        chars, flags = bold_status(p)
        if len(chars) != len(p.text):
            continue
        need = False
        for s, e, _ in spans:
            if not all(flags[s:e]):
                need = True
                for k in range(s, e):
                    flags[k] = True
        if not need:
            continue

        records = []
        pos = 0
        for r in p.runs:
            rpr = r._element.rPr
            key = rpr.xml if rpr is not None else ''
            for _ in r.text:
                records.append({'ch': chars[pos], 'key': key, 'rpr': rpr,
                                'bold': flags[pos]})
                pos += 1
        for r in list(p.runs):
            r._element.getparent().remove(r._element)
        groups = []
        for rec in records:
            if groups and groups[-1]['key'] == rec['key'] and groups[-1]['bold'] == rec['bold']:
                groups[-1]['text'].append(rec['ch'])
            else:
                groups.append({'key': rec['key'], 'rpr': rec['rpr'],
                               'bold': rec['bold'], 'text': [rec['ch']]})
        for g in groups:
            run = p.add_run(''.join(g['text']))
            if g['rpr'] is not None:
                new_rpr = copy.deepcopy(g['rpr'])
                old = run._element.rPr
                if old is not None:
                    run._element.remove(old)
                run._element.insert(0, new_rpr)
            if g['bold']:
                run.bold = True
        changed += 1
    return changed


def main():
    if len(sys.argv) < 2:
        print('用法: python check_enum_bold.py <file.docx> [--fix]')
        return 2
    path = sys.argv[1]
    do_fix = '--fix' in sys.argv[2:]
    try:
        doc = Document(path)
    except Exception as exc:
        print(f'读取失败: {exc}')
        return 2

    total, bold, missing = report(doc)
    print(f'序号总数={total}  已加粗={bold}  未加粗={total - bold}')
    for i, ctx, token in missing[:30]:
        print(f'  P{i} [{token}] …{ctx}…')
    if len(missing) > 30:
        print(f'  ……共 {len(missing)} 项')

    if do_fix and missing:
        changed = fix(doc)
        doc.save(path)
        total2, bold2, missing2 = report(Document(path))
        print(f'已重建 {changed} 个段落；复检：{bold2}/{total2}，未加粗 {total2 - bold2}')
        return 0 if total2 == bold2 else 1
    return 0 if total == bold else 1


if __name__ == '__main__':
    sys.exit(main())
