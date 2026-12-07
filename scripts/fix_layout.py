# -*- coding: utf-8 -*-
"""Word 交付版式后处理（docx-formatter 生成后必跑）
1. 表名段落与表格同页；2. 各级标题不与后续内容分页；
3. 行数<=18 的表格整表不拆页（长表允许跨页，表头已重复）；
4. 所有表格行 cantSplit，避免单行被撕开。
用法: python fix_layout.py <file.docx> [max_rows]
"""
import re
import sys
from docx import Document
from docx.oxml.ns import qn

HEAD = re.compile(r'^((一|二|三|四|五|六|七|八|九|十|十一|十二|十三|十四|十五)、|（[一二三四五六七八九十]+）)')


def fix(path, max_rows=18):
    d = Document(path)
    h = 0
    for par in d.paragraphs:
        t = par.text.strip()
        if re.match(r'^表\s*\d+', t) or HEAD.match(t):
            par.paragraph_format.keep_with_next = True
            h += 1
    whole = 0
    for tb in d.tables:
        for row in tb.rows:
            trPr = row._tr.get_or_add_trPr()
            if trPr.find(qn('w:cantSplit')) is None:
                trPr.append(trPr.makeelement(qn('w:cantSplit'), {}))
        if len(tb.rows) <= max_rows:
            for row in tb.rows[:-1]:
                for cell in row.cells:
                    for para in cell.paragraphs:
                        para.paragraph_format.keep_with_next = True
            whole += 1
    d.save(path)
    print('同页约束: 标题+表名 %d 处；整表同页 %d 张；表格总数 %d' % (h, whole, len(d.tables)))


if __name__ == '__main__':
    if len(sys.argv) < 2:
        print(__doc__)
        print('提示: 长表(接近一页)要传小一点，如 12，否则整表跳页会留大片空白')
        sys.exit(0)
    rows = int(sys.argv[2]) if len(sys.argv) > 2 else 18
    fix(sys.argv[1], rows)
