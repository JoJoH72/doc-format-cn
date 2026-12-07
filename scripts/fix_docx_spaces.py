# -*- coding: utf-8 -*-
"""fix_docx_spaces.py — 已有 docx 的规范修复（docx-formatter skill）

用法：
    python fix_docx_spaces.py <file.docx> [--dry-run]

功能（文档生成统一标准③④对既有文档的追溯执行）：
  1) 清理中英文/数字之间的空格——标题/正文/表格全覆盖，含跨 run 边界
  2) docDefaults 注入 kinsoku/overflowPunct/autoSpaceDE/DN（幂等）——标点避头尾兜底
注意：就地保存；调用方（会话）负责先备份原文件。
"""
import re, sys, io
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')
from docx import Document
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

SPACES = ' \t\u00a0\u3000'
_LATIN = set('abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789')

def _is_cjk(ch):
    return '\u4e00' <= ch <= '\u9fff' or '\u3400' <= ch <= '\u4dbf'

def _is_lat(ch):
    return ch in _LATIN

def _pair_needs_trim(l, r):
    if not l or not r:
        return False
    return (_is_cjk(l) and _is_lat(r)) or (_is_lat(l) and _is_cjk(r))

def clean_text(t):
    """单字符串内清理：汉字↔英数边界空格删除（与 md 管线规则一致）"""
    out = []
    n = 0
    i = 0
    while i < len(t):
        ch = t[i]
        if ch in SPACES:
            j = i
            while j < len(t) and t[j] in SPACES:
                j += 1
            prev = out[-1] if out else ''
            nxt = t[j] if j < len(t) else ''
            if prev and nxt and _pair_needs_trim(prev, nxt):
                n += j - i
                i = j
                continue
            out.append(t[i:j])
            i = j
        else:
            out.append(ch)
            i += 1
    return ''.join(out), n

def fix_runs(runs):
    """清理一组 runs：run 内部 + 跨 run 边界（保留格式差异，不合并 run）"""
    n = 0
    for r in runs:
        nt, k = clean_text(r.text)
        if nt != r.text:
            n += k
            r.text = nt
    i = 0
    while i < len(runs) - 1:
        a, b = runs[i], runs[i + 1]
        # 情形A：a 以空格结尾，且 a 去尾空格后的尾字符与 b 首字符构成中英对
        while a.text and a.text[-1] in SPACES and b.text and b.text[0] not in SPACES:
            stripped = a.text.rstrip(SPACES)
            if stripped and _pair_needs_trim(stripped[-1], b.text[0]):
                n += len(a.text) - len(stripped)
                a.text = stripped
            else:
                break
        # 情形B：b 以空格开头，且 a 尾字符与 b 去头空格后的首字符构成中英对
        while a.text and b.text and b.text[0] in SPACES and a.text[-1] not in SPACES:
            lstripped = b.text.lstrip(SPACES)
            if lstripped and _pair_needs_trim(a.text[-1], lstripped[0]):
                n += len(b.text) - len(lstripped)
                b.text = lstripped
            else:
                break
        i += 1
    return n

def ensure_kinsoku(doc):
    """docDefaults 注入 kinsoku/overflowPunct/autoSpaceDE/DN（幂等，保证 pPr 子元素顺序）"""
    styles_el = doc.styles.element
    dd = styles_el.find(qn('w:docDefaults'))
    if dd is None:
        return False
    pprd = dd.find(qn('w:pPrDefault'))
    if pprd is None:
        return False
    ppr = pprd.find(qn('w:pPr'))
    if ppr is None:
        return False
    tags = ('w:kinsoku', 'w:overflowPunct', 'w:autoSpaceDE', 'w:autoSpaceDN')
    existing = {t: ppr.find(qn(t)) for t in tags}
    if all(e is not None for e in existing.values()):
        return False
    for e in existing.values():
        if e is not None:
            ppr.remove(e)
    for idx, t in enumerate(tags):
        el = OxmlElement(t)
        el.set(qn('w:val'), '1')
        ppr.insert(idx, el)
    return True

def iter_all_paragraphs(doc):
    for p in doc.paragraphs:
        yield p
    for tb in doc.tables:
        for row in tb.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    yield p

def main():
    if len(sys.argv) < 2:
        print('用法: python fix_docx_spaces.py <file.docx> [--dry-run]')
        sys.exit(1)
    path = sys.argv[1]
    dry = '--dry-run' in sys.argv
    doc = Document(path)
    total = 0
    for p in iter_all_paragraphs(doc):
        total += fix_runs(p.runs)
    k = ensure_kinsoku(doc)
    if not dry:
        doc.save(path)
    print(f'清理空格 {total} 处 | kinsoku 注入: {"本次注入" if k else "已存在，跳过"} | {"dry-run 未保存" if dry else "已保存: " + path}')

if __name__ == '__main__':
    main()
