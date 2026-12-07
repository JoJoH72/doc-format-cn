# -*- coding: utf-8 -*-
"""中文文档排版整理（确定性规则实现）——只动排版，不改内容（AI 免责声明除外，属明确规则）。

用法（文本 / Markdown）:
    python format_cn.py input.txt                 # 输出到屏幕
    python format_cn.py input.txt -o output.txt   # 输出到文件
    python format_cn.py < input.txt > output.txt  # 管道

用法（Word 文档 .docx）:
    python format_cn.py input.docx                 # 原地整理（清洗+缩进+对齐+表格美化+删免责）
    python format_cn.py input.docx -o output.docx  # 输出到新文件
    python format_cn.py input.docx --no-indent     # 只清洗文本+表格，不动段落缩进
    python format_cn.py input.docx --no-clean      # 只设缩进/对齐，不清洗文本
    python format_cn.py input.docx --no-table      # 不美化表格

规则:
    1. 删除中文与（中文 / 英文 / 数字 / 符号）之间的空格；英文单词内部空格保留
    2. 直引号 / 弯引号 → 中文全角引号（成对，前后不留空格）；英文撇号 it's 保留
    3. 中文语境标点全角化（, ; : ? ! . ( )）；英文/数字内部标点保留（3.14 / 1,000 / C++）
    4. 省略号统一为 "……"
    5. 全角数字字母转半角
    6. 行首行尾空白、多余空行清理；全角空格删除
    7. 代码块（``` 包裹）与行内代码（`...`）原样保留
    8. 删除 AI 免责声明（"（注：部分内容可能由 AI 生成）" 等）
    9. Word 正文段落：首行缩进 2 字符 + 两端对齐（标题 / 列表不缩进）
   10. Word 表格美化：表头强制居中（黑底白字粗体）；列内 ≤4 字居中、≥5 字左对齐
"""
import re
import sys

CJK = '一-鿿㐀-䶿'
CJK_PUNC = '　-〿＀-￯—‘’“”'
LATIN = 'A-Za-z0-9'
FULL_MAP = {',': '，', ';': '；', ':': '：', '?': '？', '!': '！'}
QUOTE_CHARS = '“”‘’"\''

# AI 免责声明（删除）
DISCLAIMER_PATTERNS = [
    r'[\|｜]?\s*[（(]\s*注\s*[:：][^（）()]*?(?:AI|人工智能)[^（）()]*?[）)]',     # （注：…AI…）
    r'[\|｜]?\s*[（(][^（）()]*?(?:由\s*)?(?:AI|人工智能)\s*生成[^（）()]*?[）)]',  # （…由AI生成）
    r'[\|｜\s]*注\s*[:：][^\n]*?(?:AI|人工智能)[^\n]*',                           # 注：…AI…（整行）
    r'[\|｜]?\s*[（(]\s*(?:以上|本文档|本回答|本内容|此内容)[^（）()]*?(?:AI|人工智能)[^（）()]*?[）)]',
]


def is_latin(ch):
    return bool(ch) and bool(re.match(r'[' + LATIN + r']', ch))


def _fullwidth_to_half(s):
    return re.sub(r'[０-９Ａ-Ｚａ-ｚ]', lambda m: chr(ord(m.group(0)) - 0xFEE0), s)


def _strip_disclaimer(s):
    """删除 AI 免责声明子串。"""
    for pat in DISCLAIMER_PATTERNS:
        s = re.sub(pat, '', s)
    return s


def convert_quotes(s):
    s = s.replace('“', '\x01').replace('”', '\x01')
    s = s.replace('‘', '\x02').replace('’', '\x02')
    out = []
    dq_open = sq_open = True
    n = len(s)
    for i, c in enumerate(s):
        if c == '\x01' or c == '"':
            out.append('“' if dq_open else '”')
            dq_open = not dq_open
        elif c == '\x02':
            out.append('‘' if sq_open else '’')
            sq_open = not sq_open
        elif c == "'":
            prev = s[i - 1] if i > 0 else ''
            nxt = s[i + 1] if i + 1 < n else ''
            out.append("'" if (is_latin(prev) and is_latin(nxt)) else ('‘' if sq_open else '’'))
            if not (is_latin(prev) and is_latin(nxt)):
                sq_open = not sq_open
        else:
            out.append(c)
    return ''.join(out)


def _remove_spaces(s):
    s = re.sub(r'(?<=[' + CJK + r']) +', '', s)
    s = re.sub(r' +(?=[' + CJK + r'])', '', s)
    s = re.sub(r'(?<=[' + re.escape(QUOTE_CHARS) + r']) +', '', s)
    s = re.sub(r' +(?=[' + re.escape(QUOTE_CHARS) + r'])', '', s)
    return s


def _fullwidth_punct(s):
    s = re.sub(r'([' + CJK + CJK_PUNC + r'])([,;:?!])',
               lambda m: m.group(1) + FULL_MAP[m.group(2)], s)
    s = re.sub(r'([,;:?!])([' + CJK + CJK_PUNC + r'])',
               lambda m: FULL_MAP[m.group(1)] + m.group(2), s)
    s = re.sub(r'([' + CJK + CJK_PUNC + r'])\.', r'\1。', s)
    # 点 → 。：仅当点“前面不是数字”时全角化，避免把列表序号点 1. 2. 也变成句号（数字.数字 为小数，本就不匹配）
    s = re.sub(r'(?<!\d)\.([' + CJK + CJK_PUNC + r'])', r'。\1', s)
    s = re.sub(r'\((?=[' + CJK + CJK_PUNC + r'])', '（', s)
    s = re.sub(r'(?<=[' + CJK + CJK_PUNC + r'])\)', '）', s)
    return s


def clean_text(s, protect_inline_code=True):
    """核心字符级清洗（不做 strip，run 安全）。"""
    s = s.replace('　', ' ')
    s = _fullwidth_to_half(s)
    s = re.sub(r'\.{3,}', '……', s)
    s = re.sub(r'…+', '……', s)
    placeholders = {}
    if protect_inline_code:
        def _stash(m):
            key = '\x7f%d\x7f' % len(placeholders)
            placeholders[key] = m.group(0)
            return key
        s = re.sub(r'`[^`]*`', _stash, s)
    s = convert_quotes(s)
    s = _remove_spaces(s)
    s = _fullwidth_punct(s)
    for k, v in placeholders.items():
        s = s.replace(k, v)
    return s


def format_line(line):
    line = clean_text(line, protect_inline_code=True)
    line = _strip_disclaimer(line)
    line = re.sub(r' {2,}', ' ', line)
    return line.strip()


def format_text(text):
    text = text.replace('\r\n', '\n').replace('\r', '\n').replace('﻿', '')
    lines = text.split('\n')
    out, in_code, fence = [], False, ''
    for line in lines:
        s = line.strip()
        if s.startswith('```') or s.startswith('~~~'):
            cur = s[:3]
            if in_code and cur == fence:
                in_code, fence = False, ''
            elif not in_code:
                in_code, fence = True, cur
        if in_code:
            out.append(line)
            continue
        formatted = format_line(line)
        if s and not formatted:          # 原有内容、清洗后变空（纯免责声明）→ 丢弃
            continue
        out.append(formatted)
    text = '\n'.join(out)
    return re.sub(r'\n{3,}', '\n\n', text)


# ---------------- Word (.docx) ----------------

def _set_first_line_indent_chars(paragraph, chars=2):
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
    pPr = paragraph._p.get_or_add_pPr()
    for ind in pPr.findall(qn('w:ind')):
        pPr.remove(ind)
    ind = OxmlElement('w:ind')
    ind.set(qn('w:firstLineChars'), str(int(chars * 100)))
    ind.set(qn('w:firstLine'), str(int(chars * 210)))
    pPr.append(ind)


def _set_run_font(run, cn_font='宋体', size_pt=None, bold=None):
    """设置 run 字体（含东亚字体）、字号、粗体。"""
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
    from docx.shared import Pt
    if size_pt is not None:
        run.font.size = Pt(size_pt)
    if bold is not None:
        run.font.bold = bold
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = OxmlElement('w:rFonts'); rPr.append(rFonts)
    for attr in ('w:ascii', 'w:hAnsi', 'w:eastAsia', 'w:cs'):
        rFonts.set(qn(attr), cn_font)


def _style_title(p, font='宋体', size_pt=22, bold=True, center=True):
    """主标题格式：宋体加粗、二号(22pt)、居中（GB/T 9704 公文标题规范）。"""
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    if center:
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for run in p.runs:
        _set_run_font(run, font, size_pt, bold)


def _is_heading_paragraph(p, is_first=False):
    """是否为标题/标题段（不缩进）。is_first=文档首个非空段（大标题）。"""
    if is_first:
        return True
    style = (p.style.name or '').lower() if p.style else ''
    if style.startswith('heading') or style in ('title', '标题', 'subtitle'):
        return True
    text = p.text.strip()
    if re.match(r'^[^一-鿿\w]*[一二三四五六七八九十百千]+[、.．]', text):        # 一、二、
        return True
    if re.match(r'^第[一二三四五六七八九十百千\d]+[章节部分篇课层段步条]', text):  # 第一章/第一层
        return True
    if re.match(r'^\d+[、.．](?!\d)', text):                                # 1. / 1、（序号点后非数字；无空格亦算，空格已被清洗删除）
        return True
    return False


def _is_body_paragraph(p, is_first=False):
    if not p.text.strip():
        return False
    if _is_heading_paragraph(p, is_first):
        return False
    style = (p.style.name or '').lower() if p.style else ''
    if 'list' in style or '列表' in style:
        return False
    return True


def _trim_run_boundaries(p):
    runs = [r for r in p.runs if r.text]
    edge = '[' + CJK + '“”‘’]'
    for i in range(len(runs) - 1):
        a, b = runs[i].text, runs[i + 1].text
        if b[0] in ' \t' and re.match(edge, a[-1]):
            runs[i + 1].text = b.lstrip(' \t')
            b = runs[i + 1].text
            if not b:
                continue
        if a[-1] in ' \t' and re.match(edge, b[0]):
            runs[i].text = a.rstrip(' \t')


def _shade_cell(cell, hexcolor):
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
    tcPr = cell._tc.get_or_add_tcPr()
    for shd in tcPr.findall(qn('w:shd')):
        tcPr.remove(shd)
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), hexcolor)
    tcPr.append(shd)


def _set_cell_margins(table, lr=72, tb=80):
    """单元格内边距（dxa=1/20pt）。上下 80≈1.4mm，表头黑底时留出足够呼吸空间。"""
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
    tblPr = table._tbl.tblPr
    mar = tblPr.find(qn('w:tblCellMar'))
    if mar is None:
        mar = OxmlElement('w:tblCellMar'); tblPr.append(mar)
    for side, val in (('top', tb), ('left', lr), ('bottom', tb), ('right', lr)):
        e = mar.find(qn('w:' + side))
        if e is None:
            e = OxmlElement('w:' + side); mar.append(e)
        e.set(qn('w:w'), str(val)); e.set(qn('w:type'), 'dxa')


def _set_col_widths(table, doc):
    """按各列内容长度比例分配列宽；短列保底（约4字宽）防换行。"""
    from docx.shared import Emu
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
    try:
        sec = doc.sections[0]
        total = sec.page_width - sec.left_margin - sec.right_margin
    except Exception:
        total = 5760000                       # 兜底 ≈ A4 可用宽
    nrows, ncols = len(table.rows), len(table.columns)
    if ncols == 0:
        return
    import math
    header_lens, body_max, lens = [], [], []
    for c in range(ncols):
        hlen, blens = 1, []
        for r in range(nrows):
            try:
                tl = len(table.cell(r, c).text.strip())
            except Exception:
                tl = 0
            if r == 0:
                hlen = max(tl, 1)
            else:
                blens.append(tl)
        bmax = max(blens) if blens else 1
        header_lens.append(hlen)
        body_max.append(bmax)
        lens.append(max(hlen, bmax, 2))
    char_w = int(total / 42)                       # 每字宽估算（约42字/行）
    bold_w = int(char_w * 1.5)                     # 粗体字宽估算
    margin2 = 91440                                # 两侧0.05″边距 EMU
    # 每列地板：保证表头(粗体)不换行；短正文(≤6字)也保证正文不换行
    floors, short = [], []
    for i in range(ncols):
        need = bold_w * header_lens[i] + margin2
        is_short = body_max[i] <= 6
        if is_short:
            need = max(need, bold_w * body_max[i] + margin2)
        floors.append(max(need, char_w * 3 + margin2))
        short.append(is_short)
    if sum(floors) > total:                        # 地板总和超总宽：等比缩（极端情况）
        scale = total / sum(floors)
        widths = [max(int(f * scale), char_w * 2 + margin2) for f in floors]
    else:
        remaining = total - sum(floors)            # 剩余宽度只分给长内容列，短列保持最窄
        long_idx = [i for i in range(ncols) if not short[i]]
        lw = sum(math.sqrt(lens[i]) for i in long_idx) or 1
        widths = [0] * ncols
        for i in range(ncols):
            if short[i]:
                widths[i] = floors[i]
            else:
                widths[i] = int(floors[i] + remaining * math.sqrt(lens[i]) / lw)
    widths[-1] += total - sum(widths)              # 修正舍入，凑齐总宽
    # 固定布局 + 锁表宽100%（防 Word 自动重算列宽）
    tblPr = table._tbl.tblPr
    layout = tblPr.find(qn('w:tblLayout'))
    if layout is None:
        layout = OxmlElement('w:tblLayout'); tblPr.append(layout)
    layout.set(qn('w:type'), 'fixed')
    tblW = tblPr.find(qn('w:tblW'))
    if tblW is None:
        tblW = OxmlElement('w:tblW'); tblPr.append(tblW)
    tblW.set(qn('w:type'), 'pct'); tblW.set(qn('w:w'), '5000')
    try:
        table.allow_autofit = False
    except Exception:
        pass
    for i, col in enumerate(table.columns):
        try:
            col.width = Emu(widths[i])
        except Exception:
            pass
    for row in table.rows:
        for i, cell in enumerate(row.cells):
            if i < len(widths):
                try:
                    cell.width = Emu(widths[i])
                except Exception:
                    pass


def _style_table(table, short_max, doc):
    """表头强制居中（黑底白字粗体）；数据列按列内最大字数：≤short_max 居中，>short_max 左对齐；列宽按内容比例。"""
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import RGBColor, Pt
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
    from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
    nrows, ncols = len(table.rows), len(table.columns)
    if nrows == 0:
        return
    try:
        # 直接通过 XML 加表格边框，不用 Table Grid 样式（样式会重置单元格字体）
        tblPr = table._tbl.tblPr
        # 先删掉已有的 tblBorders（如果有）
        for old_borders in tblPr.findall(qn('w:tblBorders')):
            tblPr.remove(old_borders)
        borders = OxmlElement('w:tblBorders')
        for side in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
            el = OxmlElement('w:' + side)
            el.set(qn('w:val'), 'single')
            el.set(qn('w:sz'), '4')
            el.set(qn('w:space'), '0')
            el.set(qn('w:color'), '000000')
            borders.append(el)
        tblPr.insert(0, borders)
    except Exception:
        pass
    # 清洗单元格文本
    for row in table.rows:
        for cell in row.cells:
            for p in cell.paragraphs:
                for run in p.runs:
                    if run.text:
                        run.text = clean_text(run.text, protect_inline_code=False)
    # 逐单元格判定对齐：短字居中，长字左对齐（不再按整列一刀切）
    WHITE = RGBColor(0xFF, 0xFF, 0xFF)
    for r, row in enumerate(table.rows):
        for c, cell in enumerate(row.cells):
            # 清除单元格自身的内边距（让 table 级别的 tblCellMar 生效）
            tcPr = cell._tc.get_or_add_tcPr()
            for mar in tcPr.findall(qn('w:tcMar')):
                tcPr.remove(mar)
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER   # 垂直居中
            if r == 0:
                align = WD_ALIGN_PARAGRAPH.CENTER  # 表头始终居中
            else:
                txt = cell.text.strip()
                align = WD_ALIGN_PARAGRAPH.CENTER if len(txt) <= short_max else WD_ALIGN_PARAGRAPH.LEFT
            for p in cell.paragraphs:
                p.alignment = align
                p.alignment = align
                # 单倍行距 + 清除段间距：1.5 行距会导致文字偏上，视觉上不居中
                p.paragraph_format.line_spacing = 1.0
                p.paragraph_format.space_before = Pt(0)
                p.paragraph_format.space_after = Pt(0)
                for run in p.runs:
                    _set_run_font(run, cn_font='微软雅黑')
                    if r == 0:
                        run.font.bold = True
                        run.font.color.rgb = WHITE
            if r == 0:
                _shade_cell(cell, '000000')
    _set_cell_margins(table)
    _set_col_widths(table, doc)


def format_docx(path, out_path=None, clean=True, indent=True, justify=True,
                table=True, table_short_max=4, title_style=True,
                title_font='微软雅黑', title_size=22, title_bold=True):
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    doc = Document(path)
    to_remove = []
    first_seen = False
    for p in doc.paragraphs:
        is_first = False
        if p.text.strip() and not first_seen:
            first_seen = True
            is_first = True
        if clean and p.runs:
            for run in p.runs:
                if run.text:
                    run.text = clean_text(run.text, protect_inline_code=False)
            _trim_run_boundaries(p)
        # 免责声明：整段清空 → 删段；否则逐 run 清残留
        if p.text.strip() and not _strip_disclaimer(p.text).strip():
            to_remove.append(p)
            continue
        elif clean:
            for run in p.runs:
                if run.text:
                    run.text = _strip_disclaimer(run.text)
        if _is_body_paragraph(p, is_first):
            if indent:
                _set_first_line_indent_chars(p, 2)
            if justify:
                p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        elif is_first and title_style:
            _style_title(p, title_font, title_size, title_bold)   # 主标题：宋体加粗二号居中
        # 全文强制微软雅黑——给每个 run 显式设置东亚字体，防止从样式继承 fallback 到 MS Gothic
        for run in p.runs:
            if run.text.strip():
                _set_run_font(run, cn_font='微软雅黑')
    for p in to_remove:
        p._element.getparent().remove(p._element)
    if clean and table:
        for t in doc.tables:
            _style_table(t, table_short_max, doc)
    doc.save(out_path or path)
    return doc


def main():
    argv = sys.argv[1:]
    if not argv:
        sys.stdout.write(format_text(sys.stdin.read()))
        return
    src = argv[0]
    out = argv[argv.index('-o') + 1] if '-o' in argv else None
    flags = set(argv)
    if src.lower().endswith('.docx'):
        format_docx(src, out_path=out,
                    clean=('--no-clean' not in flags),
                    indent=('--no-indent' not in flags),
                    table=('--no-table' not in flags),
                    title_style=('--no-title' not in flags))
        print('已整理 Word: %s' % (out or src))
    else:
        with open(src, encoding='utf-8') as f:
            result = format_text(f.read())
        if out:
            with open(out, 'w', encoding='utf-8') as f:
                f.write(result)
            print('已整理文本: %s' % out)
        else:
            sys.stdout.write(result)


if __name__ == '__main__':
    main()
