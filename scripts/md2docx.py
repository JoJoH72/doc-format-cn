# -*- coding: utf-8 -*-
"""
md2docx.py — Markdown → 规范 Word 文档转换器（docx-formatter skill 核心资产）

用法：
    <python> md2docx.py <src.md> <dst.docx>
    建议使用: C:/Users/JoJo/.workbuddy/binaries/python/envs/default/Scripts/python.exe

支持的 Markdown 语法：
    # 主标题（文档第一个）/ 篇标题（居中黑体）  ## 一级标题  ### 二级标题
    **加粗行独立成行且不含"表N/图N"→ 视为副标题行
    **表N xxx** / 裸行 表N　xxx 独立成行 → 表名（顶格居中，黑体加粗；裸行可不加加粗星号）
    **图N xxx** / 裸行 图N　xxx 独立成行 → 图题（顶格居中，宋体 9pt，图片下方）
    | 表格 | ... |  → Table Grid 智能表格（见下）
    > 引用块  |  - 列表  |  - [ ] 复选框  |  --- 分隔线（忽略）  |  *斜体*

排版口径（唯一事实来源，改动须同步用户级记忆）：
- 页面：A4，边距 上下 2.54cm / 左右 3.18cm；页脚居中页码
- 主标题：黑体 16pt 加粗 居中；副题行：宋体 10.5pt 灰色 居中
- 篇标题(#)：黑体 15pt，段前 12pt 段后 6pt，居中
- 一级标题(##)：黑体 14pt，段前 12pt 段后 6pt
- 二级标题(###)：黑体 12pt，段前 10pt 段后 4pt
- 正文：宋体 10.5pt，两端对齐(JUSTIFY)，首行缩进 2 字符，1.5 倍行距，段后 3pt
- 列表项：左缩进 0.74cm 悬挂 0.74cm，无首行缩进，1.5 倍行距，段后 3pt
- 复选框列表：□ 前缀，同上缩进
- 引用块：宋体 10.5pt 灰色(#595959)，左右缩进 0.74cm
- 表名：黑体 10.5pt 加粗 顶格居中【无任何缩进，w:ind 节点不存在——居中段落带首行缩进
  会整体偏右，2026-11-09 用户实测纠正】，段前 6pt 段后 3pt，keep_with_next（与表格同页）
- 图题：宋体 9pt 顶格居中（无任何缩进），位于图片下方
- 表格：Table Grid；表头加粗 + 浅灰底纹(#F0F0F0)；单元格宋体 9pt
- 表格列宽：【按内容动态分配】短列（如"序号"）仅占表头单行所需最小宽度，
  长内容列按内容长度权重获取剩余空间；编号列压至最窄；固定布局(fixed)；
  表头与短值(≤5全角字)保证单行不折行
- 表格数字对齐：【整列数字】短数字（≤3位，如序号、小计数）整列居中；
  长数字（≥4位，如金额、大数值）整列右对齐；表头与该列数据同对齐
- 表格单元格：【垂直居中】内容在行高内居中（vAlign=center），非顶部对齐
- 空格规范：【中英数间无空格】中文与英文/数字之间不加空格（如"FDE需求""2026年"），
  标题/正文/表格/文件名全适用，读取 md 后自动清理；英文词组内部空格保留
- 中文标点：ASCII 直引号(")自动成对转中文引号（“”）；docDefaults 启用
  kinsoku/overflowPunct/autoSpaceDE、DN——中文标点不落行首/行尾（2026-10-14 修复）
- 页脚：居中页码
"""
import re
import copy
import sys
import io
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')

from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

if len(sys.argv) >= 3:
    SRC, DST = sys.argv[1], sys.argv[2]
else:
    print("用法: python md2docx.py <src.md> <dst.docx>")
    sys.exit(1)

# ---------- 工具函数 ----------

def set_run_font(run, cn_font="宋体", en_font="Times New Roman", size=10.5,
                 bold=None, italic=None, color=None):
    run.font.name = en_font
    run._element.rPr.rFonts.set(qn('w:eastAsia'), cn_font)
    run.font.size = Pt(size)
    if bold is not None:
        run.font.bold = bold
    if italic is not None:
        run.font.italic = italic
    if color:
        run.font.color.rgb = RGBColor.from_string(color)

def add_runs(paragraph, text, cn_font="宋体", en_font="Times New Roman", size=10.5, color=None):
    """解析行内 **加粗** 与 *斜体*"""
    parts = re.split(r'(\*\*.+?\*\*|\*[^*]+?\*)', text)
    for part in parts:
        if not part:
            continue
        if part.startswith('**') and part.endswith('**'):
            run = paragraph.add_run(part[2:-2])
            set_run_font(run, cn_font, en_font, size, bold=True, color=color)
        elif part.startswith('*') and part.endswith('*') and len(part) > 2:
            run = paragraph.add_run(part[1:-1])
            set_run_font(run, cn_font, en_font, size, italic=True, color=color)
        else:
            run = paragraph.add_run(part)
            set_run_font(run, cn_font, en_font, size, color=color)

def set_first_line_chars(paragraph, chars=200):
    """设置字符单位的首行缩进（Word 显示为 '2 字符'）"""
    pPr = paragraph._p.get_or_add_pPr()
    ind = pPr.get_or_add_ind()
    ind.set(qn('w:firstLineChars'), str(chars))
    ind.set(qn('w:firstLine'), '420')  # 后备值 420 twips = 21pt

def body_paragraph(doc, align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_indent=True,
                   left_indent=None, hanging=None, space_after=3.0):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.alignment = align
    pf.line_spacing = 1.5
    pf.space_after = Pt(space_after)
    pf.space_before = Pt(0)
    if first_indent:
        set_first_line_chars(p, 200)
    if left_indent is not None:
        pf.left_indent = Cm(left_indent)
    if hanging is not None:
        pf.first_line_indent = Cm(-hanging) if hanging else None
    return p

def caption_paragraph(doc, text, kind='table'):
    """表名/图名段落：顶格居中，显式保证无任何缩进（w:ind 节点不存在）。
    口径（document-standard.md 一）：表名黑体 10.5pt 加粗、段前 6pt 段后 3pt、
    keep_with_next 与表格同页；图题宋体 9pt 不加粗、位于图片下方。
    2026-11-09 修复：裸行「表N　名称」此前不识别，走了正文分支（首行缩进+两端对齐）；
    居中段落带首行缩进会让文字整体偏右、前面看似空两格（用户实测纠正）。
    防御：即使 pPr 已有 w:ind 也整节点删除——firstLineChars 优先级高于 firstLine，
    只置 0 无效（与 add_images 图片段清理同源教训）。"""
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf.line_spacing = 1.5
    pf.first_line_indent = None
    if kind == 'table':
        pf.space_before = Pt(6)   # 2026-11-09 修：原代码 8pt，与标准不一致，同步为 6pt
        pf.space_after = Pt(3)
        pf.keep_with_next = True  # 表名与表格同页（document-standard 三）
        font, size, bold, en = '黑体', 10.5, True, 'Arial'
    else:
        pf.space_before = Pt(3)
        pf.space_after = Pt(3)
        font, size, bold, en = '宋体', 9, None, 'Times New Roman'
    # 防御式清缩进：整节点删除可能存在的 w:ind（含 firstLineChars/firstLine/left 等）
    pPr = p._p.pPr
    if pPr is not None:
        ind = pPr.find(qn('w:ind'))
        if ind is not None:
            pPr.remove(ind)
    text = text.strip().replace('**', '')  # 剥掉可能存在的加粗星号再写 run
    run = p.add_run(text)
    set_run_font(run, cn_font=font, en_font=en, size=size, bold=bold)
    return p

def set_cell_shading(cell, color_hex):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), color_hex)
    tcPr.append(shd)

def set_cell_vertical_center(cell):
    """单元格内容垂直居中（行高内居中显示）"""
    tcPr = cell._tc.get_or_add_tcPr()
    el = tcPr.find(qn('w:vAlign'))
    if el is None:
        el = OxmlElement('w:vAlign')
        tcPr.append(el)
    el.set(qn('w:val'), 'center')

def set_table_width_pct(table, pct=5000):
    tblPr = table._tbl.tblPr
    tblW = OxmlElement('w:tblW')
    tblW.set(qn('w:w'), str(pct))
    tblW.set(qn('w:type'), 'pct')
    tblPr.append(tblW)

def set_repeat_header(row):
    """表头行跨页重复"""
    trPr = row._tr.get_or_add_trPr()
    tblHeader = OxmlElement('w:tblHeader')
    tblHeader.set(qn('w:val'), 'true')
    trPr.append(tblHeader)

def set_cant_split(row):
    """行内容禁止跨页断行"""
    trPr = row._tr.get_or_add_trPr()
    cantSplit = OxmlElement('w:cantSplit')
    trPr.append(cantSplit)

# ---------- 空格自动清理（统一标准③） ----------

def clean_cjk_spaces(text):
    """中文与英文/数字之间的空格自动清理。
    规则：汉字↔英数边界空格删除；加粗标记跨边界空格删除；
    间隔号"·"与破折号"——"两侧空格删除；英文词组内部空格保留。"""
    CJK = r'[\u4e00-\u9fff\u3400-\u4dbf]'
    CN = r'[\u4e00-\u9fff\u3400-\u4dbf\u3000-\u303f\uff01-\uff5e\u2018\u2019\u201c\u201d\u2026]'
    # 2026-11-06 修：全角空格(u3000)是表名「表N　名称」的分隔符，移出中英边界清理（此前被吞，实测表1　X→表1X）
    SP = r'[ 	 ]+'
    # 2026-11-09 修：行首「表N/图N 名称」的半角分隔空格统一规范为全角空格，不参与
    # 中英边界清理——否则"表1 名称"被清成"表1名称"，表名/图名行就无法识别
    text = re.sub(rf'(?m)^((?:\*\*)?(?:表|图)\d+){SP}(?={CN})', r'\1　', text)
    text = re.sub(rf'({CJK}){SP}([A-Za-z0-9])', r'\1\2', text)
    text = re.sub(rf'([A-Za-z0-9]){SP}({CJK})', r'\1\2', text)
    text = re.sub(rf'{SP}·{SP}', '·', text)
    text = re.sub(rf'{SP}——{SP}', '——', text)
    text = re.sub(rf'(?<={CN})\*\*{SP}(?=[^\s*])', '**', text)
    text = re.sub(rf'(?<={CN}){SP}(?=\*\*[^*])', '', text)
    text = re.sub(rf'(?<={CN})\*\*{SP}\*\*(?=[^\s*])', '****', text)
    text = re.sub(rf'(?<=[A-Za-z0-9])\*\*{SP}(?=[\u4e00-\u9fff])', '**', text)
    return text

# ---------- 智能列宽分配 ----------

def visual_len(s):
    """视觉宽度（半角单位）：中文及全角字符计 2，其余计 1"""
    n = 0
    for ch in s:
        o = ord(ch)
        if o >= 0x2E80 or o in (0x2014, 0x2018, 0x2019, 0x201C, 0x201D, 0x2026):
            n += 2
        else:
            n += 1
    return n

def compute_col_widths(data, total_cm=14.6):
    """按内容长度动态分配列宽（含表头行）。
    规则：短列（表头/短值）仅占单行所需最小宽度；长内容列按权重获取剩余空间；
    第一列若为编号列则压至最窄。"""
    ncols = max(len(r) for r in data)
    stats_cols = []
    for ci in range(ncols):
        header = data[0][ci] if ci < len(data[0]) else ''
        body = [r[ci] for r in data[1:] if ci < len(r) and r[ci].strip()]
        h = visual_len(header)
        b_lens = [visual_len(c) for c in body] or [0]
        stats_cols.append({'header': h,
                           'avg': sum(b_lens) / len(b_lens),
                           'max': max(b_lens)})

    UNIT = 0.165   # cm / 半角单位（9pt 字号）
    PAD = 0.46     # cm，单元格左右内边距合计

    # 最小宽度：表头单行 + 短内容值（≤10 半角单位即5个全角字）单行
    min_w = []
    for s in stats_cols:
        short_req = min(s['max'], 10)
        base = max(s['header'], short_req, 4)
        min_w.append(base * UNIT + PAD)

    # 第一列编号列判定：表头短 且 内容均为短编号
    first_body = [r[0] for r in data[1:] if len(r) > 0 and r[0].strip()]
    is_index = bool(first_body) and stats_cols[0]['header'] <= 4 \
        and all(visual_len(c) <= 6 for c in first_body)

    # 权重：典型内容长度（允许长内容换行折半计）
    weights = []
    for i, s in enumerate(stats_cols):
        if i == 0 and is_index:
            weights.append(0.4)
            continue
        need = max(s['avg'] * 0.55 + s['max'] * 0.45, s['header'] * 1.25)
        weights.append(max(need, 3.0))

    total_min = sum(min_w)
    if total_min >= total_cm:
        scale = total_cm / total_min
        widths = [w * scale for w in min_w]
    else:
        free = total_cm - total_min
        wsum = sum(weights)
        widths = [min_w[i] + free * weights[i] / wsum for i in range(ncols)]
        # 单列上限 72%：超限列截断，释放空间按权重回补其他列（迭代至稳定）
        cap = total_cm * 0.72
        for _ in range(4):
            over_idx = [i for i in range(ncols) if widths[i] > cap + 1e-9]
            if not over_idx:
                break
            released = sum(widths[i] - cap for i in over_idx)
            for i in over_idx:
                widths[i] = cap
            room = [i for i in range(ncols) if i not in over_idx]
            room_wsum = sum(weights[i] for i in room)
            if not room or room_wsum <= 0:
                break
            for i in room:
                widths[i] += released * weights[i] / room_wsum

    return [round(w, 2) for w in widths]

def apply_table_widths(table, widths_cm):
    """应用固定布局与列宽（同步 tblGrid 与每个单元格 tcW）"""
    tbl = table._tbl
    tblPr = tbl.tblPr
    for tag in ('w:tblW', 'w:tblLayout'):
        el = tblPr.find(qn(tag))
        if el is not None:
            tblPr.remove(el)
    layout = OxmlElement('w:tblLayout')
    layout.set(qn('w:type'), 'fixed')
    tblPr.append(layout)
    total_tw = int(round(sum(widths_cm) * 567))
    tblW = OxmlElement('w:tblW')
    tblW.set(qn('w:w'), str(total_tw))
    tblW.set(qn('w:type'), 'dxa')
    tblPr.append(tblW)
    grid = tbl.find(qn('w:tblGrid'))
    if grid is not None:
        cols = grid.findall(qn('w:gridCol'))
        for gc, w in zip(cols, widths_cm):
            gc.set(qn('w:w'), str(int(round(w * 567))))
    table.autofit = False
    for ci, w in enumerate(widths_cm):
        for cell in table.columns[ci].cells:
            cell.width = Cm(w)

def disp_width(s):
    """估算显示宽度：全角字符记1，ASCII记0.5（用于单元格对齐判定）。"""
    return sum(1 if ord(ch) > 127 else 0.5 for ch in s)

def numeric_col_align(data):
    """数字列对齐判定：整列内容均为数字时，短数字（≤3位）居中、长数字（≥4位）右对齐。
    data 为含表头的二维列表；返回 {列索引: 'center'|'right'}。"""
    ncols = max(len(r) for r in data)
    result = {}
    for ci in range(ncols):
        body = [r[ci].strip() for r in data[1:] if ci < len(r) and r[ci].strip()]
        if not body:
            continue
        nums, ok = [], True
        for c in body:
            s = c.replace(',', '').replace('%', '').replace(' ', '')
            try:
                float(s)
                nums.append(s)
            except ValueError:
                ok = False
                break
        if ok and nums:
            maxlen = max(len(n) for n in nums)
            result[ci] = 'center' if maxlen <= 3 else 'right'
    return result

def normalize_ascii_quotes(line):
    """ASCII 直引号成对转中文引号（每行重置配对）。
    防止英文引号不受中文避头规则保护、被断到行首（2026-10-14 修复）。"""
    out = []
    open_q = True
    for ch in line:
        if ch == '"':
            out.append('“' if open_q else '”')
            open_q = not open_q
        else:
            out.append(ch)
    return ''.join(out)

# ---------- 文档初始化 ----------

doc = Document()
doc.core_properties.title = "FDE 文档"
doc.core_properties.author = "FDE 项目组"

# 页面设置
sec = doc.sections[0]
sec.page_width, sec.page_height = Cm(21.0), Cm(29.7)
sec.top_margin = sec.bottom_margin = Cm(2.54)
sec.left_margin = sec.right_margin = Cm(3.18)

# 默认样式兜底
normal = doc.styles['Normal']
normal.font.name = 'Times New Roman'
normal.font.size = Pt(10.5)
normal._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')

# 中文版式兜底（2026-10-14）：首尾字符控制，中文标点不得落行首/行尾
_pPr = doc.styles.element.find(qn('w:docDefaults')).find(qn('w:pPrDefault')).find(qn('w:pPr'))
_spacing = _pPr.find(qn('w:spacing'))
for _tag in ('kinsoku', 'overflowPunct', 'autoSpaceDE', 'autoSpaceDN'):
    if _pPr.find(qn('w:' + _tag)) is None:
        _el = OxmlElement('w:' + _tag)
        _el.set(qn('w:val'), '1')
        if _spacing is not None:
            _spacing.addprevious(_el)
        else:
            _pPr.append(_el)

# 页脚页码
footer_p = sec.footer.paragraphs[0]
footer_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = footer_p.add_run()
fld1 = OxmlElement('w:fldChar'); fld1.set(qn('w:fldCharType'), 'begin')
instr = OxmlElement('w:instrText'); instr.set(qn('xml:space'), 'preserve'); instr.text = ' PAGE '
fld2 = OxmlElement('w:fldChar'); fld2.set(qn('w:fldCharType'), 'end')
run._r.append(fld1); run._r.append(instr); run._r.append(fld2)
set_run_font(run, size=9, color='808080')

# ---------- 解析 Markdown ----------

with open(SRC, encoding='utf-8') as f:
    raw = f.read()
raw = clean_cjk_spaces(raw)
lines = raw.split('\n')
lines = [normalize_ascii_quotes(l) for l in lines]

# 文档属性标题：取 md 首个 # 标题（2026-10-16）
_first_title = next((l.strip()[2:].strip() for l in lines if l.strip().startswith('# ')), None)
if _first_title:
    doc.core_properties.title = _first_title

i = 0
n = len(lines)
main_title_done = False
stats = {"tables": 0, "paras": 0}

def is_table_line(s):
    return s.strip().startswith('|') and s.strip().endswith('|')

def flush_table(rows):
    """rows: list of list[str]"""
    if not rows:
        return
    stats["tables"] += 1
    # 去掉分隔行（全为 --- : 的行）
    def is_sep(cells):
        joined = ''.join(c.strip() for c in cells)
        return bool(joined) and all(ch in '-: ' for ch in joined)
    data = [r for r in rows if not is_sep(r)]
    if not data:
        return
    ncols = max(len(r) for r in data)
    table = doc.add_table(rows=0, cols=ncols)
    table.style = 'Table Grid'
    for ri, row in enumerate(data):
        trow = table.add_row()
        set_cant_split(trow)
        if ri == 0:
            set_repeat_header(trow)
        cells = trow.cells
        for ci in range(ncols):
            txt = row[ci].strip() if ci < len(row) else ''
            cell = cells[ci]
            set_cell_vertical_center(cell)
            p = cell.paragraphs[0]
            p.paragraph_format.line_spacing = 1.0
            p.paragraph_format.space_after = Pt(1)
            p.paragraph_format.space_before = Pt(1)
            add_runs(p, txt, size=9)
            if ri == 0:
                for r in p.runs:
                    r.font.bold = True
                set_cell_shading(cell, 'F0F0F0')
    # 智能列宽：按内容动态分配（短列窄、长列宽、编号列最窄）
    widths = compute_col_widths(data)
    apply_table_widths(table, widths)
    # 单元格对齐（用户铁律，2026-10-17 明确）：
    #   表头：水平+垂直居中，不允许左对齐；
    #   数据：短内容居中（文本宽度≤列宽70%），长内容左对齐（人类表格审美）；
    #   纯数字列：短数字（≤3位）整列居中、长数字（≥4位）整列右对齐。
    num_align = numeric_col_align(data)
    # 列级对齐（用户 2026-10-17 明确）：以整列最长内容为准，整列统一。
    #   一列里只要有一行长内容，该列所有数据行都左对齐；否则整列居中；
    #   纯数字列短居中、长右对齐；表头始终水平+垂直居中。
    col_align = {}
    for ci in range(ncols):
        if ci >= len(widths):
            continue
        if ci in num_align:
            col_align[ci] = num_align[ci]
            continue
        body = [data[ri][ci].strip() for ri in range(1, len(data))
                if ci < len(data[ri]) and data[ri][ci].strip()]
        if not body:
            col_align[ci] = 'center'
        else:
            max_cm = max(disp_width(t) for t in body) * 0.317  # 9pt 全角字约 0.317cm
            col_align[ci] = 'center' if max_cm <= widths[ci] * 0.70 else 'left'
    for ri, trow in enumerate(table.rows):
        for ci in range(ncols):
            if ci >= len(widths) or ci >= len(trow.cells):
                continue
            para = trow.cells[ci].paragraphs[0]
            if ri == 0:
                para.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
            else:
                mode = col_align.get(ci, 'center')
                para.paragraph_format.alignment = {
                    'center': WD_ALIGN_PARAGRAPH.CENTER,
                    'left': WD_ALIGN_PARAGRAPH.LEFT,
                    'right': WD_ALIGN_PARAGRAPH.RIGHT,
                }[mode]
    # 表格后空段
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.0

while i < n:
    line = lines[i]
    stripped = line.strip()

    # 空行
    if not stripped:
        i += 1
        continue

    # 分隔线
    if stripped == '---':
        i += 1
        continue

    # 主标题（第一个 # ）
    if stripped.startswith('# ') and not main_title_done:
        main_title_done = True
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(6)
        p.paragraph_format.space_after = Pt(6)
        run = p.add_run(stripped[2:])
        set_run_font(run, cn_font="黑体", en_font="Arial", size=16, bold=True)
        i += 1
        continue

    # 篇标题 `# xxx`（非主标题）
    if stripped.startswith('# ') and main_title_done:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(16)
        p.paragraph_format.space_after = Pt(8)
        run = p.add_run(stripped[2:])
        set_run_font(run, cn_font="黑体", en_font="Arial", size=15, bold=True)
        i += 1
        continue

    # 章节标题
    if stripped.startswith('## '):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(12)
        p.paragraph_format.space_after = Pt(6)
        p.paragraph_format.line_spacing = 1.3
        run = p.add_run(stripped[3:])
        set_run_font(run, cn_font="黑体", en_font="Arial", size=14, bold=True)
        i += 1
        continue

    if stripped.startswith('### '):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(10)
        p.paragraph_format.space_after = Pt(4)
        p.paragraph_format.line_spacing = 1.3
        run = p.add_run(stripped[4:])
        set_run_font(run, cn_font="黑体", en_font="Arial", size=12, bold=True)
        i += 1
        continue

    # 副题行（主标题后的第一个独立加粗行，排除表名/图名行）
    if re.match(r'^\*\*.+\*\*$', stripped) and not stats.get('subtitle_done') \
            and not re.match(r'^\*\*[表图]\d', stripped):
        stats['subtitle_done'] = True
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(10)
        inner = stripped[2:-2]
        run = p.add_run(inner)
        set_run_font(run, size=10.5, color='595959')
        i += 1
        continue

    # 表名行（2026-11-09 修复：裸行「表N　名称」此前不识别走正文分支；现加粗与裸行
    # 两种写法均按表名处理。防误伤：裸行须为"表N"后跟全角空格/空格再接标题文字，
    # "表2列出了…"这类序号后无分隔空格的正文句子不命中）
    if re.match(r'^\*\*表\s*\d+.+\*\*$', stripped) or re.match(r'^表\s*\d+\s*[　\s].+$', stripped):
        caption_paragraph(doc, stripped, kind='table')
        i += 1
        continue

    # 图名行（图题在图片下方，宋体 9pt 顶格居中；识别口径同表名行）
    if re.match(r'^\*\*图\s*\d+.+\*\*$', stripped) or re.match(r'^图\s*\d+\s*[　\s].+$', stripped):
        caption_paragraph(doc, stripped, kind='figure')
        i += 1
        continue

    # 表格块
    if is_table_line(stripped):
        rows = []
        while i < n and is_table_line(lines[i].strip()):
            cells = [c.strip() for c in lines[i].strip().strip('|').split('|')]
            rows.append(cells)
            i += 1
        flush_table(rows)
        continue

    # 引用块
    if stripped.startswith('>'):
        quote_lines = []
        while i < n and lines[i].strip().startswith('>'):
            quote_lines.append(lines[i].strip().lstrip('>').strip())
            i += 1
        for ql in quote_lines:
            if not ql:
                continue
            p = body_paragraph(doc, first_indent=False, left_indent=0.74, space_after=2)
            p.paragraph_format.right_indent = Cm(0.74)
            add_runs(p, ql, size=10.5, color='595959')
        continue

    # 复选框列表
    if stripped.startswith('- [ ]') or stripped.startswith('- [x]'):
        text = stripped[5:].strip()
        p = body_paragraph(doc, align=WD_ALIGN_PARAGRAPH.LEFT, first_indent=False,
                           left_indent=0.74, hanging=0.74, space_after=2)
        run = p.add_run('□ ')
        set_run_font(run, size=10.5)
        add_runs(p, text, size=10.5)
        i += 1
        continue

    # 普通列表
    if stripped.startswith('- '):
        text = stripped[2:].strip()
        p = body_paragraph(doc, align=WD_ALIGN_PARAGRAPH.LEFT, first_indent=False,
                           left_indent=0.74, hanging=0.74, space_after=2)
        run = p.add_run('• ')
        set_run_font(run, size=10.5)
        add_runs(p, text, size=10.5)
        i += 1
        continue

    # 普通段落
    p = body_paragraph(doc)
    add_runs(p, stripped, size=10.5)
    stats["paras"] += 1
    i += 1


# ============ 用户格式铁律：一是/二是/三是…序号自动加粗 ============
ENUM_RE = re.compile(r'[一二三四五六七八九十]+是')
ENUM_BOUNDARY = '。；！？，、：\n （(”」』'

def _enum_boundary_ok(text, start):
    """只认分点序号，不把“第一是”“统一是”等词语误判为分点。"""
    return start == 0 or text[start - 1] in ENUM_BOUNDARY

def bold_enumerations(doc):
    """把正文中所有“一是/二是/…/十是”分点序号加粗，含“先总述、再分点”的段内并列。
    规则来源：用户级文档标准（2026-09-20）——分点必须写“一是…二是…”，序号加粗。
    2026-10-19 修复：原实现只匹配段落开头（^），漏掉段内并列序号；现改为全文匹配，
    按字符重建 run 并保留原 rPr（字体/字号/颜色/斜体等），仅改 bold。
    返回 (total, already, newly)。
    """
    total = already = newly = 0
    for p in doc.paragraphs:
        t = p.text
        if not t.strip():
            continue
        # 跳过标题与表名，避免把标题里的“一是”当正文分点
        first = p.runs[0] if p.runs else None
        if first is not None and first.font.size and first.font.size.pt >= 12:
            continue
        if re.match(r'^[表图]\d', t.strip()):
            continue

        spans = [(m.start(), m.end()) for m in ENUM_RE.finditer(t)
                 if _enum_boundary_ok(t, m.start())]
        if not spans:
            continue

        chars = []
        for r in p.runs:
            rpr = r._element.rPr
            key = rpr.xml if rpr is not None else ''
            bold = bool(r.bold)
            for ch in r.text:
                chars.append([ch, key, rpr, bold])
        if len(chars) != len(t):
            # 含制表、换行、域等复杂结构，跳过，避免破坏原格式
            continue

        need = False
        for s, e in spans:
            total += 1
            if all(chars[i][3] for i in range(s, e)):
                already += 1
                continue
            newly += 1
            need = True
            for i in range(s, e):
                chars[i][3] = True
        if not need:
            continue

        # 重建本段 runs：按 (rPr, bold) 分组，完整保留原字符格式
        for r in list(p.runs):
            r._element.getparent().remove(r._element)
        groups = []
        for ch, key, rpr, bold in chars:
            if groups and groups[-1]['key'] == key and groups[-1]['bold'] == bold:
                groups[-1]['text'].append(ch)
            else:
                groups.append({'key': key, 'rpr': rpr, 'bold': bold, 'text': [ch]})
        for g in groups:
            run = p.add_run(''.join(g['text']))
            if g['rpr'] is not None:
                new_rpr = copy.deepcopy(g['rpr'])
                old_rpr = run._element.rPr
                if old_rpr is not None:
                    run._element.remove(old_rpr)
                run._element.insert(0, new_rpr)
            if g['bold']:
                run.bold = True
    return total, already, newly


enum_total, enum_already, enum_newly = bold_enumerations(doc)
doc.save(DST)
print(f"OK saved: {DST}")
print(f"bold-enumerations={enum_newly} (already={enum_already}, total={enum_total}, "
      f"coverage={enum_already + enum_newly}/{enum_total})")
if enum_already + enum_newly != enum_total:
    print(f"WARNING: 序号加粗覆盖不全 {enum_already + enum_newly}/{enum_total}")
print(f"tables={stats['tables']}, paras={stats['paras']}")
