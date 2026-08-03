# -*- coding: utf-8 -*-
"""doc-format-cn 回归测试。运行: python test_format_cn.py"""
import sys, os, io, tempfile
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')
sys.path.insert(0, os.path.dirname(__file__))
from format_cn import format_text, clean_text, format_docx

passed = failed = 0
def ck(name, got, want):
    global passed, failed
    if got == want:
        passed += 1
    else:
        failed += 1
        print(f"  ✗ {name}\n      期望: {want!r}\n      实际: {got!r}")

# ---- 1. 空格删除（含原始 bug 场景：不能吃掉相邻字符）----
ck("中文-中文空格", format_text("数字 金融 营销"), "数字金融营销")
ck("中英空格", format_text("搭载 API 接口"), "搭载API接口")
ck("数字-中文空格", format_text("17 个实训"), "17个实训")
ck("英文单词内空格保留", format_text("hello world 测试"), "hello world测试")
ck("年份", format_text("2026 年 8 月"), "2026年8月")

# ---- 2. 引号 ----
ck("直引号成对", format_text('这是 "AI 味" 的文本'), '这是“AI味”的文本')
ck("引号前后空格", format_text('“ AI 味 ”'), '“AI味”')
ck("英文撇号保留", format_text("it's a test 测试"), "it's a test测试")
ck("单引号中文", format_text("他说'好'"), "他说‘好’")

# ---- 3. 标点全角化 ----
ck("标点全角", format_text("他说: 可以, 好的!"), "他说：可以，好的！")
ck("小数保留", format_text("圆周率 3.14 是常数"), "圆周率3.14是常数")
ck("千分位保留", format_text("共 1,000 人"), "共1,000人")
ck("C++保留", format_text("用 C++ 编程"), "用C++编程")
ck("括号全角", format_text("(中文)与(API)"), "（中文）与(API)")

# ---- 4. 省略号 ----
ck("三点", format_text("等等..."), "等等……")
ck("单点省略", format_text("等等…"), "等等……")
ck("双点省略不翻倍", format_text("等等……"), "等等……")

# ---- 5. 全角数字字母 ----
ck("全角数字", format_text("共０３项"), "共03项")
ck("全角字母", format_text("等级Ａ类"), "等级A类")

# ---- 6. 空白清理 ----
ck("全角空格", format_text("文　本"), "文本")
ck("行尾空格", format_text("文本   "), "文本")
ck("多空行合并", format_text("甲\n\n\n\n乙"), "甲\n\n乙")

# ---- 7. 代码块 / 行内代码保护 ----
md = "正文 API 接口\n```\n保留 API 接口 空格\n```\n继续 B 树"
ck("代码块保护", format_text(md), "正文API接口\n```\n保留 API 接口 空格\n```\n继续B树")
ck("行内代码保护", format_text("用 `list x` 命令测试"), "用`list x`命令测试")

# ---- 原始 bug 重点：相邻中文字符不被吃 ----
ck("不吃字符(核心bug)", format_text("装 3 个 电 池"), "装3个电池")

# ---- 8. AI 免责声明删除 ----
ck("免责声明带竖线", format_text("正文结束\n|（注：部分内容可能由 AI 生成）"), "正文结束")
ck("免责声明无竖线", format_text("（注：内容由AI生成）"), "")
ck("英文括号", format_text("ok (注：由 AI 生成)"), "ok")
ck("整行注", format_text("甲\n注：以上内容由AI生成\n乙"), "甲\n乙")

print(f"\n文本规则: {passed} 通过, {failed} 失败")

# ============ docx 往返测试 ============
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn

dpass = dfail = 0
def dck(name, cond):
    global dpass, dfail
    if cond: dpass += 1
    else: dfail += 1; print(f"  ✗ docx: {name}")

tmp = tempfile.mktemp(suffix=".docx")
out = tempfile.mktemp(suffix=".docx")
doc = Document()
doc.add_heading("标题 API Test", level=1)
p1 = doc.add_paragraph("正文段落：搭载 API 接口，共 17 个实训。")
p2 = doc.add_paragraph('引号 "AI 味" 测试。')
doc.add_paragraph("")  # 空段
p3 = doc.add_paragraph("第二段：圆周率 3.14 是常数。")
doc.save(tmp)

format_docx(tmp, out_path=out, clean=True, indent=True, justify=True)
d = Document(out)
paras = [p for p in d.paragraphs]
# 文本清洗
dck("正文清洗1", "正文段落：搭载API接口，共17个实训。" in paras[1].text)
dck("引号清洗", "“AI味”" in paras[2].text)
dck("小数保留", "3.14" in paras[4].text)
# 段落格式
body = [p for p in paras if p.text.strip() and not p.style.name.lower().startswith("heading")]
ind = body[0]._p.find(qn('w:pPr')).find(qn('w:ind')) if body else None
dck("首行缩进firstLineChars=200", ind is not None and ind.get(qn('w:firstLineChars')) == "200")
dck("两端对齐JUSTIFY", body[0].alignment == WD_ALIGN_PARAGRAPH.JUSTIFY)
# 标题不缩进
hd = [p for p in paras if p.style.name.lower().startswith("heading")][0]
hd_ind = hd._p.find(qn('w:pPr'))
hd_ind_ok = (hd_ind is None or hd_ind.find(qn('w:ind')) is None)
dck("标题不缩进", hd_ind_ok)

print(f"docx 测试: {dpass} 通过, {dfail} 失败")

# ============ 表格美化测试 ============
from docx.shared import RGBColor, Pt
tpass = tfail = 0
def tck(name, cond):
    global tpass, tfail
    if cond: tpass += 1
    else: tfail += 1; print(f"  ✗ 表格: {name}")

tmp3 = tempfile.mktemp(suffix=".docx")
out3 = tempfile.mktemp(suffix=".docx")
doc3 = Document()
doc3.add_paragraph("正文 API 接口 测试。")
tb = doc3.add_table(rows=3, cols=4)
data = [["序号", "简称", "备注", "详细说明"],
        ["1", "账号", "核心模块组", "为校方核心授课教师开通专属试用账号支持全功能实操"],
        ["2", "视频", "标准教学包", "以标杆案例为蓝本录制从空白智能体创建到成果输出的全流程教学视频"]]
for r in range(3):
    for c in range(4):
        tb.cell(r, c).text = data[r][c]
doc3.save(tmp3)
format_docx(tmp3, out_path=out3, clean=True, indent=False, justify=False)
d3 = Document(out3)
t = d3.tables[0]
# 表头底色黑
hd = t.cell(0, 0)._tc.get_or_add_tcPr()
shd = hd.find(qn('w:shd'))
tck("表头黑底", shd is not None and shd.get(qn('w:fill')) == "000000")
# 表头白字粗体
hr = t.cell(0, 0).paragraphs[0].runs[0]
tck("表头白字", hr.font.color.rgb == RGBColor(0xFF, 0xFF, 0xFF))
tck("表头粗体", hr.font.bold is True)
tck("表头居中", t.cell(0, 1).paragraphs[0].alignment == WD_ALIGN_PARAGRAPH.CENTER)
# 序号列(1字)居中
tck("序号列居中(≤4)", t.cell(1, 0).paragraphs[0].alignment == WD_ALIGN_PARAGRAPH.CENTER)
# 简称列(2字)居中
tck("简称列居中(≤4)", t.cell(1, 1).paragraphs[0].alignment == WD_ALIGN_PARAGRAPH.CENTER)
# 备注列(5字)左对齐 —— 边界
tck("备注列左对齐(≥5)", t.cell(1, 2).paragraphs[0].alignment == WD_ALIGN_PARAGRAPH.LEFT)
# 详细说明列(长)左对齐
tck("长内容列左对齐", t.cell(1, 3).paragraphs[0].alignment == WD_ALIGN_PARAGRAPH.LEFT)
# 列宽：不等分，短列窄/长列宽
ws = [t.cell(1, c).width for c in range(4)]
tck("列宽不等分", len(set(ws)) > 1)
tck("序号列最窄", ws[0] == min(ws))
tck("长内容列最宽", ws[3] == max(ws))
tck("序号列够窄", ws[0] < sum(ws) / 4)        # 比平均分还窄
tck("序号不换行", ws[0] >= 470000)            # ≥0.51″，粗体表头"序号"不换行
# 单元格垂直居中
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
tck("单元格垂直居中", t.cell(1, 0).vertical_alignment == WD_CELL_VERTICAL_ALIGNMENT.CENTER)
print(f"表格测试: {tpass} 通过, {tfail} 失败")
os.remove(tmp3); os.remove(out3)

# ============ 跨 run 边界空格测试（封面/多run 段落场景）===========
bpass = bfail = 0
def bck(name, cond):
    global bpass, bfail
    if cond: bpass += 1
    else: bfail += 1; print(f"  ✗ 边界: {name}")

tmp2 = tempfile.mktemp(suffix=".docx")
out2 = tempfile.mktemp(suffix=".docx")
doc2 = Document()
pp = doc2.add_paragraph()
pp.add_run("编制日期：")
pp.add_run("2026")
pp.add_run("年")
pp.add_run(" 8 月")          # 空格卡在 run 边界
doc2.save(tmp2)
format_docx(tmp2, out_path=out2, clean=True, indent=False, justify=False)
t2 = Document(out2).paragraphs[0].text
bck("跨run边界空格清除", t2 == "编制日期：2026年8月")
print(f"边界测试: {bpass} 通过, {bfail} 失败  (样例: {t2!r})")
os.remove(tmp2); os.remove(out2)

# ============ 文档标题不缩进测试 ============
hpass = hfail = 0
def hck(name, cond):
    global hpass, hfail
    if cond: hpass += 1
    else: hfail += 1; print(f"  ✗ 标题: {name}")

tmp4 = tempfile.mktemp(suffix=".docx"); out4 = tempfile.mktemp(suffix=".docx")
doc4 = Document()
doc4.add_paragraph("AI Agent金融科技实训平台产品迭代与落地实施方案")   # 无样式大标题
doc4.add_paragraph("摘要：本文阐述平台落地逻辑，系统说明各模块。")      # 正文
doc4.add_paragraph("一、项目建设背景")                                 # 无样式小标题
doc4.add_paragraph("随着职业教育数字化转型提速，AI 已成核心方向。")     # 正文
doc4.save(tmp4)
format_docx(tmp4, out_path=out4, clean=True, indent=True, justify=True)
d4 = Document(out4)
ps4 = [p for p in d4.paragraphs]
def _has_ind(p):
    pPr = p._p.find(qn('w:pPr'))
    if pPr is None: return False
    ind = pPr.find(qn('w:ind'))
    return ind is not None and ind.get(qn('w:firstLineChars')) == "200"
hck("大标题不缩进", not _has_ind(ps4[0]))
hck("小标题(一、)不缩进", not _has_ind(ps4[2]))
hck("正文段缩进", _has_ind(ps4[1]) and _has_ind(ps4[3]))
# 主标题格式：宋体加粗、二号(22pt)、居中
t0r = ps4[0].runs[0] if ps4[0].runs else None
hck("标题居中", ps4[0].alignment == WD_ALIGN_PARAGRAPH.CENTER)
hck("标题加粗", t0r is not None and t0r.font.bold is True)
hck("标题二号22pt", t0r is not None and t0r.font.size == Pt(22))
print(f"标题测试: {hpass} 通过, {hfail} 失败")
os.remove(tmp4); os.remove(out4)

print("\n总结:", "全部通过 ✅" if (failed == 0 and dfail == 0 and bfail == 0 and tfail == 0 and hfail == 0) else "有失败 ❌")
sys.exit(0 if (failed == 0 and dfail == 0 and bfail == 0 and tfail == 0 and hfail == 0) else 1)
