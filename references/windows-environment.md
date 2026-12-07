# 本机环境与 XML 操作手册（Windows · JoJo）

本文件合并自旧 skill `cn-docx-direct-gen` 与 `tencent-docx-pipeline-windows`，作为 docx-formatter 的环境与底层操作参考。**日常生成优先走 `scripts/md2docx.py`，只有 md2docx 覆盖不到的特殊格式才下沉到本文件的 python-docx/XML 操作。**

## 一、本机环境事实（先确认再动手）

| 事项 | 事实 |
| --- | --- |
| 系统 | Windows 11，用户 JoJo；路径含中文与空格（`E:\=== 创业项目 ===\`） |
| Bash 工具 | Git Bash 可用，但部分命令会被安全策略拦截；长命令偶尔报 `sandbox-center cmd decisionRecord missing actual resource subject`，拆短重试即可 |
| PowerShell | stdout 常不回显；需要时把结果 `Out-File` 到 `%TEMP%\xxx.txt`，再用 Read 读；成败看文件内容，不看退出码 |
| Python（生成） | `C:\Users\JoJo\.workbuddy\binaries\python\envs\default\Scripts\python.exe`（python-docx、openpyxl、PyMuPDF、Pillow） |
| LibreOffice | `C:\Program Files\LibreOffice\program\soffice.exe`，headless 转 PDF 可用；stderr 常报 `Could not find platform independent libraries`，**PDF 实际已生成，用文件是否存在判断成败，不要看退出码** |
| 字体 | 宋体、黑体、Times New Roman 均可用；中文字体必须同时设置 `w:rFonts` 的 `eastAsia`，否则回退宋体 |
| 已知干扰 | 360 安全软件全家桶、深信服/天擎管控；默认打印机已改为 Microsoft Print to PDF，避免 soffice 转 PDF 时弹打印机等待 |

## 二、python-docx 不直接暴露、必须手写 XML 的六件事

### 1) 首行缩进 2 字符

`firstLine` 是绝对值，`firstLineChars` 是字符数，后者优先级更高。两者同时设置才稳定：

```python
p.paragraph_format.first_line_indent = Pt(21)   # 约 420 twips
ind = p._p.pPr.find(qn('w:ind'))
ind.set(qn('w:firstLineChars'), '200')
```

### 2) 中文字体

```python
rPr = run._element.get_or_add_rPr()
rf = rPr.find(qn('w:rFonts'))
rf.set(qn('w:eastAsia'), '宋体')   # 黑体标题同理
rf.set(qn('w:ascii'), 'Times New Roman')
rf.set(qn('w:hAnsi'), 'Times New Roman')
```

### 3) 表格固定列宽

只设 `cell.width` 无效。必须同时：设置 `tblLayout type=fixed`、重建 `tblGrid` 的 `gridCol` 宽度、设置每个单元格 `tcW`。`md2docx.py` 的 `apply_table_widths()` 已封装。

### 4) 表头跨页重复 / 行不跨页

```python
trPr = table.rows[0]._tr.get_or_add_trPr()
th = OxmlElement('w:tblHeader'); th.set(qn('w:val'), 'true'); trPr.append(th)

# 每一行：
cs = OxmlElement('w:cantSplit'); cs.set(qn('w:val'), 'true'); trPr.append(cs)
```

### 5) 单元格底色与垂直居中

```python
tcPr = cell._tc.get_or_add_tcPr()
shd = OxmlElement('w:shd'); shd.set(qn('w:fill'), 'F0F0F0'); tcPr.append(shd)
va = OxmlElement('w:vAlign'); va.set(qn('w:val'), 'center'); tcPr.append(va)
```

### 6) 分点序号加粗

按"一是/二是/…/十是"切分 run：序号 run 设 `bold=True`，正文 run 设 `bold=False`。`md2docx.py` 的 `bold_enumerations()` 已自动处理，无需手写。

## 三、`w:pPr` 子元素顺序（schema 强制）

顺序错误会导致 `jc`、`ind`、`spacing` 被 Word 静默丢弃。正确顺序：

```
pStyle, keepNext, keepLines, pageBreakBefore, framePr, widowControl, numPr,
suppressLineNumbers, pBdr, shd, tabs, suppressAutoHyphens, kinsoku, wordWrap,
overflowPunct, topLinePunct, autoSpaceDE, autoSpaceDN, bidi, adjustRightInd,
snapToGrid, spacing, ind, contextualSpacing, mirrorIndents, suppressOverlap,
jc, textDirection, textAlignment, textboxTightWrap, outlineLvl, divId,
cnfStyle, rPr, sectPr, pPrChange
```

即：`spacing` → `ind` → `jc`。用 python-docx 的 `paragraph_format` 设置可自动排序；手动 `append` 时必须按上述顺序插入。

## 四、修改既有文档的铁律（来自 2026-09-15 事故）

1. 交付过 docx 后，用户可能已手工编辑（删封面行、调间距、更新目录域）。**禁止未经确认就重跑生成流水线覆盖。**
2. 格式类改动（间距/字体/页边距/对齐）→ 就地改 docx 的 XML（`styles.xml` + `w:pPr` + `w:sectPr`）。
3. 内容类改动 → 走本地 Office 编辑链路，也是就地改；不要重新生成整份文档。
4. 就地改前：`shutil.copy2` 备份到 `.workbuddy/backup/YYYY-MM-DD-HHMM/`。
5. 改后：对"全部段落文本 + 全部表格单元格文本"去空白后算 SHA256，前后必须一致；不一致立即回滚并逐字定位。
6. 必须整文件重建时（内容大改、结构变了）：先读取目标文档的段落格式（`alignment`、`first_line_indent`、`line_spacing`、`space_before`、`space_after`），与生成脚本参数比对，把差异固化进脚本，再重建。

## 五、自检与验收（交付前必跑）

### 程序校验

```python
# 正文：jc=both、firstLineChars=200、line=360、after=60 的覆盖率
# 表格：列宽合计≈8280、表头 tblHeader、行 cantSplit、单元格 vAlign=center
# 表名：^表\d+　（全角空格）
# 序号：^[一二三四五六七八九十]是 的段落首 run 必须 bold=True
```

### 文本指纹

重建类操作：去空白后 SHA256 必须一致。不一致时打印首个差异位置及前后 60 字，逐字核对；引号由 ASCII 转中文属于预期差异，需人工确认后放行。

### 视觉验收

```bash
soffice --headless --convert-to pdf --outdir <dir> <docx>
```

用 PyMuPDF 渲染关键页，检查：标题层级、正文首行缩进、表格是否跨页、表名是否与表格分离、页脚页码、图表是否完整。**用户对观感极敏感，这一步不能省。**

## 六、历史流水线（仅作参考，不再作为默认路径）

`tencent-docx` 插件（doc-writer → doc-formatter → doc-converter）的 HTML→docx 路径存在四个已知坑，已在旧 skill 中记录：

1. `<w:pPr>` 子元素顺序违反 schema → `jc` 被丢弃；
2. 转换器插入的空格是独立 run，按 `<w:t>` 抓不到；
3. 单元格继承 Normal 样式的首行缩进 → 内容整体右移；
4. 每个 HTML `<section>` 被插入 `nextPage` 分节符 → 出现空白页。

现在默认用 `md2docx.py` 直接从 Markdown 生成，不经过 HTML 转换器，上述坑不再触发。只有在必须复用 tencent-docx 模板/版式时才回看本节。
