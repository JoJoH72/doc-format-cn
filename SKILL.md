---
name: docx-formatter
description: >
  Markdown → 规范 Word 文档（.docx）转换管线，内置智能表格算法。
  排版口径（唯一事实来源）：正文两端对齐、首行缩进 2 字符、1.5 倍行距；
  表格四条规范：①表名+序号列 ②列宽按内容动态分配（短列窄、长列宽、编号列最窄，
  禁止均分）③表头一律水平+垂直居中；数据按整列统一（该列最长内容超列宽70%则整列左对齐，否则整列居中；数字短居中/长右对齐）④单元格垂直居中；表头跨页重复。
  触发词：生成Word、做一份文档、整理成文档、报告排版、纪要、表格美化、md转docx、docx。
  与 cn-docx-direct-gen（环境受限 workaround / 从零直出）互补，本技能负责"内容到成品"的转换管线。
agent_created: true
---

# docx-formatter：Markdown → 规范 Word 文档（含智能表格）

## 何时使用

- 用户要生成 / 整理一份 Word 文档（报告、纪要、方案、知识文档、汇报材料等）
- 已有 Markdown 或文字内容，需要转成排版规范的 `.docx`
- 需要美化 / 修复 Word 表格（列宽不均、数字对齐、垂直对齐）
- 交付物只给 Word、内容一次成型的场景

**不用本技能**：编辑已有文档的正文内容（走 tencent-docs 编辑链路）；PPT（pptx 技能）；纯格式转换（doc-converter）。

## 核心资产

| 文件 | 用途 |
| --- | --- |
| `scripts/md2docx.py` | 转换脚本（全部排版与表格算法都在里面；内置"一是/二是"序号自动加粗，覆盖段首与段内并列） |
| `scripts/check_enum_bold.py` | 校验/补齐既有 docx 的序号加粗：`check_enum_bold.py <file.docx> [--fix]`，只改 bold，不动文字与段落格式 |
| `references/document-standard.md` | **格式唯一事实来源**：正文/标题/表格/空格/标点/文件名/修改既有文档/数字/内容口径/自检清单 |
| `references/windows-environment.md` | 本机环境事实、python-docx 必须手写 XML 的六件事、pPr 顺序、修改既有文档铁律、自检与视觉验收 |
| `references/sample.md` | 最小测试样例（覆盖全部支持的 Markdown 语法，可用于验证管线） |

> **唯一入口声明（2026-10-17）**：本机所有 Word 交付任务只走 `docx-formatter`。旧 skill `cn-docx-direct-gen`、`tencent-docx-pipeline-windows` 已合并进 `references/windows-environment.md`，原目录移至 `skills/_deprecated/`，不再调用。

用法：

```bash
"C:/Users/JoJo/.workbuddy/binaries/python/envs/default/Scripts/python.exe" scripts/md2docx.py <src.md> <dst.docx>
```

支持的 Markdown 语法：`# 主标题/篇标题`、`## 一级`、`### 二级`、`**加粗**`、独立加粗行（副标题）、`**表N xxx**` 或裸行 `表N　xxx`（表名行，可不加加粗星号）、`**图N xxx**` 或裸行 `图N　xxx`（图题行）、表格、`> 引用`、`- 列表`、`- [ ] 复选框`、`*斜体*`、`--- 分隔线`。

## 工作流

1. **内容写入内部 md 草稿**（交付物只给 docx；md 是中间产物，除非用户明确要 md）
2. **运行脚本转换**（上表用法）
3. **两层校验**：
   - 程序校验：python-docx 读回，抽查段落格式（两端对齐/缩进/行距）与表格（列宽数值、对齐属性）；**标题结构审计**——篇编号（第一/二/三…部分）连续、章编号（第N章）连续、节号（N.x）与所在章匹配；多 part 撰写合并后**必须重跑**（曾发生"第三部分"整段缺失、篇编号二跳四的事故）
   - 视觉校验：LibreOffice headless 转 PDF → PyMuPDF 渲染 PNG → 读图抽查关键页（重点看表格页与导航目录）
4. **交付**：present_files 只展示 docx；只交付新生成的成品，不展示中间文件
5. **归档（FDE 知识类文档，跨工作空间强制）**：凡属 FDE 知识沉淀/知识资产类文档（书稿系列、方法论、复盘、概念整理等），交付后**必须转移（mv）归档到 `E:\02 FDE部门\03 FDE知识资产\`**——该目录归部门共享，与单个客户项目无关；验证文件可正常打开后，在汇报中注明归档位置。原工作位置默认不留文件（若文档同时是特定项目交付物，可归档后另存副本）
6. **命名规则**：文件名按内容主题命名（一眼知道讲什么），禁用"日期+会议纪要"式命名；文件名同样不含中英/数间空格

## 排版口径（唯一事实来源：`references/document-standard.md`）

> 本节只是摘要。完整规则（正文/标题/表格/空格/标点/文件名/修改既有文档/数字/内容口径/自检清单）以 `references/document-standard.md` 为准；两者冲突时以该文件为准，并同步修正 `md2docx.py`。

- 页面：A4，边距 上下 2.54cm / 左右 3.18cm；页脚居中页码
- 主标题：黑体 16pt 加粗 居中；副题行：宋体 10.5pt 灰色 居中
- 篇标题（#）：黑体 15pt 居中；一级标题（##）：黑体 14pt；二级标题（###）：黑体 12pt
- 正文：宋体 10.5pt，**两端对齐**，**首行缩进 2 字符**，1.5 倍行距，段后约 3pt
- **分点序号加粗（强制）**：正文分点一律"一是……；二是……；三是……"，序号加粗。`md2docx.py` 的 `bold_enumerations()` 现在覆盖**段首与段内并列**两种写法（2026-10-19 修复：旧版只匹配 `^一是`，漏掉"先总述、再分点"的段内序号）。生成日志打印 `bold-enumerations=新增 (already=已加粗, total=总数, coverage=已覆盖/总数)`，**coverage 必须等于 total**；出现 `WARNING: 序号加粗覆盖不全` 时不得交付，需检查段落是否被识别成标题/列表或含制表/换行等复杂结构
- 列表项：左缩进 0.74cm 悬挂；复选框：□ 前缀
- 引用块：宋体 10.5pt 灰色（#595959），左右缩进 0.74cm
- 表名：黑体 10.5pt 加粗，**顶格居中**（表上方，格式"表N　名称"；禁止任何首行缩进——居中段落带缩进=整体偏右、前面看似空两格，2026-11-09 用户实测纠正）；图题：宋体 9pt 顶格居中（图片下方）。md 草稿中表名/图名行均可不加加粗星号（裸行"表N　名称"同样识别）
- 表格：Table Grid；表头加粗 + 浅灰底纹（#F0F0F0）；单元格宋体 9pt
- **空格规范：中文与英文/数字之间不加空格**（如"FDE需求""2026年"）——读取 md 后自动清理（clean_cjk_spaces），标题/正文/表格/文件名全适用；英文词组内部空格保留
- 中文标点（2026-10-14）：ASCII 直引号自动成对转中文引号（“”）；docDefaults 启用 kinsoku/overflowPunct/autoSpaceDE、DN——中文标点不落行首/行尾（修复：英文引号被断到行首的问题）

## 表格四条规范（核心，来自用户明确要求与血泪教训）

**一是，结构：表名 + 序号列。** 每张表都要有表名（表1、表2…居中加粗在表上方）和序号列（首列）。

**二是，列宽按内容动态分配，禁止均分。** 用户原话："你每次都是均等分每个格子的宽度……怎么可能均等？你看看人类是怎么做的？"

- 短列（如"序号"两个字）只占"刚好放下表头一行"的宽度（约 1.2cm），**绝不折行**（不许压成"序/号"两行）
- 长内容列按内容长度权重拿走剩余空间；编号列压至最窄
- 算法实现（`compute_col_widths`）：视觉宽度（中文计 2）→ 最小宽度 = 表头与短值单行所需 → 权重 = 0.55×均值 + 0.45×最大值 → 编号列权重 0.4 → 单列上限 72% 超出按权重重分 → 固定布局三处同步（tblLayout=fixed + tblGrid + 每单元格 tcW）

**三是，对齐规则（2026-10-17 用户明确）：表头一律水平+垂直居中，禁止左对齐；数据按整列统一，不按单元格单独判断——以该列最长内容为准，最长内容超过列宽70%时整列左对齐，否则整列居中；纯数字列短数字（≤3位）整列居中、长数字（≥4位）整列右对齐。** 用户原话："一个字段下面对应的五行，其中四行都两三个字，第五行二十几个字，那肯定是以最长的那个为准，大家都左对齐；要不然短的居中、最长的左对齐，反而不对齐。"实现：`flush_table()` 先算整列最大 `disp_width()`，再决定整列模式；表头不参与列级判断，始终居中。

**四是，单元格垂直居中（中部）。** 所有单元格 `vAlign=center`（内容在行高内居中），禁止顶部对齐。实现 `set_cell_vertical_center`。

附：表头行跨页重复（`w:tblHeader`）；行禁止跨页断裂（`w:cantSplit`）。

## 扩展模式与已知坑（跨会话沉淀）

**配图（add_images.py 模式）——配图注入铁律（2026-10-14 16:36 根治版）**：
- 图片段落 pPr 必须清理缩进：删除 `w:ind` 的 `firstLineChars`/`firstLine`（及 left/hanging 系列）——**firstLineChars（字符缩进）优先级高于 firstLine（数值缩进），只设 firstLine=0 无效**，2 字符缩进仍会生效 → 每张图前顶 2 字符空白（用户抓包"图片前面为什么有空格"）
- 图片宽度按正文可用宽度铺满（14.6cm，与表格同宽）；竖版图例外等比缩小并说明（如 730×900 竖图取 9.5cm 居中，防单图占满一页）
- add_images.py 已同步（宽度 MAPPING 14.6/9.5、注入时显式删 firstLineChars、补 qn/OxmlElement 导入）——重建不复发
- 重建流程 = md2docx → add_images.py 两步

**已有 docx 的追溯修复（fix_docx_spaces.py）**：对既有文档清理中英/数间空格（run 级 + 跨 run 边界，保留格式差异不合并 run）并注入 kinsoku（幂等）；用法 `python fix_docx_spaces.py <file.docx> [--dry-run]`；调用方负责先备份。

## 安全铁律（用户历史事故教训）

- **重建整份文档前必须先核验**：读取目标文件，与预期内容/格式比对，确认是否被用户手工编辑过；有改动先合并差异，绝不静默覆盖
- **每次写入前自动备份**到 `.workbuddy/backup/`
- 能"外科手术式就地改"就不整文件重建
- 脚本顶部注释块 = 排版口径唯一事实来源；改版式先改注释再改代码
- 金额、费率等数字必须可溯源，不得编造

## 环境（2026-10-13 实测；工具状态随本机安全软件管控可能波动，以当前会话实测为准）

- Python：`C:\Users\JoJo\.workbuddy\binaries\python\envs\default\Scripts\python.exe`（python-docx / PyMuPDF / PIL / pptx 可用；该环境 pip 偶发 CacheControl 错误）
- LibreOffice：`C:\Program Files\LibreOffice\program\soffice.exe`（headless 转 PDF 正常；stderr 有 "Could not find platform independent libraries" 噪音属正常，转换照常成功）
- 该机装有 360 天擎 / 深信服等管控软件，历史上出现过 Bash 工具受限、PowerShell stdout 不回显等状况——若当前会话遇到，参考 `cn-docx-direct-gen` 技能中的 PowerShell workaround 章节

## 与其他技能的关系

- **cn-docx-direct-gen**：从零用 python-docx 写脚本直出 + 环境受限时的工作流（PowerShell Out-File 等）。与本技能互补；常规"内容 → Word"生成优先用本技能，环境异常时参考其 workaround。
- **tencent-docx 系列**：编辑已有文档正文内容的链路（本技能不用于改正文）。

## 外部 docx 整理：scripts/format_cn.py（2026-11-05 并入）

原独立技能 `doc-format-cn` 的排版整理脚本，已并入本技能 `scripts/`，不再是独立技能，也不要再按旧路径调用。

**用途**：把外部来源的、或草稿型的 `.docx` 整理成交付排版。

**能力**：去中英文空格；直引号转中文引号（成对、前后不留空格，英文撇号保留）；中文语境标点全角化；省略号统一为"……"；全角数字字母转半角；首行缩进 2 字符 + 两端对齐（标题/列表不缩进）；表格美化；删除 AI 免责声明。

**与 fix_docx_spaces.py 的分工**：
- `fix_docx_spaces.py`：只清空格 + 注入 kinsoku，幂等，适合已定稿文档的局部修补。
- `format_cn.py`：全套整理，会动引号、标点、缩进、对齐。用前备份；已手工排版的文档加 `--no-indent` 只洗文本。

```bash
python format_cn.py 文件.docx              # 原地整理
python format_cn.py 文件.docx -o 新文件.docx
python format_cn.py 文件.docx --no-indent  # 只清洗文本与表格
```

**注意**：`md2docx.py` 生成的文件已内置上述处理，不要再跑 `format_cn.py`，否则是重复劳动，还可能把已定型的表格重排一遍。
