# doc-format-cn · 中文文档排版整理

> 把 AI 生成的"机器排版"整理成符合中文排版习惯、可直接交付的文档。**只动排版，不改一个字。**

[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](./LICENSE)
[![Platform](https://img.shields.io/badge/platform-Claude%20Code%20%7C%20Cursor%20%7C%20Codex-blue)](#安装)
[![Language](https://img.shields.io/badge/lang-中文优先-red)](#)

AI 写的文档总有一股"一眼假"的味道：中英文之间多了空格、引号用了英文弯引号、表格平均切分、文末挂着"由 AI 生成"的免责声明…… `doc-format-cn` 在交付前一键把这些全部收拾干净。

## 它解决什么

| AI 味 | 处理后 |
|---|---|
| `搭载 API 接口，共 17 个` | `搭载API接口，共17个` |
| `"AI 味"` | `"AI味"` |
| `他说: 可以, 好的!` | `他说：可以，好的！` |
| `｜（注：部分内容可能由 AI 生成）` | _（删除）_ |
| 表格平均分 5 列、表头换行、文字顶格 | 表头黑底白字、列宽按内容、垂直水平居中 |
| 标题混在正文里、还首行缩进 | 主标题宋体加粗二号居中 |

## 功能清单

**文本清洗（纯文本 / Markdown / Word）**
- 删除中文与英文、数字、符号之间的空格（英文单词内部空格保留）
- 英文直引号 / 弯引号 → 中文全角引号（成对，前后无空格）；英文撇号 `it's` 保留
- 中文语境标点全角化（`,;:!?.()` → 全角），数字内部保留半角（`3.14` / `1,000` / `C++` 不动）
- 省略号统一为 `……`；全角数字字母转半角
- 删除 AI 免责声明（`（注：部分内容可能由 AI 生成）` 等）
- 代码块（` ``` `）与行内代码（`` ` `）原样保留

**Word 文档额外处理**
- 主标题（首个非空段）：宋体、加粗、二号(22pt)、居中（参照 GB/T 9704 公文标题规范）
- 正文每段首行缩进 2 字符 + 两端对齐
- 智能识别标题：首个非空段、有标题样式的段、`一、` `二、` `第一章` `第一层` `1.` 等小标题一律不缩进
- 表格美化：
  - 表头黑底白字、粗体、居中
  - 单元格水平 + 垂直双居中
  - 列对齐按内容：≤4 字居中、≥5 字左对齐
  - 列宽按内容分配（序号窄、描述宽），**每列表头保证不换行**，不再平均分

## 和「说人话」的区别

| | 说人话 shuorenhua | doc-format-cn |
|---|---|---|
| 改什么 | **腔调 / 措辞**（重写句子） | **排版**（不动内容） |
| 靠什么 | 大模型重写（会变意） | 确定性脚本（100% 不改字） |
| 定位 | 让 AI 文"像人写的" | 让 AI 文"排版合规" |

两者**互补**：说人话管腔调，doc-format-cn 管排版，搭配用最佳。

## 安装

**方式一：插件市场（推荐）**

```bash
# Claude Code / Cursor / Codex 等
/plugin marketplace add JoJoH72/doc-format-cn
/plugin install doc-format-cn
```

**方式二：手动克隆到 skills 目录**

```bash
git clone https://github.com/JoJoH72/doc-format-cn.git ~/.claude/skills/doc-format-cn
pip install python-docx   # 处理 .docx 需要
```

## 用法

装好后直接对 AI 说"把这份文档整理一下排版""去掉中英文空格""Word 表格美化"即可自动触发。也可命令行直接用：

```bash
# 文本 / Markdown
python scripts/format_cn.py input.txt -o output.txt

# Word 文档（清洗 + 缩进 + 标题 + 表格美化）
python scripts/format_cn.py input.docx -o output.docx

# 只清洗不改段落格式 / 只设格式不清洗 / 不动表格 / 不动标题
python scripts/format_cn.py input.docx --no-indent
python scripts/format_cn.py input.docx --no-clean
python scripts/format_cn.py input.docx --no-table
python scripts/format_cn.py input.docx --no-title
```

回归测试：`python scripts/test_format_cn.py`

## 效果对比

**排版前**（AI 原始输出） → **排版后**（doc-format-cn 处理）

![排版前](./docs/before.png)

![排版后](./docs/after.png)

## 规则与边界

- **红线**：不改动内容本身——不改措辞、不改事实、不增删信息、不翻译。
- **唯一例外**：AI 免责声明按规则删除。
- 代码块、行内代码原样保留。
- 标题、列表、表格内文本不缩进。

详见 [`SKILL.md`](./SKILL.md)。

## 依赖

- Python 3.10+
- `python-docx`（处理 `.docx`；纯文本/Markdown 无需）

## License

[MIT](./LICENSE) © 永远13岁的JoJo
