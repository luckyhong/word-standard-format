<div align="center">

# word-standard-format

**说一句话，得到一份可以直接交付的规范 Word。**

按《文档编写规范》生成、重排、检查 .docx 的 AI 智能体技能

[![version](https://img.shields.io/badge/version-2.0.0-2f6feb)](.claude-plugin/plugin.json)
[![Agent Skills](https://img.shields.io/badge/Agent%20Skills-compatible-8250df)](https://agentskills.io)
[![Python](https://img.shields.io/badge/python-3.9%2B-3776ab)](https://www.python.org/)
[![output](https://img.shields.io/badge/output-.docx-185abd)](examples/output/)

[快速开始](#快速开始) · [效果示例](#效果示例) · [安装](#安装) · [使用方法](#使用方法) · [常见问题](#常见问题)

</div>

<p align="center">
  <img src="examples/preview.svg" alt="输出文档版式示意：封面、目录、正文" width="100%">
</p>

## 简介

写操作手册、履职总结、功能简介时，最费时间的往往不是内容，而是排版：字号、行距、页边距要对照规范一项项调，目录要手敲，交稿前还要逐页找多余的空格和错别字。

本技能把整套写作与排版规范交给 AI 智能体执行。你只需要提供内容或已有文档，它会：

| 以前 | 现在 |
|---|---|
| 对照规范逐项调字号、行距、页边距 | 一句话生成，所有参数都来自规范 |
| 手敲目录，页码与正文对不上 | 使用 Word 目录域，打开文件时自动生成条目和页码 |
| 改格式时担心误删内容 | 重排前后自动比对文字、图片、表格，不一致就不输出 |
| 交稿前逐页找空格、标点、错别字 | 十一项检查定位到段落，再按规范的交付前自检清单逐项给出结论 |

适用于 Claude Code、Codex、Cursor、Gemini CLI、OpenCode、GitHub Copilot 等支持 [Agent Skills](https://agentskills.io) 的工具；后端模型不限，Claude、GPT、Grok、DeepSeek 等均可。

> 内置的规范是某单位总编室《文档编写规范 V2.0》的**公开版**：删去了考核奖惩条款和内部期刊引用，版式设置与原件一致。想换成自己团队的规范，见[适配自己的标准](#适配自己的标准)。

## 功能

- **生成**：把要点、Markdown 或结构化 JSON 输出成规范 Word。按文种分三类：通用文档（总结、计划、汇报）、功能类文档（功能简介、操作手册）、对外文稿（公众号底稿），各自带对应的封面、目录、页眉页脚、标题编号和样式。
- **重排**：把已有 Word 改成规范版式，保留全部文字、图片和表格，不改写一个字。
- **检查**：从空格、标点、标题编号、目录、图表编号、称谓口径、错别字、文件命名等十一个方面检查文档，分“错误”和“警告”两级，附原文片段和修改建议，最后输出交付前自检清单。

设计上的几点坚持：

- **只以规范为依据**：所有字号、行距、页边距都读取自 [`format-spec.md`](skills/word-standard-format/references/format-spec.md) 中的参数，脚本里不写死任何版式数值。
- **用样式排版**：标题、正文、图注、表格各自套用样式，不逐段手工设置格式；标题带大纲级别，导航窗格和目录都能识别。
- **生成后自检**：文件写出后重新打开，逐项核对页面、样式、封面、页眉、目录、分节、表格和图片，有一项不合格就报错，不交出文件。
- **轻量**：只依赖 python-docx 和 lxml，不需要安装 Word 或 LibreOffice。

```mermaid
flowchart LR
    A["要点 / Markdown / JSON"] --> B["生成"]
    C["已有 Word"] --> D["重排"]
    B --> E{"结构化自检"}
    D --> E
    E -- 合格 --> F["规范 .docx"]
    E -- 不合格 --> G["报错，不输出文件"]
    F --> H["十一项检查"]
    H --> I["问题清单（定位到段落）＋交付前自检"]
```

## 快速开始

**1. 安装**（以 Claude Code 为例，其他工具见[安装](#安装)）

```
/plugin marketplace add luckyhong/word-standard-format
/plugin install word-standard-format@word-standard-format
```

**2. 对智能体说**

```
把这个 Word 按总编室规范排版，这是功能操作手册，版本 V7。
```

**3. 打开生成的文件**，Word 提示“更新域”时选“是”，目录即生成条目和页码。完成。

## 效果示例

[`examples/`](examples/) 目录中有两份完整示例，内容均为虚构。

| 文件 | 说明 |
|---|---|
| [`demo.json`](examples/demo.json) | 功能类文档：“示例学习平台课程管理功能操作手册”，小数编号 |
| [`demo-summary.md`](examples/demo-summary.md) | 通用文档：“2026年度个人履职总结”，中文编号 |
| [`output/`](examples/output/) | 生成的两份 Word 和各自的检查报告 `check-report-*.txt` |
| [`assets/`](examples/assets/) | 文中使用的示意截图（脚本绘制的色块，不含真实界面） |
| [`make_demo.py`](examples/make_demo.py) | 一键重新生成以上全部文件 |

示例文档包括：

- **封面**：单位名称、文档名称、副标题、版本、编制单位、适用对象、日期七项，逐行居中，不显示页眉页码。
- **目录**：超过 5 页的配 Word 目录域，打开时自动更新；内容较少的总结不设目录。
- **正文**：功能类文档用“1.”“1.1”“1.1.1”编号，总结用“一、”“（一）”“1.”编号；图注、表题连续编号。
- **页眉页脚**：正文页眉写“文档名称（V版本）”，页脚居中显示页码，正文从第 1 页起编。
- **关键数据加粗**（可选）：只加粗与章节标题同值的数据，例如“1280人次”“86.5%”。

操作手册的检查结果：

```
[警告] 检查6·目录未更新 | 目录域 | 目录尚未生成条目和页码 | 在Word中右键目录选择“更新域”→“更新整个目录”……
合计：错误 0 条，警告 1 条
交付前自检（规范表2）：
  □ 格式：通过（有警告），警告 1 条｜首页无页眉页码；行距1.5倍；标题层级与字体符合表1；目录由域生成并带页码
  □ 文本：通过｜空格、错别字、标点、重复语句已清除；已用校对功能过一遍
  ……
```

## 安装

所有方式的共同前提是 Python 3.9 及以上。首次运行时，脚本会自动把依赖安装到独立的虚拟环境 `~/.cache/word-standard-format/venv`，不影响系统 Python（需要联网；可用环境变量 `WSF_VENV` 指定其他位置）。

| 工具 | 安装方式 |
|---|---|
| Claude Code | [插件市场](#claude-code) |
| Codex、Cursor、Gemini CLI、OpenCode、GitHub Copilot | [安装脚本](#codexcursorgemini-cliopencode-等) |
| 搭配 Grok、DeepSeek 等模型 | [选择支持该模型的工具](#搭配-grokdeepseek-等模型) |
| 网页版聊天 | [两步法](#网页版聊天) |

### Claude Code

```
/plugin marketplace add luckyhong/word-standard-format
/plugin install word-standard-format@word-standard-format
```

重启 Claude Code 后即可使用。

- 更新：`/plugin marketplace update word-standard-format`，然后重启。
- 卸载：`/plugin uninstall word-standard-format@word-standard-format`

### Codex、Cursor、Gemini CLI、OpenCode 等

这些工具都会读取 `~/.agents/skills/`。克隆仓库并运行安装脚本即可（macOS / Linux）：

```bash
git clone https://github.com/luckyhong/word-standard-format.git
cd word-standard-format
./install.sh
```

重启所用的工具后即可使用。在 Codex 中也可以输入 `$word-standard-format` 显式调用。

更新：在仓库目录执行 `git pull`，再运行一次 `./install.sh`。

<details>
<summary><b>安装脚本的更多用法</b></summary>

| 命令 | 说明 |
|---|---|
| `./install.sh --project <项目目录>` | 只装到该项目的 `.agents/skills/`，可随项目提交，团队成员打开项目即可使用 |
| `./install.sh --dir <技能目录>` | 装到其他工具的技能目录 |
| `./install.sh --claude` | 装到 `~/.claude/skills/`，供不使用插件市场的 Claude Code（已装插件的不要再装，否则会出现两份） |
| `./install.sh --link` | 用软链接代替复制，之后 `git pull` 即可更新，适合维护者 |
| `./install.sh --uninstall` | 卸载，可与上面的位置参数组合使用 |

目标位置已有同名目录但不是本技能时，脚本会停止，不会覆盖。

</details>

<details>
<summary><b>Gemini CLI 直接安装 / Windows</b></summary>

Gemini CLI 也可以按其官方文档直接从仓库安装：

```bash
gemini skills install https://github.com/luckyhong/word-standard-format.git --path skills/word-standard-format
```

Windows：把 `skills/word-standard-format` 整个目录复制到 `%USERPROFILE%\.agents\skills\` 下，脚本用 `py -3` 运行。Windows 环境尚未经过完整测试。

</details>

### 搭配 Grok、DeepSeek 等模型

Grok、DeepSeek、Qwen、Kimi 等是模型，本技能运行在智能体工具里。选择一个支持该模型、也支持 Agent Skills 的工具即可，例如 OpenCode 原生支持 xAI（Grok），也能通过 OpenAI 兼容接口接入 DeepSeek 等模型服务。按上一节安装后，在工具中切换模型即可。

### 网页版聊天

不能执行命令的环境无法直接生成文件，可以分两步完成：

1. 把 [`SKILL.md`](skills/word-standard-format/SKILL.md)、[`text-rules.md`](skills/word-standard-format/references/text-rules.md) 和要整理的内容发给模型，请它按 [`examples/demo.json`](examples/demo.json) 的格式输出 JSON。
2. 把 JSON 保存为文件，在本机运行 `python3 skills/word-standard-format/scripts/build_docx.py 内容.json --out-dir 输出目录`。

## 使用方法

### 对话

用自然语言描述需求，附上文件或内容即可，智能体会按技能流程完成：

| 场景 | 可以这样说 |
|---|---|
| 重排 | “把这个 Word 按总编室规范排版，版本 V7”（附上 .docx） |
| 功能类文档 | “根据这些要点生成一份企业管理员的操作手册 Word，版本 V1” |
| 履职总结 | “把这份年度履职总结整理成规范 Word” |
| 对外文稿 | “把这篇公众号文章整理成 Word 底稿，编号 135” |
| 检查 | “检查这个 Word 是否符合文档编写规范” |
| 突出数据 | “生成 Word，关键数据加粗” |
| 特别要求 | “这份不要页眉”“这份总结不要目录” |

拿到文件后，在 Word 中更新目录，确认目录带页码，再按检查报告里的“交付前自检”逐项确认。

### 命令行

脚本也可以不经过智能体、单独使用（在 `skills/word-standard-format/` 目录下运行）：

```bash
python3 scripts/build_docx.py 内容.json --out-dir 输出目录                       # 生成
python3 scripts/build_docx.py 原文件.docx --out-dir 输出目录 --doc-type manual --version 7   # 重排
python3 scripts/check_docx.py 文件.docx --format                                 # 检查
```

<details>
<summary><b>build_docx.py 参数</b></summary>

| 参数 | 说明 |
|---|---|
| `--out-dir` | 输出目录，默认为当前目录；同名文件直接覆盖 |
| `--doc-type general\|manual\|article` | 文种：通用文档（默认）、功能类文档、对外文稿 |
| `--version` / `--date` | 版本号（通用文档、功能类文档必填）和发送日期（YYYY-MM-DD），用于封面、页眉和文件名 |
| `--seq` | 对外文稿的编号，用于“编号. 月日-标题”命名 |
| `--title` / `--subtitle` / `--unit` / `--dept` / `--scope` | 封面各行的文字；重排时也可以用 `--cover-json` 整体指定 |
| `--toc auto\|on\|off` / `--toc-levels 1\|2` | 目录：默认正文超过 5 页时生成，只列一级标题 |
| `--no-toc` / `--no-header` | 委托人要求不配目录、不显示页眉时使用 |
| `--bold-data off\|core\|all` | 关键数据加粗：默认不加粗；`core` 只加粗与章节标题同值的数据，`all` 加粗全部“数字＋单位” |
| `--image-width-cm` | 同组图片的统一宽度（厘米），不超过版心 |
| `--author` | 文件属性中的作者，默认留空 |

退出码：成功为 0，失败为 1。

</details>

<details>
<summary><b>check_docx.py 参数</b></summary>

| 参数 | 说明 |
|---|---|
| `--format` | 追加版式检查（页面、样式、封面、页眉、目录域、分节、表格、图片、颜色） |
| `--json` | 以 JSON 格式输出 |
| `--alias 旧称=新称` | 追加需要检查的新旧名称 |
| `--no-header` / `--no-toc` | 生成时用过同名参数的文件，检查时同样加上 |

版式和标题编号体系从文件中自动识别。退出码：没有错误为 0（可以有警告），有错误为 1，文件无法读取为 2。

</details>

<details>
<summary><b>输入格式</b></summary>

**JSON**（推荐，结构最稳定），完整写法见 [`examples/demo.json`](examples/demo.json)：

```json
{
  "meta": {"doc_type": "manual", "version": "1", "date": "2026-12-16", "bold_data": "core"},
  "cover": {"title": "示例功能操作手册", "subtitle": "（企业管理员）", "scope": "企业管理员"},
  "body": [
    {"type": "heading", "level": 1, "text": "1.功能概述"},
    {"type": "paragraph", "text": "正文……"},
    {"type": "paragraph", "runs": [{"text": "点击"}, {"text": "“提交”", "bold": true}, {"text": "完成申请。"}]},
    {"type": "image", "path": "assets/page.png", "caption": "首页总览"},
    {"type": "table", "caption": "字段说明", "header": ["字段", "说明"], "rows": [["名称", "与OA一致"]]}
  ],
  "appendices": [{"title": "常见问题", "body": ["……"]}]
}
```

封面的单位名称、编制单位有缺省值，版本和日期由 `meta` 生成；图注和表题不写编号时，会自动按“图N 图名”“表N 表名”连续编号。

**Markdown / 纯文本**（写法见 [`examples/demo-summary.md`](examples/demo-summary.md)）：

- 开头用 front matter 写 `title`、`subtitle`、`scope`、`version`、`date`、`doc_type`、`seq`；
- 按“一、”“（一）”“1.”或“1.”“1.1”“1.1.1”编号识别标题层级，也可以用 `#`；
- `1. ` 列表转为“（1）”；
- `![图名](路径)` 识别为图片，`|` 表格识别为表格。

</details>

## 版式与检查

<details>
<summary><b>版式速览</b></summary>

完整参数及每项的出处见 [`format-spec.md`](skills/word-standard-format/references/format-spec.md)。

| 项目 | 通用文档、功能类文档 |
|---|---|
| 页面 | A4，上下左右页边距 2.5 厘米 |
| 封面 | 单位名称（楷体三号）、文档名称（黑体 30 磅加粗）、副标题（楷体三号）、版本、编制单位、适用对象、日期（宋体四号），七项不得缺项 |
| 目录 | 正文超过 5 页设目录；标题“目录”黑体三号加粗；Word 目录域，自动带页码 |
| 页眉页脚 | 正文页眉“文档名称（V版本）”，小五居中带下框线；页脚居中页码，正文从 1 起；封面、目录页不加页眉页码 |
| 标题 | 四号，一级黑体加粗、二级楷体加粗、三级仿宋加粗、四级宋体；通用文档编号“一、”“（一）”“1.”“（1）”，功能类文档“1.”“1.1”“1.1.1”，两套不混用 |
| 正文 | 宋体四号，西文与数字 Times New Roman，1.5 倍行距，首行缩进 2 字符，两端对齐 |
| 图表 | 图名在图下、表题在表上，居中，连续编号；表格单倍行距、框线、小四、表头加粗、跨页重复表头 |
| 颜色 | 全文黑色，不局部改色，强调只用加粗 |
| 文件名 | `名称-YYMMDD-V版本.docx`，不加“最终版”“修改稿” |

对外文稿用公众号版式：首段标题方正公文小标宋二号居中，正文仿宋_GB2312 三号、段前段后 0.5 行、不缩进，小标题“一、”加粗；无封面、目录、页眉页码；文件名 `编号. M月D日-标题.docx`。

</details>

<details>
<summary><b>十一项检查</b></summary>

| 编号 | 检查内容 |
|---|---|
| 1 | 中文与英文、数字之间的多余空格 |
| 2 | 半角标点、连用标点、省略号、区间符号、括号配对、单引号 |
| 3 | 空格代替缩进、行末空格、连续空格 |
| 4 | 空段落、手工分页符、重复分页（空白页隐患） |
| 5 | 标题样式、编号格式、编号与层级是否对应、两套编号混用、编号粘连、年度总结标题写法 |
| 6 | 是否按篇幅配目录、目录是否已更新并带页码、目录条目与正文标题是否一致 |
| 7 | 图注、表题的格式与连续编号 |
| 8 | 称谓混用、同一概念多种叫法（如“序号1”与“步骤1”）、新旧名称并存 |
| 9 | “三个方面”这类数量表述与实际列举的项数是否一致 |
| 10 | 高频错别字、误导表述（如“可以不学”）、计划功能、占位文字 |
| 11 | 文件命名、禁用词，以及文件名、封面、页眉的版本号是否一致 |

引号、书名号内作为示例引用的内容不算错误。检查结果最后按规范表2输出交付前自检：格式、文本、表格、图片、内容、命名六项，并列出需要人工确认的事项。

</details>

## 常见问题

<details>
<summary><b>目录为什么没有页码？</b></summary>

脚本不渲染文档，无法计算页码。生成的是 Word 目录域，并设置了打开时更新：Word 提示“更新域”时选“是”即可；WPS 中右键目录选择“更新域”。交付前确认目录已出现条目和页码。

</details>

<details>
<summary><b>标题编号用“一、”还是“1.1”？</b></summary>

规范规定正式文书用“一、”“（一）”“1.”“（1）”，技术类说明可以用“1”“1.1”“1.1.1”，两套不得混用。本技能默认通用文档用前者、功能类文档用后者；生成时按标题文字自动识别，检查时混用会报错。

</details>

<details>
<summary><b>字体显示和规范不一样？</b></summary>

通用文档和功能类文档用的黑体、楷体、仿宋、宋体是 Windows 自带字体；对外文稿用的方正公文小标宋、仿宋_GB2312 需要另装。电脑上没有这些字体时，Word 会用其他字体代替显示；文件中的字体设置是正确的，在装有字体的电脑上打开即可正常显示。

</details>

<details>
<summary><b>重排会改动我的文字吗？</b></summary>

不会。重排只改版式，输出前会比对原文与新文件的文字、图片数量和表格内容，不一致就报错，不输出文件。检查发现的文字问题会列成清单，由你决定是否修改。

</details>

<details>
<summary><b>可以不要页眉、不要目录吗？</b></summary>

可以。直接说“这份不要页眉”“这份总结不要目录”即可。没有提出时，默认按规范在正文页眉写文档名称和版本；正文超过 5 页时配目录。

</details>

<details>
<summary><b>能用红色或高亮标出关键数据吗？</b></summary>

规范要求全文不局部改色，所以不提供彩色和高亮。需要突出数据时，可以说“关键数据加粗”，默认只加粗与章节标题同值的核心指标，避免满篇加粗。

</details>

<details>
<summary><b>错别字都能查出来吗？</b></summary>

不能。第 10 项检查只覆盖 [`text-rules.md`](skills/word-standard-format/references/text-rules.md) 中列出的高频错别字和提示用语，交付前仍需人工通读，并用 Word 的校对功能过一遍。

</details>

## 适配自己的标准

1. **改版式**：只改 [`format-spec.md`](skills/word-standard-format/references/format-spec.md) 末尾的 JSON 参数块（文种、页面、封面、页眉、各级标题与正文的字体字号、表格等），并同步更新上方的说明表。
2. **改文字规则**：只改 [`text-rules.md`](skills/word-standard-format/references/text-rules.md) 末尾的 JSON 词表（称谓、口径、新旧名称、提示用语、错别字、占位文字）。
3. **换规范原件**：替换 `references/source-standard.docx`，回归测试会用它做比对。
4. **改名称**：修改 `SKILL.md` 和 `.claude-plugin/` 中的名称与描述，避免与本技能混淆。

## 参与维护

修改参数或脚本后，在仓库根目录运行验收测试：

```bash
python3 tests/run_acceptance.py          # 加 --keep 可保留测试产物
```

| 验收项 | 内容 |
|---|---|
| 回归 | 重排规范原件，逐段比对文字、字体字号、行距段距、标题层级和页面设置，核对页眉 |
| 脏稿 | 构造有问题的文档，十一项检查必须全部命中并定位到段落 |
| 功能类长文 | 小数编号、10 页以上，核对封面七项、标题层级、目录域、页眉页码、版本号一致性和图片比例 |
| 通用短文 | 中文编号层级、目录自动判断、关键数据加粗、页眉开关、封面缺项与编号混用 |
| 对外文稿 | 公众号版式、无页眉页码、“编号. 月日-标题”命名 |

全部通过后再提交：递增 `.claude-plugin/plugin.json` 中的版本号并同步 README 顶部的版本徽章，再运行 `python3 examples/make_demo.py` 更新示例。智能体在本仓库工作时遵循 [`AGENTS.md`](AGENTS.md)。

<details>
<summary><b>项目结构</b></summary>

```
skills/word-standard-format/
├── SKILL.md                         技能流程（Agent Skills 格式，智能体按此执行）
├── scripts/build_docx.py            生成与重排，写出后做结构化自检
├── scripts/check_docx.py            十一项文字、结构与命名检查，--format 追加版式检查
└── references/
    ├── format-spec.md               版式参数（JSON 块为唯一的数值来源）
    ├── text-rules.md                文字规则与称谓、口径、错别字词表
    ├── source-standard.docx         《文档编写规范》V2.0 原件（公开版）
    └── text-rules-source-v1.1.docx  文字规则的旧版出处
examples/                            示例输入、示意截图、输出文件、版式示意图与生成脚本
tests/run_acceptance.py              五项验收测试
install.sh                           安装到 Codex、Cursor、Gemini CLI、OpenCode 等工具
.claude-plugin/                      Claude Code 插件与插件市场清单
AGENTS.md                            智能体在本仓库工作的说明（CLAUDE.md 引用它）
```

</details>

## 许可

本仓库暂未附开源许可证。如需在本仓库之外复制、修改或分发，请先联系仓库维护者。
