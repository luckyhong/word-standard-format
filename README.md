<div align="center">

# word-standard-format

**说一句话，得到一份可以直接交付的规范 Word。**

按《Word 文档写作与排版标准》生成、重排、检查 .docx 的 AI 智能体技能

[![version](https://img.shields.io/badge/version-1.4.0-2f6feb)](.claude-plugin/plugin.json)
[![Agent Skills](https://img.shields.io/badge/Agent%20Skills-compatible-8250df)](https://agentskills.io)
[![Python](https://img.shields.io/badge/python-3.9%2B-3776ab)](https://www.python.org/)
[![output](https://img.shields.io/badge/output-.docx-185abd)](examples/output/)

[快速开始](#快速开始) · [效果示例](#效果示例) · [安装](#安装) · [使用方法](#使用方法) · [常见问题](#常见问题)

</div>

<p align="center">
  <img src="examples/preview.svg" alt="输出文档版式示意：封面、目录、正文" width="100%">
</p>

## 简介

写操作手册、年终总结、功能简介时，最费时间的往往不是内容，而是排版：字号、行距、页边距要对照标准一项项调，目录要手敲，交稿前还要逐页找多余的空格和错别字。

本技能把整套写作与排版标准交给 AI 智能体执行。你只需要提供内容或已有文档，它会：

| 以前 | 现在 |
|---|---|
| 对照标准逐项调字号、行距、页边距 | 一句话生成，所有参数都来自标准 |
| 手敲目录，页码与正文对不上 | 使用 Word 自动目录，已预填标题，按 F9 即生成页码 |
| 改格式时担心误删内容 | 重排前后自动比对文字、图片、表格，不一致就不输出 |
| 交稿前逐页找空格、标点、错别字 | 十项检查，定位到段落，并给出修改建议 |

适用于 Claude Code、Codex、Cursor、Gemini CLI、OpenCode、GitHub Copilot 等支持 [Agent Skills](https://agentskills.io) 的工具；后端模型不限，Claude、GPT、Grok、DeepSeek 等均可。

> 内置的标准是某单位总编室《Word文档写作与排版标准 V1.1》的**公开版**：删去了内部附录和考核条款，示例改为通用写法，版式参数与原件一致。想换成自己团队的标准，见[适配自己的标准](#适配自己的标准)。

## 功能

- **生成**：把要点、Markdown 或结构化 JSON 输出成标准 Word，带封面、目录、页眉页脚和标题样式，图注与表题自动连续编号。
- **重排**：把已有 Word 改成标准版式，保留全部文字、图片和表格，不改写一个字。
- **检查**：从空格、标点、称谓、图注编号、目录、标题样式、空白页、错别字等十个方面检查文档，分“错误”和“警告”两级，附原文片段和修改建议。

设计上的几点坚持：

- **只以标准为依据**：所有字号、行距、页边距都读取自 [`format-spec.md`](skills/word-standard-format/references/format-spec.md) 中的参数，脚本里不写死任何版式数值。
- **用样式排版**：标题、正文、图注、表格各自套用样式，不逐段手工设置格式；标题带大纲级别，导航窗格和目录都能识别。
- **生成后自检**：文件写出后重新打开，逐项核对页面、样式、目录、分节、表格和图片，有一项不合格就报错，不交出文件。
- **轻量**：只依赖 python-docx 和 lxml，不需要安装 Word 或 LibreOffice。

```mermaid
flowchart LR
    A["要点 / Markdown / JSON"] --> B["生成"]
    C["已有 Word"] --> D["重排"]
    B --> E{"结构化自检"}
    D --> E
    E -- 合格 --> F["标准 .docx"]
    E -- 不合格 --> G["报错，不输出文件"]
    F --> H["十项检查"]
    H --> I["问题清单（定位到段落）"]
```

## 快速开始

**1. 安装**（以 Claude Code 为例，其他工具见[安装](#安装)）

```
/plugin marketplace add luckyhong/word-standard-format
/plugin install word-standard-format@word-standard-format
```

**2. 对智能体说**

```
把这个 Word 按总编室标准排版。
```

**3. 打开生成的文件**，在 Word 中全选并按 F9，选择“更新整个目录”。完成。

## 效果示例

[`examples/`](examples/) 目录中有一份完整示例，内容均为虚构。

| 文件 | 说明 |
|---|---|
| [`demo.json`](examples/demo.json) | 输入：“示例学习平台课程管理功能操作手册” |
| [`output/`](examples/output/) | 输出：生成的 Word 文件和检查报告 `check-report.txt` |
| [`assets/`](examples/assets/) | 文中使用的示意截图（脚本绘制的色块，不含真实界面） |
| [`make_demo.py`](examples/make_demo.py) | 一键重新生成以上全部文件 |

示例文档包括：

- **封面**：单位、部门、文档名称、版本、适用对象、日期，逐行居中，不显示页眉页脚。
- **目录**：Word 自动目录，已预填一、二级标题。
- **正文**：三级标题，“（1）（2）”步骤，3 张图和 2 张表，图注、表题连续编号。
- **关键数据加粗**：只加粗与章节标题同值的数据，例如“1280人次”“86.5%”。
- **页眉页脚**：页眉右侧显示电话，页脚居中显示页码，正文从第 1 页起编。

检查结果：

```
[警告] 检查6·目录未更新 | 目录域 | 14条目录尚无页码 | 在Word中全选后按F9，选择“更新整个目录”，再核对页码
合计：错误 0 条，警告 1 条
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
| 重排 | “把这个 Word 按总编室标准排版”（附上 .docx） |
| 生成 | “根据这些要点生成一份操作手册 Word，序号 1，版本 V6” |
| 年终总结 | “把这份年终总结整理成标准 Word” |
| 检查 | “检查这个 Word 是否符合总编室标准” |
| 突出数据 | “生成 Word，关键数据加粗” |
| 特别要求 | “页眉不要电话”“这份总结不要目录” |

拿到文件后，在 Word 中全选并按 F9，选择“更新整个目录”，再核对目录页码与正文。

### 命令行

脚本也可以不经过智能体、单独使用（在 `skills/word-standard-format/` 目录下运行）：

```bash
python3 scripts/build_docx.py 内容.json --out-dir 输出目录            # 生成
python3 scripts/build_docx.py 原文件.docx --out-dir 输出目录 --seq 1   # 重排
python3 scripts/check_docx.py 文件.docx --format                      # 检查
```

<details>
<summary><b>build_docx.py 参数</b></summary>

| 参数 | 说明 |
|---|---|
| `--out-dir` | 输出目录，默认为当前目录；同名文件直接覆盖 |
| `--seq` / `--version` / `--date` | 文件名中的序号、版本号、日期（YYYY-MM-DD），用于按标准命名 |
| `--title` / `--unit` / `--dept` / `--scope` | 封面各行的文字；重排时也可以用 `--cover-json` 整体指定 |
| `--toc auto\|on\|off` | 目录：默认按估算页数判断，正文 5 页以上必须配目录 |
| `--no-toc` | 委托人要求不配目录时使用，不受 5 页规则限制 |
| `--no-header` | 委托人要求不显示页眉电话时使用 |
| `--bold-data off\|core\|all` | 关键数据加粗：默认不加粗；`core` 只加粗与章节标题同值的数据，`all` 加粗全部“数字＋单位” |
| `--image-width-cm` | 同类图片的统一宽度（厘米），不超过版心 |
| `--author` | 文件属性中的作者，默认留空 |

退出码：成功为 0，失败为 1。

</details>

<details>
<summary><b>check_docx.py 参数</b></summary>

| 参数 | 说明 |
|---|---|
| `--format` | 追加版式检查（页面、样式、目录域、分节、表格、图片、颜色） |
| `--json` | 以 JSON 格式输出 |
| `--alias 旧称=新称` | 追加需要检查的新旧名称 |
| `--no-header` / `--no-toc` | 生成时用过同名参数的文件，检查时同样加上 |

退出码：没有错误为 0（可以有警告），有错误为 1，文件无法读取为 2。

</details>

<details>
<summary><b>输入格式</b></summary>

**JSON**（推荐，结构最稳定），完整写法见 [`examples/demo.json`](examples/demo.json)：

```json
{
  "meta": {"seq": "1", "version": "1", "date": "2026-12-14", "bold_data": "core"},
  "cover": {"title": "示例功能操作手册（企业管理员）", "version": "（V1）", "scope": "适用对象：企业管理员"},
  "body": [
    {"type": "heading", "level": 1, "text": "1.功能权限说明"},
    {"type": "paragraph", "text": "正文……"},
    {"type": "paragraph", "runs": [{"text": "需强调的内容", "bold": true}, {"text": "其余文字。"}]},
    {"type": "image", "path": "assets/page.png", "caption": "首页总览"},
    {"type": "table", "caption": "字段说明", "header": ["字段", "说明"], "rows": [["名称", "与OA一致"]]}
  ],
  "appendices": [{"title": "常见问题", "body": ["……"]}]
}
```

图注和表题不写编号时，会自动按“图N 图题”“表N 表题”连续编号。

**Markdown / 纯文本**：

- 开头可用 front matter 写 `title`、`seq`、`version`、`date`；
- 按“1.”“1.1”“1.1.1”编号或 `#` 识别标题层级；
- `1. ` 列表转为“（1）”；
- `![图题](路径)` 识别为图片，`|` 表格识别为表格。

</details>

## 版式与检查

<details>
<summary><b>版式标准速览</b></summary>

完整参数及每项的出处见 [`format-spec.md`](skills/word-standard-format/references/format-spec.md)。

| 项目 | 标准 |
|---|---|
| 页面 | A4，上下左右页边距 2.2 厘米；页眉距边界 0.5 厘米，页脚距边界 1.3 厘米 |
| 页眉页脚 | 页眉右对齐，宋体小四；页脚居中显示页码；封面无页眉页脚，目录页不编页码，正文从 1 起编 |
| 封面 | 单位与部门（微软雅黑 18 磅加粗）、文档名称（方正公文小标宋 26 磅加粗）、版本、适用对象、日期，逐行居中 |
| 目录 | 标题“目  录”用仿宋_GB2312 20 磅加粗居中；Word 自动目录，只显示一、二级标题 |
| 标题 | 一级方正楷体_GB2312 16 磅，二级仿宋_GB2312 16 磅加粗，三级仿宋_GB2312 16 磅；编号写作“1.”“1.1”“1.1.1”，与文字紧接 |
| 正文 | 仿宋_GB2312 16 磅（三号），1.5 倍行距，首行缩进 2 字符，两端对齐 |
| 图注、表题 | 宋体 10.5 磅居中；“图N 图题”在图下，“表N 表题”在表上，全文连续编号 |
| 表格 | 宽度等于版心，0.5 磅黑色单线，表头浅灰底（F2F2F2）、加粗、居中 |
| 颜色 | 文字一律黑色，强调只用加粗 |
| 文件名 | 有版本号：`序号. 标题-YYMMDD-V版本.docx`；无版本号：`序号. M月D日-标题.docx` |

</details>

<details>
<summary><b>十项检查</b></summary>

| 编号 | 检查内容 |
|---|---|
| 1 | 中文与英文、数字之间的多余空格 |
| 2 | 半角标点、连用标点、省略号、区间符号、括号配对 |
| 3 | 空格代替缩进、行末空格、连续空格 |
| 4 | 空段落、手工分页符、重复分页（空白页隐患） |
| 5 | 标题是否套用标题样式、标题编号格式、编号与英文或数字粘连 |
| 6 | 是否按篇幅配目录、目录是否已更新、目录条目与正文标题是否一致 |
| 7 | 图注、表题的格式与连续编号 |
| 8 | 称谓混用、新旧名称并存 |
| 9 | “三个方面”这类数量表述与实际列举的项数是否一致 |
| 10 | 高频错别字、占位文字 |

引号、书名号内作为示例引用的内容不算错误。

</details>

## 常见问题

<details>
<summary><b>目录为什么没有页码？</b></summary>

脚本不渲染文档，无法计算页码。目录已预填一、二级标题，在 Word 中全选并按 F9，选择“更新整个目录”即可生成页码。在 Word 以外的软件中打开，可能不会自动更新。

</details>

<details>
<summary><b>字体显示和标准不一样？</b></summary>

标准使用方正公文小标宋、方正楷体_GB2312、仿宋_GB2312。电脑上没有安装这些字体时，Word 会用其他字体代替显示；文件中的字体设置是正确的，在安装了字体的电脑上打开即可正常显示。

</details>

<details>
<summary><b>重排会改动我的文字吗？</b></summary>

不会。重排只改版式，输出前会比对原文与新文件的文字、图片数量和表格内容，不一致就报错，不输出文件。检查发现的文字问题会列成清单，由你决定是否修改。

</details>

<details>
<summary><b>可以不要页眉电话、不要目录吗？</b></summary>

可以。标准规定委托人的特别要求优先，直接说“页眉不要电话”“这份总结不要目录”即可。没有提出时，默认按标准显示电话；正文 5 页以上默认配目录。

</details>

<details>
<summary><b>能用红色标出关键数据吗？</b></summary>

标准规定正文一律黑色、强调只用加粗，所以不提供彩色。需要突出数据时，可以说“关键数据加粗”，默认只加粗与章节标题同值的核心指标，避免满篇加粗。

</details>

<details>
<summary><b>重排结果不理想怎么办？</b></summary>

重排按规则识别封面各行和“手工加粗冒充的标题”。个别不规范的文档识别不准时，可以用 `--cover-json`、`--title` 等参数指定封面，或者先转成 Markdown / JSON 再生成。

</details>

<details>
<summary><b>错别字都能查出来吗？</b></summary>

不能。第 10 项检查只覆盖 [`text-rules.md`](skills/word-standard-format/references/text-rules.md) 中列出的高频错别字，交付前仍需人工通读。

</details>

## 适配自己的标准

1. **改版式**：只改 [`format-spec.md`](skills/word-standard-format/references/format-spec.md) 末尾的 JSON 参数块（页面、封面、页眉文字、各级标题与正文的字体字号、表格等），并同步更新上方的说明表。
2. **改文字规则**：只改 [`text-rules.md`](skills/word-standard-format/references/text-rules.md) 末尾的 JSON 词表（称谓、新旧名称、错别字、占位文字）。
3. **换标准原件**：替换 `references/source-standard.docx`，回归测试会用它做比对。
4. **改名称**：修改 `SKILL.md` 和 `.claude-plugin/` 中的名称与描述，避免与本技能混淆。

## 参与维护

修改参数或脚本后，在仓库根目录运行验收测试：

```bash
python3 tests/run_acceptance.py          # 加 --keep 可保留测试产物
```

| 验收项 | 内容 |
|---|---|
| 回归 | 重排标准原件，逐段比对文字、字体字号、行距缩进、标题层级和页面设置 |
| 脏稿 | 构造有问题的文档，十项检查必须全部命中并定位到段落 |
| 长文 | 生成 10 页以上的文档，核对标题层级、目录预填条目、分节和图片比例 |
| 选项 | 短文目录的自动判断、编号粘连、关键数据加粗，以及页眉、目录开关 |

全部通过后再提交：递增 `.claude-plugin/plugin.json` 中的版本号并同步 README 顶部的版本徽章，再运行 `python3 examples/make_demo.py` 更新示例。智能体在本仓库工作时遵循 [`AGENTS.md`](AGENTS.md)。

<details>
<summary><b>项目结构</b></summary>

```
skills/word-standard-format/
├── SKILL.md                     技能流程（Agent Skills 格式，智能体按此执行）
├── scripts/build_docx.py        生成与重排，写出后做结构化自检
├── scripts/check_docx.py        十项文字与结构检查，--format 追加版式检查
└── references/
    ├── format-spec.md           版式参数（JSON 块为唯一的数值来源）
    ├── text-rules.md            文字规则与错别字、称谓词表
    └── source-standard.docx     标准原件（公开版）
examples/                        示例输入、示意截图、输出文件、版式示意图与生成脚本
tests/run_acceptance.py          四项验收测试
install.sh                       安装到 Codex、Cursor、Gemini CLI、OpenCode 等工具
.claude-plugin/                  Claude Code 插件与插件市场清单
AGENTS.md                        智能体在本仓库工作的说明（CLAUDE.md 引用它）
```

</details>

## 许可

本仓库暂未附开源许可证。如需在本仓库之外复制、修改或分发，请先联系仓库维护者。
