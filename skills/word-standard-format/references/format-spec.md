# 版式参数（format-spec）

来源：`source-standard.docx`（《文档编写规范》V2.0 公开版：删去考核奖惩条款和内部期刊引用，版式设置与原件一致）。
【文】= 规范条文；【实】= 从规范原件 document.xml / styles.xml / header*.xml 实际读出（条文没写的以此为准）；【样】= 规范指定的参照文件（公众号样式参照《一份合格制度：到底该怎么写》，功能类文档参照承包商培训功能操作手册）；【定】= 条文与原件都没写，按 2026-12-16 分析结论取值。

本文件末尾的 JSON 块是 `build_docx.py` 与 `check_docx.py` 唯一的数值来源，脚本启动时解析它。修改参数只改 JSON 块，并同步改上方说明表。

单位约定：twips（1/20 磅，567 twips≈1 厘米）；字号用半磅（sz，28=14 磅=四号）；`*_lines` 为百分之一行（50=0.5 行）；`*_chars` 为百分之一字符（200=2 字符）；行距 `line` 配 `lineRule=auto` 时 240=单倍、360=1.5 倍。

## 文种、版式与编号

| 文种 `doc_type` | 适用 | 版式 `layout` | 默认编号 | 来源 |
|---|---|---|---|---|
| `general` 通用文档（默认） | 履职总结、工作计划、汇报材料、说明类文件 | `standard` | 中文编号“一、（一）1.（1）”，最多四级 | 【文】三（二） |
| `manual` 功能类文档 | 功能简介、操作手册、功能模块文档 | `standard` | 小数编号“1.／1.1／1.1.1”，最多三级 | 【文】三（二）技术类说明＋【样】承包商手册 |
| `article` 对外文稿 | 公众号等对外文稿的 Word 底稿 | `article` | 中文编号“一、” | 【文】九（三）＋【样】《一份合格制度》 |

- 编号写进标题文字，与文字紧接，不加空格。两套编号不得混用【文】三（二）；脚本按标题文字自动识别编号体系，混用时报错。
- 小数编号的一级写作“1.标题”（带点），二级起“1.1标题”“1.1.1标题”【样】。
- 标题末尾不加句号；标题一律黑色；标题与其后正文同页【文】三（三）。

## 标准版式 `standard`（通用文档、功能类文档）

### 页面与页眉页脚

| 项目 | 参数 | 来源 |
|---|---|---|
| 纸张 | A4，11906×16838 twips | 【文】二（一） |
| 页边距 | 上下左右 1417 twips（2.5 厘米）；版心宽 9072 | 【文】二（一） |
| 页眉、页脚距边界 | 850（1.5 厘米） | 【实】 |
| 页眉 | 正文页写“文档名称（V版本）”，如“文档编写规范（V2.0）”；宋体小五（9 磅），不加粗，居中，下方 0.75 磅单线 | 【文】二（四）＋【实】 |
| 页脚 | PAGE 域，居中，宋体小五，阿拉伯数字 | 【文】二（四）＋【实】 |
| 分节 | 第 1 节 = 封面＋目录：页眉页脚为空；第 2 节 = 正文：下一页分节，页码从 1 起 | 【文】二（四）（目录页也不加页眉页码，只能分节实现） |

### 封面（逐行居中，行距 1.5 倍，无缩进，黑色；7 项不得缺项，版本号不得留空）

| 行 | 字段 | 写法 | 中文字体 | 字号 | 加粗 | 段前 | 段后 | 来源 |
|---|---|---|---|---|---|---|---|---|
| 1 | unit 单位名称 | 安星达（西安）科技有限公司 | 楷体 | 16 磅（三号） | 否 | 1440 | 840 | 【文】二（二）＋【实】 |
| 2 | title 文档名称 | 原文 | 黑体 | 30 磅 | 是 | 0 | 320 | 【实】 |
| 3 | subtitle 副标题 | 原文 | 楷体 | 16 磅 | 否 | 0 | 2640 | 【实】 |
| 4 | version 版本 | 版本：V2.0 | 宋体 | 14 磅（四号） | 否 | 0 | 200 | 【实】 |
| 5 | dept 编制单位 | 编制单位：总编室 | 宋体 | 14 磅 | 否 | 0 | 200 | 【实】 |
| 6 | scope 适用对象 | 适用对象：企业管理员 | 宋体 | 14 磅 | 否 | 0 | 200 | 【实】 |
| 7 | date 日期 | 日期：2026年12月16日 | 宋体 | 14 磅 | 否 | 0 | 200 | 【实】 |

缺省值：unit＝“安星达（西安）科技有限公司”，dept＝“总编室”。版本行由版本号生成，日期行由 `--date` 生成；没写“版本：”“编制单位：”“适用对象：”“日期：”的，脚本自动补上。

### 目录

| 项目 | 参数 | 来源 |
|---|---|---|
| 是否配目录 | 正文超过 5 页且需要导航的设目录，内容较少的不设；`--toc auto`（默认）估算超过 5−`toc_auto_margin` 页时生成；`--toc on/off` 强制；委托人要求不配时 `--no-toc` | 【文】二（三） |
| 目录标题 | “目录”，黑体三号（16 磅）加粗，居中，段前 120、段后 480，段前分页 | 【实】 |
| 目录域 | `TOC \o "1-1" \h \z \u`（默认只列一级，`--toc-levels 2` 列两级）；fldChar begin 带 dirty，settings 设 updateFields，打开时自动更新、自动带页码 | 【文】二（三）＋【实】 |
| 域结果 | 写提示语“目录将在打开文档时自动更新，如未显示页码请右键选择“更新域”。”，不手工敲条目和页码 | 【实】 |
| 目录条目 | toc 1：宋体四号，1.5 倍，顶格，右对齐制表位 9072 点状前导符；toc 2 同 toc 1，左缩进 2 字符 | 【实】＋【定】 |
| 页数估算 | 不渲染：从第一个标题起，段落按 `chars_per_line` 字折行，表格每行 `table_row_lines` 行，图片按高度折行，`lines_per_page` 行/页；只用于判断是否配目录 | 估算 |

### 标题（基于内置 heading 1—4，样式内设置，不逐段手工格式；均顶格、左对齐、1.5 倍、与下段同页、段中不分页）

| 级别 | 中文编号 | 小数编号 | 中文字体 | 字号 | 加粗 | 段前/段后 | 大纲 | 来源 |
|---|---|---|---|---|---|---|---|---|
| Heading 1 | 一、 | 1. | 黑体 | 四号 14 磅 | 是 | 280/120 | 1 | 【文】表 1＋【实】 |
| Heading 2 | （一） | 1.1 | 楷体 | 四号 | 是 | 220/100 | 2 | 【文】表 1＋【实】 |
| Heading 3 | 1. | 1.1.1 | 仿宋 | 四号 | 是 | 180/80 | 3 | 【文】表 1＋【实】 |
| Heading 4 | （1） | 不用 | 宋体 | 四号 | 否 | 140/60 | 4 | 【文】表 1＋【定】 |

只有正文第一个一级标题随分节另起页，其后各章不另起页。附录标题用 Heading 1，形如“附录A 标题”。

### 正文

中文宋体、西文与数字 Times New Roman，四号（14 磅），不加粗，黑色；1.5 倍行距；段前段后 0；首行缩进 2 字符；两端对齐。全文字体字号一致，不局部放大、缩小或改色。【文】四（一）

### 图片、图注、表格

| 项目 | 参数 | 来源 |
|---|---|---|
| 图片段落 | 嵌入型，居中，单独成行，无缩进，单倍行距，段前段后 0，与下段（图注）同页；宽度不超过版心 9072，等比缩放；settings 设“不压缩文件中的图像” | 【文】五（三）（五） |
| 图注 | 图片下方居中，“图N 图名”，宋体小四（12 磅），不加粗，单倍行距，段前 60、段后 120 | 【文】五（四）＋【定】 |
| 表题 | 表格上方居中，“表N 表名”，末尾不加标点；宋体小四，不加粗，1.5 倍，段前 120、段后 80，与下段同页 | 【文】五（二）＋【实】 |
| 表格 | 固定布局，总宽 9072＝版心，居中；外框和内线单线 0.5 磅黑色；单元格左右边距 108；每行不跨页，首行跨页重复 | 【文】五（一）＋【实】 |
| 表内文字 | 宋体小四（比正文小一号），单倍行距，段前段后 0，无缩进，单元格垂直居中 | 【文】五（一）＋【实】 |
| 表头 | 加粗，水平居中，不加底纹 | 【文】五（一）＋【实】 |
| 表体对齐 | 文本左对齐，数字右对齐，日期与短值（≤4 字）居中，同列一致 | 【定】（沿用旧标准 2.6（三）） |
| 表格后 | 表格后的第一段正文段前 0.5 行 | 【定】 |

## 公众号版式 `article`（对外文稿）

| 项目 | 参数 | 来源 |
|---|---|---|
| 页面 | A4，页边距 2.5 厘米；只有一节；无封面、目录、页眉、页码 | 【样】＋【定】页边距统一 |
| 文章标题 | 首段，方正公文小标宋二号（22 磅），不加粗，居中，1.5 倍，段前段后 0.5 行 | 【样】 |
| 正文 | 仿宋_GB2312 三号（16 磅），1.5 倍，段前段后 0.5 行，不缩进，两端对齐 | 【样】 |
| 小标题 | “一、”，仿宋_GB2312 三号加粗，段前段后 0.5 行；二级“（一）”同；三、四级不加粗 | 【样】（不沿用原文的黄色高亮，【文】四（一）不改色） |
| 图注、表题、表格 | 宋体四号（比正文小一号），其余同标准版式 | 【文】五＋【定】 |

## 颜色

文字一律 000000；表头不加底纹；样式中不得保留主题色（4F81BD 等）与主题字体属性（asciiTheme/eastAsiaTheme 等）。【文】三（三）、四（一）

## 关键数据加粗（可选，默认关闭）

强调只用加粗、不用彩色（四（一）不改色）。`--bold-data core` 只加粗正文中与所在章节标题同值的数据（标题即本节核心指标）；`--bold-data all` 加粗正文中全部“数字＋单位/百分号”。日期（年月日）、版本号（V、版）、序数（第N）不加粗；只作用于正文段落，不作用于标题、图注、表格。用字符样式 `WSF Key Data`（仅加粗）实现，不逐段手工设格式。单位表见 JSON `key_data.units`。

## 文件命名（【文】六（一）（二））

- 通用文档、功能类文档：`{名称}-{YYMMDD}-V{版本}.docx`，如“承包商培训功能操作手册（企业管理员）-261207-V7.docx”；日期为实际发送当日，改一次升一版。
- 对外文稿：`{编号}. {M月D日}-{标题}.docx`，如“135. 12月15日-你以为的经验：也可能只是重复了很久的侥幸.docx”；未给编号时省略前缀并警告。
- 文件名不加“最终版”“修改稿”等字样，名称中不用空格和特殊符号（对外文稿编号后的一个空格除外）；文件名、封面、页眉的版本号一致。

## 机读参数（脚本唯一数值来源）

```json
{
  "version": "V2.0",
  "latin_font": "Times New Roman",
  "color": "000000",
  "doc_types": {
    "general": {"layout": "standard", "numbering": "cn", "label": "通用文档"},
    "manual": {"layout": "standard", "numbering": "decimal", "label": "功能类文档"},
    "article": {"layout": "article", "numbering": "cn", "label": "对外文稿"}
  },
  "numbering": {"cn": {"max_level": 4}, "decimal": {"max_level": 3}},
  "toc_min_pages": 5,
  "page_estimate": {"chars_per_line": 31, "lines_per_page": 25, "table_row_lines": 1.3, "toc_auto_margin": 1},
  "key_data": {"style": "WSF Key Data", "units": ["万元", "亿元", "人次", "人日", "人天", "工日", "小时", "分钟", "%", "‰", "倍", "项", "个", "处", "次", "人", "名", "门", "家", "篇", "条", "款", "套", "台", "份", "例", "场", "页", "张", "位", "批", "轮", "万", "亿", "元", "天", "周", "秒"]},
  "naming": {"standard": "{title}-{yymmdd}-V{version}.docx", "article": "{seq}. {month}月{day}日-{title}.docx",
             "forbidden": ["最终版", "修改稿", "终稿", "定稿版", "修订稿"]},
  "layouts": {
    "standard": {
      "page": {"width": 11906, "height": 16838, "top": 1417, "bottom": 1417, "left": 1417, "right": 1417, "header": 850, "footer": 850, "gutter": 0},
      "content_width": 9072,
      "header": {"template": "{title}（V{version}）", "east_asia": "宋体", "sz": 18, "bold": false, "jc": "center",
                 "border": {"val": "single", "sz": 6, "space": 1, "color": "000000"}},
      "footer": {"east_asia": "宋体", "sz": 18, "bold": false, "jc": "center", "field": "PAGE"},
      "cover_defaults": {"unit": "安星达（西安）科技有限公司", "dept": "总编室"},
      "cover": [
        {"key": "unit",     "label": "",         "style": "WSF Cover Unit",     "east_asia": "楷体", "sz": 32, "bold": false, "before": 1440, "after": 840},
        {"key": "title",    "label": "",         "style": "WSF Cover Title",    "east_asia": "黑体", "sz": 60, "bold": true,  "before": 0,    "after": 320},
        {"key": "subtitle", "label": "",         "style": "WSF Cover Subtitle", "east_asia": "楷体", "sz": 32, "bold": false, "before": 0,    "after": 2640},
        {"key": "version",  "label": "版本：",     "style": "WSF Cover Version",  "east_asia": "宋体", "sz": 28, "bold": false, "before": 0,    "after": 200},
        {"key": "dept",     "label": "编制单位：", "style": "WSF Cover Dept",     "east_asia": "宋体", "sz": 28, "bold": false, "before": 0,    "after": 200},
        {"key": "scope",    "label": "适用对象：", "style": "WSF Cover Scope",    "east_asia": "宋体", "sz": 28, "bold": false, "before": 0,    "after": 200},
        {"key": "date",     "label": "日期：",     "style": "WSF Cover Date",     "east_asia": "宋体", "sz": 28, "bold": false, "before": 0,    "after": 200}
      ],
      "cover_line": 360,
      "toc_title": {"style": "WSF TOC Title", "text": "目录", "east_asia": "黑体", "sz": 32, "bold": true, "jc": "center", "before": 120, "after": 480, "line": 360, "page_break_before": true},
      "toc_instr": "TOC \\o \"1-{levels}\" \\h \\z \\u",
      "toc_placeholder": "目录将在打开文档时自动更新，如未显示页码请右键选择“更新域”。",
      "toc1": {"style_id": "TOC1", "name": "toc 1", "east_asia": "宋体", "sz": 28, "bold": false, "line": 360, "left_chars": 0},
      "toc2": {"style_id": "TOC2", "name": "toc 2", "east_asia": "宋体", "sz": 28, "bold": false, "line": 360, "left_chars": 200},
      "toc_tab": {"pos": 9072, "leader": "dot"},
      "headings": {
        "1": {"style_id": "Heading1", "name": "heading 1", "east_asia": "黑体", "sz": 28, "bold": true,  "line": 360, "before": 280, "after": 120, "outline": 0},
        "2": {"style_id": "Heading2", "name": "heading 2", "east_asia": "楷体", "sz": 28, "bold": true,  "line": 360, "before": 220, "after": 100, "outline": 1},
        "3": {"style_id": "Heading3", "name": "heading 3", "east_asia": "仿宋", "sz": 28, "bold": true,  "line": 360, "before": 180, "after": 80,  "outline": 2},
        "4": {"style_id": "Heading4", "name": "heading 4", "east_asia": "宋体", "sz": 28, "bold": false, "line": 360, "before": 140, "after": 60,  "outline": 3}
      },
      "body": {"style_id": "Normal", "east_asia": "宋体", "sz": 28, "bold": false, "line": 360, "before": 0, "after": 0, "first_line_chars": 200, "jc": "both"},
      "body_after_table": {"style": "WSF Body After Table", "before_lines": 50},
      "image": {"style": "WSF Figure", "jc": "center", "line": 240, "before": 0, "after": 0, "max_width": 9072},
      "caption": {"style_id": "Caption", "name": "caption", "east_asia": "宋体", "sz": 24, "bold": false, "jc": "center", "line": 240, "before": 60, "after": 120},
      "table_caption": {"style": "WSF Table Caption", "line": 360, "before": 120, "after": 80},
      "table": {
        "style": "WSF Table", "width": 9072, "border_sz": 4, "border_color": "000000", "cell_margin_lr": 108,
        "east_asia": "宋体", "sz": 24, "line": 240, "before": 0, "after": 0,
        "styles": {"header": "WSF Table Header", "left": "WSF Table Text", "right": "WSF Table Number", "center": "WSF Table Center"},
        "short_value_max_chars": 4
      }
    },
    "article": {
      "page": {"width": 11906, "height": 16838, "top": 1417, "bottom": 1417, "left": 1417, "right": 1417, "header": 850, "footer": 850, "gutter": 0},
      "content_width": 9072,
      "title": {"style": "WSF Article Title", "east_asia": "方正公文小标宋", "sz": 44, "bold": false, "jc": "center", "line": 360, "before_lines": 50, "after_lines": 50},
      "headings": {
        "1": {"style_id": "Heading1", "name": "heading 1", "east_asia": "仿宋_GB2312", "sz": 32, "bold": true,  "line": 360, "before_lines": 50, "after_lines": 50, "outline": 0},
        "2": {"style_id": "Heading2", "name": "heading 2", "east_asia": "仿宋_GB2312", "sz": 32, "bold": true,  "line": 360, "before_lines": 50, "after_lines": 50, "outline": 1},
        "3": {"style_id": "Heading3", "name": "heading 3", "east_asia": "仿宋_GB2312", "sz": 32, "bold": false, "line": 360, "before_lines": 50, "after_lines": 50, "outline": 2},
        "4": {"style_id": "Heading4", "name": "heading 4", "east_asia": "仿宋_GB2312", "sz": 32, "bold": false, "line": 360, "before_lines": 50, "after_lines": 50, "outline": 3}
      },
      "body": {"style_id": "Normal", "east_asia": "仿宋_GB2312", "sz": 32, "bold": false, "line": 360, "before_lines": 50, "after_lines": 50, "first_line_chars": 0, "jc": "both"},
      "body_after_table": {"style": "WSF Body After Table", "before_lines": 50},
      "image": {"style": "WSF Figure", "jc": "center", "line": 240, "before": 0, "after": 0, "max_width": 9072},
      "caption": {"style_id": "Caption", "name": "caption", "east_asia": "宋体", "sz": 28, "bold": false, "jc": "center", "line": 240, "before": 60, "after": 120},
      "table_caption": {"style": "WSF Table Caption", "line": 360, "before": 120, "after": 80},
      "table": {
        "style": "WSF Table", "width": 9072, "border_sz": 4, "border_color": "000000", "cell_margin_lr": 108,
        "east_asia": "宋体", "sz": 28, "line": 240, "before": 0, "after": 0,
        "styles": {"header": "WSF Table Header", "left": "WSF Table Text", "right": "WSF Table Number", "center": "WSF Table Center"},
        "short_value_max_chars": 4
      }
    }
  }
}
```
