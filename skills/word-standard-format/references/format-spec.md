# 版式参数（format-spec）

来源：`source-standard.docx`（《总编室Word文档写作与排版标准-V1.1》公开版：删去内部群聊记录附录与考核扣款条款，项目名称示例改为通用示例；版式设置与原件一致）。
【实】= 从该文件 document.xml / styles.xml / header1.xml / footer1.xml 实际读出；【文】= 条文规定；【定】= 实际与条文冲突或缺项，经总编室 2026-12-08 确认的取值。

本文件末尾的 JSON 块是 `build_docx.py` 与 `check_docx.py` 唯一的数值来源，脚本启动时解析它。修改参数只改 JSON 块，并同步改上方说明表。

单位约定：twips（1/20 磅，567 twips≈1 厘米）；字号用半磅（sz，32=16 磅）；`*_lines` 为百分之一行（50=0.5 行）；`*_chars` 为百分之一字符（200=2 字符）；行距 `line` 配 `lineRule=auto` 时 240=单倍、360=1.5 倍。

## 页面与页眉页脚

| 项目 | 参数 | 来源 |
|---|---|---|
| 纸张 | A4，11906×16838 twips | 【实】【文】2.1（一） |
| 页边距 | 上下左右 1247 twips（2.2 厘米） | 【实】【文】 |
| 页眉、页脚距边界 | 页眉 283（0.5 厘米），页脚 737（1.3 厘米） | 【实】【文】 |
| 页眉 | “电话：400-900-8863”，右对齐，宋体/Times New Roman，12 磅（小四），不加粗，黑色；委托人要求不显示时用 `--no-header`，页眉段落保留样式、不写文字 | 【实】【文】2.1（三）＋1.3（一） |
| 页脚 | PAGE 域，居中，宋体/Times New Roman，10.5 磅，阿拉伯数字 | 【实】 |
| 分节 | 第 1 节 = 封面＋目录：首页不同，封面无页眉页脚，目录页有页眉、无页码；第 2 节 = 正文：下一页分节，页码从 1 起 | 【定】1（条文 2.1（四）） |

## 封面（逐行居中，行距 1.5 倍，段后 0，无缩进，黑色）

| 行 | 字段 | 中文字体 | 字号 | 加粗 | 段前 | 来源 |
|---|---|---|---|---|---|---|
| 1 | unit 单位名称 | 微软雅黑 | 18 磅 | 是 | 3000 twips（150 磅） | 【实】 |
| 2 | dept 部门 | 微软雅黑 | 18 磅 | 是 | 240（12 磅） | 【实】 |
| 3 | title 文档名称 | 方正公文小标宋 | 26 磅 | 是 | 1600（80 磅） | 【实】【文】2.2（一） |
| 4 | version 版本/适用对象行 | 方正公文小标宋 | 16 磅 | 否 | 120（6 磅） | 【实】 |
| 5 | scope 适用范围 | 仿宋_GB2312 | 16 磅 | 否 | 1800（90 磅） | 【实】 |
| 6 | date 日期 | 仿宋_GB2312 | 16 磅 | 否 | 160（8 磅） | 【实】 |

缺省值：unit=“安星达（西安）科技有限公司”，dept=“总编室”（条文 3.4（二））。缺少的行直接省略。

## 目录

| 项目 | 参数 | 来源 |
|---|---|---|
| 目录标题 | “目  录”（两个半角空格），仿宋_GB2312，20 磅，加粗，居中，段前分页，段后 240，行距 276（1.15 倍，源文件该段未设行距、实际继承文档默认值） | 【实】【文】2.2（二） |
| 目录域 | `TOC \o "1-2" \h \z \u`，fldChar begin 带 dirty；settings 加 updateFields | 【实】【文】 |
| 目录条目 toc 1 | 仿宋_GB2312，16 磅，不加粗，1.5 倍，段前 0.5 行，顶格，右对齐制表位 9412 点状前导符 | 【文】2.2（三）＋【定】8 |
| 目录条目 toc 2 | 同 toc 1，左缩进 2 字符 | 【定】8 |
| 是否配目录 | 估算正文 ≥ `toc_min_pages`（5）页必须配目录；`--toc auto`（默认）在估算 ≥ 5−`toc_auto_margin` 页时生成，低于时不配（封面后直接正文）；`--toc on/off` 强制；委托人要求不配目录时用 `--no-toc`（JSON `meta.toc="none"`），不受 5 页限制，检查同加 `--no-toc` | 【文】2.2（六）＋估算余量＋1.3（一） |
| 预填条目 | 目录域结果预先写入一、二级标题文字＋制表位，页码留空，打开 Word 更新域后生成页码与超链接；无标题时写 `toc_placeholder` | 【文】2.2（三）（四） |
| 页数估算 | 不渲染：从第一个标题起，段落按 `chars_per_line` 字折行，表格每行 `table_row_lines` 行，图片按高度折行，`lines_per_page` 行/页；仅用于判断是否配目录 | 估算，非条文 |

## 标题（均基于内置 heading 1/2/3，样式内设置，不逐段手工格式）

| 级别 | 中文字体 | 字号 | 加粗 | 对齐/缩进 | 行距/段前段后 | 其他 | 来源 |
|---|---|---|---|---|---|---|---|
| Heading 1 | 方正楷体_GB2312 | 16 磅 | 否 | 顶格 | 1.5 倍，0/0 | 与下段同页、段中不分页，大纲 1 级，编号“1.标题” | 【实】【文】2.3（一） |
| Heading 2 | 仿宋_GB2312 | 16 磅 | 是 | 顶格 | 1.5 倍，0/0 | 同上，大纲 2 级，编号“1.1标题” | 【实】【文】2.3（二） |
| Heading 3 | 仿宋_GB2312 | 16 磅 | 否 | 顶格 | 1.5 倍，0/0 | 同上，大纲 3 级，不进目录，编号“1.1.1标题” | 【定】7 |

只有正文第一个一级标题随分节另起页，其后各章不另起页【实】。附录标题用 Heading 1，形如“附录A 标题”。

## 正文

中文仿宋_GB2312、西文 Times New Roman，16 磅（三号），不加粗，黑色；1.5 倍行距；段前段后 0；首行缩进 firstLineChars=200；两端对齐。【实】【文】2.4（一）

## 图片、图注、表格

| 项目 | 参数 | 来源 |
|---|---|---|
| 图片段落 | 嵌入型，居中，无缩进，单倍行距，段前段后 0，与下段同页；宽度不超过版心 9412 twips（16.6 厘米），等比缩放 | 【文】2.5（一）＋【定】9 |
| 图注 caption | 图片下方，宋体/Times New Roman，10.5 磅，不加粗，居中，单倍行距，段前段后 0，格式“图N 图题” | 【文】2.5（四）＋【定】6 |
| 表题 | 表格上方，同图注，另加段前 0.5 行、与下段同页，格式“表N 表题” | 【文】2.6（二）＋【定】5、6 |
| 表格 | 固定布局，总宽 9412 = 版心，居中，单元格宽度与网格一致；外框和内线单线 0.5 磅（sz=4）黑色；单元格左右边距 108 | 【文】2.6（四）＋【实】＋【定】2、4 |
| 表内文字 | 宋体/Times New Roman，10.5 磅，单倍行距，段前段后 40（2 磅），无缩进，单元格垂直居中 | 【实】【文】 |
| 表头 | 底色 F2F2F2，加粗，水平居中；每行不跨页，首行跨页重复 | 【实】【文】＋【定】3 |
| 表体对齐 | 文本左对齐，数字右对齐，日期与短值（≤4 字）居中，同列一致 | 【文】2.6（三）＋【定】3 |
| 表格后 | 表格后的第一段段前 0.5 行 | 【定】5 |

## 颜色

文字一律 000000；唯一底色为表头 F2F2F2；样式中不得保留主题色（4F81BD 等）与主题字体属性（asciiTheme/eastAsiaTheme 等）。【实】【文】2.7

## 关键数据加粗（可选，默认关闭）

强调只用加粗、不用彩色（2.7（一））。`--bold-data core` 只加粗正文中与所在章节标题同值的数据（标题即本节核心指标）；`--bold-data all` 加粗正文中全部“数字＋单位/百分号”。日期（年月日）、版本号（V、版）、序数（第N）不加粗；只作用于正文段落，不作用于标题、图注、表格。用字符样式 `WSF Key Data`（仅加粗）实现，不逐段手工设格式。单位表见 JSON `key_data.units`。

## 文件命名（条文 3.5，【定】10）

- 给了版本号：`{序号}. {标题}-{YYMMDD}-V{版本}.docx`，如“1. 承包商培训功能操作手册（企业管理员）-261207-V6.docx”。
- 未给版本号：`{序号}. {M月D日}-{标题}.docx`，如“130. 12月8日-隧道着火：怎么防怎么救.docx”。
- 未给序号：省略“{序号}. ”前缀并给出警告。同名文件覆盖写入，不留副本。

## 机读参数（脚本唯一数值来源）

```json
{
  "version": "V1.1",
  "latin_font": "Times New Roman",
  "color": "000000",
  "page": {"width": 11906, "height": 16838, "top": 1247, "bottom": 1247, "left": 1247, "right": 1247, "header": 283, "footer": 737, "gutter": 0},
  "content_width": 9412,
  "header": {"text": "电话：400-900-8863", "east_asia": "宋体", "sz": 24, "bold": false, "jc": "right"},
  "footer": {"east_asia": "宋体", "sz": 21, "bold": false, "jc": "center", "field": "PAGE"},
  "cover_defaults": {"unit": "安星达（西安）科技有限公司", "dept": "总编室"},
  "cover": [
    {"key": "unit",    "style": "WSF Cover Unit",    "east_asia": "微软雅黑",       "sz": 36, "bold": true,  "before": 3000},
    {"key": "dept",    "style": "WSF Cover Dept",    "east_asia": "微软雅黑",       "sz": 36, "bold": true,  "before": 240},
    {"key": "title",   "style": "WSF Cover Title",   "east_asia": "方正公文小标宋", "sz": 52, "bold": true,  "before": 1600},
    {"key": "version", "style": "WSF Cover Version", "east_asia": "方正公文小标宋", "sz": 32, "bold": false, "before": 120},
    {"key": "scope",   "style": "WSF Cover Scope",   "east_asia": "仿宋_GB2312",    "sz": 32, "bold": false, "before": 1800},
    {"key": "date",    "style": "WSF Cover Date",    "east_asia": "仿宋_GB2312",    "sz": 32, "bold": false, "before": 160}
  ],
  "cover_line": 360,
  "toc_title": {"style": "WSF TOC Title", "text": "目  录", "east_asia": "仿宋_GB2312", "sz": 40, "bold": true, "jc": "center", "after": 240, "line": 276, "page_break_before": true},
  "toc_instr": "TOC \\o \"1-2\" \\h \\z \\u",
  "toc_placeholder": "（在Word中全选后按F9，选择“更新整个目录”生成页码）",
  "toc1": {"style_id": "TOC1", "name": "toc 1", "east_asia": "仿宋_GB2312", "sz": 32, "bold": false, "line": 360, "before_lines": 50, "left_chars": 0},
  "toc2": {"style_id": "TOC2", "name": "toc 2", "east_asia": "仿宋_GB2312", "sz": 32, "bold": false, "line": 360, "before_lines": 50, "left_chars": 200},
  "toc_tab": {"pos": 9412, "leader": "dot"},
  "headings": {
    "1": {"style_id": "Heading1", "name": "heading 1", "east_asia": "方正楷体_GB2312", "sz": 32, "bold": false, "line": 360, "before": 0, "after": 0, "outline": 0},
    "2": {"style_id": "Heading2", "name": "heading 2", "east_asia": "仿宋_GB2312",     "sz": 32, "bold": true,  "line": 360, "before": 0, "after": 0, "outline": 1},
    "3": {"style_id": "Heading3", "name": "heading 3", "east_asia": "仿宋_GB2312",     "sz": 32, "bold": false, "line": 360, "before": 0, "after": 0, "outline": 2}
  },
  "body": {"style_id": "Normal", "east_asia": "仿宋_GB2312", "sz": 32, "bold": false, "line": 360, "before": 0, "after": 0, "first_line_chars": 200, "jc": "both"},
  "body_after_table": {"style": "WSF Body After Table", "before_lines": 50},
  "image": {"style": "WSF Figure", "jc": "center", "line": 240, "before": 0, "after": 0, "max_width": 9412},
  "caption": {"style_id": "Caption", "name": "caption", "east_asia": "宋体", "sz": 21, "bold": false, "jc": "center", "line": 240, "before": 0, "after": 0},
  "table_caption": {"style": "WSF Table Caption", "before_lines": 50},
  "table": {
    "style": "WSF Table", "width": 9412, "border_sz": 4, "border_color": "000000", "cell_margin_lr": 108,
    "header_fill": "F2F2F2", "east_asia": "宋体", "sz": 21, "line": 240, "before": 40, "after": 40,
    "styles": {"header": "WSF Table Header", "left": "WSF Table Text", "right": "WSF Table Number", "center": "WSF Table Center"},
    "short_value_max_chars": 4
  },
  "toc_min_pages": 5,
  "page_estimate": {"chars_per_line": 29, "lines_per_page": 25, "table_row_lines": 1.3, "toc_auto_margin": 1},
  "key_data": {"style": "WSF Key Data", "units": ["万元", "亿元", "人次", "人日", "人天", "工日", "小时", "分钟", "%", "‰", "倍", "项", "个", "处", "次", "人", "名", "门", "家", "篇", "条", "款", "套", "台", "份", "例", "场", "页", "张", "位", "批", "轮", "万", "亿", "元", "天", "周", "秒"]},
  "naming": {"versioned": "{seq}. {title}-{yymmdd}-V{version}.docx", "article": "{seq}. {month}月{day}日-{title}.docx"}
}
```
