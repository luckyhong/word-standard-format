# word-standard-format

Claude Code 插件：按《总编室Word文档写作与排版标准》生成、重排、检查 Word（.docx）文档。

- **生成**：把要点、Markdown 或结构化 JSON 输出成带封面、自动目录、页眉页脚、标题样式的标准 Word。
- **重排**：把已有 Word 改成标准版式，保留全部文字、图片和表格，不改写文字。
- **检查**：列出空格、标点、称谓、图注编号、目录、标题样式、空白页、错别字等问题，定位到段落。

## 安装

需要 Claude Code 和 Python 3.9 及以上。在 Claude Code 中执行：

```
/plugin marketplace add luckyhong/word-standard-format
/plugin install word-standard-format@word-standard-format
```

重启 Claude Code 即可使用。首次运行会自动把 python-docx、lxml 装到 `~/.cache/word-standard-format/venv`（需联网）。

更新：`/plugin marketplace update word-standard-format`

## 使用

直接对 Claude 说：

- “把这个 Word 按总编室标准排版”（附 .docx）
- “根据这些要点生成一份操作手册 Word，序号 1，版本 V6”
- “检查这个 Word 是否符合总编室标准”

- “生成 Word，页眉不要电话”（默认按标准显示电话，委托人要求时才去掉）
- “年终总结不要目录”（`--no-toc`，委托人要求时不受 5 页配目录规则限制）
- “生成 Word，关键数据加粗”（加粗与章节标题同值的数据；不使用彩色，标准规定强调只用加粗）

正文估算 5 页以上自动配目录，目录已预填一、二级标题；拿到文件后在 Word 中全选按 F9，选“更新整个目录”生成页码。

## 目录结构

```
skills/word-standard-format/
├── SKILL.md                     技能流程
├── scripts/build_docx.py        生成与重排，生成后结构化自检
├── scripts/check_docx.py        十项文字与结构检查，--format 追加版式断言
└── references/
    ├── format-spec.md           版式参数（JSON 块为唯一数值来源）
    ├── text-rules.md            文字规则与错别字、称谓词表
    └── source-standard.docx     标准原件（公开版）
tests/run_acceptance.py          四项验收
```

## 维护

修改版式参数只改 `references/format-spec.md` 的 JSON 块；增删错别字或称谓只改 `references/text-rules.md` 的 JSON 块。改完运行：

```
python3 tests/run_acceptance.py
```

四项（回归重排标准原件、脏稿十项检查、10 页以上长文、短文目录、关键数据与页眉选项）全部通过后再提交，并在 `.claude-plugin/plugin.json` 中递增版本号。
