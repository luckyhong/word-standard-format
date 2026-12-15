# AGENTS.md

本仓库是 Agent Skills 格式的技能 `word-standard-format`：按《Word 文档写作与排版标准》生成、重排、检查 Word（.docx）。技能本体在 `skills/word-standard-format/`，适用于任何能读文件、能执行命令的智能体工具，与所用模型无关。

## 用户要处理 Word 时

用户要求按标准排版、生成或检查 Word 时，读取 `skills/word-standard-format/SKILL.md` 并按其中的流程执行，即使当前工具没有安装该技能。脚本用 `python3` 直接运行，首次运行会自动安装依赖。

## 修改本仓库时

- 版式数值只写在 `skills/word-standard-format/references/format-spec.md` 的 JSON 块，文字规则词表只写在 `references/text-rules.md` 的 JSON 块，不在脚本里写死。
- 脚本只依赖 python-docx 和 lxml；不引入 LibreOffice、Word 或任何渲染、转图片步骤。
- 排版用样式解决，不逐段设置手工格式。
- `SKILL.md` 保持工具无关：用祈使句，500 行以内，不写某个智能体工具专属的用法。技能目录里不放 README、CHANGELOG 等附属文件。
- 改完在仓库根目录运行 `python3 tests/run_acceptance.py`，四项全部通过后：
  1. 递增 `.claude-plugin/plugin.json` 的 `version`，同步 README 中的“当前版本”；
  2. 运行 `python3 examples/make_demo.py` 更新示例。
- 示例和测试只用虚构内容；不提交个人信息、本机路径、账号或密钥。
