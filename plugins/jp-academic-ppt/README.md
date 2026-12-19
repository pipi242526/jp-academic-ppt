# JP Academic PPT v1.5.2 · 2026-12-19

日本大学课堂、实地调查、ゼミ、文献阅读和提案发表共用的 PowerPoint 插件。以用户的原始材料为准，保留个人经历、日语表达及课程规定。用日语备注说明每页内容，把观察和推测分开。[CF-R](skills/jp-academic-ppt/references/cf-r.md) 和[学术写作](skills/jp-academic-ppt/references/academic-writing.md) 已内置，优先复用宿主现有能力，按需补缺。

**v1.5.2** 制作方向、配色和三页样稿按顺序用宿主原生选项卡确认。每次等用户回复，本次任务中已指定的选择直接沿用。缺少选项工具时展示编号选项，同样停下等待。

**v1.5.1** 按目录页段给正文标题自动加章号。整稿检查逐页拦截漏号、跳号、倒序、格式混用和越界。传入 `--chapter-pages` 可核对换章位置。目录不显示页段，总结仅在目录列出时编号。

修复整段文字在 Mac PowerPoint 中可能提前出现的问题。新增[参考稿对照、照片裁切检查、图表实图预览和放映测试](skills/jp-academic-ppt/references/field-review.md)。Mac 可记录每次单击前后的目标区域，Windows 可选检查页序。基础制作无需安装 Office 自动化组件。

## 安装与使用

Claude Code 可从仓库安装。

```text
/plugin marketplace add pipi242526/jp-academic-ppt
/plugin install jp-academic-ppt@jp-academic-ppt-marketplace
```

Codex 可使用以下命令。

```bash
codex plugin marketplace add https://github.com/pipi242526/jp-academic-ppt
codex plugin add jp-academic-ppt@jp-academic-ppt-marketplace
```

Antigravity 使用本目录的 plugin.json。其他支持 Agent Skills 的工具可单独复制完整的 skills/jp-academic-ppt 目录。各工具均从 [SKILL.md](skills/jp-academic-ppt/SKILL.md) 读取流程。成稿需要 Python 3.10+、python-pptx、Pillow 和日文字体。

1. 按[发表类型](skills/jp-academic-ppt/references/presentation-types.md)确认目录、内容和视觉方向。
2. 使用同一内容比较 12 套配色，确认后预览三页实际样稿。
3. 生成整稿，正文默认含照片与可编辑表格，按需署明外部来源。保留第 2 页目录（编号与标题）、倒数第二页总结、末页文献。核对[图表与证据](skills/jp-academic-ppt/references/academic-evidence.md)、[讲稿和问答](skills/jp-academic-ppt/references/delivery-and-qa.md)，检查每页实图。

建议请求「把现场观察笔记整理成 10 页日语发表，时限 6 分钟含 1 分钟问答。保留我的亲身经历，先给我看日语目录和重点。」
