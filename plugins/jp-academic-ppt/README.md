# JP Academic PPT v1.7.0 · 2026-12-19

日本大学课堂、实地调查、ゼミ、文献阅读和提案发表共用的 PowerPoint 插件。以用户的原始材料为准，保留个人经历、日语表达及课程规定。用日语备注说明每页内容，把观察和推测分开。[CF-R](skills/jp-academic-ppt/references/academic-reading.md) 和[学术写作](skills/jp-academic-ppt/references/academic-writing.md) 已内置，优先复用宿主现有能力，按需补缺。

v1.7.0 新增智能封面构图（`add_cover`）、本人实拍免出典与裁切（`add_photo`）、iPhone `.HEIC` 预处理（`prepare_photos.py`）、默认柔和斑马纹三线表（`add_three_line_table`）、单对象动画呼出块（`add_callout`），以及日文行首禁则/孤字折行、重复配图与动画底框分离质检。

[流程与项目记录](skills/jp-academic-ppt/references/workflow.md)支持三步原生确认和文字备选。调整内容保留配色。按[质检流程](skills/jp-academic-ppt/references/quality-check.md)核对隐藏页、章号、三页样稿与对应整稿，验证图表及放映。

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

1. 按[发表类型](skills/jp-academic-ppt/references/academic-writing.md)确认目录、内容和视觉方向。
2. 未指定配色时使用同一内容比较 12 套配色，确认后预览三页实际样稿。
3. 生成整稿，正文默认含照片与可编辑表格，按需署明外部来源。保留第 2 页目录（编号与标题）、倒数第二页总结、末页文献。核对[图表与证据](skills/jp-academic-ppt/references/evidence.md)、[讲稿和问答](skills/jp-academic-ppt/references/academic-writing.md)，检查每页实图。

建议请求「把现场观察笔记整理成 10 页日语发表，时限 6 分钟含 1 分钟问答。保留我的亲身经历，先给我看日语目录和重点。」
