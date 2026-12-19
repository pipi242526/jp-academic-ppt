---
name: jp-academic-ppt
description: >-
  制作、重做或质检日本大学课堂、实地调查、ゼミ和研究发表的原生可编辑 PPTX。
  论文转发表默认使用 CF-R 精读和学术写作，优先复用已有能力，缺项自动用内置版。支持日语发表、日语讲稿、12 套配色、三步交互确认和版式检查。
---

# JP Academic PPT v1.7.0 · 2026-12-19

新作或重做先读[确认流程](references/workflow.md)，用 `python3 scripts/review.py "$project" status` 续做。使用工作区内独立项目目录，保留原件。仅质检或局部修改直达对应步骤，其他问题列作建议。

**方向、配色、三页样稿按顺序分别确认。** 本次已明确指定的选择直接记录，缺项先展示再用宿主原生选择器提问，等真实回复后才进入下一步。原生工具不可用时给编号文字选项，同样等待。只按用户明确要求跳过指定步骤。

## 1. 方向

以原材料为准。论文、文献、研究及实地报告先做 [CF-R](references/academic-reading.md) 和[学术写作](references/academic-writing.md)，复用已有分析和技能，缺项用内置方法。保留本人观察，区分引用与推测，按[证据](references/evidence.md)定位关键内容。参考稿按[实图对照](references/quality-check.md)提取风格。

按[设计指南](references/design.md)推荐一个方向，展示具体日语目录、各章页段、内容取舍和视觉重点。正文默认至少一张相关实景照片和一张可编辑原生表格，说明来源和用途。仅用户明确取消时省去相应项目。确认方向，记录计划。

## 2. 配色

按[配色](references/palettes.md)用相同的真实标题和两条内容展示 4 套推荐和 12 套总览，确认色号。指定配色直接沿用。调整内容时保留配色。

## 3. 三页样稿

默认封面、照片页和表格页。用户点名的难页优先。正文用 `chapter_title(标题, 章号)` 和预计正式页码，每页附日语讲稿。用 `review.save` 保存独立样稿，按第 5 步检查并展示三页实图。调整后另存并重新确认。

## 4. 整稿

先通过 `review.check(project, "final")`。写逐页文稿，列出标题、上屏内容、视觉重点、素材、来源和讲稿。复用获批样稿的生成函数，按[发表规范与七校资料](references/academic-standards.md)和 [jp_pptlib.py](scripts/jp_pptlib.py) 制作原生对象。

整稿为 **表紙 → 第 2 页独立目次 → 正文 → 倒数第二页まとめ → 末页引用文献・参考文献リスト**，全计入页数。课程要求冲突时说明具体差异，请用户决定。封面配图优先使用 `add_cover(..., photo=..., photo_layout="auto")`，按原图长宽比自动匹配全景或竖幅分栏；本人实地实拍照片用 `add_photo(..., credit=None, caption=...)` 免写外部出典，iPhone `.HEIC` 批次先用 `scripts/prepare_photos.py` 转正校验。目录用 `add_agenda(..., pages=页段列表)`，列 3～5 项编号及标题，省去右侧页段。每张正文用 `add_header` 按正式页码加章号，同章沿用「1. 标题」，总结仅在目录列出时编号。表格用 `add_three_line_table`（默认柔和斑马纹），动画呼出块用 `add_callout` 避免空框露底。保留普通页码，按需注明外部出处，省去本人原稿自引。逐页写日语备注，用 `review.save` 另存。

## 5. 验收与交付

按[质检与放映](references/quality-check.md)逐页检查实图和实际文件，复核章节、讲稿和时长、图表、出处及与原文的对应。动画或用户要求实测时验证实际放映。修复后重检。交付原生 PPTX，说明页数、主要结构、照片和表格位置、检查结果与待确认项。

脚本相对本技能目录运行。Python 3.10+、python-pptx>=1.0、Pillow>=10，需日文字体。预览字体可用 JP_PPT_FONT、JP_PPT_FONT_BOLD、JP_PPT_FONT_ZH 指定。遇到 CHART_NATIVE_PREVIEW_REQUIRED 时使用 PowerPoint 或 LibreOffice 导出整稿实图，保留原生图表。
