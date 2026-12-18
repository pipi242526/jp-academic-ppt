---
name: jp-academic-ppt
description: >-
  制作、重做或质检日本大学课堂、实地调查、ゼミ和研究发表的原生可编辑 PPTX。
  论文转发表默认使用 CF-R 精读和学术写作，优先复用已有能力，缺项自动用内置版。支持日语发表、日语讲稿、12 套配色、样稿确认和版式检查。
---

# JP Academic PPT v1.5.1 · 2026-12-18

整稿固定为 **表紙 → 第 2 页独立「目次」（3～5 项）→ 正文 → 倒数第二页「まとめ」→ 末页「引用文献・参考文献リスト」**。全计入总页数。短发表、个人经历、重做和直接生成都保留。页数紧时精简正文。课程明文冲突时先说明差异请用户决定，助手不得擅自省略、合并或移位。

**正文默认包含相关实景照片和可编辑原生表格，各至少一处。** 仅用户明确取消某项时省去该项。个人经历与本次原稿的定位留在制作记录中，页脚出典按实际引用需要填写。目录用 01、02 等编号和标题，右侧省去页段，保留本页页码。每张正文页标题必须带对应章号，如「1. 調査の目的」。同章多页沿用同一编号。总结仅在目录列出时编号。封面、目录标题及文献页免章号。

以本技能目录为相对路径起点。各宿主共用此流程，项目文件和确认记录写入用户的工作目录。保护原件，重做另建版本目录。仅检查或局部调整时直达相应步骤，报告范围外的问题，保持其余内容原样。

独立运行需要 Python 3.10+、python-pptx>=1.0、Pillow>=10 和日文字体。预览可指定 `JP_PPT_FONT`、`JP_PPT_FONT_BOLD`、`JP_PPT_FONT_ZH`。日文 Windows 的重定向输出使用 UTF-8。Pillow 仅模拟单一簇状柱形图，遇到 `CHART_NATIVE_PREVIEW_REQUIRED` 时用 PowerPoint 或 LibreOffice 导出整稿实图再验收，保留原生图表。

收到参考稿时先按[实图对照与放映](references/field-review.md)提取风格，说明沿用与调整的细节。照片逐页核对主体，数字按比较关系选图。

## 1. 确认方向 ★停

读[原材料与确认记录](references/creative-brief.md)，按[发表类型](references/presentation-types.md)选择主线。论文、文献、研究报告和实地调查默认先精读再写作。分别复用已有分析与可用技能，缺项自动执行[内置 CF-R](references/cf-r.md)和[内置写作](references/academic-writing.md)的对应部分。先按[原文复核](references/source-review.md)记录关键经历和论据，再按材料确定照片来源与表格内容，查[证据与出典](references/academic-evidence.md)。按[视觉方向](references/style-profiles.md)给一项具体推荐。

用原材料中的证据说明取舍，给出**日语目录、各章预计页段、拟用照片和表格内容**。一次确认想要的样子、内容重点、具体调整，只补问影响制作的缺项。先停在方案。

## 2. 选择配色 ★停

按[配色说明](references/palettes.md)用同一真实标题和两条内容生成 4 套推荐及全部 12 套总览，说明首选。可换一批、从图或旧稿取色、按色号混搭。单独报色号只确认配色。

## 3. 审阅三页样稿 ★停

先写三页试稿，按[发表规范](references/jp-academic-standards.md)、[版式](references/layout-and-anti-slop.md)和[讲稿](references/delivery-and-qa.md)生成独立可编辑样稿。默认抽取封面、实际照片页、原生表格页；指定检查其他页面时按需替换，优先复现用户点名的难页。保留预计正式页码，用 `chapter_title(标题, 章号)` 给样稿正文添加对应章号，附整稿目录页段。按第 5 步检查，展示三页实图，请用户确认内容和版式。

每个 ★停 都先展示结果并结束回复，收到本步明确决定再继续。用 [review.py](scripts/review.py) 分步记录。用户明确简化确认时只跳过指定环节，仍执行整稿结构与质检。

## 4. 制作整稿

写 `0_场景卡与逐页文稿.md`，逐页列标题、视觉焦点与阅读顺序、上屏文字、图像、数据来源、页型和讲稿。按[版式与证据](references/layout-and-anti-slop.md)选择照片特写、原生图表、路线图或文字对照。将关键主张及其证据定位随文稿保存在项目内。套用已确认样稿的生成函数，按内容调整。用 [jp_pptlib.py](scripts/jp_pptlib.py) 制作原生对象，按[章节规划](references/jp-academic-standards.md)在封面后调用 `add_agenda(..., pages=页段列表)`，用 `add_header` 按正式页码自动编号，正文用 `add_photo` 和 `add_three_line_table`，每页写入日语备注。交互流程用 `review.save`，直接生成先运行 `deck_structure.require_structure(prs)`。按发表场景准备时间分配及问答。插件回归测试按用户已指定的参考方向单独制作，保留测试标识和实际选择，禁止将自动选色、样稿或测试结果记为用户确认。

## 5. 验收与交付

样稿和整稿使用各自的预览目录，输出路径指向项目。按宿主环境选择 Python 解释器。

```bash
python3 scripts/render_pptx_pil.py "$deck" "$preview" "$overview"
python3 scripts/check_jp_deck.py "$deck" "$preview" --chapter-pages 3-4 5-7 8-10
```

- 整稿将示例页段换成实际规划。逐页核对章节，在换章处复查标题内容及折行。独立样稿去掉 `--chapter-pages` 和页段参数。
- 仅独立三页样稿在检查命令后加 `--sample`。修复渲染警告、检查错误并重跑。对照参考稿检查信息密度、图片细节与讲稿深度。看总览及重点单页，复核左右重心、连续版式、日文换行、图表标注和溢出。有动画或用户要求实测时，按[放映流程](references/field-review.md)核验目标出现时机和实际页码，明确记录实测范围。
- 学术内容按[原文一致性检查](references/source-review.md)核对实际 PPTX 和原材料，检查数字、出处、亲身经历和推测语气。
- 核对目录名称、顺序与正文，结论与证据，备注与时间，图片、表格、图表、动画触发、文件名等本次要求。交付原生文件，说明总页数、目录、总结、文献页码、照片和表格的位置及实测结果。标明仍需确认之处。
- 查阅规则出处或遇到课程差异时再读[七校教材与适用范围](references/university-guidelines.md)。
