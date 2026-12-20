# 更新记录

## v1.7.2 · 2026-12-20

- 样稿图表按系列核对名称、分类与数值。兼容旧批准记录。
- 按页面内容核对目录编号和普通页码，兼容文本框改名。配色区分色号「2」与顺序「第二套」。
- 增加 Python 环境探测和发布测试中的隐私扫描，保持三步确认流程。

## v1.7.1 · 2026-12-20

- 测试数据改用虚构示例。照片转换使用独立目录和独占写入，遇到重名自动编号。
- 图题与图片署名分别处理。按计划核对目录标题和顺序，兼容已有项目。
- 制作与质检共用柱状图计算。整合封面、实拍和确认流程的说明。

## v1.7.0 · 2026-12-19

本次依据真实大学课题制作复盘（见 [field-findings-v1.5.1.md](field-findings-v1.5.1.md)）逐项强化了封面美观、本人实拍处理、表格可读性与日文排版质检：

- **封面智能配图（`add_cover`）**：支持 `photo` / `credit` / `photo_layout="auto"|"top"|"bottom"|"left"|"right"` / `crop`；`auto` 按原图长宽比自动选型（横幅风景满出血上/下全景，竖幅人像满高右/左分栏），4 行署名自动抬升防贴底。
- **本人实拍免出典 + 裁切（`add_photo`）与 iPhone HEIC 预处理（`prepare_photos.py`）**：本人实拍传 `credit=None` 免写外部出典，支持 `caption` 图题与精准边缘裁切；`prepare_photos.py` 软解 `.HEIC`、防黑屏校验并生成带编号联系表。
- **柔和斑马纹三线表（`add_three_line_table`）与单对象呼出块（`add_callout`）**：默认开启隔行斑马纹与共享上下细横线（兼容纸底配色）；`add_callout()` 将底色与文字合为单一对象，彻底避免点击动画提前露出空色框。
- **三项新增深层质检**：`render_pptx_pil.py` 自动检出日文行首禁则标点（`KINSOKU_LINE_START`）与 1～2 字孤字折行（`ORPHAN_WRAP`）；`check_jp_deck.py` 自动检出同稿重复配图（SHA-256）与动画文本框下方未动画底框。

### v1.6.0 基础能力延续
- 一份项目记录保存要求、页段、待答问题、选择、样稿校验值与检查摘要。调整内容保留配色，换色后重审样稿。
- 样稿提前检查章号、照片和表格。整稿重读时按已登记的页段及样稿复核对应页面。隐藏页逐页报告。见[质检与放映](../plugins/jp-academic-ppt/skills/jp-academic-ppt/references/quality-check.md)。
- 论文和实地报告复用已有 CF-R 与学术写作，缺项由内置方法补齐。[按需读取](../plugins/jp-academic-ppt/skills/jp-academic-ppt/references/workflow.md)的指南整合为 8 份，保留 12 套配色、七校教材和原文复核。
