---
name: jp-academic-ppt
description: >-
  日本大学发表・ゼミ汇报・课程发表・研究发表专用「去 AI 味、基础扎实、有松弛感」PPT 制作与质检技能。
  适用于制作、重构、排版或检查面向日本高校（或日式极简「見る資料」风格）的 PowerPoint (.pptx) 演示文稿。
  包含：开工省 Token 定调提问（方案 A）、10 套低饱和日式学术配色实景样张可视化盲选、原生可编辑 python-pptx 生成库、
  真实メイリオ字体渲染预览与反「上重下空」自动视觉质检闭环。
---

# 日式学术去 AI 味 PPT 制作技能（jp-academic-ppt）

核心目标：**让听众在 3 秒内看懂逻辑，完全看不出是 AI 做的——先打牢结构、留白与可读性基础，再极度克制地用色与排版。**

## 五条铁律

1. **「見る資料」为本**：1 页只讲 1 件事（1スライド1メッセージ）；放不下就果断拆页，绝不缩字号或挤占留白；保持 40%～50% 以上呼吸感。
2. **基础优先，零无用美化**：禁止右上角重复章节标签、禁止无信息功能的装饰短线与多余分隔线、禁止每页重复底部灰框总结条、禁止圆角卡片/阴影/渐变/胶囊标签/无关插画；**平等并列项一律同色，绝不为了“用强调色”而乱变色**。
3. **反「上重下空」**：少字页绝不机械顶对齐留出底部死白，而是把内容块在页眉线与页脚之间做**垂直光学居中**（上下留白比控制在 1:1～1:1.3），并顺势放大主数字、要点或分栏字号。
4. **严格日式学术规范**：全篇统一无衬线日文黑体（`メイリオ` 等，**主题 `theme1.xml` + 正文 run + 原生图表 `<c:chartSpace>` 全链路锁死 `a:latin`/`a:ea`/`a:cs` + `lang="ja-JP"`**，严禁中文版 PowerPoint 回退宋体；段内软换行必须用 `<a:br/>` 禁原始 `\n`；簇状柱图必须设负 `overlap` + 自动拟合数据标签防重叠）；条列用**体言止め**；图题在下、表题在上；**页脚左出典・右纯数字页码同底线对齐**（不写总页数，自绘模式图写 `〜をもとに作成`）；最后停在 `まとめ`（答辩留屏，不做致谢页），参考文献置末页；每页自带 `ノート` 日语演讲备注。
5. **先自查，再交稿**：每次生成 `.pptx` 后必须跑真实字体渲染出逐页 PNG 与总览图，先过自动质检脚本再亲眼看图，修完所有溢出、重叠、孤字换行与上重下空后再交付。

---

## 标准四阶段工作流

标 **★停** 的节点等待用户确认后再推进，避免盲做浪费 Token。

### 阶段一：开工简短定调（方案 A，省 Token）★停

收到主题、报告或要求后，先通读已有材料；**能从文件读出的不问**，用 3～4 个简短聚焦问题一次问清缺项：
1. **发表场合与时长**：课堂小发表 / ゼミ文献汇报 / 毕设・学会？预计几分钟？
2. **封面缺项**：源文未写明时，确认是否补全 `授業科目名`、`学部・学科`、`学籍番号`、`氏名`。
3. **内容侧重点与素材**：本次偏重逻辑条列、数据图表还是实拍案例？是否有现成照片/图源？
4. **风格倾向**：默认「极简松弛・基础优先」，如有特别偏好（如某类色调或学校指定色）提前说明。

### 阶段二：10 选 1 配色样张可视化盲选 ★停

定调后，用本技能自带脚本生成一张**「单张代表内容页 × 10 种低饱和日式配色实景样张」**（带本次课题相关标题），把图片路径发给用户直接报编号（`01`～`10`，或自由混搭）。其中 `<SKILL_DIR>` 为本 `SKILL.md` 所在目录（Claude Code 中亦可用 `${CLAUDE_PLUGIN_ROOT}/skills/jp-academic-ppt`）：

```bash
uv run --with pillow python3 "<SKILL_DIR>/scripts/render_palette_sampler.py" \
  --title "<代表页标题>" \
  --out "<项目目录>/配色方案样张_10选1.png"
```
> 若处于离线沙盒且依赖已缓存，可加 `--offline`；若环境已装 `python-pptx` 与 `pillow`，可直接用 `python3` 运行。

* 配色完整 Token 与适用学科对照见 [references/palettes.md](./references/palettes.md)。

### 阶段三：写逐页文稿（MD）→ 原生可编辑生成（`.pptx`）

1. **先写逐页 MD 文稿**（`0_场景卡与逐页文稿.md`）：冻结每页标题、上屏原文（体言止め）、数据、出典、配图与版式分工。**严禁编造数字或文献**；源文缺漏数据/漏列参考文献标出提醒。
2. **编写生成脚本**：导入 [scripts/jp_pptlib.py](./scripts/jp_pptlib.py)（内含 10 套配色 Token、XML 东亚字体锁定、统一页脚左出典+右纯数字页码、日式三线表、矢量多边形、`picture_fit` 防拉伸裁切、`center_y` 垂直光学居中计算、`add_notes` 演讲者备注），生成原生可编辑 `.pptx`。
3. 版式原型、行距实机校准与去 AI 味禁令见 [references/layout-and-anti-slop.md](./references/layout-and-anti-slop.md)；完整日式学术写作与排版规范见 [references/jp-academic-standards.md](./references/jp-academic-standards.md)。

### 阶段四：真字体渲染 + 自动质检 + 视觉精修交付

1. **渲染逐页高清图 + 拼总览图**（使用真实 `メイリオ` 字体度量，无 GUI 弹窗阻塞）：
   ```bash
   uv run --with python-pptx --with pillow python3 "<SKILL_DIR>/scripts/render_pptx_pil.py" \
     "<成品.pptx>" "<项目目录>/preview" "<项目目录>/成品总览.png"
   ```
2. **运行自动质检**（扫描主题与图表 `a:ea` 字体锁定、双柱数据标签防重叠、段内原始 `\n`、越界、违禁圆角卡片、小字、违禁占位符/错字、**上下留白失衡/上重下空**）：
   ```bash
   uv run --with python-pptx --with pillow python3 "<SKILL_DIR>/scripts/check_jp_deck.py" \
     "<成品.pptx>" "<项目目录>/preview"
   ```
3. **亲眼看图精修**：使用图片查看工具（如 `Read` / `read_file` / `view_image`）查看 `成品总览.png` 与重点单页 PNG，重点检查：
   * 所有标题单行不换行、无单字/助词/右引号 `」` 孤悬换行；
   * 图文/标线零重叠；
   * 少字页上下留白均衡（无底部大空洞）；
   * 平等并列项颜色完全一致、强调色克制；
   * 全部页面 `warns=NONE` 且无 `上重下空` 报警后再交付。
4. **交付汇报固定三点**：
   * 本次完成了什么（页数、选定配色、版式与自查修正项）；
   * 源文未核实/缺项提醒（如漏列参考文献、缺课程名）；
   * 请用户重点把关之处（建议关闭旧 PowerPoint 窗口后打开新版检查）。

---

## 参考文档与工具清单

| 路径 | 用途 |
| :--- | :--- |
| [references/jp-academic-standards.md](./references/jp-academic-standards.md) | 日本高校官方规范（封面5要素、体言止め、図下表上、页脚出典、まとめ留屏、ノート备注、PowerPoint 实机行距校准） |
| [references/palettes.md](./references/palettes.md) | 10 套低饱和护眼日式学术色板 Token、图表色阶与严格用色纪律 |
| [references/layout-and-anti-slop.md](./references/layout-and-anti-slop.md) | 反「上重下空」垂直光学居中法、7 种学术页型原型、去 AI 味禁令与 10 秒验毒法 |
| [scripts/jp_pptlib.py](./scripts/jp_pptlib.py) | 原生 `python-pptx` 公共库（10 色板、XML 字体绑定、页脚、三线表、矢量多边形、图片防拉伸、光学居中计算） |
| [scripts/render_palette_sampler.py](./scripts/render_palette_sampler.py) | 10 选 1 配色实景样张生成器 |
| [scripts/render_pptx_pil.py](./scripts/render_pptx_pil.py) | 真实 `メイリオ` 字体度量 PPTX → 1920×1080 PNG 与总览图渲染器 |
| [scripts/check_jp_deck.py](./scripts/check_jp_deck.py) | 自动质检脚本（含上下留白失衡/上重下空检测） |
