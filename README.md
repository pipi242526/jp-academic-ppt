<div align="center">

<img src="./plugins/jp-academic-ppt/assets/logo.png" alt="jp-academic-ppt icon" width="128" height="128" />

# JP Academic PPT v1.7.0 · 2026-12-19

**日本大学课堂、实地调查与研究发表的原生 PowerPoint 制作和质检**

Claude Code · Codex · Antigravity · Agent Skills

</div>

## v1.7.0 · 2026-12-19

三端共用同一份[技能入口](plugins/jp-academic-ppt/skills/jp-academic-ppt/SKILL.md)，清单版本为 `1.7.0+20261219`。本次依据真实大学课题制作复盘（见 [field-findings-v1.5.1.md](docs/field-findings-v1.5.1.md)）逐项强化了封面美观、本人实拍处理、表格可读性与日文排版质检：

- **封面智能配图（`add_cover`）**：支持 `photo` / `credit` / `photo_layout="auto"|"top"|"bottom"|"left"|"right"` / `crop`；`auto` 按原图长宽比自动选型（横幅风景满出血上/下全景，竖幅人像满高右/左分栏），4 行署名自动抬升防贴底。
- **本人实拍免出典 + 裁切（`add_photo`）与 iPhone HEIC 预处理（`prepare_photos.py`）**：本人实拍传 `credit=None` 免写外部出典，支持 `caption` 图题与精准边缘裁切；`prepare_photos.py` 软解 `.HEIC`、防黑屏校验并生成带编号联系表。
- **柔和斑马纹三线表（`add_three_line_table`）与单对象呼出块（`add_callout`）**：默认开启隔行斑马纹与共享上下细横线（兼容纸底配色）；`add_callout()` 将底色与文字合为单一对象，彻底避免点击动画提前露出空色框。
- **三项新增深层质检**：`render_pptx_pil.py` 自动检出日文行首禁则标点（`KINSOKU_LINE_START`）与 1～2 字孤字折行（`ORPHAN_WRAP`）；`check_jp_deck.py` 自动检出同稿重复配图（SHA-256）与动画文本框下方未动画底框。

### v1.6.0 基础能力延续
- 一份项目记录保存要求、页段、待答问题、选择、样稿校验值与检查摘要。调整内容保留配色，换色后重审样稿。
- 样稿提前检查章号、照片和表格。整稿重读时按已登记的页段及样稿复核对应页面。隐藏页逐页报告。见[质检与放映](plugins/jp-academic-ppt/skills/jp-academic-ppt/references/quality-check.md)。
- 论文和实地报告复用已有 CF-R 与学术写作，缺项由内置方法补齐。[按需读取](plugins/jp-academic-ppt/skills/jp-academic-ppt/references/workflow.md)的指南整合为 8 份，保留 12 套配色、七校教材和原文复核。

## 效果一览

### 1. 四种页型示例（节选）

> 纯白极简封面 · 垂直居中大数页（反上重下空）· 防重叠原生 Excel 柱状图 · 日式三线表（表上/图下/按需标注出典/右下纯页码）

![Four slide types](./docs/sample-slides-preview.png)

### 2. 12 套日式学术配色样张

> 用课题中的同一组内容比较颜色。先看四套推荐，也可从全部 12 套中选择。回复编号后进入三页打样。

![12 Japanese academic palettes sampler](./docs/palette-sampler.png)

---

## 快速安装

### 1. Claude Code

**方式 A：直接从 GitHub 安装（推荐）**
```text
/plugin marketplace add pipi242526/jp-academic-ppt
/plugin install jp-academic-ppt@jp-academic-ppt-marketplace
```
或在终端执行：
```bash
claude plugin marketplace add pipi242526/jp-academic-ppt
claude plugin install jp-academic-ppt@jp-academic-ppt-marketplace
```

**方式 B：本地克隆零安装试用**
```bash
git clone https://github.com/pipi242526/jp-academic-ppt.git
claude --plugin-dir ./jp-academic-ppt/plugins/jp-academic-ppt
```

---

### 2. OpenAI Codex

**方式 A：通过 Codex 插件市场安装**
```bash
codex plugin marketplace add https://github.com/pipi242526/jp-academic-ppt
codex plugin add jp-academic-ppt@jp-academic-ppt-marketplace
```

**方式 B：作为独立 Agent Skill 安装**
```bash
git clone https://github.com/pipi242526/jp-academic-ppt.git
./jp-academic-ppt/install.sh --codex-skill
# 将技能安装到 ~/.agents/skills/jp-academic-ppt
```

---

### 3. Antigravity

```bash
git clone https://github.com/pipi242526/jp-academic-ppt.git
./jp-academic-ppt/install.sh --antigravity
# 将插件安装到 ~/.gemini/config/plugins/jp-academic-ppt
```

---

### 4. 其他 Agent Skills 工具

将完整 [jp-academic-ppt 技能目录](plugins/jp-academic-ppt/skills/jp-academic-ppt) 复制到工具支持的技能位置。保留 scripts 与 references 的相对位置。在同一工具中选择插件或独立技能一种安装方式。宿主需要能运行本地 Python 才能生成和检查文件。

复制式安装更新时，旧副本保存在 `~/.local/share/jp-academic-ppt/backups/`。CLI 报错时先检查已有安装，避免重复注册。

### 5. 一键三端全装

```bash
git clone https://github.com/pipi242526/jp-academic-ppt.git
./jp-academic-ppt/install.sh --all
```

---

## 环境依赖

需要 Python 3.10+ 和日文字体。以下命令在同一 Python 环境运行。使用 uv 时可加前缀 `uv run --with python-pptx --with pillow`。

```bash
python3 -m pip install "python-pptx>=1.0" "pillow>=10"
```

预览优先读取本机メイリオ，可设置 `JP_PPT_FONT`、`JP_PPT_FONT_BOLD` 和 `JP_PPT_FONT_ZH` 指定日文常规、粗体和中文字体文件。Pillow 预览用于检查布局，最终换行和动画以 PowerPoint 实际放映为准。用独立项目目录存放输出，避免覆盖原件。

## 工作流程

整稿固定为 **表紙 → 第 2 页独立目次（3～5 项）→ 正文 → まとめ → 末页参考文献**。短发表也保留目录。三页样稿用于审阅内容与版式。[高校教材与具体约定](plugins/jp-academic-ppt/skills/jp-academic-ppt/references/academic-standards.md)。

1. **确认方向**。规划章节、照片和表格位置，页段仅用于制作。阅读原始材料，提出内容取舍、视觉建议和需要调整的细节，等待用户回应。
2. **确认配色**。给出 4 套推荐和 12 套总览，也支持重新推荐、照片取色、参考稿取色和自定义颜色。
3. **确认样稿**。默认先交封面、照片页和原生表格页。用户要求调整时修改样稿，确认后再制作全稿。
4. **制作**。编写逐页文稿，基于通过的样稿生成原生可编辑的 `.pptx`。
5. **检查**。样稿和成品均渲染预览、检查版式及内容，再核对实际文件。

用户可明确指定跳过哪些步骤。单独质检、局部调整按指定范围执行。交互流程用项目中的 `.jp-academic-ppt.json` 记录简短的决定和样稿校验值。调整方案后复核受影响的选择，保留仍适用的明确要求。见[具体用法](plugins/jp-academic-ppt/skills/jp-academic-ppt/references/workflow.md)。

### 检查已有文件

在技能目录下运行。请把路径改为实际的项目文件。仅三页样稿使用 `--sample`，仅整稿有净讲述时限时附加 `--minutes`。输出目录中的 s01.png 等同名预览会更新。

```bash
python3 scripts/render_pptx_pil.py "$deck" "$preview" "$overview"
python3 scripts/check_jp_deck.py "$deck" "$preview" --minutes 8 --cpm 300
```

默认用 `add_photo` 标记正文照片。核对旧稿时，若实拍图缺少 `Photo_` 或「写真」标记，先核实图片内容。仅在用户明确要求去掉相应元素时使用 `--no-photo` 或 `--no-table`，与保存参数保持一致。详见[素材规则](plugins/jp-academic-ppt/skills/jp-academic-ppt/references/evidence.md)。

### 常用请求

- 根据这份 Word 报告做 10 分钟的课堂发表。先说说最值得讲什么，以及旧稿哪里该改。
- 我喜欢第 12 套。先出三页样稿，注意右边的留白。
- 只检查这份发表 PPT 的字体、引用、图表和版式。

## 开发与测试

[技能入口](plugins/jp-academic-ppt/skills/jp-academic-ppt/SKILL.md)链接到学术规范和版式指南。[配色说明](plugins/jp-academic-ppt/skills/jp-academic-ppt/references/palettes.md)列出色板和命令示例。预览与正式稿使用同一份 `scripts/palettes.json`。

在仓库根目录运行 `python3 -m unittest discover -s tests -v`。测试使用临时目录和通用示例材料。

## 自动质检项（`check_jp_deck.py`）

默认检查整稿，有硬性问题时返回非零退出码。仅检查独立三页样稿时使用 `--sample`。检查文件时同时传入匹配的逐页 PNG，才能计算实际留白。左右重心和重复布局作为目视复核建议单独列出。

| 检测项 | 检查范围 |
| :--- | :--- |
| **发表结构** | 封面标题、第 2 页目录标题及 3～5 个不同条目、目录无右侧页段、倒数第二页总结、末页文献。讲稿和目录与正文的对应关系另作人工复核 |
| **图表与出典** | 核对正文内有标记的嵌入照片及有内容的原生表格，拦截多余的本人原稿自引。照片内容、授权和外部出处需人工核实 |
| **主题字体锁定** | 检查主题东亚字体缺失和日中字体配置中的部分回退字体 |
| **图表东亚字体** | 检查所有 `ppt/charts/chart*.xml` 的 `<a:defRPr>` 是否漏写 `a:ea`（防止纯汉字图例变宋体） |
| **柱图标签防重叠** | 结合 `gapWidth`、`overlap`、柱宽与格式化文本宽度，提前拦截双柱标签互撞或撞柱 |
| **软换行规范** | 拦截 `<a:t>` 中的原始 `\n`（必须使用 `<a:br/>`，防止 PowerPoint 误加 `space_after`） |
| **反「上重下空」** | 像素级分析有效舞台上下留白比，拦截少字页底部大空洞 |
| **去 AI 味红线** | 检查装饰竖条、圆角卡片、等宽卡片阵列、`ご清聴ありがとうございました` 独立致谢页、AI 套话与未清理占位符 |
| **基础可读性** | 检查元素越界、显式文字字号（普通文字至少 13 pt，图片署名至少 8.5 pt）、片假名/URL 常见错别字 |
| **演讲者备注** | 检查每页有讲稿文本，忽略【出典】后的资料。语速估时另列，内容需复核 |
| **左右重心** | 在正文范围估算实际笔画分布与连续空白，标出重心明显偏移的页面 |
| **连续版式** | 复核连续三页相似构图、跨页重复的文字版面及过多的居中短句，保留有意义的对比 |

## License

[MIT License](./LICENSE) © 2026 [pipi242526](https://github.com/pipi242526)
