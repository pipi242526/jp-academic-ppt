<div align="center">

<img src="./plugins/jp-academic-ppt/assets/logo.png" alt="jp-academic-ppt icon" width="128" height="128" />

# JP Academic PPT v1.5.2 · 2026-12-19

**日本大学课堂、实地调查与研究发表的原生 PowerPoint 制作和质检**

Claude Code · Codex · Antigravity · Agent Skills

</div>

## 更新与验证

**v1.5.2** 制作方向、配色和三页样稿按顺序用宿主原生选项卡确认。每次等用户回复，本次任务中已指定的选择直接沿用。缺少选项工具时展示编号选项，同样停下等待。

**v1.5.1** 按目录页段给正文标题自动加章号。整稿检查逐页拦截漏号、跳号、倒序、格式混用和越界。传入 `--chapter-pages` 可核对换章位置。目录不显示页段，总结仅在目录列出时编号。

修复整段文字在 Mac PowerPoint 中可能提前出现的问题。新增[参考稿对照、照片裁切检查、图表实图预览和放映测试](plugins/jp-academic-ppt/skills/jp-academic-ppt/references/field-review.md)。Mac 可记录每次单击前后的目标区域，Windows 可选检查页序。基础制作无需安装 Office 自动化组件。

## 制作流程

三个插件清单共用版本 `1.5.2+20261219`。后续更新同时递增版本并在末尾附发布日期。各工具读取同一个 [SKILL.md](plugins/jp-academic-ppt/skills/jp-academic-ppt/SKILL.md)，独立安装也能工作。

- 用参考稿判断页面密度与表达方式。正文先看观察、依据和解释，支持照片细节裁切、可编辑对照表、路线示意和嵌入 Excel 的图表。
- 原文重点反查可发现整段经历遗漏。整稿检查增加跨页重复、短句过多、讲稿偏短及章节编号检查。人工复核负责语义和图像。
- 12 套配色使用同一目录，验证正文、表头与强调色的对比度。旧的 13–18 号按[迁移说明](plugins/jp-academic-ppt/skills/jp-academic-ppt/references/palettes.md)处理。
- 整稿默认在正文插入与论点相关的真实照片和原生可编辑表格。仅在用户明确取消相应项目时豁免。没有数量数据时用有依据的文字对照表。
- 「目次」只列编号与标题，保留右下角页码。个人观察无需反复标注自己的原稿。外部图片、数据和引文按需署名。
- 论文、研究报告、实地调查默认使用 [CF-R](plugins/jp-academic-ppt/skills/jp-academic-ppt/references/cf-r.md) 和[学术写作](plugins/jp-academic-ppt/skills/jp-academic-ppt/references/academic-writing.md)。分别优先复用已启用的能力，缺项使用内置方法。无额外技能安装，无需全局配置。只改版式时跳过。详见[调用顺序](plugins/jp-academic-ppt/skills/jp-academic-ppt/references/creative-brief.md)。
- 增加[原文与成品复核](plugins/jp-academic-ppt/skills/jp-academic-ppt/references/source-review.md)。可重用同一版材料的证据定位，按需检查 DOCX 或纯文本与 PPTX 的对应短语、版本、漏页和新增量值。语义、引用归属和图像另行检查。
- 按[五种发表类型](plugins/jp-academic-ppt/skills/jp-academic-ppt/references/presentation-types.md)规划正文，按需查阅[七校公开教材](plugins/jp-academic-ppt/skills/jp-academic-ppt/references/university-guidelines.md)。
- 区分本人观察、文献与推测，补全[照片、地图、调查和图表的出典](plugins/jp-academic-ppt/skills/jp-academic-ppt/references/academic-evidence.md)。
- 按[现场、审阅或兼顾模式](plugins/jp-academic-ppt/skills/jp-academic-ppt/references/delivery-and-qa.md)安排备注、时长和独立问答稿。
- 原生对象支持同页多个点击动画。预览逐页合成总览，保留目录中的其他图片。检查脚本报告原生表格、图表和点击效果所在页。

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

整稿固定为 **表紙 → 第 2 页独立目次（3～5 项）→ 正文 → まとめ → 末页参考文献**。短发表也保留目录。三页样稿仅用于审阅版式。[高校教材与具体约定](plugins/jp-academic-ppt/skills/jp-academic-ppt/references/jp-academic-standards.md)。

1. **确认方向**。规划章节、照片和表格位置，页段仅用于制作。阅读原始材料，提出内容取舍、视觉建议和需要调整的细节，等待用户回应。
2. **确认配色**。给出 4 套推荐和 12 套总览，也支持重新推荐、照片取色、参考稿取色和自定义颜色。
3. **确认样稿**。先交封面、代表性图文页和证据页。用户要求调整时修改样稿，确认后再制作全稿。
4. **制作**。编写逐页文稿，基于通过的样稿生成原生可编辑的 `.pptx`。
5. **检查**。样稿和成品均渲染预览、检查版式及内容，再核对实际文件。

用户可明确指定跳过哪些步骤。单独质检、局部调整按指定范围执行。交互流程用项目中的 `.jp-academic-ppt.json` 记录简短的决定和样稿校验值。调整方案后复核受影响的选择，保留仍适用的明确要求。见[具体用法](plugins/jp-academic-ppt/skills/jp-academic-ppt/references/creative-brief.md)。

### 检查已有文件

在技能目录下运行。请把路径改为实际的项目文件。仅三页样稿使用 `--sample`，仅整稿有净讲述时限时附加 `--minutes`。输出目录中的 s01.png 等同名预览会更新。

```bash
python3 scripts/render_pptx_pil.py "$deck" "$preview" "$overview"
python3 scripts/check_jp_deck.py "$deck" "$preview" --minutes 8 --cpm 300
```

默认用 `add_photo` 标记正文照片。核对旧稿时，若实拍图缺少 `Photo_` 或「写真」标记，先核实图片内容。仅在用户明确要求去掉相应元素时使用 `--no-photo` 或 `--no-table`，与保存参数保持一致。详见[素材规则](plugins/jp-academic-ppt/skills/jp-academic-ppt/references/academic-evidence.md)。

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
