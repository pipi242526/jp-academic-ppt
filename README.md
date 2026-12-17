<div align="center">

<img src="./plugins/jp-academic-ppt/assets/logo.png" alt="jp-academic-ppt icon" width="128" height="128" />

# jp-academic-ppt

**日本大学发表・ゼミ汇报・研究发表专用「去 AI 味、基础扎实、有松弛感」PPT 制作与质检插件**

*De-AI'd Minimalist Japanese Academic PowerPoint (`.pptx`) Generator & Visual QA Plugin*

[![Claude Code](https://img.shields.io/badge/Claude_Code-Plugin_Ready-D97757?style=flat-square)](https://docs.anthropic.com)
[![OpenAI Codex](https://img.shields.io/badge/OpenAI_Codex-Plugin_Ready-10A37F?style=flat-square)](https://openai.com/codex)
[![Antigravity](https://img.shields.io/badge/Antigravity-Plugin_Ready-25426B?style=flat-square)](#3-antigravity)
[![License: MIT](https://img.shields.io/badge/License-MIT-5A6572?style=flat-square)](./LICENSE)

**一份源码，原生兼容 Claude Code / OpenAI Codex / Antigravity 三端**

</div>

---

## 从原稿到发表

先从论文或报告中找出最值得讲清楚的问题。用户依次确认制作方向、配色、三页实际样稿后，再生成完整文件。可以使用本机已有的 `academic-study`（CF-R）和 `academic-writing`，也可以独立运行。

- 每页一个要点。以日语短句、实地记录、图表和具体例子组织内容。讲稿写入演讲者备注。
- 正文、三线表、矢量示意图、内嵌 Excel 图表和点击动画均为原生 PowerPoint 对象。
- 日语字体写入主题、正文和图表。段内使用软换行，簇状柱图按柱宽调整间隔及标签。
- 真实字体预览后检查页面边界、上下和左右留白、连续重复的布局。保留有意的非对称构图。

## 效果一览

### 1. 原生生成示例（4 种高频日式学术页型）

> 纯白极简封面 · 垂直居中大数页（反上重下空）· 防重叠原生 Excel 柱状图 · 日式三线表（表上/图下/左下出典/右下纯页码）

![4-slide de-AI'd showcase preview](./docs/sample-slides-preview.png)

### 2. 18 套日式学术配色样张

> 用课题中的同一组内容比较颜色。先看四套推荐，也可从全部 18 套中选择。回复编号后进入三页打样。

![18 Japanese academic palettes sampler](./docs/palette-sampler.png)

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

**方式 B：作为通用 Agent Skill 安装（适用所有版本 Codex）**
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

### 4. 一键三端全装

```bash
git clone https://github.com/pipi242526/jp-academic-ppt.git
./jp-academic-ppt/install.sh --all
```

---

## 环境依赖

生成 `.pptx`、离线渲染 PNG 预览与运行自动质检需要 **Python 3** 以及 `python-pptx`、`pillow`（推荐安装 [`uv`](https://docs.astral.sh/uv/)，运行时自动拉取依赖，无需手工建虚拟环境）：

```bash
# 推荐：安装 uv 后零配置直接运行
uv --version

# 或直接装入本机 Python
pip install python-pptx pillow
```

> **预览字体说明**：在装有 Microsoft PowerPoint 的 macOS 或 Windows 上，渲染器会自动调用真实 `メイリオ`（`meiryo.ttc`）；Linux 或未装 PowerPoint 的环境会自动优雅降级为ヒラギノ角ゴ或 Noto Sans CJK，**生成的 `.pptx` 内部始终严格锁定 `メイリオ`**。

---

## 工作流程

整稿固定为 **表紙 → 第 2 页独立目次（3～5 项）→ 正文 → まとめ → 末页参考文献**。短发表也保留目录。三页样稿仅用于审阅版式。[高校教材与具体约定](plugins/jp-academic-ppt/skills/jp-academic-ppt/references/jp-academic-standards.md)。

1. **确认方向**。列出目录及对应页段。阅读原始材料，提出内容取舍、视觉建议和需要调整的细节，等待用户回应。
2. **确认配色**。给出 4 套推荐和 18 套总览，也支持重新推荐、照片取色、参考稿取色和自定义颜色。
3. **确认样稿**。先交封面、代表性图文页和证据页。用户要求调整时修改样稿，确认后再制作全稿。
4. **制作**。编写逐页文稿，基于通过的样稿生成原生可编辑的 `.pptx`。
5. **检查**。样稿和成品均渲染预览、检查版式及内容，再核对实际文件。

用户可明确要求直接生成。单独质检、局部调整按指定范围执行。交互流程用项目中的 `.jp-academic-ppt.json` 记录简短的决定和样稿校验值。更改方向或配色会重新开启后续确认。见[具体用法](plugins/jp-academic-ppt/skills/jp-academic-ppt/references/creative-brief.md)。

### 常用请求

- 根据这份 Word 报告做 10 分钟的课堂发表。先说说最值得讲什么，以及旧稿哪里该改。
- 我喜欢第 12 套。先出三页样稿，注意右边的留白。
- 只检查这份发表 PPT 的字体、引用、图表和版式。

## 开发与测试

[技能入口](plugins/jp-academic-ppt/skills/jp-academic-ppt/SKILL.md)链接到学术规范和版式指南。[配色说明](plugins/jp-academic-ppt/skills/jp-academic-ppt/references/palettes.md)列出色板和命令示例。预览与正式稿使用同一份 `scripts/palettes.json`。

在仓库根目录运行 `python3 -m unittest discover -s tests -v`。测试使用临时目录和通用示例材料。

## 自动质检项（`check_jp_deck.py`）

默认检查整稿，有硬性问题时返回非零退出码。仅检查独立三页样稿时使用 `--sample`。检查文件时同时传入匹配的逐页 PNG，才能计算实际留白。左右重心和重复布局作为目视复核建议单独列出。

| 检测项 | 拦截内容 |
| :--- | :--- |
| **发表结构** | 封面标题、第 2 页目录标题及 3～5 个不同条目、原生目录页码范围及顺序、倒数第二页总结、末页文献。讲稿和目录与正文的对应关系另作人工复核 |
| **主题字体锁定** | 检查 `theme1.xml` / `theme2.xml` 是否残留 `宋体`、`ＭＳ Ｐゴシック`、`Calibri` 或空 `a:ea` |
| **图表东亚字体** | 检查所有 `ppt/charts/chart*.xml` 的 `<a:defRPr>` 是否漏写 `a:ea`（防止纯汉字图例变宋体） |
| **柱图标签防重叠** | 结合 `gapWidth`、`overlap`、柱宽与格式化文本宽度，提前拦截双柱标签互撞或撞柱 |
| **软换行规范** | 拦截 `<a:t>` 中的原始 `\n`（必须使用 `<a:br/>`，防止 PowerPoint 误加 `space_after`） |
| **反「上重下空」** | 像素级分析有效舞台上下留白比，拦截少字页底部大空洞 |
| **去 AI 味红线** | 拦截违禁圆角卡片、`ご清聴ありがとうございました` 独立致谢页、AI 套话与未清理占位符 |
| **基础可读性** | 拦截元素越界、正文小字（`<13pt`）、片假名/URL 常见错别字 |
| **演讲者备注** | 检查每页是否完整写入 `ノート` 备注栏 |
| **左右重心** | 在正文范围估算实际笔画分布与连续空白，标出重心明显偏移的页面 |
| **连续版式** | 复核连续三页及以上的相似构图，保留必要的连续对比 |

## License

[MIT License](./LICENSE) © 2026 [pipi242526](https://github.com/pipi242526)
