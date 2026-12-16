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

## 为什么做这个插件？

AI 生成的学术 PPT 往往一眼就能看出「机器味」：满屏圆角卡片、等宽三栏、右上角重复小徽章、无意义的装饰短线、每页底部硬塞灰底总结条、少字页「上重下空」，甚至在 Mac / 中文版 PowerPoint 打开后**图表汉字悄悄回退成宋体、数据标签互相碰撞、段内换行被误撑出大空行**。

**`jp-academic-ppt`** 基于大阪大学・广岛大学・京都外国语大学等日本高校官方发表指南与『伝わるデザイン』规范，结合多轮 PowerPoint 实机渲染踩坑总结，打造了一套**从定调 → 盲选配色 → 原生可编辑 `.pptx` 生成 → 真字体离线渲染与自动质检**的完整闭环：

- **真正「去 AI 味」的「見る資料」**：1 页 1 主题、体言止め、无圆角/无阴影/无冗余装饰线、平等并列项绝不乱变色、少字页垂直光学居中打破「上重下空」。
- **100% 原生可编辑 PowerPoint**：不是把网页截图糊进 PPT——正文、日式三线表、矢量示意图、**内嵌真实 `.xlsx` 数据的 Excel 图表**、点击触发动画与全页 `ノート` 日语口语演讲稿全部原生可编辑。
- **彻底根治 PowerPoint 跨平台 OOXML 暗坑**：
  - 全链路锁定 `メイリオ`（`theme1.xml`/`theme2.xml` + 正文 run + Excel 图表 `<c:chartSpace>` 同步写入 `a:latin`/`a:ea`/`a:cs` + `lang="ja-JP"`），杜绝中/日版 PowerPoint 回退宋体；
  - 段内多行统一输出 `<a:br/>` 软换行，杜绝 PowerPoint 把原始 `\n` 当硬回车误加段后距；
  - 簇状柱状图自动设置负 `overlap`（柱间留气口）并按柱宽自动拟合数据标签与横轴字号，彻底告别相邻数值相撞。

---

## 效果一览

### 1. 原生生成示例（4 种高频日式学术页型）

> 纯白极简封面 · 垂直居中大数页（反上重下空）· 防重叠原生 Excel 柱状图 · 日式三线表（表上/图下/左下出典/右下纯页码）

![4-slide de-AI'd showcase preview](./docs/sample-slides-preview.png)

### 2. 10 套低饱和护眼日式学术配色盲选样张

> 动工前自动带入你的课题标题生成实景对比图，直接报编号（`01`～`10`）即可全局生效

![10 Japanese academic palettes sampler](./docs/palette-sampler.png)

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

## 标准四阶段工作流

```text
阶段一：省 Token 开工定调（读材料，只问缺项）          ──▶  ★ 等你确认
阶段二：生成 10 选 1 低饱和日式学术配色实景样张         ──▶  ★ 直接报编号
阶段三：写逐页文稿 MD ─▶ 调用 jp_pptlib.py 生成原生 .pptx
阶段四：真字体渲染 1920×1080 PNG ─▶ 自动质检全绿 ─▶ 视觉复核交付
```

### 常用对话示例

- *「根据这份 Word 报告，帮我做一份 10 分钟、20 页的日式大学发表 PPT（先定调并生成 10 套配色样张给我选）」*
- *「把这份旧的 `.pptx` 按日式极简学术风格重构，去掉 AI 味、统一页脚出典并修正上重下空」*
- *「用 `check_jp_deck.py` 帮我全面体检这份发表 PPT（查字体回退、图表数据标签重叠、段内换行与留白比例）」*

---

## 仓库结构

```text
jp-academic-ppt/
├── .claude-plugin/marketplace.json          # Claude Code 插件市场索引
├── .agents/plugins/marketplace.json         # OpenAI Codex 插件市场索引
├── install.sh                               # 三端一键本地安装脚本
├── docs/                                    # README 视觉样张
│   ├── sample-slides-preview.png
│   └── palette-sampler.png
├── LICENSE                                  # MIT License
└── plugins/
    └── jp-academic-ppt/                     # 三端通用插件本体（零重复源码）
        ├── plugin.json                      # Antigravity / Agent Plugins 1.0 清单
        ├── .claude-plugin/plugin.json       # Claude Code 清单
        ├── .codex-plugin/plugin.json        # OpenAI Codex 清单
        ├── assets/
        │   ├── logo.png                     # 512×512 视网膜图标（明暗双模式高对比）
        │   └── logo.svg                     # 矢量源图标
        ├── README.md
        └── skills/jp-academic-ppt/          # 技能核心（三端共享）
            ├── SKILL.md                     # 核心铁律与四阶段工作流
            ├── references/
            │   ├── jp-academic-standards.md # 日本高校官方规范 + OOXML 避坑铁律
            │   ├── palettes.md              # 10 套低饱和学术色板 Token 表
            │   └── layout-and-anti-slop.md  # 7 种页型原型、反上重下空与 10 禁令
            └── scripts/
                ├── jp_pptlib.py             # 原生 python-pptx 公共库
                ├── render_palette_sampler.py# 10 选 1 配色样张生成器
                ├── render_pptx_pil.py       # 真字体 1920×1080 渲染与图表防撞检测
                └── check_jp_deck.py         # 全链路自动化质检脚本
```

---

## 自动质检项（`check_jp_deck.py`）

每次生成完 `.pptx` 后，自动扫描以下 **8 类必检红线**：

| 检测项 | 拦截内容 |
| :--- | :--- |
| **主题字体锁定** | 检查 `theme1.xml` / `theme2.xml` 是否残留 `宋体`、`ＭＳ Ｐゴシック`、`Calibri` 或空 `a:ea` |
| **图表东亚字体** | 检查所有 `ppt/charts/chart*.xml` 的 `<a:defRPr>` 是否漏写 `a:ea`（防止纯汉字图例变宋体） |
| **柱图标签防重叠** | 结合 `gapWidth`、`overlap`、柱宽与格式化文本宽度，提前拦截双柱标签互撞或撞柱 |
| **软换行规范** | 拦截 `<a:t>` 中的原始 `\n`（必须使用 `<a:br/>`，防止 PowerPoint 误加 `space_after`） |
| **反「上重下空」** | 像素级分析有效舞台上下留白比，拦截少字页底部大空洞 |
| **去 AI 味红线** | 拦截违禁圆角卡片、`ご清聴ありがとうございました` 独立致谢页、AI 套话与未清理占位符 |
| **基础可读性** | 拦截元素越界、正文小字（`<13pt`）、片假名/URL 常见错别字 |
| **演讲者备注** | 检查每页是否完整写入 `ノート` 备注栏 |

---

## License

[MIT License](./LICENSE) © 2026 [pipi242526](https://github.com/pipi242526)
