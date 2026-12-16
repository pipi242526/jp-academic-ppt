# jp-academic-ppt

日本大学发表・ゼミ汇报・课程发表・研究发表专用「去 AI 味、基础扎实、有松弛感」PowerPoint（`.pptx`）制作与质检插件。

## 包含内容

- **技能**：`skills/jp-academic-ppt/SKILL.md`
- **规范参考**：
  - `references/jp-academic-standards.md`（日本高校发表规范 + PowerPoint OOXML 东亚字体/软换行/柱图防重叠铁律）
  - `references/palettes.md`（10 套低饱和护眼日式学术色板 Token）
  - `references/layout-and-anti-slop.md`（7 种学术页型、反「上重下空」垂直居中与十类去 AI 味红线）
- **自动化脚本**：
  - `scripts/jp_pptlib.py`（原生 `python-pptx` 公共库）
  - `scripts/render_palette_sampler.py`（10 套配色样张实景生成器）
  - `scripts/render_pptx_pil.py`（真实字体渲染与图表防撞检测）
  - `scripts/check_jp_deck.py`（全链路字体/软换行/图表标签/留白平衡自动质检）

## 常用触发方式

- 「帮我做一份日式大学发表 PPT（先定调并出 10 套配色样张给我选）」
- 「把这份 `.pptx` 按日式极简学术风格重构，去 AI 味并修上重下空」
- 「质检这份日式发表 PPT 的字体回退、图表重叠、页脚出典与留白」
