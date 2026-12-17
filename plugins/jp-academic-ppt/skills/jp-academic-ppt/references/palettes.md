# 12 套日式学术配色

样张与正式稿共用 `scripts/palettes.json`。01–10 用白底，11 用暖纸底，12 用冷纸底。正文用 `ink`，解释用 `sub`。主色占约 10%–20%，强调色只标出一个有意义的差异。并列要点同色。

色名、场景和色值以 [palettes.json](../scripts/palettes.json) 为唯一来源。推荐时读 name 和 tag。按内容从 01～12 中选，保留原编号。

选色依据：[滑铁卢大学](https://uwaterloo.ca/uw-teaching-and-learning-conference/accessibility)建议为投影增强对比，灰度下也能读图。[剑桥大学](https://www.cctl.cam.ac.uk/slide-accessibility-guidance)建议浅纸色配深色字。借用 [W3C 对比度算法](https://www.w3.org/WAI/WCAG22/Understanding/contrast-minimum.html)做屏幕预检。内置方案的正文与背景至少 7:1，主色、强调色和辅助字在底色及表头浅色上至少 4.5:1。细线仅作分隔。试投时再看教室光线。12 套是编辑选项，无统一喜好排名。

参考稿优先看整套常用的文字与背景，单个高饱和重点保留为强调色。中性课堂稿先看 07，正式研究 01，户外观察 03、08，暖色人文 04、11。用户已有记录含 `colors` 时续做直接用该快照。旧版 13–18 或需要完全复原旧稿时，从原文件核实旧配色，自定义保存，避免拿新编号替代。

图表按需使用 `jp_pptlib.blend_white(pal["main"], alpha)`，从 100%、72%、44%、20% 中选取清晰可辨的层次。颜色之外保留文字或直接标注。

## 配色样张

在技能目录执行。参数为示例，换成本次材料的短标题、关键词和两条实际内容。给出最适合的 4 套和全表，按原编号选择。一次只想看几套时用 `--select 03,12`。要求换一批时按反馈另选四套，沿用原编号。用户只给色名时先据其意图做一版可视化。

```bash
python3 scripts/render_palette_sampler.py --title "地域調査の進め方" --focus "聞き取り" \
  --item1 "調査対象" --detail1 "どの地域で、誰に聞くか" \
  --item2 "記録方法" --detail2 "発言と観察を分けて記録" \
  --recommend 01,04,07,11 --recommended-out "推荐4套.png" --out "全部12套.png"
```

- 数字型页面可用 `--big-num` 和 `--unit` 替代 `--focus`。无确切数据用关键词。可用 `--photo` 加入同一张本地参考照片。
- 自定义方案任选一种来源。用 `--main '#27495E'` 指定主色，用 `--from-image 本地照片.jpg` 从图片提取，或用 `--from-pptx 参考稿.pptx` 优先统计页面用色、再取主题色。可用 `--accent '#B86B43'` 混搭。过亮的取样色会适当加深。检查与参考稿的差异再推荐。
- 自定义时单独输出一张预览，另存同名 JSON。确认后样稿和正稿均用 `json.loads(Path(文件名).read_text(encoding="utf-8"))` 作为 pal。内置配色调用 `jp_pptlib.get_palette("08")`，只用用户选定的编号。
