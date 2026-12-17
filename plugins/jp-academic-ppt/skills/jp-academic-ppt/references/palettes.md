# 18 套日式学术配色

样张与正式稿共用 `scripts/palettes.json`。01–10 保留原色，11、16、18 的正文页使用淡纸色，其余使用白底。封面仍用白底。小字优先用 `ink` 或 `sub`，浅主色用于图形、大字。主色占约 10%–20%，强调色只标出一个有意义的差异。并列要点同色。

色名、场景和色值以 [palettes.json](../scripts/palettes.json) 为唯一来源。推荐时读 name 和 tag。按内容从 01～18 中选，保留原编号。

图表按需使用 `jp_pptlib.blend_white(pal["main"], alpha)`，从 100%、72%、44%、20% 中选取清晰可辨的层次。颜色之外保留文字或直接标注。

## 配色样张

在技能目录执行。参数为示例，换成本次材料的短标题、关键词和两条实际内容。给出最适合的 4 套和全表，按原编号选择。一次只想看几套时用 `--select 03,12`。要求换一批时按反馈另选四套，沿用原编号。用户只给色名时先据其意图做一版可视化。

```bash
python3 scripts/render_palette_sampler.py --title "地域調査の進め方" --focus "聞き取り" \
  --item1 "調査対象" --detail1 "どの地域で、誰に聞くか" \
  --item2 "記録方法" --detail2 "発言と観察を分けて記録" \
  --recommend 02,04,11,16 --recommended-out "推荐4套.png" --out "全部18套.png"
```

- 数字型页面可用 `--big-num` 和 `--unit` 替代 `--focus`。无确切数据用关键词。可用 `--photo` 加入同一张本地参考照片。
- 自定义方案任选一种来源。用 `--main '#27495E'` 指定主色，用 `--from-image 本地照片.jpg` 从图片提取，或用 `--from-pptx 参考稿.pptx` 优先统计页面用色、再取主题色。可用 `--accent '#B86B43'` 混搭。过亮的取样色会适当加深。检查与参考稿的差异再推荐。
- 自定义时单独输出一张预览，另存同名 JSON。确认后样稿和正稿均用 `json.loads(Path(文件名).read_text(encoding="utf-8"))` 作为 pal。内置配色调用 `jp_pptlib.get_palette("08")`，只用用户选定的编号。
