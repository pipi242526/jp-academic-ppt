# 按材料选择精读与写作

论文、研究报告、文献发表和实地调查转 PPT 时默认完成精读和写作两步。课堂讲义按需提取要点。局部内容改动只核对受影响的主张。纯视觉、配色、动画和文件转换跳过两步。重做以原始资料为准，旧稿只用于识别偏好和问题。

## 复用顺序

1. 先查[项目已有分析](evidence.md)。材料版本、问题和证据范围一致时复用。修改内容仅重查有变化的判断。
2. **精读**。从当前 AI 工具提供的可用技能中选择一个实际支持 CF-R 的入口。已有独立 `cf-r` 或明确提供同等功能的能力时优先复用；也可用 `academic-study` 内的 `references/cf-r.md`。两者同时存在时只用一份。核对范围、研究方法、核心证据定位、推断边界、多文献比较及转述；缺什么就从[内置 CF-R](academic-reading.md)补什么。
3. **写作**。独立判断 `academic-writing` 或同等写作能力是否可用。复用其发表结构、论证检查和日语表达。缺项按[内置学术写作](academic-writing.md)相应小节补齐。若写作技能也要求精读，传入上一步结果，避免再次精读或循环调用。
4. 宿主无技能列表、读取失败、同名但用途不符时直接用对应内置方法。两份内置资料随插件分发，按需读取，无需额外安装或写入全局目录。读取外部方法时使用宿主提供的入口，保留本插件的三次确认、原生生成和质检流程。

本地目录型技能可用 `python3 scripts/academic_plan.py --skill "<技能目录>" --skill "<另一技能目录>"` 列出可读入口和缺项，参数只传宿主确认可用的目录。无参数可查看独立方案。解析器只列候选，须实际阅读并应用。其他宿主直接按上述顺序执行。只报告本次实际使用的能力。

## 项目与续做

每次新作或重做使用独立项目目录，续做时使用原目录。下文命令在技能目录内运行，每次只执行当前一步。首次读取旧版记录保持原文件，下一次写入时合并为 `.jp-academic-ppt.json`。此后旧的 pending 文件仅留作备查。

```bash
python3 scripts/review.py "$project" status
python3 scripts/review.py "$project" plan --requirements "本次明确的约束" --agenda "問い" "調査方法" "結果" --pages 3-4 5-7 8-10
```

确认方向后，按展示顺序填入目录原文（省略章号）和连续页段。修改目录时先用 revise direction，确认更新后的计划再制稿。用户指定其他三页时给 plan 加 `--custom-sample`，恢复默认用 `--no-custom-sample`。计划只记录约束。根据 status 的 next、confirmed、skipped 和 pending 续做，待回复时复用原问题和 ID。

## 每步只问缺项

- 有明确决定时依次用 `approve direction "主线和视觉要求"`、`approve palette 09`、`approve sample "用户已确认" --deck "$project/样稿.pptx"`。仅在用户看过同一份样稿后记录批准。单给色号时给方向问题附加 `--palette 09`，保留到方向确认，调整内容后仍沿用。仅对用户明确免去的步骤用 `skip 步骤 "原话"`。命令前缀均为 `python3 scripts/review.py "$project"`。
- 需要询问时先展示方案、色样或三页实图，再执行对应命令。给出本次推荐理由，色号按实际展示的四组填写。

```bash
python3 scripts/review.py "$project" prompt direction --proposal "待决定的主线、重点或视觉方向"
python3 scripts/review.py "$project" prompt palette --recommend 09,04,01,07
python3 scripts/review.py "$project" prompt sample --deck "$project/样稿.pptx"
```

脚本生成待答记录，宿主负责发出一次单选。选项按对话语言显示，保留原标签映射。

| 宿主能力 | 操作 |
|---|---|
| Codex 提供 request_user_input_async | 用 pending.questions 调用原生工具，异步返回后停在当前步骤等回复。 |
| request_user_input、Claude Code 的 AskUserQuestion、Antigravity 等原生选择器 | 按工具参数适配标题、短标签和说明。选项数受限时在题面补足其余方式。 |
| 仅普通聊天或调用失败 | 在聊天展示同一问题和编号选项，结束回复，等用户选择。 |

收到对应回复后运行 `python3 scripts/review.py "$project" answer "<pending.id>" "<用户所选原标签或色号>"`。预选、投递成功、关闭、超时、无关消息和含糊的“继续”均保持等待。自动测试仅在隔离目录使用合成回复。

## 调整选择

- 数字按实际色号解析，“第几个”按选项顺序映射。配色支持“换一批”“自定义颜色”“#RRGGBB”“沿用原稿”和“返回上一步”。换一批时重新展示四套。指定自定义色先展示最终取色效果，按用户实际选择保存，参考稿和混搭方案另保留取色 JSON。
- “修改方向”保留现有选择的配色。“修改样稿”保留方向和配色。“重新选配色”清除旧配色和样稿批准。需更改更早的决定或撤回待答卡片时执行 `revise direction|palette|sample`，按影响范围更新计划，重新展示变更。过期 ID 作废。
- 生成前调用 `review.check(project, stage)`，保存用 `review.save(prs, project, filename, stage)`，stage 为 sample 或 final。另存新文件，样稿使用正式页码。明确取消照片或表格时传 no_photo=True 或 no_table=True，需要恢复时显式传 False。见[验收](quality-check.md)。
