# 从原稿到制作方向

## 选择阅读深度

先用当前 AI 工具的技能列表查找协作技能。读取路径相对各自的技能目录。无需固定宿主、账号、联网服务或个人目录。

1. **CF-R**。有 `academic-study` 时先读其 `SKILL.md` 及 `references/cf-r.md`，实际应用于原文。提炼一个中心问题和有代表性的证据，记录章节、表号或页码。比较数据核对时间、地区、单位、对象及口径。标出原文结论、作者个人体验、推测与建议的区别。有旧分析时仅复用仍与原材料一致的依据。
2. **学术写作**。有 `academic-writing` 时读其 `SKILL.md` 和 `references/research-structure.md`。日语表达按需读 `references/japanese-writing.md`，因果和数据按需读 `references/argument-evidence.md`。沿用前一步证据，按听众、时长和原作者语气拟定主线，区分屏上要点与口头补充。PPT 的文件生成及检查仍由本插件承担。
3. **独立运行**。缺少任一技能或参考文件，按上面的阅读或写作要点直接完成相应部分，照常进入确认流程。只说明实际用过的技能。仅有题目时列出缺少的关键材料，按用户允许的来源范围处理。

论文、研究报告和实地调查执行上述两步。课堂讲义按需提炼要点与出处。局部论证修改只核对相关依据，纯排版和质检保留原文。重做从原始文件出发，旧稿用于识别偏好和待改处。

## 记录与续做

每个新版本使用单独项目子目录。交互制作在技能目录用 `python3 scripts/review.py <项目目录> status` 查询当前步骤。首次没有文件就从 direction 开始。脚本只记录确认顺序，回复的意思由助手根据用户当次表达判断。材料、旧版本选择和自动推荐都不能代替本次确认。

收到对应的明确回复后才运行一条 `approve`，只存简短决定。方向、实际选色、样稿三次分别记录。示意命令如下。

```bash
python3 scripts/review.py "$project" approve direction "<用户已确认的视觉、重点、改动>"
python3 scripts/review.py "$project" approve palette "<用户所选编号或自选方案>"
python3 scripts/review.py "$project" approve sample "<确认意见>" --deck "$project/样稿.pptx"
```

- 每次只记录当前步骤。调色或改样期间保留当前待确认步骤，再给用户看一版。回改已确认方向时用 `revise direction`，换色用 `revise palette`，重做已确认样稿用 `revise sample`，保留更早的有效决定和原文件。
- 样稿与成品使用同一套页面生成函数。将技能 scripts 目录加入 Python 模块搜索路径，导入 `review` 和 `jp_pptlib`。创建前用 `review.check(project, stage)`，保存时用 `review.save(prs, project, filename, stage)`，stage 取 `sample` 或 `final`。新文件名使用 .pptx，样稿放项目目录内，修改另存。正稿开始前核对样稿摘要，样稿变化需重新确认。
- 用户明确要求直接出稿或简化确认时，仅跳过指定节点。部分简化用 `skip` 按顺序记录用户要求，例如 `python3 scripts/review.py "$project" skip palette "用户指定沿用旧稿颜色"`。直接出整稿用 `deck_structure.require_structure(prs)` 后另存新文件，执行完整质检。局部编辑按指定范围进行。
