# 按材料选择精读与写作

论文、研究报告、文献发表和实地调查转 PPT 时默认完成精读和写作两步。课堂讲义按需提取要点。局部内容改动只核对受影响的主张。纯视觉、配色、动画和文件转换跳过两步。重做以原始资料为准，旧稿只用于识别偏好和问题。

## 复用顺序

1. 先查[项目已有分析](source-review.md)。材料版本、问题和证据范围一致时复用。修改内容仅重查有变化的判断。
2. **精读**。从当前 AI 工具提供的可用技能中选择一个实际支持 CF-R 的入口。已有独立 `cf-r` 或明确提供同等功能的能力时优先复用；也可用 `academic-study` 内的 `references/cf-r.md`。两者同时存在时只用一份。核对范围、研究方法、核心证据定位、推断边界、多文献比较及转述；缺什么就从[内置 CF-R](cf-r.md)补什么。
3. **写作**。独立判断 `academic-writing` 或同等写作能力是否可用。复用其发表结构、论证检查和日语表达。缺项按[内置学术写作](academic-writing.md)相应小节补齐。若写作技能也要求精读，传入上一步结果，避免再次精读或循环调用。
4. 宿主无技能列表、读取失败、同名但用途不符时直接用对应内置方法。两份内置资料随插件分发，按需读取，无需额外安装或写入全局目录。读取外部方法时使用宿主提供的入口，保留本插件的三次确认、原生生成和质检流程。

本地目录型技能可用 `python3 scripts/academic_plan.py --skill "<技能目录>" --skill "<另一技能目录>"` 列出可读入口和缺项，参数只传宿主确认可用的目录。无参数可查看独立方案。解析器只列候选，须实际阅读并应用。其他宿主直接按上述顺序执行。只报告本次实际使用的能力。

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
