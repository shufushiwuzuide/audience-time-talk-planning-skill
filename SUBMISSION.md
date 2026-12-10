# 按听众与时长组织学术汇报：目标—听众—叙事—页级主张—问答 + 证据映射与可编辑导出

## 好任务

同一份研究，组会要讲清方法与进度，答辩要讲清创新点与边界，评审要讲清结论与证据强度；听众、
时长、页数、模板、图表和问答压力共同约束「哪些内容上页、按什么顺序讲、每页留一句什么话」。
现有 Agent 的典型失败是把摘要和 Results 逐段搬成页面：页数与讲时脱节、图表与页内结论不对应、
公式与引用错位、备注缺失或与页面重复、导出不合规、被追问无准备。

本作品选择「把已有研究材料按指定听众与时长组织成可讲页面，并保留每页主张到来源的映射」作为
明确问题。它交付：可检查的报告目标、听众建模、叙事顺序、每页一句主张 + 支撑证据 + 证据强度 +
讲稿备注 + 问答准备，并据此生成套用真实母版/版式的可编辑 PPTX + 真实 PDF/PNG 导出。不负责论文
精读、学术写作成稿或科研绘图素材生产。

## 好作品

使用者在 `/input` 提供任务说明与科研材料（论文 PDF、数据表、起始 deck、目标模板）。Skill 流程：

1. **读入与约束**：锁定听众、时长、页数、起始 deck、目标模板；识别材料角色，不从文件名猜。
2. **汇报规划**（LLM 决策，写入 deck-model.json）：`goal`（可检查目标）、`audience_profile`
   （先验知识/关注点/质疑）、`narrative`（arc+emphasis+cuts）、`time_limit_seconds`、
   `qa_prep`（mechanism/data/control/limitation 四类）。
3. **逐页主张**：每页一个 claim + 支撑点（唯一 eid）+ 图引用 + `claim_evidence.strength`
   （strong/moderate/weak/undeclared 四档，结论措辞与强度匹配）+ `notes`（transition/emphasis/
   backup/limits）+ `time_seconds` + `why_this_page` + 该页 `qa`。
4. **校验**（脚本确定性）：`check_deck.py` 把**正确性**作为硬门槛——悬空图引用、数值非逐字、
   证据/来源缺失、页数超限、核心角色缺失、备注重复页面等一律拒绝；把**规划质量**（goal/narrative/
   qa_prep/time_seconds/why_this_page/strength/audience_profile）记为 warning，缺项不阻塞流程，
   避免 LLM 在规划项上循环耗尽预算。asset 写 `source_pdf+page+crop`（或 source_image）即可通过
   画前校验，`extract_asset.py` 再解析真实 PNG 路径。同一 model 同一模板字节一致重建。
5. **生成与导出**：`make_deck.py` 以模板为基底新增 slide，保留 master/layout/theme/notesMaster
   原字节，写入讲稿备注（含时长、证据强度、该页问答与完整 quote）；`render_office.py` 用真实
   后端导出 PDF 与逐页 PNG，缺后端如实报告。
6. **读回与结果**：`verify_deck.py` 重开真实 PPTX 核对标题/主张/数值/表格/图片哈希与宽高比/
   notes 及模板原字节；`result.json` 保留 case_id 与全部 `output_contract` 字段，加
   sources/uncertainty/change_records。

核心资源：`SKILL.md`、`references/narrative-rules.md`（目标/听众/叙事/页级重点/时长/问答规则）、
`references/limitations.md`、13 个脚本、一个合成示例。依赖 `python-pptx==1.0.2`（含 Pillow）。

## 好效果

本地合成回归：核心 24 步全部通过；deck-model 在校验下 0 错误 0 警告；原生生成与重复构建字节
一致；模板 master/layout/theme/notesMaster 字节保留；就地编辑、图片等比、篡改检测、证据导出、
Office 后端缺失如实报告均验证。负向校验确认：缺规划项只产生 warning 不阻塞、缺证据/来源/主张
仍是 error、asset 带 source_pdf 可通过而完全缺源被拒。合成示例明确标注**非官方案例答案、非白板、
非对照**。

本版修复六处已在本地产物上复现的缺陷：(1) 占位符几何继承自 layout 时，只写单边尺寸会生成仅含
`ext` 的 `<a:xfrm>` 并把宽度写成 0，PowerPoint 中正文退化为每行一字——本包示例 5 页中曾出现 3 页；
现在生成前把解析到的四元组显式写回本页形状。(2) 正文容量判据把绝对纵坐标当作可用长度，导致放得下
的页面被判溢出而中断。(3) 图文比例写死 64%，改为按正文所需宽度在 0.64→0.40（双图 0.60→0.36）
取第一个放得下的档位并记录 `image_share`。(4) 图注钉在图片列底部而与图分离，改为图与图注整体居中。
(5) `notes` 写成字符串时校验抛 `AttributeError`，现按讲稿正文接受并给 `notes_unstructured` warning。
(6) supporting claim 中的 `[F1]`/`[T2]` 引用记号被误判为裸数值，与「图必须被正文引用」规则冲突。
回读新增 `collapsed_shape_extent`、`incomplete_shape_xfrm`、`unresolved_shape_geometry` 三项几何硬检查；
smoke 增加把正文框宽度改成 0 的回归用例，确认会被拒绝。同一份修复前产物被查出 6 处失败，修复后 0 失败。

本作品在同输入、同听众与时长设定下相对基础 Agent 的质量/效率增益，应由平台三案例、三重复的
实际对照得出；不以文字自述替代。公开作品与入口见同目录 `GITHUB_URL.txt`。
