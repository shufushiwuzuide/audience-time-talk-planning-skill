# 按听众与时长组织学术汇报：重构候选版

## 明确问题

同一份研究在组会、答辩、评审中面对不同听众、时长和页数限制。本 Skill 把已有研究材料组织成
可讲述的页面，保留逐页主张、原文证据、证据强度、讲述时长、非复述讲稿和问答，再交付真正的
可编辑 PPTX 与真实 Office 导出。它不负责重新推导研究结论、统计重算或从零绘制科研图。

## 本版先处理的已确认故障

用户提供的官方排查说明显示：旧版 attempt 153563／153116 的 5.0 分由原始分 0 加 GitHub 5 分组成；
native 阶段出现 `native_exit_code=124`、`native_skill_loaded=false`，未产出包含
`case_id/status/editable_source/export_artifact/content_map/compliance_checks/exceptions` 的结果。

本版因此优先改变执行链，而不是继续润色页面：

1. `SKILL.md` 首次工具调用即执行 `init_result.py`，先镜像实际 case 的 output_contract；缺省契约
   也是官方排査列出的五个字段。
2. `finalize_result.py` 从磁盘产物确定性生成契约映射；缺产物如实为 null 或 exception，不让模型在
   最后阶段临时拼接 JSON，也不虚构成功。
3. 自我保护截止线为 300 秒：材料解析外层 55 秒超时，Office 阶段另留 65 秒上限；到期不再迭代，
   必须保存已有真实产物并完成结果检查。
4. 真实起始 PPTX 使用 `source_slide_number` 和原形状名建立页级对应，不把外部形状强制改成生成器
   的 `sb-*` 命名。`edit_deck.py` 的完整页级 notes 更新同时保留时长、问答和证据。
5. 页级问答统一使用 `qa`，readback 实际检查问题与答案；`speaker-notes.md` 同步导出时长、本页
   存在理由、问答与非复述提示。

## 交付与责任边界

- 按指定听众、时长、页数及真实模板生成可编辑演示；给定起始稿时不覆盖原文件、不静默删除原页。
- `check_deck.py` 检查来源、数字、图与表对应、页数和讲稿复述；模型检查 warning 不被用来反复延迟交付。
- `make_deck.py` 创建源 PPTX；`edit_deck.py` 在原始形状上进行来源记录的修改；`verify_deck.py`
  独立读回原生对象、文本、表格、图字节、备注和几何。
- `render_office.py` 调用真实 Office，而非把 SVG 或自制示意图冒充 PDF/PNG。
- `export_evidence.py` 输出页面内容模型、证据映射、逐页讲稿；`finalize_result.py` 输出完整 JSON。

适用于逐页学术汇报组织；动画、视频/OLE、未授权结构重排、公式重排修复及材料未提供的科学信息不在
本工具的可靠覆盖范围内，必须标为 exception 或 partial。

## 本地验证范围

2026-12-10 的重构候选回归中：14 个 Python 脚本 AST 语法检查通过；35 个 smoke 执行步骤通过。

具体包含：相同模型字节一致重建；真实模板母版/版式/主题保留；占位符继承几何修复后的正文读回；
外部起始稿原形状名映射、编辑后的 title／table／notes 回读；页级时间、问答和来源保存；原生表格／图片；
错误数字与篡改、零宽正文等负例拒绝；无 Office 后端时如实报告；五字段完整产物与中断场景的 JSON
机器检查均通过。

本机已确认安装 Microsoft PowerPoint 16（`PowerPoint.Application.16`），但自动化会话实际调用返回
`0x80080005 (CO_E_SERVER_EXEC_FAILURE)`，未能启动 PowerPoint COM 服务，故尚未完成本机 PDF/PNG
导出验收。报告中不再将“找不到 LibreOffice”误写成“电脑没有 Office”；真实导出仍须在可用后端上验证。
合成 fixture 不是三个官方案例，也不证明新版一定获得某个分数。发布版本和公开可访问性验证由交付阶段
记录；正式评测是否提交及实际分数应另见平台结果，不能由本地脚本推断。

## 创新边界（相对已有方案）

- **基础 LLM Agent（无 Skill）**：把摘要和 Results 逐段搬成页面，页数与讲述时长脱节、图表与
  页内结论不对应、讲稿缺失或与页面重复，被追问无准备。本 Skill 每页绑定 `claim_evidence`
  （quote/locator/source/strength）、`time_seconds`、非复述 `notes` 与页级 `qa`，全局 `qa_prep`
  覆盖机制/数据/对照/局限四类追问，结论强度与证据匹配。
- **通用 PPT 生成工具（python-pptx 裸用 / 模板填充脚本）**：能填充占位符，但无「听众/时长/叙事」
  规划，也不校验数字是否逐字在原文、图引用是否悬空、讲稿是否复述。本 Skill 用 `check_deck.py`
  画前拦截来源缺失/编号重复/数字不在 quote/超页数/备注复述，`verify_deck.py` 独立回读真实 PPTX
  的标题、数值、notes 来源、页级 Q&A、图字节与几何。
- **现成模板 / 在线演示工具（Canva/美化模板）**：样式好看但多为私有工程，页级证据映射与取舍
  过程不可复核、批量一致性靠人工。本 Skill 输出真实母版/版式驱动的可编辑 PPTX + 真实 Office
  PDF/逐页 PNG + `evidence-map.{json,md}` 证据映射 + `speaker-notes.md`，从源材料到成稿的取舍
  可由他人复核。
- **相邻课题**：本课题只负责从已有内容材料到可讲页面的组织与交付；论文精读、学术写作成稿、
  科研绘图素材生产、统计与结论推导由相邻课题承担，本 Skill 不做这些。

## 三类不确定性

`result.json` 的 `uncertainty` 与 `exceptions` 每条带 `category`，按题面三类分别说明：
`material_missing`（材料缺失/不可读/覆盖不足）、`cannot_judge`（来源缺失/数字不在 quote/取舍
无法判定）、`run_failed`（无 PPTX/导出失败/回读失败/超时）。详见 `SKILL.md`。
