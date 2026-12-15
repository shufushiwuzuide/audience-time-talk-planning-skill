---
name: weekly-skill
description: Organize a paper into an academic talk for a fixed audience, duration and slide limit. Use for page-level planning, sourced claims, speaker notes and Q&A, generating a template-based PPTX or revising a provided starting deck, and exporting real PDF/PNG previews. Not for paper writing or creating scientific figures from scratch.
---

# 按听众与时长组织学术汇报

把实际论文／研究材料组织成能直接汇报的可编辑 PPT。每页只有一个主张、真实来源、
非复述讲稿和计划时长；报告目标、听众、叙事取舍及机制／数据／对照／局限问答必须可复核。
不从摘要编造正文，不把图示意图当实验数据，不覆盖原母版或原 PPT。

## 0. 首先交付契约，再分析材料

平台把本 Skill 安装到 `/skills/weekly-skill`；输入在 `/input`，工作目录 `/app/work`，
最终产物在 `/app/output`。单案例平台预算写为 64 requests、900 秒、每次响应 16384 tokens；**本流程的自我保护截止线是 300 秒**，不把平台上限当成可用完的时间。

**第一次工具调用就是下面三条，之前不要通读 PDF、盘点环境、编写新脚本或研究排版。**

```bash
export SKILL=/skills/weekly-skill
export PYTHONUTF8=1
START_TIME=$(date +%s)
mkdir -p /app/work /app/output
python "$SKILL/scripts/init_result.py" --case /input/case.json --work /app/work --output /app/output
```

`result.json` 的第一版必须立即存在。脚本镜像实际 `case.json` 的 `output_contract`；缺失契约
时使用五个必需字段：`editable_source`、`export_artifact`、`content_map`、
`compliance_checks`、`exceptions`，并保留 `case_id` 和 `status`。不确定字段为 null 并附原因，
不得猜一个契约名称或拖延到 finish 才写文件。

每阶段结束各记录一次耗时：

```bash
echo "elapsed_seconds=$(( $(date +%s) - START_TIME ))"
```

时限是硬约束，不是建议：

| 阶段 | 最迟完成（从开始计） | 超时后的动作 |
|---|---:|---|
| 初始化契约 | 5 秒 | 不再分析；保留 scaffold |
| 材料解析、模板/起始稿盘点 | 60 秒 | 使用已提取的真实内容，将未读部分列为 exception |
| 一次性 authoring + 至多一轮事实修复 | 150 秒 | 保存当前模型，禁止扩页、加校验或继续润色 |
| 生成与独立回读 | 210 秒 | 保留已有 PPT；不进入第三轮修复 |
| 真实 Office 导出 | 275 秒 | 外层命令最多再等 65 秒；后端失败即记录，不重试 |
| 证据导出、契约映射与检查 | 300 秒前 | 必须执行 `finalize_result.py` 和 `check_result.py` |

不要为了“再改好一点”突破这些时点。一轮修复仍失败就如实交付 partial，不能耗尽预算而无 JSON。

## 1. 读取实际输入，区分新建和修改

先读 `/input/case.json`、`task.md`，再盘点真实文件及其角色：原始材料、目标模板、
以及需要修改的**起始 PPT**（已有页不是空白模板，不得删除）。听众、时长、页数上限、
固定模板、输出契约均以任务原文为准。

```bash
timeout 55s python "$SKILL/scripts/parse_sources.py" --input /input --out /app/work/materials.json --max-pages 16
python "$SKILL/scripts/inspect_template.py" "$ACTUAL_TEMPLATE_OR_START_DECK" \
  --out /app/work/template-inventory.json
python -c "import pptx; print(pptx.__version__)"
```

依赖 `python-pptx==1.0.2` 和 Pillow；允许安装且缺失时才安装。真实 Office/字体工具以
`environment/resources.yaml` 和实际可执行程序为准。`--max-pages 16` 的材料覆盖必须如实记录；
包含关键证据的页超出解析范围时再定点读取，不声称已通读所有未读页。加密、无文本、缺图、
模板占位符不足、解析超时分别记录，按已有真实材料继续，不凭文件名补内容。

## 2. 一次性生成页级模型

按 [references/narrative-rules.md](references/narrative-rules.md) 写
`/app/work/deck-model.json`。不要先写自由散文版大纲再抄第二遍。顶层字段：

- `title`、`audience`、`goal`、`paper_citation`、`paper_citation_evidence`；
- `audience_profile:{prior_knowledge,concerns,objections}`；
- `time_limit_seconds` 与 `constraints.max_slides`；
- `narrative:{arc,emphasis,cuts}`：说明讲什么、听众记住什么、明确舍弃什么；
- `qa_prep`：至少含 `mechanism/data/control/limitation` 各一条，字段为
  `category/question/answer_points/page_refs`；
- `template_path`，有起始稿时用 `base_deck_path`；`slides[]`。

每页字段：`id`、`role`、`title`、`claim`、`evidence_id`、`claim_evidence`、
`time_seconds`、`why_this_page`、`claims[]`、`notes`、`qa`。
至少含 `title/problem/method/results/conclusion`，并有限制页或在 notes 内写 `limits`。

- 一页一个主张；至多 4 条 supporting claims、2 个真实图。
- `claim_evidence:{quote,locator,source,strength}`。quote 是材料原句，不是自己的摘要。
- `strength=strong/moderate/weak/undeclared`；强结论要有对应统计与样本证据，无支撑不得夸大。
- 数字使用定量 claim：`eid/kind:"quantitative"/label/value/display/unit/evidence`，
  `display` 与 `unit` 必须逐字存在于 quote。其他数字成表格时逐格可回溯。
- 定性要点写 `eid/kind/text/evidence`；图号引用不是数值证据。
- 每页讲稿写 `notes:{transition,emphasis,backup,limits}`（limits 可省略），不能复述标题或要点。
- 页级 `qa:[{question,answer}]` 与本页结论同口径；跨页总问答放 `qa_prep`。
- `time_seconds` 依据实际讲述量分配；总和不得超过时限 120%，低于 60% 要记录原因。
- asset 用 `source_pdf + page + crop_normalised` 或任务实际提供的 PNG/JPEG，附 source hash。
  示意图标 `kind:"schematic"`，不能充作实测结果。模板图按原文件等比保留，不重造科学数据。

运行一次检查：

```bash
python "$SKILL/scripts/check_deck.py" /app/work/deck-model.json --out /app/work/model-check.json
```

事实错误（来源缺失、编号重复、数字不在 quote、图引用悬空、超页数、备注复述）必须一次修完。
规划项 warning 由 `finalize_result.py` 归入 exceptions（`category: cannot_judge`）并继续。
禁止连续多轮追求零 warning；禁止修改校验器来放行。

需要 PDF 图片时：

```bash
python "$SKILL/scripts/extract_asset.py" /app/work/deck-model.json \
  --work /app/work/assets --out /app/work/deck-model-with-assets.json \
  --manifest /app/work/assets/manifest.json --dpi 240
```

## 3A. 没有起始 PPT：在真实模板内新建

```bash
python "$SKILL/scripts/make_deck.py" /app/work/deck-model-with-assets.json \
  --out /app/output/presentation.pptx --report /app/work/build.json
```

无图片时可把输入路径改为 `deck-model.json`。生成器解析真实 layout 和占位符、显式保留继承几何，
保留 master/layout/theme/notesMaster，不用极小字塞入溢出内容。图文宽度与表格行高可在明确档位内
适配；容量不足时减项或移入 backup，不擅自拆页超过上限。

## 3B. 有起始 PPT：保留原页和形状，做来源记录的修改

起始稿的每个修改目标都用真实 1-based 页号和原始形状名绑定在对应 slide 上：

```json
{"id":"s02", "source_slide_number":2,
 "title_shape_name":"Title 1", "body_shape_name":"Content Placeholder 2"}
```

原始图可在 asset 中写 `shape_name`；必要时 `caption_shape_name` 绑定既有来源图注。
原始表格在 table 写 `shape_name`。形状名来自 `template-inventory.json`，不猜 Office 默认名。
这些是**编辑映射**，不是大段改写模型，使用后就保留。

拷贝原文件，不覆盖；为每页用 `retitle`/`set_text` 修改目标文字，`set_notes` 必须携带
本页完整 slide 对象，才能同时写入时长、问答及所有证据。按需用 `replace_image`、
`set_style`、`add_evidence_footer`。所有操作写 `edits.json: {"ops":[]}`，每项含 reason 和
真实证据（`retitle`/`set_text` 的文本内数值必须在 evidence quote 中）。

```json
{"op":"set_notes", "slide_number":2,
 "slide":{"id":"s02", "notes":{"transition":"...", "emphasis":"..."},
          "time_seconds":45, "why_this_page":"...",
          "qa":[{"question":"...", "answer":"..."}],
          "evidence_id":"P2", "claim_evidence":{"quote":"...", "locator":"p. 2", "source":"paper.pdf", "strength":"weak"},
          "claims":[]},
 "reason":"retain the current timing, Q&A and sources while revising the speaker notes"}
```

```bash
python "$SKILL/scripts/edit_deck.py" /app/work/original-before.pptx /app/work/edits.json \
  --out /app/output/presentation.pptx --report /app/work/edit-report.json --asset-base /app/work
```

保留原始形状名和未点名的页面/元素；工具会报告 applied/refused 并检查非目标变化。
若要重排、删除或新增页面，先核对任务是否允许；本工具不能声称完成未实现的结构操作。

## 4. 独立回读和真实导出

```bash
python "$SKILL/scripts/verify_deck.py" /app/work/deck-model-with-assets.json \
  /app/output/presentation.pptx --out /app/output/verification.json
timeout 65s python "$SKILL/scripts/render_office.py" /app/output/presentation.pptx \
  --model /app/work/deck-model-with-assets.json \
  --outdir /app/output/rendered --report /app/output/office-render.json
```

未提取图片时，`--model` 参数与 verify 的第一个参数改为 `deck-model.json`。
回读核对真实 PPTX 的标题、主张、数值、notes 中的来源、页级 Q&A、图字节／比例、表格值、
页面几何和模板保护；外部起始稿按第 3B 节的页号/形状名映射，不能换成生成器专用命名。

真实 Office PDF/逐页 PNG 导出不可替代。SVG 只能示意布局，不能冒充 Office 渲染。
缺后端、转换超时、PDF 页数不一、标题不可检索、字体未嵌入都要写 exception；不得声称成功。
打开实际 PNG 检查最长标题、主要结果页、中文／公式／表格页。发现错误只修已定位项，
仍受 275 秒停止线约束。

## 5. 导出内容与确定性收尾

```bash
python "$SKILL/scripts/export_evidence.py" /app/work/deck-model-with-assets.json --outdir /app/output
python "$SKILL/scripts/finalize_result.py" \
  --case /input/case.json --result /app/output/result.json --work /app/work --output /app/output \
  --model /app/work/deck-model-with-assets.json --pptx /app/output/presentation.pptx
python "$SKILL/scripts/check_result.py" --case /input/case.json --result /app/output/result.json
```

`export_evidence.py` 保存 `presentation_model.json`、`evidence-map.{json,md}` 和
`speaker-notes.md`（含各页时长、该页问答与非复述提示）。`finalize_result.py` 自动读取 output 中
真实存在的 verification 和 office-render，映射为：

- `editable_source`：实际 PPTX 路径、可编辑性与 SHA-256；没有就 null。
- `export_artifact`：实际 PPTX、PDF、render report、逐页 PNG；不存在的不声称已导出。
- `content_map`：presentation model、证据映射、页数与 `qa_prep` 是否保存。
- `compliance_checks`：model check、独立 PPTX 回读、真实 Office 导出及后端状态。
- `exceptions`：实际缺失、失败、时间上限、材料覆盖和未执行检查的列表，每条带 `category`。

## 三类不确定性（材料缺失 / 无法判断 / 运行失败分别说明）

`uncertainty` 与 `exceptions` 的每一条都按题面三类**分别**说明，不统称「不确定」；
`finalize_result.py` 已按 `stage`+`detail` 自动归类：

| category | 适用 |
|-|-|
| `material_missing` | 输入 case/材料缺失或不可读、加密、无文本、缺图、材料覆盖不足、无 case_id（`init_result.py` 自动填） |
| `cannot_judge` | model_check 的来源缺失、数字不在 quote、图引用悬空、规划 warning 等事实/取舍无法完全判定 |
| `run_failed` | 无 PPTX、Office/PDF/PNG 导出失败、回读失败、超时 |

`completed` 只在 PPTX 回读通过且真实 PDF/PNG 均存在时使用，否则为 `partial`。
不删除未解决项来制造 completed。任何时刻超时前再跑一次 `finalize_result.py` 即可保留最新
真实进度；不要手工拼一个与磁盘产物不一致的 result。

## 最小调用示例与边界

`examples/synthetic-talk/` 是显式合成的听众/时长 fixture，不是三个官方案例、白板或对照：

```bash
python "$SKILL/scripts/check_deck.py" "$SKILL/examples/synthetic-talk/deck-model.json" --out /app/work/example-check.json
python "$SKILL/scripts/make_deck.py" "$SKILL/examples/synthetic-talk/deck-model.json" --out /app/work/example.pptx --report /app/work/example-build.json
python "$SKILL/scripts/smoke_test.py" --work /app/work/smoke
```

覆盖范围、依赖与失败边界见 [references/limitations.md](references/limitations.md)。
本 Skill 不做科研结论推导、论文润稿或从零科研绘图；材料不足时交付可核验的 partial。
