---
name: audience-time-talk-planning
description: Turn a fixed paper or research material into a ready-to-deliver academic talk: extract the research question/method/results/limitations into a narrative main line, plan the talk goal, audience profile, time budget, page-level claims with figure references, speaker notes and anticipated Q&A, then generate an editable template-based PPTX (or edit a provided starting deck) with every page claim mapped to a source quote/locator and a real PDF/PNG export check. Use when asked to organize or adapt an academic presentation for a specific audience and duration, build speaker notes and Q&A prep, or convert paper material into slides. Requires source reading and native Office outputs; does not do paper deep-reading, full academic writing, or scientific figure creation.
---

# 按听众与时长组织学术汇报

本 Skill 负责把**已有论文/研究材料 → 针对指定听众与时长、可直接上台的可编辑演示**，聚焦
报告目标、听众定位、叙事顺序、逐页重点信息与问答准备，并把每页主张回溯到源材料位置。它
不负责论文精读、学术写作成稿或科研绘图素材生产；图表作为源材料等比引用，不代表重绘。

最邻近的非触发请求：只做模板换肤/版式迁移、只做科研绘图、只写论文正文、或没有源材料的
通用营销幻灯片——这些不应把本 Skill 的听众/时长组织流程当作替代。

运行位置：`/input/case.json` 与 task.md 是实际输入；工作目录 `/app/work`；最终源文件、预览和
结构化结果在 `/app/output`。平台把本 Skill 安装到 `/skills/weekly-skill`。单案例预算
64 requests / 900 s / 16384 tokens。尽早写保底 `result.json`，不把预制正式案例内容放进资源。

```bash
export SKILL=/skills/weekly-skill
export PYTHONUTF8=1
mkdir -p /app/work /app/output
find /input -maxdepth 3 -type f -print
cat environment/resources.yaml
python "$SKILL/scripts/init_result.py" --case /input/case.json --work /app/work --output /app/output
```

`init_result.py` 镜像 case 原始 `output_contract`；只认可实际 `case_id/caseId/id/caseID`
（含 `case` 对象内字段），缺失则 `case_id:null` 并写理由。

## 0. LLM 决策 vs 脚本确定性（不要混）

本 Skill 的分工是评分与可复核的关键：

| 工作 | 谁做 | 产出 |
|-|-|-|
| 哪些页存在、顺序与角色；每页一句主张；支撑证据与强度；讲稿说什么；听众会问什么 | **Agent/人** | 写入 `deck-model.json`（DeckSpec） |
| 版式解析、占位符填充、字数/行数估算、确定性写 `.pptx`、导出 PDF/PNG、gates、`result.json` | **脚本** | `scripts/*.py`，不手改 |

因此**永远不手改** `presentation.pptx`、`speaker-notes.md` 或预览件：改 `deck-model.json`
（或用 `edit_deck.py` 的 ops 并记入 change_records）后重建。同一 model + 同一模板产生字节一致
的 `.pptx`（zip 归一化，无时间戳泄漏）。

预算纪律：一次 ingest、一次 authored model、**最多两轮修复**、一次 build、一次 check、一次 result。
`materials.json` 是缓存，不重复读已读材料；尽早保存 `status:partial`，不追求完美稿。两轮修复后：
正确性 error 仍未清 → 在 result.json 记 failure 并列出未解决项；只有规划 warning 未清 → 记 uncertainty
并**继续生成**，不要第三次回头改模型。宁可交付带 warning 的完整稿，也不要循环到超时只交出空 result。

## 1. 读取真实任务、材料与三类约束

先读 case、task.md 和全部原始文件。必须区分并锁定：

- **源论文/研究材料**：内容事实唯一来源；
- **听众与时长**：固定 audience、`time_limit`、`max_slides`（组会讲清方法与进度、答辩讲清
  创新点与边界、评审讲清结论与证据强度）；
- **起始演示与目标模板**：起始 deck 不是空白模板、不能删；目标模板提供母版/layout/主题。

多个 PPTX/图片同时存在时，按任务说明与文件实际内容辨别角色，不从文件名猜。任务指定的
听众/时长/页数/模板/起始 deck 是硬约束，写进 deck model。

```bash
python "$SKILL/scripts/parse_sources.py" --input /input --out /app/work/sources/inventory.json
python "$SKILL/scripts/inspect_template.py" "$TARGET_TEMPLATE" --out /app/work/template-inventory.json
```

依赖 `python-pptx==1.0.2`（含 Pillow）。平台未预装且允许时
`python -m pip install python-pptx==1.0.2`。缺失依赖、加密 PDF、字体缺失、模板无可编辑正文
布局、公式为图片、页数超限，均明确记录，不得生成无依据的完成结论。

## 2. 先做汇报规划：目标、听众、叙事、时长、问答

这是本 Skill 的组织层，规则见 [references/narrative-rules.md](references/narrative-rules.md)。
生成 deck model 前必须先定五件事：

- **goal**：把「这次汇报要达成什么」写成可检查目标（让评委认可方法新颖性 / 让合作者理解进度
  风险 / 让审稿人判断证据强度），据此定页数与结论强度。
- **audience_profile**：`prior_knowledge`/`concerns`/`objections`，决定背景铺垫比例、术语解释
  范围、证据展示深度；判断不了写「未知」并按组会口径保守处理。
- **narrative**：`arc`（问题—方法—结果—结论的讲述路径）+ `emphasis`（要听众记住的一两点）+
  `cuts`（明确不上台的取舍及理由），不按论文目录逐节搬运。
- **time_limit_seconds**：总讲时；每页 `time_seconds` 与之匹配（总和不超过 120%、不低于 60%）。
- **qa_prep**：至少覆盖 `mechanism`/`data`/`control`/`limitation` 四类追问，每条带问题、口径
  一致的要点、可引用页面 id。

这五件事越全，评分越高（对应报告目标/听众/叙事/重点/问答五个考察点）；但它们由 check_deck 记为
warning，缺项不阻塞流程。无法确定时写「未知」或保守口径，而不是停下来等完美信息。

## 3. 重组主线，逐页写一个主张 + 证据 + 讲稿

按叙事 arc 组织页面（不照论文机械切块）：每页一个 `claim`（一句可讲结论）+ 至多 4 条
`claims`（支撑点，每条带唯一 eid）+ 1–2 张图（`asset_refs` 显式链接）+ `notes`（transition/
emphasis/backup/limits）+ `time_seconds` + `why_this_page` + 该页 `qa`。至少含 title、problem、
method、results、conclusion；limits 独立页或写入 notes.limits。数字只进定量 claim 且逐字
出现在该条 source quote。每页主证据写 `claim_evidence.strength` 四档：strong（统计量+n+CI/
显著性）、moderate（有数值无统计）、weak（仅定性）、undeclared（无支撑，主结论页不得出现）；
结论措辞与强度匹配。来源定位精确到页/节/panel/表行/列/数据列，并核对图的尺度、对照、分母、
单位、有效数字。

生成 `/app/work/deck-model.json` 后校验：

```bash
python "$SKILL/scripts/check_deck.py" /app/work/deck-model.json --out /app/work/model-check.json
```

`time_budget_exceeded`、`numeric_not_verbatim`、`dangling_asset_reference`、`notes_repeat_slide`、
`primary_evidence_id_missing`、`evidence_*_missing` 等**正确性 error 必须先修**（它们指向张冠李戴、
篡改数值或重复备注）。`goal/narrative/qa_prep/time_seconds/why_this_page/strength` 等规划项是
**warning：能补就补，补不全也不阻塞**——在 result.json 的 uncertainty 里如实记录缺了哪项，然后
继续走完流程，绝不在这些 warning 上循环耗尽预算。pass 只表示输入契约通过，不等于论文提取已科学复核。

## 4. 抽取真实图表，不从图片造数

```bash
python "$SKILL/scripts/extract_asset.py" /app/work/deck-model.json \
  --work /app/work/assets --out /app/work/deck-model-with-assets.json \
  --manifest /app/work/assets/manifest.json --dpi 240
```

asset 绑定真实 PDF 页号与归一化 crop（或真实提供的 PNG/JPEG），保留页号、crop、源 PDF 哈希、
PNG 哈希与尺寸；示意机画标 `kind:"schematic"` 并注明非实验数据。

deck-model 里的 asset 写 `source_pdf + page + crop`（或 `source_image`）即可，**不需要先有 `path`**；
check_deck 接受这种未提取的 asset 描述。`extract_asset.py` 再把它解析成真实 PNG 路径并回填
`path/resolved_path/sha256`，之后 make_deck 使用带路径的 `deck-model-with-assets.json`。

## 5. 在不改动母版的前提下生成 PPTX

```bash
python "$SKILL/scripts/make_deck.py" /app/work/deck-model-with-assets.json \
  --out /app/output/presentation.pptx \
  --report /app/work/build.json \
  --layout-preview /app/work/layout-preview.svg
```

`template_path` 指向目标模板时，以模板为基底新增 slide，保留 master/layout/theme/notesMaster
原字节；禁用文本框自动缩小，溢出即要求精简/拆页。讲稿备注写入 transition/emphasis/backup/
limits + 时长 + 该页问答 + 每条证据的完整 quote。**模板已有起始 slide 时不允许 make_deck 静默
删掉，走编辑路径。**

## 6. 独立回读：版式一致性 + 实际导出

```bash
python "$SKILL/scripts/verify_deck.py" /app/work/deck-model-with-assets.json \
  /app/output/presentation.pptx --out /app/output/verification.json
python "$SKILL/scripts/render_office.py" /app/output/presentation.pptx \
  --model /app/work/deck-model-with-assets.json \
  --outdir /app/output/rendered --report /app/output/office-render.json
```

`verify_deck.py` 重开真实 PPTX 读标题、主张、数值、表格、图片哈希与宽高比、notes（含时长与
问答），并核对原 master/layout/theme/notesMaster 字节未被动。`render_office.py` 用真实后端
导出 PDF 与逐页 PNG；缺后端返回 2，SVG 不冒充渲染。打开 PNG 逐页检查长标题、主要结果页、
最密图注页与含中文/公式页；问题修复后完整重跑。技术检查通过不证明页面主张或证据选择科学上正确。

## 7. 导出证据与结构化结果

```bash
python "$SKILL/scripts/export_evidence.py" /app/work/deck-model-with-assets.json --outdir /app/output
python "$SKILL/scripts/check_result.py" --case /input/case.json --result /app/output/result.json
```

最终交付真实源 `.pptx`、`rendered/` 下实际 PDF/逐页 PNG、`presentation_model.json`（含 goal/
audience_profile/narrative/time_limit/qa_prep）、`evidence-map.{json,md}`、`speaker-notes.md`、
`verification.json`、`office-render.json` 与 `result.json`。
`result.json` 含 `case_id`、真实状态、全套原 `output_contract` 字段加 sources/uncertainty/
change_records；`completed` 要有相应产物与验证支持，材料缺失/流程故障/导出未完成分列 partial
或失败，不冒名完成。

## 修改给定 PPTX

先备份并 inspect，记录 before hash、布局与形状清单；编辑写 `ops[]`，原稿从不覆盖。编辑操作
（retitle/set_text/set_notes/replace_image/set_style/add_evidence_footer）语义同原生基础层；
超出最小编辑能力的结构变化诚实标出。

```bash
python "$SKILL/scripts/edit_deck.py" /app/work/original-before.pptx /app/work/edits.json \
  --out /app/output/presentation-edited.pptx --report /app/output/edit-report.json
```

## 最小调用示例与边界

`examples/synthetic-talk/` 是显式合成的听众/时长组织 fixture（source + deck model + 说明），
不是官方案例、白板或平台得分；其中数值只与自身 source 文件内部绑定。

```bash
python "$SKILL/scripts/check_deck.py" "$SKILL/examples/synthetic-talk/deck-model.json" --out /app/work/ex-check.json
python "$SKILL/scripts/make_deck.py" "$SKILL/examples/synthetic-talk/deck-model.json" --out /app/work/ex.pptx --report /app/work/ex-build.json
python "$SKILL/scripts/smoke_test.py" --work /app/work/smoke-native
```

适用范围、依赖与限制见 [references/limitations.md](references/limitations.md)。
