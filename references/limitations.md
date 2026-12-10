# 适用范围与限制

## 适用场景

- 把固定论文/研究材料按**指定听众与时长**组织成可直接上台的可编辑演示（组会/答辩/评审/
  进度汇报），含报告目标、听众定位、叙事顺序、逐页主张、讲稿备注与问答准备；
- 只给论文材料 + 目标模板时，按模板生成可编辑、可核验的学术 PPT；给起始 deck 时就地编辑
  （不静默删页）；
- 需要整册统一处理字体/字号/颜色、图表等比、页脚/页码/标题位置，并证明「模板真的被套用」；
- 需要「源材料→成稿」的逐页证据映射可复核（页/节/panel/表行/列 + verbatim quote + 证据强度）。

## 不适用场景

- 论文精读、学术写作成稿、科研绘图素材生产（相邻课题）；
- 从零重绘论文图、推导新科学结论、统计重算或显著性分析；
- 装饰性海报、通用营销幻灯片；
- 超出最小编辑能力的结构重排、动画、视频/OLE、公式排版重做（应诚实标出，不伪造 applied）。

## 依赖与版本

- `python-pptx==1.0.2`（含 Pillow；本 Skill 配套合成样例已验证），`lxml`（edit_deck.py 的
  C14N 签名比较需要）。
- PDF 文本/渲染：`pdftotext`、`pdftoppm`、`pdfinfo`/PyMuPDF、`pdffonts`（可用时）。
- 真实 Office 导出：LibreOffice headless 或平台提供的等价后端（`SOFFICE_PATH` 可指定）。
- 依赖与工具以 `environment/resources.yaml` 与运行时实际可执行为准；缺什么记什么。

## 失败与不确定处理

- 缺 python-pptx/Office/PDF 工具：返回非零或 `render_status: unavailable`，保留 PPTX 与
  partial 状态，不冒名成功。
- 缺 goal/audience 信息：不编造目标/听众，标 `goal_missing`/`audience_missing` 并用中性假设
  且注明；时长与页数冲突标 `duration_slide_mismatch` 并记录取舍。
- 证据强度无法判定：标 `undeclared`，主结论页不得出现；问答无显式问题时从局限句与未覆盖
  要素（对照、样本量、机制）生成模板并标 `derived_from_limitation`。
- 加密 PDF、扫描件无 OCR、字体缺失、公式为图片、模板无可编辑正文布局、占位符不足、页数超限、
  图尺度/对照/分母/单位/有效数字无法核对：逐项写入 uncertainty 与 change_records。
- 起始 deck 存在时禁止 make_deck 静默删页；编辑路径原稿从不覆盖，失败操作原子回退。
- 字节级母版/版式/主题一致、字号/溢出估算、图片等比与读回属于**技术检查**，不构成科学正确性、
  同行评审、实测时长/听众效果或官方基线提升的证据。

## 已知边界

- 单次内部目标为 300 秒内交付真实产物与完整契约，不是保证语法或科学内容均达到 completed 的时限。
  55 秒解析／65 秒 Office 硬超时可能使慢后端只能获得 partial；此时不得宣称已导出材料或 PDF。
- 本机已安装 Microsoft PowerPoint 16，但当前脚本只发现 LibreOffice 类型的 `soffice`，且实际尝试
  PowerPoint COM 自动化时返回 `0x80080005 (CO_E_SERVER_EXEC_FAILURE)`。因此本地 smoke 报告
  `office_render: unavailable_not_tested` 仅指本工具没有完成真实导出验证，不表示机器没有 Office。
  不把几何预览或 SVG 当成 PowerPoint 的实际 PDF/PNG 验收。
- 听众建模与证据强度基于规则而非语义理解；中文讲速按约 220 字/分钟估算，需按实际语速复核。
- 合成示例 `examples/synthetic-*` 仅用于接口与回归，不是官方案例答案、白板或对照结果。
- 官方三案例、三重复的实际表现与质量/效率增益以平台评分为准，不能以文字自述替代。
