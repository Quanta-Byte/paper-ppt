# SUBMISSION — 论文转学术 PPT（paper2slides）

## 一、好任务：为什么值得做

科研人员把论文改成汇报 PPT 的真实痛点，不是“生成不出幻灯片”，而是**生成了一份看起来像 PPT、却进不了真实科研流程的产物**：

1. **叙事失焦**：通用 Agent 把摘要和正文段落按顺序贴进页面，主线按章节顺序搬运而非按论证逻辑重构，听众听不到“问题—方法—证据—结论”的骨架。
2. **图表错位**：页面引用 `Fig. 3` 时，正文里根本不存在这张图；图表编号与正文引用对不上，讲到第三页引用的是不存在的图。
3. **事实改写**：数字、单位、指标名、基线对象在搬运中被四舍五入或改写；方法示意图被当成实验数据；他人基线成绩被写成本文结果。
4. **模板破坏**：直接重画页面会清掉母版的标题、页脚、Logo 和配色，交付时无法套用单位/会议的统一样式。
5. **溢出不自知**：长句塞进窄文本框溢出页面或被缩放成蚂蚁字，导出 PDF、换机打开后字体替换、版面崩坏。
6. **讲稿复读**：备注要么缺失，要么把页面文字重复一遍，起不到提示作用。

本课题只负责“论文内容如何变成可讲、可核验、可编辑的学术 PPT”这条链路，判断标准是三条：主线是否与论文自身贡献一致；每页能否回溯到论文的图/表/章节/数据；成品能否在指定模板与软件版本中正常打开、播放、编辑并被他人复跑出同一版式。

## 二、好作品：方案怎么用

`paper2slides` 是一个可被 Agent 调用的 Skill：**确定性 Python 工具链 + 严格学术汇报 SOP**，把“写 PPT”从纯文本思维变成“探针 → 结构规划 → 模板合成 → 渲染门禁”的闭环。

### 整体架构

| 组件 | 职责 |
|-|-|
| `scripts/probe_case.py` | 深度体检：解析母版（宽高、Master/Layout、Placeholder、主题字体配色、起始页）与论文（每页文本块、图/表题注定位与高 DPI 裁剪），输出 `template_schema.json`、`evidence_index.json`、`diagnostics.json` |
| `scripts/build_pptx.py` | 母版合规 + 防溢出合成：克隆/选用 layout 建页，填充原生占位符，断言式标题，短语化要点，原生可编辑表格，图下方加来源标注，三段式讲稿写入备注 |
| `scripts/audit_and_render.py` | 渲染验证与门禁：LibreOffice 转 PDF、`pdftoppm` 逐页 PNG；检查页数、文本溢出、占位符残留、图片长宽比、证据引用真实存在、`result.json` 字段完整；额外产出 `page_gold_standard.json`（页级金标准与证据映射表）与 `render_version_record.json`（源/输出件身份、模板信息、字体与工具版本） |
| `scripts/benchmark_ab.py` | 同输入 A/B 与机制消融基准：在相同论文/模板/页数上限下对比 `naive_baseline`、`ablation_no_evidence_gate`、`ablation_no_font_fit`、`ablation_no_notes_split`、`paper2slides_full` 五组配置，用客观检测器输出 `ab_benchmark_report.json` |
| `scripts/ooxml.py` | 零脆弱依赖的 OOXML 读写（标准库 + lxml，不依赖 python-pptx），确定性生成新 slide 部件、严格保留母版/主题 |
| `scripts/pdf_io.py` | PDF 文本/题注/图片提取（pdftotext/pdfimages/pdftoppm + pypdf），加密/扫描件检测；图（题注上方）/表（题注下方）方向感知的区域裁剪 |
| `references/gold_standard_dataset.md` | 公开论文基准题集与页级金标准模板（Transformer / ResNet 两例 + `page_gold_standard.json` 字段规范与复核清单） |
| `references/exception_handling_playbook.md` | 5 类典型异常的最小触发构造、预期输出与验收标准 |

### 关键方法机制

- **证据保留**：`probe_case.py` 从论文 PDF 识别 `Figure N`/`Table N` 题注，记录页码、题注原文、边界框，并按 200 DPI 裁剪出真实图表资产；`evidence_index.json` 是页面引用的唯一事实来源，杜绝“引用不存在的图”。
- **母版合规**：新建页直接引用模板自带 layout 并填充原生 Placeholder，或在模板提供起始页时克隆起始页改写；**从不重写 master/layout/theme/背景**。
- **防溢出**：按文本框面积与字符宽度动态微调字号（设最小可读下限 12–14pt），仍溢出则告警并进入修复闭环。
- **讲稿分离**：备注强制三段式（过渡 / 口头阐述 / Q&A 原文证据），与页面正文分离生成，不复读。
- **渲染闭环**：每个案例都产出可编辑 `.pptx` + 真实 `.pdf` + 逐页 `.png`，机器可读 `audit_report.json` 驱动 Agent 做 1–2 轮精准修复。
- **可复现 A/B 与消融**：`benchmark_ab.py` 在完全相同的论文/模板/页数上限下，用 `audit_and_render.py` 的同一套检测器量化证据绑定率、引用零幻觉率、溢出图形数、占位符残留、讲稿非复读率与端到端耗时，机制消融可定位每个组件的贡献。

### 输入 / 输出契约

- 输入：`/input/case.json`、`task.md`、论文 PDF、指定 `.pptx` 母版/起始模板、`environment/resources.yaml`。
- 输出：`/app/output/slides.pptx`、`slides.pdf`、`previews/*.png`、`result.json`（含 `case_id` 与 `output_contract` 全部字段）、`audit_report.json`、`page_gold_standard.json`、`render_version_record.json`；过程文件在 `/app/work`（`slide_plan.json`、`evidence_index.json` 等）。

### 依赖与适用条件

- Python 标准库 + `lxml`；命令行 `soffice`/`pdftotext`/`pdfimages`/`pdftoppm`/`fc-list`（评测环境资源清单已含 office-renderer、pdf-text-tool、pdf-render-tool、font-discovery）。`pypdf`、`Pillow` 可选，缺失自动降级。
- 适用：有可提取文本层的科研论文 PDF；对扫描版/加密 PDF 自动降级并诚实披露。不负责绘图美化与写作润色。

### 异常处理

见 `SKILL.md` 阶段 5 的异常矩阵：加密/扫描 PDF、矢量图裁剪不完整、占位符不足、字体缺失、页数超限、工具缺失，均有明确降级动作与 `result.json` 披露规范；运行失败、材料缺失、无法判断分别写明。

## 三、好效果：与基础 Agent 的机制差异

以下对比基于**设计机制与本地模拟自测**（在构造的模拟论文 PDF 与多 Layout 母版上跑通全链路，LibreOffice 转 PDF、逐页 PNG 导出无报错、无溢出、无占位符残留）。**不虚构官方评测分数**；正式评测结果以平台三个固定案例的对照为准。

| 维度 | 通用基础 Agent 的典型行为 | 本 Skill 的机制改进 |
|-|-|-|
| 主线提取 | 按摘要/章节顺序贴段落，主线丢失 | 强制四段主线重构，一页一主张，主结论优先 |
| 图表证据 | 引用不存在的图，示意图当实验数据 | 证据索引 + 图表裁剪 + 每页 `evidence_mapping`，门禁校验图表编号真实存在 |
| 母版合规 | 清空/覆盖母版背景、页眉页脚、Logo | 引用/克隆自带 layout，原生占位符填充，不重写 master/theme |
| 溢出控制 | 长句溢出或被缩放成蚂蚁字 | 文本框容量计算 + 动态字号（下限 12–14pt）+ 溢出告警 |
| 讲稿备注 | 缺失或复读正文 | 三段式备注与正文分离生成，含 Q&A 原文证据 |
| 可核验性 | 只给一个 pptx，无法复核 | 每案例同时给 pptx + pdf + 逐页 png + 证据映射 + 渲染/版本记录 |

**本地内置基准测试集同输入 A/B 对照实测结果（非官方平台评分）**：以下数据由 `python3 scripts/benchmark_ab.py --builtin-demo` 真实运行产生——同一份 3 页论文 PDF（含 1 个带坐标轴标签的矢量图 + 1 张题注在上的数值表）、同一个双 Layout 母版、同一页数上限（6 页），用 `audit_and_render.py` 的客观检测器测量：

| 配置 | 证据绑定率 | 引用零幻觉率 | 溢出图形数 | 占位符残留 | 讲稿非复读率 | 渲染成功 | 端到端耗时 |
|-|-|-|-|-|-|-|-|
| `naive_baseline`（长段落堆砌/无证据/无防溢出/备注复读） | 0.00 | 0.00 | 0 | 0 | 0.00 | ✅ | 1.47s |
| `ablation_no_evidence_gate`（去掉证据索引校验） | 0.00 | 0.00 | 0 | 0 | 0.61 | ✅ | 1.63s |
| `ablation_no_font_fit`（固定字号，关防溢出） | 1.00 | 1.00 | **1** | 0 | 0.61 | ✅ | 1.62s |
| `ablation_no_notes_split`（备注塞回正文） | 1.00 | 1.00 | 0 | 0 | 0.00 | ✅ | 1.57s |
| **`paper2slides_full`（完整流程）** | **1.00** | **1.00** | **0** | **0** | **0.61** | ✅ | 1.59s |

对照结论：完整流程相对 `naive_baseline` 证据绑定率 **+1.00**、引用零幻觉率 **+1.00**、讲稿非复读率 **+0.61**；相对 `ablation_no_font_fit` 溢出图形数 **−1**；相对 `ablation_no_notes_split` 讲稿非复读率 **+0.61**；相对 `ablation_no_evidence_gate` 证据绑定率 **+1.00**。端到端耗时与朴素基线基本持平（+0.12s），未以牺牲效率换取质量。

**全链路自测（同上内置用例，非官方评分）**：`probe → build → audit/render` 无报错，产出 6 页可编辑 pptx、6 页 PDF/PNG 预览，门禁 `passed=True`（0 溢出、0 占位符残留、0 证据引用错误），并自动生成 `page_gold_standard.json`（绑定率 1.00 / 引用零幻觉率 1.00 / 三段式讲稿完整率 1.00）与 `render_version_record.json`。
