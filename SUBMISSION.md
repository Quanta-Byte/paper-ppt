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
| `scripts/audit_and_render.py` | 渲染验证与门禁：LibreOffice 转 PDF、`pdftoppm` 逐页 PNG；检查页数、文本溢出、占位符残留、图片长宽比、证据引用真实存在、`result.json` 字段完整 |
| `scripts/ooxml.py` | 零脆弱依赖的 OOXML 读写（标准库 + lxml，不依赖 python-pptx），确定性生成新 slide 部件、严格保留母版/主题 |
| `scripts/pdf_io.py` | PDF 文本/题注/图片提取（pdftotext/pdfimages/pdftoppm + pypdf），加密/扫描件检测 |

### 关键方法机制

- **证据保留**：`probe_case.py` 从论文 PDF 识别 `Figure N`/`Table N` 题注，记录页码、题注原文、边界框，并按 200 DPI 裁剪出真实图表资产；`evidence_index.json` 是页面引用的唯一事实来源，杜绝“引用不存在的图”。
- **母版合规**：新建页直接引用模板自带 layout 并填充原生 Placeholder，或在模板提供起始页时克隆起始页改写；**从不重写 master/layout/theme/背景**。
- **防溢出**：按文本框面积与字符宽度动态微调字号（设最小可读下限 12–14pt），仍溢出则告警并进入修复闭环。
- **讲稿分离**：备注强制三段式（过渡 / 口头阐述 / Q&A 原文证据），与页面正文分离生成，不复读。
- **渲染闭环**：每个案例都产出可编辑 `.pptx` + 真实 `.pdf` + 逐页 `.png`，机器可读 `audit_report.json` 驱动 Agent 做 1–2 轮精准修复。

### 输入 / 输出契约

- 输入：`/input/case.json`、`task.md`、论文 PDF、指定 `.pptx` 母版/起始模板、`environment/resources.yaml`。
- 输出：`/app/output/slides.pptx`、`slides.pdf`、`previews/*.png`、`result.json`（含 `case_id` 与 `output_contract` 全部字段）、`audit_report.json`；过程文件在 `/app/work`（`slide_plan.json`、`evidence_index.json` 等）。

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

**本地模拟自测结果（示意，非官方评分）**：在模拟论文（3 页，含 1 图 1 表）与模拟双 Layout 母版上，`probe → build → audit/render` 全链路无报错，产出 6 页可编辑 pptx、6 页 PDF/PNG 预览，门禁 `passed=True`（0 溢出、0 占位符残留、0 证据引用错误）。
