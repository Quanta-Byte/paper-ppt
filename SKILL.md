---
name: paper2slides
description: 把一篇科研论文转成结构清晰、证据可回溯、模板合规、可编辑的学术汇报 PPT。当任务涉及论文转学术 PPT、科研汇报生成、论文主线提取、页级证据映射、按指定母版适配排版、生成讲稿/备注、PPT 渲染自检或复核时触发。不负责科研绘图的图形美化、学术写作润色，也不负责论文精读结论本身的生成——本 Skill 只对“论文内容如何变成可讲、可核验、可编辑的学术 PPT”负责。
---

# paper2slides：论文转学术 PPT（证据映射版）

把一篇论文或研究材料组织成**结构清楚、证据可追溯、可编辑并符合模板要求**的学术汇报产物。核心原则：**不是把段落切成行，而是一次结构重写**——一页一个主张，主张背后必须挂着论文里的某张图、某张表或某段结论，并且能在给定母版里排得下、讲得通、导出后不崩版。

运行时约定（Harbor 评测）：

- 输入：`/input/case.json` + `/input/task.md` + 实际论文 PDF + 指定 `.pptx` 母版/起始模板，以及 `environment/resources.yaml`。
- 工作目录：`/app/work`；最终交付：`/app/output`。
- 最终产物：可编辑 `.pptx`、LibreOffice 导出的 `.pdf`、逐页 `.png` 预览、`result.json`（含 `case_id` 与 `output_contract` 全部字段）、`audit_report.json`。
- 预算：64 次模型请求、900 秒、单响应 16384 tokens。**尽早存盘，先产出再优化。**

本 Skill 的脚本都在 `scripts/`，用 `__file__` 相对定位，可被安装到任意路径调用。设 `SKILL_DIR` 为本目录后统一调用：

```bash
SKILL_DIR="$(cd "$(dirname "${BASH_SOURCE[0]:-$0}")" && pwd)"
```

---

## 阶段 1：契约与环境探针（必做第一步，不可跳过）

1. 读取并摘要 `/input/case.json` 与 `/input/task.md`。提取：`case_id`、`output_contract`（`result.json` 必须逐字段回填）、页数上限、受众、时长、模板/软件版本约束。
2. 运行体检器，生成模板结构与证据索引：

```bash
python3 "$SKILL_DIR/scripts/probe_case.py" \
  --input-dir /input --work-dir /app/work \
  --assets-dir /app/work/extracted_assets --dpi 200
```

3. 阅读四个输出：
   - `case_manifest.json`：`case_id`、`output_contract`、`page_limit`、输入文件路径。
   - `template_schema.json`：幻灯片宽高、Master/Layout 索引、每个 Layout 的 Placeholder（`idx/type/name/坐标`）、主题字体配色、起始页结构。
   - `evidence_index.json`：每页文本、`Figure N` / `Table N` 题注（页码、题注原文、裁剪图路径）、嵌入图片、告警。
   - `diagnostics.json`：异常探测（加密/扫描件、占位符缺失、字体缺失、可用工具）。

**先看异常再动笔**：`diagnostics.anomalies` 里非空项必须在阶段 5 的异常矩阵中找到对应降级动作。

---

## 阶段 2：叙事主线重构（禁止按段落搬运）

从论文提炼四段式主线：**核心痛点/研究空白 → 方法创新 → 关键实验证据（含消融/对比）→ 局限与未来方向**。按页数预算，给每一页分配一个唯一的“页面主张（Claim）”，区分**主结论**与**支撑细节**；支撑细节只出现在它能直接支撑主结论的页面上。

事实保真铁律（违反即事实错误，直接损失“结果正确性”）：

- 所有数字、指标名、单位、数据集名、基线对比对象必须与 `evidence_index.json` / 原文**一字不差**，禁止四舍五入或“顺手改写”。
- **示意图（Overview/Architecture）不得当作实验结果展示**；他人基线成绩不得写成本文结果。
- 原文未给出条件或数据缺失时，在 `evidence_mapping.sentence` 或备注中显式标注 `uncertainty`，**绝不脑补**。
- 图表编号与正文引用必须对得上：页面引用 `Fig. 3` 时，该编号必须真实存在于 `evidence_index.json`。

---

## 阶段 3：单页结构与三段式讲稿

编写 `/app/work/slide_plan.json`。每页一个对象：

```json
{
  "slide_index": 0,
  "role": "title|problem|method|result|ablation|limitation|summary|section",
  "layout_idx": 1,
  "clone_slide_idx": null,
  "assertion_title": "一句话核心主张（短句，防折行）",
  "bullets": ["短语化要点，高信噪比", "…"],
  "visuals": [
    {"path": "extracted_assets/Fig_3_p5.png",
     "caption": "Source: Fig. 3, p.5（必要时补条件说明）"}
  ],
  "table": {
    "name": "Table 1 摘要", "columns": ["方法", "指标"],
    "rows": [["方法名", "数值"]]
  },
  "evidence_mapping": {"page": 5, "section": "Results",
                       "figure": "Fig. 3", "table": "Table 1",
                       "sentence": "原文关键句锚点"},
  "speaker_notes": {
    "transition": "[过渡衔接]",
    "talking": "[核心口头阐述与强调点，不复读页面文字]",
    "qa": "[问答防御与原文补充证据]"
  }
}
```

字段规则：

- `assertion_title`：断言式短句，控制字数防折行（正文语言下建议 ≤ 12–14 个词或 ≤ 24–28 个中文字符；更长会自动缩小字号并告警）。
- `bullets`：短语化，单页要点数 ≤ 4–6 条、单条尽量 ≤ 1 行；脚本会自动做防溢出字号适配（正文不低于 12pt）。
- `visuals[].path`：优先用 `probe_case.py` 裁剪出的**真实图表资产**（相对 `/app/work` 的相对路径或绝对路径均可，脚本用 `--assets-base /app/work` 解析相对路径）。
- `speaker_notes`：三段式，**强制不复读正文**；`transition` 写承接上一页的一句话，`talking` 写口头强调点，`qa` 写被追问时的原文证据定位。
- `layout_idx` 按 `template_schema.json` 选：封面/章节用含 `ctrTitle`/`title` 的布局，内容页用含 `title`+`body` 的布局；若模板提供起始页（`clone_slide_idx` 指向 `template_schema.slides[].index`），优先克隆并改写，以最严格保留母版/页眉/页脚/Logo。

---

## 阶段 4：增量保存与合成渲染闭环（早存盘）

完成初版 `slide_plan.json` 后**立即**合成并渲染，不要等所有页都精修完：

```bash
python3 "$SKILL_DIR/scripts/build_pptx.py" \
  --plan /app/work/slide_plan.json \
  --template /input/template.pptx \
  --out /app/work/out.pptx \
  --template-schema /app/work/template_schema.json \
  --assets-base /app/work

python3 "$SKILL_DIR/scripts/audit_and_render.py" \
  --pptx /app/work/out.pptx --work-dir /app/work --output-dir /app/output \
  --case-manifest /app/work/case_manifest.json \
  --plan /app/work/slide_plan.json \
  --evidence /app/work/evidence_index.json
```

`audit_and_render.py` 会：用 LibreOffice 转 PDF、用 `pdftoppm` 出逐页 PNG；做门禁检查（页数、文本溢出、占位符残留、图片长宽比、证据引用真实存在、`result.json` 字段完整）；写出 `audit_report.json`、`result.json`、`page_gold_standard.json`（页级金标准与证据映射表，含 `coverage_summary` 的绑定率/引用零幻觉率/三段式讲稿完整率）与 `render_version_record.json`（源/输出件身份、模板信息、字体与工具版本）。

**修复闭环**：读 `audit_report.json` 的 `issues[]` 与 `fix_hints[]`，必要时看 `previews/` 的 PNG，针对溢出/引用错位做 **1–2 轮精准修复**后重跑渲染；不要无限重试（预算有限）。`result.json` 由脚本诚实生成，字段含 `case_id`、`status`、`output_contract`、`artifacts`、`sources`、`uncertainty`、`change_log`。

---

## 阶段 5：异常处理矩阵（诚实披露，不许伪造）

| 情况 | 标准降级动作 | result.json 披露 |
|-|-|-|
| PDF 加密 / 扫描版（`diagnostics.anomalies` 提示） | 用 OCR 工具或仅依据可提取文本；标注可提取范围 | `uncertainty` 写明“加密/扫描，文本不完整” |
| 矢量图裁剪不完整 | 保留题注与页码映射，图改用整页渲染裁剪；仍不清晰则只写图注引用 | `uncertainty` 写明裁剪范围 |
| 模板占位符数量不足 | 在安全区（避开页眉/页脚）新增文本框/图片/原生表格，不覆盖母版 | `change_log` 记录适配动作 |
| 字体缺失 | 自动映射到 Noto Sans CJK SC / DejaVu Sans，`diagnostics.fonts` 给出可用字体 | `uncertainty` 记录字体替换 |
| 页数超限 | 按“主结论优先”砍支撑页/合并页，重新走阶段 2 | `metrics.n_slides` 与页数上限对照 |
| 缺图/缺数据 | 页内留白并用文字引用原文位置，不贴无关示意图 | `uncertainty` 显式标注 |
| 工具缺失（soffice/pdftotext 等） | `audit_and_render` 会标记渲染失败并给出 `issues`，仍尽量输出可编辑 pptx | `status` 降级为 `partial` 并说明 |
| `lxml` 缺失 | 探针/合成会报明确错误并写入 `diagnostics`；应急 `pip install lxml`（评测环境几乎必装） | `change_log` 记录缺失依赖 |

运行失败、材料缺失、无法判断三者必须分别写明，不得互相混淆。

---

## 脚本与产物速查

| 文件 | 作用 |
|-|-|
| `scripts/probe_case.py` | 输入/模板深度体检，输出 `template_schema.json`、`evidence_index.json`、`diagnostics.json`、`case_manifest.json` |
| `scripts/build_pptx.py` | 母版合规 + 防溢出的 PPTX 合成，输出 `out.pptx` 与 `out.pptx.build_report.json` |
| `scripts/audit_and_render.py` | 渲染验证 + 门禁自检，输出 `slides.pptx`、`slides.pdf`、`previews/*.png`、`audit_report.json`、`result.json`、`page_gold_standard.json`、`render_version_record.json` |
| `scripts/benchmark_ab.py` | 同输入 A/B 与机制消融基准（`--builtin-demo` 无需联网），输出 `ab_benchmark_report.json` |
| `scripts/ooxml.py` | 零脆弱依赖的 OOXML 读写（仅标准库 + lxml），不依赖 python-pptx |
| `scripts/pdf_io.py` | PDF 文本/图片/题注提取（pdftotext/pdfimages/pdftoppm + pypdf），图/表方向感知区域裁剪 |
| `scripts/common.py` | 字体发现、JSON、路径等公共工具 |

依赖说明：脚本只需 Python 标准库 + `lxml`（近乎普遍存在）+ 命令行工具 `soffice`/`pdftotext`/`pdfimages`/`pdftoppm`/`fc-list`（评测环境已列在资源清单）；`pypdf`、`Pillow` 可选，缺失时自动降级并告警。
