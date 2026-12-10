# 最小调用示例（示意）

> **【示意示例，非正式评测结果】** 本文件所有输入、输出与数值均为说明接口与流程的示例，不代表任何正式测试案例或正式评测分数。

## 1. 输入

运行时 `/input/` 下：

- `case.json`：含 `case_id` 与 `output_contract`（`result.json` 需要逐字段回填）。
- `task.md`：任务说明（受众、时长、页数上限、模板要求）。
- `paper.pdf`：实际论文 PDF。
- `template.pptx`：指定母版/起始模板。

```json
// case.json 片段
{
  "case_id": "example-case-001",
  "output_contract": {
    "presentation_file": {"type": "path"},
    "evidence_mapping": {"type": "path"},
    "render_preview": {"type": "path"},
    "uncertainty_notes": {"type": "text"}
  },
  "page_limit": 6,
  "audience": "peer researchers, 10-minute talk"
}
```

## 2. 阶段 1：探针

```bash
SKILL_DIR=/skills/weekly-skill   # 或 /app/submission
python3 "$SKILL_DIR/scripts/probe_case.py" \
  --input-dir /input --work-dir /app/work \
  --assets-dir /app/work/extracted_assets --dpi 200
```

`probe_case.py` 的 stdout 摘要（示例）：

```
case_id: example-case-001
pdf: /input/paper.pdf | pages: 3
template: /input/template.pptx | layouts: 2 | slides: 0
figures found: 1 | tables: 1
output_contract keys: ['evidence_mapping', 'presentation_file', 'render_preview', 'uncertainty_notes']
anomalies: 0
```

产出 `case_manifest.json`、`template_schema.json`、`evidence_index.json`、`diagnostics.json`。`evidence_index.json` 里每条题注带页码与裁剪资产：

```json
{"page": 2, "label": "Fig. 1", "caption": "BLEU scores on ...",
 "crop_asset": "extracted_assets/Fig_1_p2.png", "crop_ok": true}
```

## 3. 阶段 2–3：slide_plan.json 片段

```json
{
  "case_id": "example-case-001",
  "font": "Noto Sans CJK SC",
  "color": "1F3864",
  "slides": [
    {
      "slide_index": 3,
      "role": "result",
      "layout_idx": 1,
      "assertion_title": "Base model reaches 28.4 BLEU (EN-DE)",
      "bullets": ["Outperforms prior best models",
                  "Ablations isolate which components matter"],
      "visuals": [{"path": "extracted_assets/Fig_1_p2.png",
                   "caption": "Source: Fig. 1, p.2"}],
      "evidence_mapping": {"page": 2, "section": "5  Results",
                           "figure": "Fig. 1",
                           "sentence": "the base Transformer model reaches 28.4 BLEU"},
      "speaker_notes": {
        "transition": "现在看证据。",
        "talking": "指出 28.4 的柱子与基线的差距。",
        "qa": "完整数值见原文 Table 1（p.2）。"
      }
    }
  ]
}
```

## 4. 阶段 4：合成与渲染

```bash
python3 "$SKILL_DIR/scripts/build_pptx.py" \
  --plan /app/work/slide_plan.json --template /input/template.pptx \
  --out /app/work/out.pptx --template-schema /app/work/template_schema.json \
  --assets-base /app/work

python3 "$SKILL_DIR/scripts/audit_and_render.py" \
  --pptx /app/work/out.pptx --work-dir /app/work --output-dir /app/output \
  --case-manifest /app/work/case_manifest.json --plan /app/work/slide_plan.json \
  --evidence /app/work/evidence_index.json
```

`audit_and_render.py` 输出（示例）：

```
passed: True | status: success
pdf rendered: True | png previews: 6
overflow shapes: 0 | empty placeholders: 0
issues: 0
```

## 5. result.json 输出结构（示例）

```json
{
  "case_id": "example-case-001",
  "status": "success",
  "output_contract": {
    "presentation_file": "/app/output/slides.pptx",
    "evidence_mapping": "/app/work/evidence_index.json",
    "render_preview": "/app/output/previews",
    "uncertainty_notes": []
  },
  "artifacts": {
    "pptx": "/app/output/slides.pptx",
    "pdf": "/app/output/slides.pdf",
    "previews": ["/app/output/previews/slide-1.png", "..."],
    "evidence_index": "/app/work/evidence_index.json",
    "slide_plan": "/app/work/slide_plan.json",
    "case_manifest": "/app/work/case_manifest.json"
  },
  "metrics": {"n_slides": 6, "n_figures": 1, "n_tables": 1,
              "audit_passed": true, "status": "success"},
  "sources": [{"type": "figure", "label": "Fig. 1", "page": 2,
               "caption": "BLEU scores on ..."}],
  "uncertainty": [],
  "change_log": [{"step": "audit_and_render", "note": "rendered and audited"}],
  "audit": {"passed": true, "issues": [], "fix_hints": []}
}
```

## 6. 异常示例（诚实披露）

若 PDF 为扫描件，`result.json` 应如实降级：

```json
{
  "status": "partial",
  "uncertainty": ["PDF appears to be a scan: text extraction incomplete on 3/8 pages"],
  "audit": {"passed": false, "issues": [{"code": "text_overflow", "msg": "..."}]}
}
```

原则：缺数据、运行失败、无法判断要分别写明；不伪造分数，不虚构结果。
