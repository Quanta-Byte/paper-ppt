# 异常处理可复现验证手册

> 本手册给出 5 类典型异常的**最小触发构造命令、预期输出结构与验收标准**，用于复现验证 `probe_case.py` / `audit_and_render.py` 的诚实降级行为。所有测试在 `/app/work` 下进行，不污染 `/app/submission`。

## 通用准备

```bash
SKILL_DIR="/app/submission"
WORK="/app/work/exception_test"
mkdir -p "$WORK"
```

---

## 1. 加密 PDF

**触发构造**（用 pypdf 给任意论文加口令）：

```python
from pypdf import PdfReader, PdfWriter
w = PdfWriter()
for pg in PdfReader("/path/paper.pdf").pages:
    w.add_page(pg)
w.encrypt("secret")
with open("/app/work/encrypted.pdf", "wb") as f:
    w.write(f)
```

**预期输出**：

- `diagnostics.json`：
  ```json
  { "anomalies": [
      "pdf:PDF is encrypted; text extraction may be empty.",
      "PDF encrypted; expect degraded text extraction." ] }
  ```
- `evidence_index.json`：`"encrypted": true`，`"n_pages": null`，图/表为空。
- `result.json`：`"status": "partial"`，`"uncertainty"` 写明"加密，文本不完整"。

**验收标准**：不崩溃、不抛异常；`result.json` 诚实披露而非伪造页面内容。

---

## 2. 扫描件 PDF（低文本密度）

**触发构造**（生成只有图像、无文本层的 PDF）：

```python
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.backends.backend_pdf import PdfPages
with PdfPages("/app/work/scanned.pdf") as pdf:
    for _ in range(2):
        fig = plt.figure(figsize=(8.5, 11))
        ax = fig.add_axes([0, 0, 1, 1]); ax.imshow([[0, 1], [1, 0]], aspect="auto"); ax.axis("off")
        pdf.savefig(fig); plt.close(fig)
```

**预期输出**：

- `diagnostics.json`：`"anomalies"` 含 `"PDF appears to be a scan (2/2 pages have almost no text)."`
- `evidence_index.json`：每页 `"likely_scanned": true`。

**验收标准**：探针识别出"扫描件"并降级为"仅依据可提取文本"；`result.json` 的 `uncertainty` 标注可提取范围，不强行贴无关图。

---

## 3. 字体缺失降级

**触发构造**：在无 CJK 字体的容器中运行（或用 `fc-list` 不可用的环境），处理含中文的论文。

**预期输出**：

- `diagnostics.json`：`"anomalies"` 含 `"fc-list unavailable; font rendering may fall back to defaults."`
- 合成阶段自动映射：CJK → `Noto Sans CJK SC`（回退 `DejaVu Sans`），拉丁 → `DejaVu Sans`。

**验收标准**：`diagnostics.fonts` 给出可用字体样本；`result.json.uncertainty` 记录字体替换；不因缺字体中断合成。

---

## 4. 模板占位符不足

**触发构造**：构造只有 body、没有 title 占位符的模板（删除 title placeholder）。

**预期输出**：

- `diagnostics.json`：`"anomalies"` 含 `"No title placeholder found in template layouts."`
- 合成阶段在安全区（避开页眉/页脚）新增文本框/图片/原生表格，不覆盖母版。

**验收标准**：`change_log` 记录适配动作；成品仍能正常打开、播放、编辑。

---

## 5. 页数超限

**触发构造**：`slide_plan.json` 的页数 > `case_manifest.json` 的 `page_limit`。

**预期输出**：

- `audit_report.json`：`"passed": false`，`"status": "partial"`，`issues` 含
  `{"code": "page_limit_exceeded", "msg": "N slides exceed limit M"}`。
- `result.json`：`"status": "partial"`，`metrics.n_slides` 与页数上限对照。

**验收标准**：门禁**拒绝通过但继续产出**可编辑 pptx + pdf/png；不静默截断，也不谎报通过。

---

## 修复闭环提示

读到 `audit_report.json` 的 `issues[]`/`fix_hints[]` 后，针对 `text_overflow` / `page_limit_exceeded` / `figure_not_found` / `table_not_found` 做 **1–2 轮精准修复**（砍支撑页、合并页、缩短要点、核对图表编号），再重跑渲染门禁，不要无限重试。
