# 公开论文基准题集与页级金标准模板

> 本文档是**公开论文基准题集与金标准模板，供复用与对照**。两篇样例论文均为公开经典论文，页级金标准按 paper2slides 的 `page_gold_standard.json` 规范给出；图中/表中的**页码为示意锚点，实际使用时以目标论文 PDF 的真实页码回填**，图表编号与指标数值以论文原文为准。

## 一、`page_gold_standard.json` 字段规范

每页一个对象，顶层含 `case_id`、`template_used`、`n_slides`、`page_limit`、`slides[]`、`coverage_summary`：

| 字段 | 含义 | 取值要求 |
|-|-|-|
| `slide_index` | 页序号（从 0 起） | 整数，与 `slide_plan.json` 一致 |
| `role` | 页角色 | `title/problem/method/result/ablation/limitation/summary/section` |
| `assertion_title` | 断言式标题 | 一句话核心主张，非章节名复读 |
| `claims_summary` | 要点数组 | 短语化、高信噪比，单条尽量 ≤ 1 行 |
| `evidence_mapping` | 证据定位 | `{page, section, figure, table, sentence}` 五者可缺省 |
| `visual_assets` | 视觉资产路径 | 指向 `evidence_index.json` 裁剪出的真实图/表资产 |
| `speaker_notes_structure` | 三段式讲稿是否完整 | `transition/talking/qa` 均非空且不复读正文 |
| `evidence_verified` | 证据核验结果 | 页码在范围内且图表编号在 `evidence_index.json` 中存在 |

`coverage_summary` 三个指标：`evidence_binding_rate`（有证据映射页 / 总页数）、`valid_citation_rate`（有效图/表/页码引用 / 引用总数）、`notes_three_part_rate`（三段式讲稿完整页 / 总页数）。

人工/自动复核评分清单：

- [ ] 每页 `assertion_title` 是否是一句**可被否证**的主张，而非章节标题
- [ ] 每页 `evidence_mapping` 的图/表编号是否能在论文原文中找到
- [ ] 数字、单位、指标名、基线对象是否与论文原文逐字一致
- [ ] 讲稿 `talking` 是否复读了页面正文（复读即扣分）
- [ ] 页数是否在 `page_limit` 内，主结论页是否排在最前

---

## 二、样例 A：*Attention Is All You Need*（6 页快闪汇报预算）

论文：Vaswani et al., "Attention Is All You Need", NeurIPS 2017。

| 页 | role | assertion_title | evidence_mapping | 三段式讲稿要点 |
|-|-|-|-|-|
| 0 | title | Transformer：完全基于注意力、无需循环/卷积的序列转导模型 | `{section:"Abstract"}` | 开场报核心贡献，不念标题 |
| 1 | problem | 循环网络的顺序计算阻碍长序列并行化 | `{section:"1 Introduction"}` | 强调"训练慢、长程依赖难"，引出注意力 |
| 2 | method | 缩放点积注意力与多头注意力是本方法的核心 | `{section:"3.2 Attention", figure:"Figure 2"}` | 讲 Q/K/V 与缩放因子，配架构图 |
| 3 | method | 位置编码以确定性的正弦函数注入序列位置信息 | `{section:"3.5 Positional Encoding", table:"Table 1"}` | 说明为何不学位置嵌入也能工作 |
| 4 | result | Transformer 在 WMT 2014 EN-DE/EN-FR 上取得当时最优 BLEU 且训练成本更低 | `{section:"5.1", table:"Table 2", sentence:"28.4 BLEU"}` | 只报主表两个关键数字，不念整表 |
| 5 | limitation | 模型仍受限于固定窗口长度与对位置的归纳偏置 | `{section:"7 Conclusion"}` | 诚实收敛，留 Q&A 空间 |

核验清单：`28.4`（EN-DE big model BLEU）、`41.8`（EN-FR big model BLEU）、`Table 1` 为最大路径长度/每层复杂度对比、`Figure 1` 为整体架构、`Figure 2` 为缩放点积/多头注意力示意，均以论文原文为准。

---

## 三、样例 B：*Deep Residual Learning for Image Recognition*（8 页常规会议汇报预算）

论文：He et al., "Deep Residual Learning for Image Recognition", CVPR 2016。

| 页 | role | assertion_title | evidence_mapping | 三段式讲稿要点 |
|-|-|-|-|-|
| 0 | title | 残差学习让极深网络可训练，赢得 ILSVRC 2015 分类任务 | `{section:"Abstract"}` | 开场报"152 层、3.57% top-5 错误率" |
| 1 | problem | 更深网络出现"退化"：训练误差反而上升，且非过拟合 | `{section:"1 Introduction", figure:"Figure 1"}` | 讲退化现象，配训练误差曲线 |
| 2 | method | 残差块学习恒等映射的残差，短路连接不引入额外参数 | `{section:"3.1 Residual Learning", figure:"Figure 2"}` | 讲 `H(x)=F(x)+x` 的直觉 |
| 3 | method | 瓶颈设计以 1×1 卷积降维，控制深网络的计算量 | `{section:"3.3", table:"Table 1"}` | 讲 50/101/152 层的模块化堆叠 |
| 4 | result | ImageNet 上 ResNet 显著低于 VGG/GoogLeNet 等浅层基线 | `{section:"4.1", table:"Table 4"}` | 只报单模型 top-1/top-5，主结论优先 |
| 5 | result | 更深 ResNet 一致提升精度，152 层达到 3.57% top-5 | `{section:"4.2", figure:"Figure 6"}` | 讲深度 vs 精度的单调增益 |
| 6 | ablation | 恒等映射与瓶颈结构的每个选择都有可测贡献 | `{section:"4.4", table:"Table 7"}` | 讲消融排序，不念整表 |
| 7 | limitation | 结果针对 ImageNet 分类任务，检测/定位的迁移性需另行验证 | `{section:"6 Conclusion"}` | 诚实收敛，指出跨任务验证 |

核验清单：`152 层`、`3.57% top-5 error`、`ILSVRC 2015`、`Figure 2` 为残差块、`Table 4` 为单模型误差对比，均以论文原文为准。

---

## 四、复用方式

1. 把目标论文的 `evidence_index.json` 与上述页级金标准对照，逐页核对 `evidence_mapping` 的图/表编号是否真实存在；
2. 用 `scripts/audit_and_render.py` 自动生成 `page_gold_standard.json` 后，与人工金标准比对 `coverage_summary` 三项指标；
3. 把人工金标准当作"参考答案"，用于评测不同 Agent/Skill 的主线提取与证据绑定质量。
