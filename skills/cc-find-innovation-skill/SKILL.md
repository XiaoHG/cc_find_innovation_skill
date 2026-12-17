---
name: cc-find-innovation-skill
description: "文献矩阵拆解与公式/理论驱动的创新挖掘技能：先内嵌执行文献矩阵法能力（通读全文、按 7 个维度/矩阵字段提取信息、列出全部图表、挑选 1–3 个核心图表、用 PyMuPDF 按 200 dpi 裁剪并逐张视觉检查截图、生成带核心图表截图的文献矩阵数据/Excel），再基于拆解结果提取原文创新模块、识别可替换/可延伸环节、检索匹配数学公式/理论/方法、形成可落地的新创新点与改写/验证方案；最终每篇文献占 Excel 一行，所有字段独立成列，输出带核心图表截图的统一创新矩阵 Excel 与截图 zip。当用户要求文献创新点挖掘、创新模块提取、公式/理论替换创新、创新点生成、文献创新矩阵 Excel、带核心图表的文献创新分析表时使用。Use when the user asks for innovation mining from papers, extracting innovation modules, formula/theory-driven innovation ideas, or a unified innovation matrix Excel with core figure screenshots. Triggers: 创新点挖掘, 创新模块提取, 公式替换, 理论替换, 创新矩阵, 创新矩阵Excel, 文献创新分析, 文献创新矩阵, 创新点生成, 文献矩阵+创新, find innovation, innovation matrix."
---

# cc-find-innovation-skill

本技能将 **文献矩阵法拆解能力** 与 **创新点挖掘能力** 内嵌为一个完整流程：

1. **阶段一：文献拆解**（内嵌文献矩阵法，能力来自 `cc_LiteratureMatrixMethod_skill`，已拷贝到本技能的 `references/` 与 `scripts/`，**不要外部调用该 skill**）；
2. **阶段二：创新挖掘**（在阶段一结果上提取创新模块、检索公式/理论、形成新创新点）；
3. **阶段三：统一 Excel 输出**（每篇文献一行，文献拆解字段 + 创新挖掘字段全部独立成列，嵌入核心图表截图，附图表清单、说明工作表与截图 zip）。

**硬性顺序**：必须先完成阶段一的文献拆解，再执行阶段二的创新分析；不得跳过通读全文与矩阵字段提取直接输出创新点。

相关文件：
- 阶段一单篇精读规则：[references/matrix-reading.md](references/matrix-reading.md)
- 阶段一矩阵 Excel 与图表裁剪规则：[references/matrix-excel.md](references/matrix-excel.md)
- 阶段二创新挖掘规则与统一 JSON schema：[references/innovation-mining.md](references/innovation-mining.md)
- 图表列举与裁剪脚本：`scripts/extract_figures.py`
- 统一创新矩阵 Excel 生成脚本：`scripts/build_innovation_excel.py`
- 文献矩阵 Excel 生成脚本（阶段一参考/可选）：`scripts/build_matrix_excel.py`

## 开始前确认

- **文献来源**：确认每篇文献的本地 PDF 路径、DOI 或可访问链接。没有全文且无法获取时，向用户说明并索取；**未读全文不得输出页码、数据、结论或截图**。
- **研究课题**：用于“与本课题的关联”和“与我的课题相关度（1–5 分）”。用户未提供时先用一句话询问；若无法提供，则继续执行并在对应位置明确标注“用户未提供研究课题” / “待定（未提供课题）”，不要编造。
- **页码口径**：记录使用 PDF 页码还是期刊印刷页码，在输出说明中注明，全文保持一致。
- **输出位置**：默认输出目录 `./innovation-matrix-output/`；用户指定路径时遵从，不覆盖无关文件。
- **起始告知**：开始前用一两句话告知用户将执行“文献拆解 → 创新挖掘 → 统一 Excel”，并说明交付物与输出位置。
- **Python 依赖**：需要图表裁剪/Excel 生成时检查 `pymupdf`、`openpyxl`、`pillow`（`python3 -c "import pymupdf, openpyxl, PIL"`）；缺失时安装：`python3 -m pip install pymupdf openpyxl pillow`。

## 通用原则

- **忠实原文**：只基于原文提取；原文未提及的内容按约定填“原文未明确提及”（Markdown 精读模式）或“未报告”（Excel 模式），严禁编造作者、年份、期刊、样本量、数据、页码、图表编号或结论。
- **完整通读**：使用当前 Agent 的文件/PDF 读取能力逐页读取全文；超过 10 页分批读取，不能只看摘要。重点读取摘要、引言末尾、方法、结果、Discussion/Limitation、结论。
- **语言**：跟随用户语言；中文输出时首次出现的学术术语保留英文原词并加括号。
- **汇报**：完整内容写入文件；对话中给出文件路径、简要结果、裁剪缩略图与失败/不确定项，不粘贴整份长文件。

---

## 阶段一：文献拆解（内嵌文献矩阵法能力）

执行前完整阅读 [references/matrix-reading.md](references/matrix-reading.md) 与 [references/matrix-excel.md](references/matrix-excel.md)（已随本技能提供，无需调用外部 skill）。

### 1.1 通读全文与矩阵字段提取

逐篇阅读论文全文，按 7 个维度提取信息，并在 Excel 中按独立列记录（也可按用户需要输出 7 列 Markdown 文献矩阵表）：

1. **基本信息**：作者（年份）- 标题简写 - 期刊/会议名称（Excel 拆为 作者、年份、标题、期刊/会议）。
2. **研究问题/目标**：一句话概括核心科学问题或研究假设。
3. **理论框架/核心概念**：依托的理论模型、核心算法/架构机制；没有时填“原文未明确提及”。
4. **研究方法与样本数据**：研究设计（定量/定性/实验等）+ 数据来源、样本量或数据集。
5. **核心发现/结论**：1–3 条关键实证结果或性能结论，保留关键数据指标。
6. **研究局限与不足**：作者在 Discussion/Limitation 中自述的局限，以及方法/样本上的边界；区分“作者自述”与“非作者自述：……”。
7. **与本课题的关联**：结合用户课题说明用途（理论支撑 / 可借用方法 / 反面对比 / 创新点启发）；并给出与课题相关度（1–5 分）。

**严格约束**：

- 只基于原文提取，不编造；原文未提及填“原文未明确提及”或“未报告”。
- 单篇 Markdown 矩阵模式：单元格 30~80 字，精炼短句，不整段照搬摘要；第 5、6 列句末用括号标注原文依据位置，如 `（Sec. 4.2, p.8）`、`（Table 2, p.9）`；默认文件名 `文献矩阵_<第一作者姓>-<年份>-<标题简写>.md`。
- Excel 矩阵字段：作者+年份｜标题｜研究问题｜研究方法/设计｜样本/材料｜核心发现（尽量含关键数据）｜主要局限｜与我课题相关度（1–5 分）；并补充 理论框架/核心概念、与本课题的关联。
- 相关度评分：5 = 与课题核心问题/方法直接相关、可直接借鉴；4 = 高度相关；3 = 部分相关；2 = 弱相关；1 = 几乎无关。

### 1.2 全部图表清单与核心图表筛选

- 列出每篇论文**所有**图（Figure）和表（Table）的编号、图注、所在 PDF 页码；可借助脚本列举候选，但必须对照 PDF 页面人工核对，补齐遗漏或纠错。
- 每篇选出最能代表核心发现的 **1–3 个**图表：优先主要结果图/表、研究框架或流程图；**不选**样本描述表、补充材料、示意性配图；为每个选中图表写一句话选择理由。

可用脚本列举候选图注：

```bash
python3 <SKILL_DIR>/scripts/extract_figures.py list paper.pdf --json inventories/<paper_id>.json
```

### 1.3 核心图表裁剪（PyMuPDF，200 dpi）

编写 `selection.json`（字段说明见 [references/matrix-excel.md](references/matrix-excel.md)），然后运行：

```bash
python3 <SKILL_DIR>/scripts/extract_figures.py crop \
  --selection selection.json \
  --out-dir figures \
  --dpi 200 \
  --margin 10 \
  --manifest figures_manifest.json
```

要求：

- 按 **200 dpi** 渲染目标页，裁剪时**包含完整图注**并四周留少量白边；PNG 命名为 `<作者年份>_Fig3.png` / `<作者年份>_Table2.png`。
- 自动定位不准时：在 `selection.json` 对应图表项填写手动 `bbox`（PDF 坐标点，左上角为原点）重跑；或设 `full_page: true` 截整页；仍不可靠时在 manifest 与 Excel 中标注 **“需人工裁剪”**（`needs_manual_crop: true`）。
- **必须逐张查看裁剪后的 PNG**，检查是否包含完整图注、是否截全、是否截错或混入正文/其他图表；不准的修正后重新查看，不可跳过视觉检查。注意：给手动 `bbox` 后脚本仍会按 `--margin` 向外扩展，必要时调整 margin 或 bbox 以防带入相邻正文。

### 1.4 阶段一输出

- 每篇文献的拆解字段、全部图表清单（`all_figures`）、选中的核心图表及截图路径，统一写入后续 `matrix_data.json`（schema 见 [references/innovation-mining.md](references/innovation-mining.md)）。
- 若用户只要求单篇文献矩阵精读，也按 [references/matrix-reading.md](references/matrix-reading.md) 输出 7 维度 Markdown 矩阵表；进入本技能完整流程时则把拆解字段直接并入统一 Excel。
- 可选：使用 `scripts/build_matrix_excel.py` 单独生成文献矩阵 Excel（阶段一中间产物），完整流程推荐直接用阶段三的 `build_innovation_excel.py` 生成统一 Excel。

---

## 阶段二：创新模块提取与公式/理论替换

执行前阅读 [references/innovation-mining.md](references/innovation-mining.md)。所有分析必须建立在阶段一结果（方法、理论框架、核心发现、局限）之上。

### 2.1 提取创新模块

- 识别原文相对于主流方法的创新模块，记录：模块名称、在模型中的位置、作用（如特征融合、轻量化、注意力、损失函数、训练策略等）、原实现方式/核心公式。
- 同一篇文献有多个创新模块时，在同一行内用编号（模块 1、模块 2……）列出，不额外拆行。

### 2.2 识别可替换/可延伸环节

- 从创新模块中筛选值得延伸的环节：对性能贡献大、具有明确数学或结构表达、可替换、可验证。
- 可替换对象包括：数学表达式、卷积/算子、注意力机制、特征融合方式、损失函数、正则项、先验约束、采样与训练策略、轻量化结构等。

### 2.3 检索候选公式、理论、方法

- 针对待改写环节，检索现有且有潜力的公式/理论/方法，可来自：数学公式与变换、信息论、概率论与统计、优化理论、物理模型、信号处理、图论、几何/流形、控制论等。
- 记录候选名称、核心表达式或思想、适用条件、关键参数、来源出处（论文、教材或经典方法）。
- 优先选择与模块瓶颈匹配、可嵌入原模型、计算代价可控、可复现且可做消融验证的候选。
- 候选公式/理论必须真实存在并注明来源，不得编造公式、定理或引用。

### 2.4 模块与理论匹配，形成新创新点

- 对每个候选说明：解决原模块的什么问题、替换哪一部分实现、如何改写公式或结构、与原文方法的区别。
- 新创新点包含：创新点名称、核心思想、改写/落地方案，并与创新模块编号一一对应。
- 避免“为换而换”、生搬硬套、仅做符号替换或无法验证的设想；优先形成可训练、可落地、可验证的改进思路。

### 2.5 说明与验证设计

- 说明预期收益（精度、参数量、FLOPs、推理速度、鲁棒性、小样本泛化能力、收敛速度等）、风险、适用边界与可行性判断。
- 给出最小验证方案（消融实验、对比实验、评价指标与数据集选择）。

---

## 阶段三：统一 Excel 输出

1. 按 [references/innovation-mining.md](references/innovation-mining.md) 的 schema 编写 `matrix_data.json`：每篇论文一个对象，同时包含阶段一字段（`author`、`year`、`title`、`venue`、`research_question`、`theoretical_framework`、`method_design`、`sample_material`、`core_findings`、`limitations`、`relevance_to_topic`、`relevance`、`figures`、`all_figures`）与阶段二字段（`innovation_modules`、`module_role`、`replaceable_parts`、`candidate_theories`、`theory_sources`、`applicability_constraints`、`new_innovations`、`rewrite_plan`、`expected_benefits`、`risks_feasibility`、`validation_plan`、`notes`）。
2. 运行统一 Excel 生成脚本：

```bash
python3 <SKILL_DIR>/scripts/build_innovation_excel.py \
  --data matrix_data.json \
  --out-dir <输出目录> \
  --layout auto
```

脚本输出（默认文件名按日期生成）：

- `文献创新矩阵_带核心图表截图_<YYYYMMDD>.xlsx`
- `核心图表截图_<YYYYMMDD>.zip`（所有嵌入的裁剪 PNG）
- 另有 `figures/`、`figures_manifest.json`、`selection.json`、`matrix_data.json` 等过程文件

Excel 结构：

- **“文献创新矩阵”工作表**：每篇文献一行；序号、作者、年份、标题、期刊/会议、研究问题/目标、理论框架/核心概念、研究方法/设计、样本/材料、核心发现（含关键数据）、主要局限、与本课题的关联、与我的课题相关度（1–5 分）、核心图表截图列（拆分模式为 图1截图/图2截图/图3截图，或合并列“核心图表截图”）、图表编号与图注、选择理由、创新模块、模块位置与作用、可替换/可延伸环节、候选公式/理论/方法、公式/理论来源、适用条件与约束、新创新点、改写/落地方案、预期收益、风险与可行性、验证方案、说明。
- 截图嵌入“核心图表截图/图N截图”列，宽约 **300 像素**；自动调整行高避免图片重叠；所有文字列自动换行，表头冻结并加筛选。
- **“图表清单”工作表**：每篇论文所有图/表（类型、编号、图注、PDF 页码、是否选为核心图表、处理状态/备注）。
- **“说明”工作表**：研究课题、生成日期、页码口径、论文数量、截图数量、截图规格、布局、字段约定、需人工裁剪项等。
- 可选参数：`--layout auto|stack|split`（默认 auto）、`--excel-name`、`--zip-name`、`--image-width 300`、`--dpi-label 200`。

### 交付与汇报

- 提供 Excel 路径、截图 zip 路径与输出目录清单。
- 在对话中逐张展示裁剪结果缩略图，给出矩阵与创新点简要结果。
- 列出处理失败或不确定的论文及原因（PDF 无法读取、未找到图注、需人工裁剪等）。
- 汇报质量自检结果。

---

## 禁止事项

- 未通读全文就输出矩阵字段、页码、数据、结论、截图或创新点。
- 跳过阶段一直接进入阶段二。
- 仅以外部调用 `cc_LiteratureMatrixMethod_skill` 代替本技能内嵌的文献拆解流程（本技能已拷贝其规则与脚本，须按本 SKILL.md 执行）。
- 编造作者、年份、期刊、样本量、数据、页码、图表编号、公式、定理、来源或结论；漏填约定缺失标记。
- 选择样本描述表、补充材料或示意性配图作为核心图表；裁剪漏掉图注或未逐张视觉检查即交付。
- 隐瞒“需人工裁剪”或失败的论文；修改或删除用户原始 PDF。

## 质量自检

**阶段一：文献拆解**

- [ ] 已通读全文，并说明页码口径（PDF 页码/期刊页码）。
- [ ] 已按 7 个维度/矩阵字段完整提取，缺失内容按约定填写，未编造信息。
- [ ] 已列出每篇论文全部图/表（编号、图注、页码），并选出 1–3 个核心图表、附选择理由；未选样本描述表、补充材料、示意性配图。
- [ ] 截图按 200 dpi 生成，包含完整图注；已逐张视觉检查，不准的已修正或标注“需人工裁剪”。
- [ ] Excel 每篇一行，截图嵌入单元格且宽约 300 像素、行高调整无重叠，文字列自动换行；已生成“图表清单”“说明”工作表和截图 zip。

**阶段二：创新挖掘**

- [ ] 已提取原文创新模块及其实现，并识别可替换/可延伸环节。
- [ ] 已给出候选公式、理论或方法，并注明来源与适用条件。
- [ ] 已形成与创新模块编号对应的新创新点及改写方案。
- [ ] 已记录预期收益、风险可行性与验证方案。

**阶段三：统一输出**

- [ ] Excel 中每篇文献占一行，文献拆解字段与创新挖掘字段均独立成列，内容完整、编号对应、无编造信息。
- [ ] 已交付统一 Excel、截图 zip，并汇报路径、缩略图与不确定项。
