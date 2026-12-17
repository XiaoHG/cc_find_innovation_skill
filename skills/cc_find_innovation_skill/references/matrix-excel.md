# 带核心图表截图的文献矩阵 Excel 表（模式 B）

> **所属模式**：模式 B（多篇文献 + 明确要求生成文献矩阵 Excel）
> **输出**：嵌入核心图表截图的 `.xlsx` + 所有截图的 `.zip` + 截图 PNG 目录
> **上游输入**：若干篇论文 PDF + 用户研究课题

我上传了若干篇论文 PDF。请编写并运行 Python 代码（使用 PyMuPDF 和 openpyxl），为我生成一份【带核心图表截图的文献矩阵 Excel 表】。

本技能提供两个可直接运行的辅助脚本（位于 `SKILL.md` 同级目录的 `scripts/` 下）：

- `extract_figures.py`：`list` 列举 PDF 图/表图注候选；`crop` 按 200 dpi 裁剪选定图表并写 manifest。
- `build_matrix_excel.py`：读取 `matrix_data.json`，生成嵌入截图的 Excel 和截图 zip。

> 命令中的 `<SKILL_DIR>` 指本技能目录（包含 `SKILL.md` 的目录）的绝对路径。脚本只依赖 `pymupdf`、`openpyxl`、`pillow`：
> `python3 -m pip install pymupdf openpyxl pillow`

## 默认输出目录与文件

默认输出目录：`./literature-matrix-output/`（用户指定目录时用指定目录）。建议结构：

```text
<输出目录>/
├── 文献矩阵_带核心图表截图_<YYYYMMDD>.xlsx   # 最终 Excel
├── 核心图表截图_<YYYYMMDD>.zip               # 所有截图打包
├── figures/                                  # 裁剪后的 PNG（<作者年份>_Fig3.png 等）
├── figures_manifest.json                     # 裁剪结果清单（含 bbox、状态）
├── selection.json                            # 裁剪输入（选中的图表）
├── matrix_data.json                          # Excel 输入的完整字段与图表信息
└── inventory_<paper>.json                    # 可选：list 列举的图注候选
```

---

## 【第一步：提取矩阵字段】

逐篇阅读论文，只基于原文提取以下字段，找不到的填“未报告”：

| 字段 | JSON 键 | 说明 |
|---|---|---|
| 作者+年份 | `author_year` | 如 `Zhang et al. (2024)` |
| 标题 | `title` | 原文标题 |
| 研究问题 | `research_question` | 一句话概括核心问题/目标 |
| 研究方法/设计 | `method_design` | 研究设计、方法或模型 |
| 样本/材料 | `sample_material` | 样本量、数据集、材料来源 |
| 核心发现（尽量含关键数据） | `core_findings` | 1–3 条关键结果，保留数据指标 |
| 主要局限 | `limitations` | 作者自述局限或原文明确指出的边界 |
| 与我课题的相关度（1–5 分） | `relevance` | 整数 1–5；我的课题是：<用户研究课题> |

相关度评分标准：

- 5 = 与课题核心问题/方法直接相关，可直接借鉴；
- 4 = 高度相关；
- 3 = 部分相关；
- 2 = 弱相关；
- 1 = 几乎无关。

要求：每篇论文通读全文（不要只看摘要）；只使用原文信息；找不到的字段填“未报告”，不要推测。

---

## 【第二步：挑选核心图表】

1. 列出每篇论文中所有图（Figure）和表（Table）的编号、图注、所在页码。
   - 可先用脚本辅助列出候选图注：

     ```bash
     python3 <SKILL_DIR>/scripts/extract_figures.py list paper.pdf --json inventory.json
     ```

   - 输出 JSON 包含 `captions`: `label`（如 `Figure 3`）、`kind`、`number`、`page`（PDF 页码，从 1 开始）、`caption`、`bbox`。脚本为自动识别，**必须对照 PDF 页面核对**，遗漏或误识别的图表要人工补齐。
   - 把核对后的**全部**图/表记录到 `matrix_data.json` 的 `all_figures` 字段（见第四步）。
2. 结合摘要和结论，选出最能代表核心发现的 **1–3 个**图表：
   - **优先选**：主要结果图/表、研究框架或流程图；
   - **不选**：样本描述表、补充材料、示意性配图。
3. 写一句话说明选择理由（填入 `reason`）。

---

## 【第三步：截取图表】

### 1. 编写 `selection.json`

```json
{
  "papers": [
    {
      "paper_id": "Zhang2024",
      "pdf": "/abs/path/to/Zhang2024.pdf",
      "figures": [
        {
          "label": "Figure 3",
          "page": 7,
          "caption": "Figure 3. 原文图注……",
          "reason": "展示干预组与对照组的核心结局差异，是全文主要结果图。",
          "bbox": null,
          "full_page": false,
          "needs_manual_crop": false
        }
      ]
    }
  ]
}
```

字段说明：

- `paper_id`：截图文件名前缀，使用 `<作者首姓><年份>`（如 `Zhang2024`）；同一作者同年有多篇时加字母后缀（`Zhang2024a`、`Zhang2024b`）。
- `pdf`：PDF 路径；相对路径以 `selection.json` 所在目录为基准。
- `label`：图表编号，支持 `Figure 3` / `Fig. 3` / `Table 2` / `图3` / `表2` / `Supplementary Figure 2`。
- `page`：图注所在 PDF 页码（从 1 开始）。省略或填错时脚本会在全文中查找并给出 `page_mismatch` 警告，以找到的实际页为准。
- `caption`：原文图注（用于记录；可留空，脚本会使用检测到的图注）。
- `reason`：选择理由（一句话）。
- `bbox`：可选，手动裁剪区域 `[x0, y0, x1, y1]`，单位为 PDF 坐标点（1 英寸 = 72 点），原点在页面左上角，x 向右、y 向下；脚本会在该区域外再加 `--margin` 白边。只在自动裁剪不准时填写。
- `full_page`：设为 `true` 时强制截取整页。
- `needs_manual_crop`：设为 `true` 时在 Excel 中标注“需人工裁剪”；脚本定位失败或裁剪结果不可靠时也会自动设为 `true`。

### 2. 运行裁剪脚本

```bash
python3 <SKILL_DIR>/scripts/extract_figures.py crop \
  --selection selection.json \
  --out-dir figures \
  --dpi 200 \
  --margin 10 \
  --manifest figures_manifest.json
```

脚本行为（对应原要求）：

1. 用 PyMuPDF 把图表所在页按 **200 dpi** 渲染成图片。
2. 根据页面中图片块、矢量图形和图注文字的坐标，确定图表区域，裁剪时包含完整的图注，四周留少量白边（`--margin`，默认 10 pt）。
3. 保存为 PNG，命名为 `<paper_id>_Fig3.png` / `<paper_id>_Table2.png`（如 `Zhang2024_Fig3.png`）。
4. 如果无法准确定位区域，就截取整页，并在 manifest 与 Excel 中标注 **“需人工裁剪”**（`needs_manual_crop: true`）。

`figures_manifest.json` 关键字段：

```json
{
  "items": [
    {
      "paper_id": "Zhang2024",
      "label": "Figure 3",
      "kind": "figure",
      "number": "3",
      "page": 7,
      "caption": "……",
      "image": "figures/Zhang2024_Fig3.png",
      "image_abs": "/abs/path/literature-matrix-output/figures/Zhang2024_Fig3.png",
      "bbox": [40.0, 300.0, 555.0, 620.0],
      "mode": "auto",
      "needs_manual_crop": false,
      "warnings": []
    }
  ]
}
```

说明：`image` 为相对 manifest 所在目录的路径（若截图不在 manifest 目录下则为绝对路径）；`image_abs` 始终为绝对路径。`mode` 取值 `auto`（自动定位裁剪）/ `manual`（手动 bbox）/ `full_page`（整页截图）；`warnings` 非空或 `needs_manual_crop: true` 时需在最终汇报中说明。

### 3. 视觉检查与修正（必做）

- 用当前 Agent 支持图片查看的工具**逐张**打开裁剪后的 PNG，检查：是否包含完整图注、是否截全主要内容、是否截错/混入正文或其他图表。
- 自动裁剪不准时，在 `selection.json` 对应图表项中填写 `bbox`（可先用 `list` 输出的图注 bbox 作为参照，向四周扩展到图表主体），重新运行 `crop`；或设 `full_page: true` 截整页。
- 重新查看 PNG 直到正确。`warnings` 非空或 `needs_manual_crop: true` 的项目必须在最终汇报中说明。

---

## 【第四步：生成 Excel】

### 1. 编写 `matrix_data.json`

```json
{
  "topic": "用户研究课题",
  "generated_date": "2026-12-16",
  "papers": [
    {
      "author_year": "Zhang et al. (2024)",
      "title": "……",
      "research_question": "……",
      "method_design": "……",
      "sample_material": "……",
      "core_findings": "……",
      "limitations": "……",
      "relevance": 4,
      "figures": [
        {
          "image": "figures/Zhang2024_Fig3.png",
          "label": "Figure 3",
          "caption": "Figure 3. 原文图注……",
          "page": 7,
          "reason": "展示主要结果，是全文核心发现所在。",
          "needs_manual_crop": false
        }
      ],
      "all_figures": [
        {"type": "figure", "number": "Figure 1", "caption": "……", "page": 2, "selected": false},
        {"type": "figure", "number": "Figure 3", "caption": "……", "page": 7, "selected": true},
        {"type": "table", "number": "Table 1", "caption": "……", "page": 4, "selected": false}
      ]
    }
  ]
}
```

说明：

- 每篇论文一个对象；文本字段缺失时脚本会填“未报告”；`relevance` 填整数 1–5，缺失填“未报告”。
- `figures`：第 2、3 步选中的核心图表（1–3 个）。`image` 路径相对 `matrix_data.json` 所在目录（也可用绝对路径）；直接从 `figures_manifest.json` 复制 `image`、`label`、`caption`、`page`、`needs_manual_crop`。
- `all_figures`：第 2 步列出的该论文**所有**图/表（编号、图注、PDF 页码、是否选为核心图表）。若省略，脚本会用 `figures` 生成图表清单；建议完整填写。
- 可选字段 `excel_name` / `zip_name` 可覆盖默认输出文件名。

### 2. 运行生成脚本

```bash
python3 <SKILL_DIR>/scripts/build_matrix_excel.py \
  --data matrix_data.json \
  --out-dir <输出目录> \
  --layout auto
```

可选参数：`--layout auto|stack|split`（默认 `auto`：多图优先在“核心图表截图”列纵向排列，超出 Excel 行高上限时自动拆成“图1截图/图2截图/图3截图”多列）、`--excel-name`、`--zip-name`、`--dpi-label 200`（仅用于说明）。

脚本生成的 Excel 包含：

- **“文献矩阵”工作表**：
  - 每篇论文一行；
  - 列：`作者+年份｜标题｜研究问题｜研究方法/设计｜样本/材料｜核心发现｜主要局限｜与我的课题相关度（1–5 分）｜核心图表截图｜图表编号与图注｜选择理由`（拆分模式下“核心图表截图”变为 `图1截图｜图2截图｜图3截图` 多列）；
  - 截图直接嵌入“核心图表截图”列单元格中，缩放到宽约 **300 像素**，自动调整行高避免图片重叠；多张图纵向排列（间隔少量像素），或拆成“图1/图2/图3”多列；
  - “图表编号与图注”逐个列出 `图1：Figure 3 — 图注（PDF p.7）`；`needs_manual_crop: true` 的项目标注 **【需人工裁剪】**；
  - “选择理由”逐个列出 `图1：……`；
  - 所有文字列开启自动换行，表头冻结并加筛选。
- **“图表清单”工作表**：每篇论文所有图/表（类型、编号、图注、PDF 页码、是否选为核心图表、处理状态/备注）。
- **“说明”工作表**：研究课题、生成日期、论文数量、截图数量、截图规格说明。
- **截图 zip**：默认 `核心图表截图_<YYYYMMDD>.zip`，打包所有被引用的截图 PNG。

---

## 【第五步：交付与自查】

1. **提供下载/路径**：在对话中给出 Excel 文件路径 + 所有截图打包的 zip 路径（以及输出目录），方便用户获取。
2. **逐张展示缩略图**：在对话中通过当前 Agent 的图片展示能力逐张展示裁剪后的 PNG，方便用户检查是否截全、截错。
3. **列出失败或不确定项**：列出处理失败或不确定的论文及原因，包括：PDF 无法读取/加密、未找到图注、裁剪结果需人工调整、需人工裁剪（整页截图）、缺少核心图表等。
4. 逐项完成自查清单。

## 失败与不确定处理

| 情况 | 处理方式 |
|---|---|
| PDF 无法打开/加密 | 记录失败原因，该论文在 Excel 中保留字段行（缺失填“未报告”），不嵌入图片；在汇报中列出 |
| 找不到图注/图表区域 | 截取整页，`needs_manual_crop: true`，Excel 标注“需人工裁剪”，汇报中列出 |
| 自动裁剪区域不准/包含无关内容 | 用 `bbox` 手动指定区域（或 `full_page: true`）重跑 `crop`；仍不确定则保留标记“需人工裁剪” |
| 论文没有图或表 | 字段填“未报告”，核心图表截图/图表编号与图注/选择理由填“未报告”；汇报中说明 |
| 扫描版 PDF 无文字层 | 图注无法识别时按“需人工裁剪”整页截图处理，并说明原因；可提示用户需 OCR |
| 多张图纵向排列超过行高上限 | 脚本自动拆成“图1截图/图2截图/图3截图”多列，无需手工调整 |

## 质量自检

- [ ] 每篇论文占一行，第一步所有字段已填写，找不到的填“未报告”。
- [ ] 列出了每篇论文所有图/表的编号、图注、页码（`all_figures` / “图表清单”工作表）。
- [ ] 每篇选出 1–3 个核心图表，优先主要结果图/表或研究框架/流程图，未选样本描述表、补充材料、示意性配图；每图有一句话选择理由。
- [ ] 截图按 200 dpi 生成，包含完整图注并留少量白边；命名形如 `<作者年份>_Fig3.png`。
- [ ] 已逐张用图片查看工具检查裁剪 PNG；不准的已手动 bbox 修正或截整页并标注“需人工裁剪”。
- [ ] Excel 截图嵌入“核心图表截图”列单元格，宽约 300 像素，行高自动调整、无图片重叠；多图纵向排列或拆为图1/图2/图3多列。
- [ ] 文字列已开启自动换行。
- [ ] 已生成 Excel 文件与所有截图的 zip。
- [ ] 对话中已逐张展示裁剪缩略图，并给出文件路径。
- [ ] 已列出处理失败或不确定的论文及原因。
- [ ] 未编造原文未提供的信息、图表编号或图注。

## 禁止事项

- 未读原文就填写矩阵字段或编造数据、页码、图注。
- 选择样本描述表、补充材料、示意性配图作为核心图表。
- 裁剪时漏掉图注或直接截取不相关区域而不修正。
- 未逐张查看裁剪结果就交付。
- 隐瞒处理失败或需人工裁剪的论文。
- 修改或删除用户原始 PDF 文件。
