#!/usr/bin/env python3
"""Build a unified literature-matrix + innovation-mining Excel workbook.

Reads matrix_data.json (Stage-1 literature decomposition fields + selected
core figure screenshots + full figure inventory + Stage-2 innovation-mining
fields), writes:
  - <out-dir>/<excel_name>  : styled xlsx workbook
  - <out-dir>/<zip_name>    : zip archive of all embedded screenshots

Requires: openpyxl, pillow (PIL). PyMuPDF is not needed here.

Example:
  python3 build_innovation_excel.py --data matrix_data.json --out-dir ./innovation-matrix-output

JSON schema: see references/innovation-mining.md
"""

from __future__ import annotations

import argparse
import json
import math
import re
import sys
import time
import unicodedata
import zipfile
from pathlib import Path

try:
    import openpyxl  # noqa: F401
    from openpyxl.drawing.image import Image as XLImage
    from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, OneCellAnchor
    from openpyxl.drawing.xdr import XDRPositiveSize2D
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
    from openpyxl.utils.units import pixels_to_EMU
except ImportError:  # pragma: no cover
    sys.stderr.write(
        "缺少依赖 openpyxl。请先运行: python3 -m pip install pymupdf openpyxl pillow\n"
    )
    raise SystemExit(2)

try:
    from PIL import Image as PILImage
except ImportError:  # pragma: no cover
    sys.stderr.write(
        "缺少依赖 pillow。请先运行: python3 -m pip install pymupdf openpyxl pillow\n"
    )
    raise SystemExit(2)


# ---------------------------------------------------------------------------
# Constants
# ---------------------------------------------------------------------------

MISSING = "未报告"

SEQ_HEADER = "序号"
SEQ_WIDTH = 7

LITERATURE_COLUMNS = [
    ("author", "作者", 14),
    ("year", "年份", 8),
    ("title", "标题", 26),
    ("venue", "期刊/会议", 18),
    ("research_question", "研究问题/目标", 24),
    ("theoretical_framework", "理论框架/核心概念", 24),
    ("method_design", "研究方法/设计", 26),
    ("sample_material", "样本/材料", 22),
    ("core_findings", "核心发现（含关键数据）", 30),
    ("limitations", "主要局限", 24),
    ("relevance_to_topic", "与本课题的关联", 24),
]

RELEVANCE_HEADER = "与我的课题相关度（1–5 分）"
RELEVANCE_WIDTH = 14

INNOVATION_COLUMNS = [
    ("innovation_modules", "创新模块", 24),
    ("module_role", "模块位置与作用", 24),
    ("replaceable_parts", "可替换/可延伸环节", 24),
    ("candidate_theories", "候选公式/理论/方法", 30),
    ("theory_sources", "公式/理论来源", 24),
    ("applicability_constraints", "适用条件与约束", 24),
    ("new_innovations", "新创新点", 28),
    ("rewrite_plan", "改写/落地方案", 28),
    ("expected_benefits", "预期收益", 22),
    ("risks_feasibility", "风险与可行性", 22),
    ("validation_plan", "验证方案", 24),
    ("notes", "说明", 22),
]

IMAGE_COL_WIDTH = 45  # ~320 px for Calibri 11
ROW_HEIGHT_MAX_PT = 409.0
STACK_MAX_PT = 405.0  # leave a little margin below Excel's 409 pt limit
IMG_GAP_PX = 8
IMG_PAD_PX = 4

HEADER_FILL = PatternFill("solid", start_color="1F4E79", end_color="1F4E79")
HEADER_FONT = Font(name="Microsoft YaHei", size=10.5, bold=True, color="FFFFFF")
BODY_FONT = Font(name="Microsoft YaHei", size=10, color="1A1A1A")
ALT_FILL = PatternFill("solid", start_color="F7F9FC", end_color="F7F9FC")
THIN_SIDE = Side(style="thin", color="D9D9D9")
CELL_BORDER = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
WRAP_LEFT_TOP = Alignment(wrap_text=True, vertical="top", horizontal="left")
CENTER_TOP = Alignment(wrap_text=True, vertical="center", horizontal="center")


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def clean_text(value) -> str:
    if value is None:
        return MISSING
    if isinstance(value, (list, tuple)):
        value = "；".join(str(v) for v in value if v is not None and str(v).strip())
    text = str(value).strip()
    return text if text else MISSING


def normalize_relevance(value):
    if value is None or (isinstance(value, str) and not value.strip()):
        return MISSING
    if isinstance(value, bool):
        return str(value)
    try:
        num = float(value)
        if num.is_integer() and 1 <= int(num) <= 5:
            return int(num)
    except (TypeError, ValueError):
        pass
    return str(value).strip()


def display_units(text: str) -> int:
    units = 0
    for ch in text:
        if ch == "\t":
            units += 2
        elif unicodedata.east_asian_width(ch) in ("W", "F"):
            units += 2
        elif ord(ch) > 0x2E80:
            units += 2
        else:
            units += 1
    return units


def estimate_text_height_pt(text: str, col_width: float, font_size: float = 10.0) -> float:
    """Rough row height (points) needed for wrapped text in a column."""
    text = str(text)
    capacity = max((col_width - 1.5), 4.0)
    line_pt = font_size * 1.42
    total_lines = 0
    for para in text.split("\n"):
        units = display_units(para)
        total_lines += max(1, math.ceil(units / capacity))
    return total_lines * line_pt + 4.0


def parse_number_key(label: str):
    m = re.search(r"([A-Za-z]?\d+[A-Za-z]?)", str(label or ""))
    raw = m.group(1).lower() if m else str(label or "").lower()
    m2 = re.match(r"^([a-z]*)(\d+)([a-z]*)$", raw)
    if m2:
        lead, digits, trail = m2.groups()
        return (lead, int(digits), trail)
    return raw


def label_kind(label: str, fallback_type: str = "") -> str:
    t = (label or "").lower()
    if "table" in t or "表" in t or str(fallback_type).lower() in ("table", "表"):
        return "table"
    return "figure"


def same_label(a: str, b: str) -> bool:
    if not a or not b:
        return False
    if a.strip().lower() == b.strip().lower():
        return True
    return parse_number_key(a) == parse_number_key(b) and (
        label_kind(a) == label_kind(b)
    )


def resolve_image_path(raw: str, data_dir: Path, out_dir: Path) -> Path | None:
    if not raw:
        return None
    p = Path(raw).expanduser()
    if p.is_absolute():
        return p if p.exists() else None
    candidates = [data_dir / p, out_dir / p, Path.cwd() / p]
    for c in candidates:
        if c.exists():
            return c.resolve()
    return None


def load_image_size(path: Path) -> tuple[int, int]:
    with PILImage.open(str(path)) as im:
        return int(im.width), int(im.height)


# ---------------------------------------------------------------------------
# Workbook styling helpers
# ---------------------------------------------------------------------------

def write_header(ws, headers: list[str], widths: list[float], row: int = 1):
    for idx, (header, width) in enumerate(zip(headers, widths), start=1):
        cell = ws.cell(row=row, column=idx, value=header)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = CENTER_TOP
        cell.border = CELL_BORDER
        ws.column_dimensions[get_column_letter(idx)].width = width
    ws.row_dimensions[row].height = 34


def style_body_cell(cell, fill_alt: bool = False, center: bool = False):
    cell.font = BODY_FONT
    cell.alignment = CENTER_TOP if center else WRAP_LEFT_TOP
    cell.border = CELL_BORDER
    if fill_alt:
        cell.fill = ALT_FILL


def add_image_to_cell(ws, image_path: Path, col_idx_1based: int, row_idx_1based: int,
                      width_px: int, height_px: int, offset_x_px: float, offset_y_px: float):
    """Place a scaled image inside a cell using an absolute one-cell anchor."""
    img = XLImage(str(image_path))
    img.width = width_px
    img.height = height_px
    anchor = OneCellAnchor()
    anchor._from = AnchorMarker(
        col=col_idx_1based - 1,
        colOff=pixels_to_EMU(int(round(offset_x_px))),
        row=row_idx_1based - 1,
        rowOff=pixels_to_EMU(int(round(offset_y_px))),
    )
    anchor.ext = XDRPositiveSize2D(
        pixels_to_EMU(width_px), pixels_to_EMU(height_px)
    )
    img.anchor = anchor
    ws.add_image(img)


# ---------------------------------------------------------------------------
# Data preparation
# ---------------------------------------------------------------------------

def prepare_papers(spec: dict, data_dir: Path, out_dir: Path, target_width: int):
    """Normalize papers and resolve/validate all figure images."""
    errors: list[str] = []
    papers_out: list[dict] = []
    warnings: list[str] = []

    papers = spec.get("papers")
    if not isinstance(papers, list) or not papers:
        errors.append("matrix_data.json 中 'papers' 为空或格式不正确")
        return papers_out, errors, warnings

    for p_idx, paper in enumerate(papers, start=1):
        if not isinstance(paper, dict):
            errors.append(f"第 {p_idx} 篇论文数据不是对象")
            continue

        fields: dict[str, str] = {}
        for key, _, _ in LITERATURE_COLUMNS:
            if key == "author":
                val = paper.get("author") or paper.get("author_year")
            elif key == "venue":
                val = paper.get("venue") or paper.get("journal") or paper.get("conference")
            else:
                val = paper.get(key)
            fields[key] = clean_text(val)

        innovation: dict[str, str] = {}
        for key, _, _ in INNOVATION_COLUMNS:
            innovation[key] = clean_text(paper.get(key))

        seq_raw = paper.get("seq")
        seq = clean_text(seq_raw) if seq_raw not in (None, "") else str(p_idx)

        author = fields.get("author") or MISSING
        year = fields.get("year") or MISSING
        if year == MISSING or str(year) in author:
            author_label = author
        else:
            author_label = f"{author} ({year})"

        item = {
            "seq": seq,
            "fields": fields,
            "innovation": innovation,
            "relevance": normalize_relevance(paper.get("relevance")),
            "author_label": author_label,
            "figures": [],
            "all_figures": paper.get("all_figures") if isinstance(paper.get("all_figures"), list) else [],
        }
        label_for_err = author_label or f"第 {p_idx} 篇"

        figures = paper.get("figures") or []
        if not isinstance(figures, list):
            warnings.append(f"{label_for_err}: figures 不是列表，已忽略")
            figures = []
        for f_idx, fig in enumerate(figures, start=1):
            if not isinstance(fig, dict):
                errors.append(f"{label_for_err} 图表 {f_idx}: 不是对象")
                continue
            raw_img = str(fig.get("image") or "").strip()
            img_path = resolve_image_path(raw_img, data_dir, out_dir)
            if img_path is None:
                errors.append(
                    f"{label_for_err} 图表 {f_idx}（{fig.get('label', '')}）: 找不到截图文件 {raw_img!r}"
                )
                continue
            try:
                orig_w, orig_h = load_image_size(img_path)
                if orig_w <= 0 or orig_h <= 0:
                    raise ValueError("图片尺寸无效")
            except Exception as exc:
                errors.append(f"{label_for_err} 图表 {f_idx}: 无法读取图片 {img_path}: {exc}")
                continue

            disp_w = target_width
            disp_h = max(1, int(round(orig_h * disp_w / orig_w)))
            # Guard: extremely tall image would exceed Excel's row height limit
            max_img_h_px = 520
            if disp_h > max_img_h_px:
                scale = max_img_h_px / disp_h
                disp_w = max(120, int(round(disp_w * scale)))
                disp_h = max(1, int(round(orig_h * disp_w / orig_w)))
                warnings.append(
                    f"{label_for_err} {fig.get('label', '')}: 截图过高，显示宽度调整为 {disp_w}px 以避免超出 Excel 行高上限"
                )

            item["figures"].append(
                {
                    "image_path": img_path,
                    "image_raw": raw_img,
                    "label": clean_text(fig.get("label")) if fig.get("label") else "",
                    "caption": str(fig.get("caption") or "").strip(),
                    "page": fig.get("page"),
                    "reason": str(fig.get("reason") or "").strip(),
                    "needs_manual_crop": bool(fig.get("needs_manual_crop", False)),
                    "disp_w": disp_w,
                    "disp_h": disp_h,
                }
            )
        papers_out.append(item)

    return papers_out, errors, warnings


# ---------------------------------------------------------------------------
# Cell text builders
# ---------------------------------------------------------------------------

def caption_starts_with_label(caption: str, label: str) -> bool:
    c = (caption or "").strip()
    l = (label or "").strip()
    if not c or not l:
        return False
    if c.lower().startswith(l.lower()):
        return True
    m = re.match(
        r"^(?:supplementary\s+)?(figure|fig\.?|table|tab\.?|图|表)\s*([a-z]?\d+[a-z]?)",
        c,
        re.IGNORECASE,
    )
    if not m:
        return False
    if label_kind(m.group(1)) != label_kind(l):
        return False
    return parse_number_key(m.group(2)) == parse_number_key(l)


def format_caption_cell(figures: list[dict]) -> str:
    if not figures:
        return MISSING
    lines = []
    for i, fig in enumerate(figures, start=1):
        label = fig.get("label") or MISSING
        caption = fig.get("caption") or ""
        parts = [f"图{i}："]
        if caption:
            if label != MISSING and caption_starts_with_label(caption, label):
                parts.append(caption)
            elif label != MISSING:
                parts.append(f"{label} — {caption}")
            else:
                parts.append(caption)
        else:
            parts.append(label)
        page = fig.get("page")
        if page not in (None, ""):
            parts.append(f"（PDF p.{page}）")
        if fig.get("needs_manual_crop"):
            parts.append("【需人工裁剪】")
        lines.append("".join(parts))
    return "\n".join(lines)


def format_reason_cell(figures: list[dict]) -> str:
    if not figures:
        return MISSING
    lines = []
    for i, fig in enumerate(figures, start=1):
        reason = fig.get("reason") or MISSING
        lines.append(f"图{i}：{reason}")
    return "\n".join(lines)


# ---------------------------------------------------------------------------
# Sheets
# ---------------------------------------------------------------------------

def build_main_sheet(ws, papers: list[dict], layout: str, max_figs: int, topic: str):
    if layout == "split":
        img_headers = [f"图{i}截图" for i in range(1, max_figs + 1)]
        img_widths = [IMAGE_COL_WIDTH] * max_figs
    else:
        img_headers = ["核心图表截图"]
        img_widths = [IMAGE_COL_WIDTH]

    headers = (
        [SEQ_HEADER]
        + [header for _, header, _ in LITERATURE_COLUMNS]
        + [RELEVANCE_HEADER]
        + img_headers
        + ["图表编号与图注", "选择理由"]
        + [header for _, header, _ in INNOVATION_COLUMNS]
    )
    widths = (
        [SEQ_WIDTH]
        + [width for _, _, width in LITERATURE_COLUMNS]
        + [RELEVANCE_WIDTH]
        + img_widths
        + [34, 30]
        + [width for _, _, width in INNOVATION_COLUMNS]
    )
    write_header(ws, headers, widths)

    col = 1
    seq_col = col
    col += 1
    lit_start_col = col
    col += len(LITERATURE_COLUMNS)
    rel_col = col
    col += 1
    n_image_cols = len(img_headers)
    image_col_start = col
    col += n_image_cols
    caption_col = col
    col += 1
    reason_col = col
    col += 1
    innov_start_col = col
    assert innov_start_col + len(INNOVATION_COLUMNS) - 1 == len(headers)

    for r_idx, paper in enumerate(papers, start=2):
        alt = (r_idx % 2 == 0)

        # Sequence
        seq_cell = ws.cell(row=r_idx, column=seq_col, value=paper["seq"])
        style_body_cell(seq_cell, fill_alt=alt, center=True)

        # Stage-1 literature decomposition fields
        for i, (key, _, _) in enumerate(LITERATURE_COLUMNS):
            cell = ws.cell(row=r_idx, column=lit_start_col + i, value=paper["fields"][key])
            center = key in ("year",)
            style_body_cell(cell, fill_alt=alt, center=center)

        # Relevance
        rel_cell = ws.cell(row=r_idx, column=rel_col, value=paper["relevance"])
        style_body_cell(rel_cell, fill_alt=alt, center=True)

        # Figures
        figures = paper["figures"]
        image_height_px = 0
        if figures:
            if layout == "split":
                for i, fig in enumerate(figures[:max_figs]):
                    col_idx = image_col_start + i
                    add_image_to_cell(
                        ws, fig["image_path"], col_idx, r_idx,
                        fig["disp_w"], fig["disp_h"], IMG_PAD_PX, IMG_PAD_PX,
                    )
                    image_height_px = max(image_height_px, fig["disp_h"] + 2 * IMG_PAD_PX)
            else:
                offset_y = float(IMG_PAD_PX)
                for fig in figures:
                    add_image_to_cell(
                        ws, fig["image_path"], image_col_start, r_idx,
                        fig["disp_w"], fig["disp_h"], IMG_PAD_PX, offset_y,
                    )
                    offset_y += fig["disp_h"] + IMG_GAP_PX
                image_height_px = int(offset_y - IMG_GAP_PX + IMG_PAD_PX)
            for i in range(n_image_cols):
                cell = ws.cell(row=r_idx, column=image_col_start + i)
                cell.border = CELL_BORDER
                if alt:
                    cell.fill = ALT_FILL
        else:
            for i in range(n_image_cols):
                cell = ws.cell(
                    row=r_idx,
                    column=image_col_start + i,
                    value=MISSING if i == 0 else None,
                )
                style_body_cell(cell, fill_alt=alt, center=True)

        caption_cell = ws.cell(
            row=r_idx, column=caption_col, value=format_caption_cell(figures)
        )
        style_body_cell(caption_cell, fill_alt=alt)
        reason_cell = ws.cell(
            row=r_idx, column=reason_col, value=format_reason_cell(figures)
        )
        style_body_cell(reason_cell, fill_alt=alt)

        # Stage-2 innovation-mining fields
        for i, (key, _, _) in enumerate(INNOVATION_COLUMNS):
            cell = ws.cell(row=r_idx, column=innov_start_col + i, value=paper["innovation"][key])
            style_body_cell(cell, fill_alt=alt)

        # Estimate needed row height from all text cells
        text_height = 20.0
        for key, _, width in LITERATURE_COLUMNS:
            text_height = max(
                text_height,
                estimate_text_height_pt(str(paper["fields"][key]), width),
            )
        for key, _, width in INNOVATION_COLUMNS:
            text_height = max(
                text_height,
                estimate_text_height_pt(str(paper["innovation"][key]), width),
            )
        text_height = max(
            text_height,
            estimate_text_height_pt(str(paper["relevance"]), RELEVANCE_WIDTH),
            estimate_text_height_pt(format_caption_cell(figures), 34),
            estimate_text_height_pt(format_reason_cell(figures), 30),
        )
        image_height_pt = image_height_px * 0.75 if image_height_px else 0.0
        row_height_pt = max(text_height, image_height_pt + 2.0, 22.0)
        row_height_pt = min(row_height_pt, ROW_HEIGHT_MAX_PT)
        ws.row_dimensions[r_idx].height = round(row_height_pt, 1)

    last_row = max(1, len(papers) + 1)
    last_col = len(headers)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(last_col)}{last_row}"
    ws.sheet_view.zoomScale = 90


def build_inventory_sheet(ws, papers: list[dict]):
    headers = [
        "论文（作者+年份）",
        "类型",
        "编号",
        "图注/表题",
        "页码（PDF）",
        "是否选为核心图表",
        "处理状态/备注",
    ]
    widths = [20, 8, 16, 54, 10, 16, 24]
    write_header(ws, headers, widths)

    row = 2
    for paper in papers:
        author = paper.get("author_label") or MISSING
        selected_figs = paper["figures"]
        used_selected: set[int] = set()
        all_figures = paper["all_figures"]

        def match_selected(label: str, idx: int):
            for si, sf in enumerate(selected_figs):
                if si in used_selected:
                    continue
                if sf["label"] and label and same_label(sf["label"], label):
                    return si
            return None

        if all_figures:
            for entry in all_figures:
                if not isinstance(entry, dict):
                    continue
                number = (
                    entry.get("number")
                    or entry.get("label")
                    or entry.get("id")
                    or MISSING
                )
                number = str(number).strip() or MISSING
                etype = str(entry.get("type") or "").strip()
                kind = label_kind(number, etype)
                type_cn = "表" if kind == "table" else "图"
                caption = str(entry.get("caption") or entry.get("title") or "").strip()
                page = entry.get("page")
                selected_flag = bool(entry.get("selected", False))
                sel_idx = match_selected(number, row)
                if sel_idx is not None:
                    used_selected.add(sel_idx)
                    selected_flag = True
                status = ""
                if sel_idx is not None:
                    status = (
                        "需人工裁剪"
                        if selected_figs[sel_idx].get("needs_manual_crop")
                        else "已裁剪并嵌入"
                    )
                values = [
                    author,
                    type_cn,
                    number,
                    caption or MISSING,
                    page if page not in (None, "") else MISSING,
                    "是" if selected_flag else "否",
                    status
                    or (
                        "已选中（未找到对应截图）"
                        if selected_flag
                        else "—"
                    ),
                ]
                for c_idx, val in enumerate(values, start=1):
                    cell = ws.cell(row=row, column=c_idx, value=val)
                    style_body_cell(cell, fill_alt=(row % 2 == 0), center=(c_idx in (2, 3, 5, 6)))
                ws.row_dimensions[row].height = max(
                    20.0,
                    estimate_text_height_pt(caption or MISSING, 54),
                )
                row += 1

        # Append selected figures not present in all_figures
        for si, sf in enumerate(selected_figs):
            if si in used_selected:
                continue
            label = sf.get("label") or MISSING
            kind = label_kind(label)
            values = [
                author,
                "表" if kind == "table" else "图",
                label,
                sf.get("caption") or MISSING,
                sf.get("page") if sf.get("page") not in (None, "") else MISSING,
                "是",
                "需人工裁剪" if sf.get("needs_manual_crop") else "已裁剪并嵌入",
            ]
            for c_idx, val in enumerate(values, start=1):
                cell = ws.cell(row=row, column=c_idx, value=val)
                style_body_cell(cell, fill_alt=(row % 2 == 0), center=(c_idx in (2, 3, 5, 6)))
            ws.row_dimensions[row].height = max(
                20.0, estimate_text_height_pt(str(sf.get("caption") or MISSING), 54)
            )
            row += 1

        if not all_figures and not selected_figs:
            values = [author, MISSING, MISSING, MISSING, MISSING, MISSING, "未找到图表"]
            for c_idx, val in enumerate(values, start=1):
                cell = ws.cell(row=row, column=c_idx, value=val)
                style_body_cell(cell, fill_alt=(row % 2 == 0), center=(c_idx in (2, 3, 5, 6)))
            row += 1

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{max(1, row - 1)}"


def build_info_sheet(ws, papers: list[dict], topic: str, date_str: str,
                     page_numbering: str, layout: str, target_width: int,
                     dpi_label: int):
    total_figs = sum(len(p["figures"]) for p in papers)
    manual_items = []
    for p in papers:
        author = p.get("author_label") or MISSING
        for fig in p["figures"]:
            if fig.get("needs_manual_crop"):
                label = fig.get("label") or "未报告"
                page = fig.get("page")
                suffix = f"（p.{page}）" if page not in (None, "") else ""
                manual_items.append(f"{author} {label}{suffix}")

    ws.column_dimensions["A"].width = 22
    ws.column_dimensions["B"].width = 90
    title_cell = ws.cell(row=1, column=1, value="文献拆解与创新挖掘矩阵说明")
    title_cell.font = Font(name="Microsoft YaHei", size=14, bold=True, color="1F4E79")
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=2)
    ws.row_dimensions[1].height = 26

    rows = [
        ("研究课题", topic or MISSING),
        ("生成日期", date_str),
        ("页码口径", page_numbering or MISSING),
        ("论文数量", len(papers)),
        ("核心图表截图数量", total_figs),
        ("截图规格", f"{dpi_label} dpi 渲染，嵌入单元格宽度约 {target_width} 像素（多图时自动调整行高）"),
        (
            "多图布局",
            "拆分为图1/图2/图3多列"
            if layout == "split"
            else "在“核心图表截图”列纵向排列",
        ),
        (
            "表格结构",
            "A. 文献拆解字段（序号、作者、年份、标题、期刊/会议、研究问题/目标、理论框架/核心概念、"
            "研究方法/设计、样本/材料、核心发现、主要局限、与本课题的关联、与我的课题相关度、"
            "核心图表截图、图表编号与图注、选择理由）；"
            "B. 创新挖掘字段（创新模块、模块位置与作用、可替换/可延伸环节、候选公式/理论/方法、"
            "公式/理论来源、适用条件与约束、新创新点、改写/落地方案、预期收益、风险与可行性、"
            "验证方案、说明）。",
        ),
        ("字段缺失约定", "原文未报告或无法确认的字段统一填“未报告”，不编造。"),
        (
            "需人工裁剪",
            "；".join(manual_items)
            if manual_items
            else "无（或见对话中的处理说明）",
        ),
        (
            "说明",
            "“图表清单”工作表列出每篇论文的所有图/表及选中的核心图表；"
            "本表由 cc-find-innovation-skill 生成，先完成文献拆解，再进行创新挖掘。",
        ),
    ]
    for i, (label, value) in enumerate(rows, start=3):
        c1 = ws.cell(row=i, column=1, value=label)
        c1.font = Font(name="Microsoft YaHei", size=10, bold=True)
        c1.alignment = Alignment(vertical="top", wrap_text=True)
        c1.border = CELL_BORDER
        c2 = ws.cell(row=i, column=2, value=value)
        c2.font = BODY_FONT
        c2.alignment = WRAP_LEFT_TOP
        c2.border = CELL_BORDER
        ws.row_dimensions[i].height = max(
            20.0, estimate_text_height_pt(str(value), 90)
        )


# ---------------------------------------------------------------------------
# Main build
# ---------------------------------------------------------------------------

def build_zip(image_paths: list[Path], zip_path: Path) -> int:
    zip_path.parent.mkdir(parents=True, exist_ok=True)
    seen: set[str] = set()
    count = 0
    with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for path in image_paths:
            name = path.name
            if name in seen:
                stem, suffix = path.stem, path.suffix
                i = 2
                while f"{stem}_{i}{suffix}" in seen:
                    i += 1
                name = f"{stem}_{i}{suffix}"
            seen.add(name)
            zf.write(path, arcname=name)
            count += 1
    return count


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(
        description="生成文献拆解 + 创新挖掘统一 Excel 表与截图 zip"
    )
    parser.add_argument("--data", required=True, help="matrix_data.json 路径")
    parser.add_argument("--out-dir", default=".", help="输出目录（默认当前目录）")
    parser.add_argument("--excel-name", default=None, help="Excel 文件名（可选）")
    parser.add_argument("--zip-name", default=None, help="截图 zip 文件名（可选）")
    parser.add_argument(
        "--layout",
        choices=["auto", "stack", "split"],
        default="auto",
        help="多图布局：stack=纵向排列，split=拆分为图1/图2/图3多列，auto=自动（默认）",
    )
    parser.add_argument(
        "--image-width", type=int, default=300, help="嵌入截图宽度像素（默认 300）"
    )
    parser.add_argument(
        "--dpi-label", type=int, default=200, help="说明工作表中标注的截图 dpi（默认 200）"
    )
    args = parser.parse_args(argv)

    data_path = Path(args.data).resolve()
    if not data_path.exists():
        sys.stderr.write(f"错误: 找不到数据文件: {data_path}\n")
        return 2
    try:
        spec = json.loads(data_path.read_text(encoding="utf-8"))
    except Exception as exc:
        sys.stderr.write(f"错误: 数据文件不是有效 JSON: {exc}\n")
        return 2

    data_dir = data_path.parent
    out_dir = Path(args.out_dir).expanduser()
    if not out_dir.is_absolute():
        out_dir = (Path.cwd() / out_dir).resolve()
    out_dir.mkdir(parents=True, exist_ok=True)

    target_width = max(60, int(args.image_width))
    papers, errors, warnings = prepare_papers(spec, data_dir, out_dir, target_width)

    if errors:
        sys.stderr.write("数据校验失败：\n")
        for err in errors:
            sys.stderr.write(f"  - {err}\n")
        return 1

    # Determine layout
    max_figs = max((len(p["figures"]) for p in papers), default=0)

    def stack_height_pt(p: dict) -> float:
        n = len(p["figures"])
        if n == 0:
            return 0.0
        total_px = sum(f["disp_h"] for f in p["figures"]) + (n - 1) * IMG_GAP_PX + 2 * IMG_PAD_PX
        return total_px * 0.75 + 2.0

    needs_split = any(stack_height_pt(p) > STACK_MAX_PT for p in papers)
    layout = args.layout
    if layout == "auto":
        layout = "split" if needs_split else "stack"
    elif layout == "stack" and needs_split:
        warnings.append(
            "纵向排列超出 Excel 行高上限，已自动改用拆分列布局（图1/图2/图3）"
        )
        layout = "split"
    elif layout == "split" and max_figs <= 1:
        layout = "split"  # single column named 图1截图
    if layout == "split" and max_figs == 0:
        layout = "stack"

    topic = clean_text(spec.get("topic")) if spec.get("topic") else ""
    page_numbering = clean_text(spec.get("page_numbering")) if spec.get("page_numbering") else ""
    date_raw = str(spec.get("generated_date") or "").strip()
    if date_raw:
        date_str = date_raw
    else:
        date_str = time.strftime("%Y-%m-%d")
    digits = re.sub(r"[^0-9]", "", date_str)
    date_tag = digits[:8] if len(digits) >= 8 else time.strftime("%Y%m%d")

    excel_name = (
        args.excel_name
        or spec.get("excel_name")
        or f"文献创新矩阵_带核心图表截图_{date_tag}.xlsx"
    )
    zip_name = (
        args.zip_name
        or spec.get("zip_name")
        or f"核心图表截图_{date_tag}.zip"
    )
    if not str(excel_name).lower().endswith(".xlsx"):
        excel_name = f"{excel_name}.xlsx"
    if not str(zip_name).lower().endswith(".zip"):
        zip_name = f"{zip_name}.zip"
    excel_path = (out_dir / excel_name).resolve()
    zip_path = (out_dir / zip_name).resolve()

    from openpyxl import Workbook

    wb = Workbook()
    ws_main = wb.active
    ws_main.title = "文献创新矩阵"
    build_main_sheet(ws_main, papers, layout, max_figs, topic)

    ws_inv = wb.create_sheet("图表清单")
    build_inventory_sheet(ws_inv, papers)

    ws_info = wb.create_sheet("说明")
    build_info_sheet(
        ws_info, papers, topic, date_str, page_numbering, layout,
        target_width, args.dpi_label,
    )

    wb.properties.title = "文献拆解与创新挖掘矩阵 Excel 表"
    wb.properties.subject = topic or "文献创新矩阵"
    wb.properties.creator = "cc-find-innovation-skill"
    wb.properties.description = "每篇论文一行，内嵌文献拆解字段、创新挖掘字段与核心图表截图"
    excel_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(excel_path))

    all_images: list[Path] = []
    for p in papers:
        for fig in p["figures"]:
            all_images.append(fig["image_path"])
    zip_count = build_zip(all_images, zip_path)

    print(f"Excel: {excel_path}")
    print(f"Zip:   {zip_path}（{zip_count} 张截图）")
    print(
        f"论文数: {len(papers)}，核心图表数: {len(all_images)}，"
        f"布局: {'拆分列' if layout == 'split' else '纵向排列'}"
    )
    for w in warnings:
        print(f"提示: {w}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
