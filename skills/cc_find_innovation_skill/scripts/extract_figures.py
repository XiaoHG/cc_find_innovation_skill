#!/usr/bin/env python3
"""List figure/table captions and crop selected figures/tables from PDFs.

Uses PyMuPDF to:
  1. `list` : enumerate caption candidates (Figure/Table/图/表) with page + bbox.
  2. `crop` : render selected figures/tables at 200 dpi, auto-locating the region
              from image blocks, vector drawings and caption coordinates.
              Falls back to a full-page render (needs_manual_crop=True) when the
              region cannot be located reliably.

Examples:
  python3 extract_figures.py list paper.pdf --json inventory.json

  python3 extract_figures.py crop \
      --selection selection.json --out-dir figures --dpi 200 --margin 10 \
      --manifest figures_manifest.json

selection.json:
{
  "papers": [
    {
      "paper_id": "Zhang2024",
      "pdf": "paper.pdf",
      "figures": [
        {
          "label": "Figure 3",
          "page": 7,
          "caption": "Figure 3. ...",
          "reason": "...",
          "bbox": null,
          "full_page": false,
          "needs_manual_crop": false
        }
      ]
    }
  ]
}
"""

from __future__ import annotations

import argparse
import json
import math
import os
import re
import sys
import time
from collections import Counter
from pathlib import Path

try:  # PyMuPDF >= 1.24 exposes `pymupdf`; older versions use `fitz`
    import pymupdf as fitz
except ImportError:  # pragma: no cover
    try:
        import fitz  # type: ignore
    except ImportError:
        sys.stderr.write(
            "缺少依赖 PyMuPDF。请先运行: python3 -m pip install pymupdf openpyxl pillow\n"
        )
        raise SystemExit(2)


# ---------------------------------------------------------------------------
# Caption parsing
# ---------------------------------------------------------------------------

CAPTION_RE = re.compile(
    r"^\s*(?P<prefix>(?i:(?:supplementary\s+)?(?:figure|fig\.?|table|tab\.?))|图|表)\s*"
    r"(?P<number>[A-Za-z]?\d+[A-Za-z]?)\s*(?P<rest>.*)$"
)

# Words that usually follow an in-text reference such as "Figure 3 shows ...".
REFERENCE_VERBS = {
    "show", "shows", "showing", "shown", "illustrate", "illustrates",
    "illustrating", "present", "presents", "presenting", "give", "gives",
    "list", "lists", "report", "reports", "compare", "compares", "depict",
    "depicts", "is", "are", "was", "were", "has", "have", "had", "can",
    "could", "may", "might", "will", "would", "summarize", "summarizes",
    "summarised", "summarized", "describes", "describe", "indicates",
    "indicate", "reveals", "reveal", "highlights", "highlight", "provides",
    "provide", "demonstrates", "demonstrate", "contains", "contain",
    "displays", "display", "plots", "plot", "represents", "represent",
    "suggests", "suggest", "documents", "document", "details", "detail",
    "reports", "outlines", "outline", "also", "and", "or", "as", "in",
    "for", "from", "with", "by", "on", "at", "to", "of",
}


def parse_caption_line(text: str):
    """Parse a line that starts like a figure/table caption.

    Returns None when the line looks like an in-text reference
    (e.g. "Figure 3 shows that ...").
    """
    t = (text or "").strip()
    if not t:
        return None
    m = CAPTION_RE.match(t)
    if not m:
        return None

    prefix = m.group("prefix").strip()
    low = prefix.lower()
    number = m.group("number").strip()
    rest = m.group("rest").strip()

    if low == "图" or low.endswith("图"):
        kind = "figure"
        supplementary = False
        style = "zh"
    elif low == "表" or low.endswith("表"):
        kind = "table"
        supplementary = False
        style = "zh"
    else:
        supplementary = low.startswith("supplementary")
        kind = "table" if ("table" in low or low.startswith("tab")) else "figure"
        style = "en"

    strong = False
    if rest == "":
        strong = True
    else:
        first = rest[0]
        if first in ".:：、|—–-":
            strong = True
        elif first in "（(":
            # e.g. "Figure 3(a) shows ..." vs "Figure 3 (a) Caption ..."
            panel = re.match(r"^[（(][A-Za-z0-9]+[)）]\s*(.*)$", rest)
            after = panel.group(1).strip() if panel else rest
            first_word = re.split(r"[\s,，。]", after, maxsplit=1)[0].lower() if after else ""
            if first_word in REFERENCE_VERBS:
                return None
            strong = True
        else:
            if re.match(r"^[A-Z一-鿿0-9]", rest):
                first_word = re.split(r"[\s,，。]", rest, maxsplit=1)[0].lower()
                if first_word in REFERENCE_VERBS:
                    return None
                # Caption without punctuation after the label: accept only as weak match
                if len(rest) < 2:
                    return None
            else:
                return None

    return {
        "kind": kind,
        "number": number,
        "supplementary": supplementary,
        "style": style,
        "strong": strong,
    }


def make_label(kind: str, number: str, supplementary: bool = False) -> str:
    name = "Figure" if kind == "figure" else "Table"
    if supplementary:
        return f"Supplementary {name} {number}"
    return f"{name} {number}"


def number_key(number: str):
    n = (number or "").strip().lower()
    m = re.match(r"^([a-z]*)(\d+)([a-z]*)$", n)
    if m:
        lead, digits, trail = m.groups()
        return (lead, int(digits), trail)
    return (n, -1, "")


def parse_target_label(label: str):
    """Parse a user supplied label such as 'Fig. 3', 'Table 2', '图3'."""
    parsed = parse_caption_line((label or "").strip())
    if parsed:
        return parsed
    # Fallback: label with trailing descriptive text is fine; parse_caption_line
    # already accepts most forms. Try a looser pattern as a last resort.
    m = re.match(
        r"^\s*(?P<prefix>(?i:(?:supplementary\s+)?(?:figure|fig\.?|table|tab\.?))|图|表)\s*"
        r"(?P<number>[A-Za-z]?\d+[A-Za-z]?)",
        label or "",
        re.IGNORECASE,
    )
    if not m:
        return None
    return parse_caption_line(f"{m.group('prefix')} {m.group('number')}.")


# ---------------------------------------------------------------------------
# Page text extraction and caption clusters
# ---------------------------------------------------------------------------

def page_lines(page) -> list[dict]:
    """Return text lines on the page with bbox, font size and block id."""
    lines: list[dict] = []
    try:
        data = page.get_text("dict")
    except Exception:
        return lines
    for b_no, block in enumerate(data.get("blocks", [])):
        if block.get("type", 0) != 0:
            continue
        for line in block.get("lines", []):
            spans = line.get("spans", [])
            text = "".join(s.get("text", "") for s in spans).strip()
            if not text:
                continue
            size = max((float(s.get("size", 0) or 0) for s in spans), default=0.0)
            bbox = fitz.Rect(line.get("bbox", (0, 0, 0, 0)))
            if bbox.is_empty or not bbox.is_valid:
                continue
            lines.append(
                {
                    "text": text,
                    "bbox": bbox,
                    "size": round(size, 2),
                    "block": b_no,
                }
            )
    lines.sort(key=lambda item: (round(item["bbox"].y0, 1), item["bbox"].x0))
    return lines


def body_font_size(lines: list[dict]) -> float:
    counter: Counter = Counter()
    for line in lines:
        key = round(line["size"] * 2) / 2.0
        counter[key] += len(line["text"])
    if not counter:
        return 10.0
    return float(counter.most_common(1)[0][0])


def detect_captions(lines: list[dict], page_no: int) -> list[dict]:
    """Detect caption clusters (caption line + wrapped continuation lines)."""
    clusters: list[dict] = []
    n = len(lines)
    for i, line in enumerate(lines):
        parsed = parse_caption_line(line["text"])
        if not parsed:
            continue
        bbox = fitz.Rect(line["bbox"])
        texts = [line["text"]]
        size = line["size"]
        last = line
        j = i + 1
        merged = 1
        while j < n and merged < 25:
            nxt = lines[j]
            same_block = nxt["block"] == last["block"]
            gap_limit = max(4.0, 0.8 * size) if same_block else max(2.5, 0.4 * size)

            if nxt["bbox"].y0 > last["bbox"].y1 + gap_limit:
                break
            if nxt["bbox"].y0 < last["bbox"].y1 - max(3.0, 0.8 * size):
                j += 1
                continue

            overlap = min(bbox.x1, nxt["bbox"].x1) - max(bbox.x0, nxt["bbox"].x0)
            min_w = min(bbox.width, nxt["bbox"].width)
            if min_w <= 0 or overlap < max(0.3 * min_w, 1.0):
                j += 1
                continue

            if abs(nxt["size"] - size) > 1.5:
                break
            if parse_caption_line(nxt["text"]):
                break
            if nxt["bbox"].y0 < last["bbox"].y1 - 2.0:
                j += 1
                continue

            bbox |= nxt["bbox"]
            texts.append(nxt["text"])
            last = nxt
            merged += 1
            j += 1

        clusters.append(
            {
                "label": make_label(
                    parsed["kind"], parsed["number"], parsed["supplementary"]
                ),
                "kind": parsed["kind"],
                "number": parsed["number"],
                "supplementary": parsed["supplementary"],
                "style": parsed["style"],
                "strong": parsed["strong"],
                "caption": " ".join(texts).strip(),
                "bbox": [bbox.x0, bbox.y0, bbox.x1, bbox.y1],
                "page": page_no,
                "size": size,
            }
        )
    return clusters


def _cluster_rect(c: dict) -> fitz.Rect:
    return fitz.Rect(c["bbox"])


def _caption_score(candidate: dict, body_size: float) -> float:
    score = 2.0 if candidate.get("strong") else 0.0
    size = float(candidate.get("size", 0))
    if size and size < body_size - 0.3:
        score += 1.0
    elif size and abs(size - body_size) <= 0.3:
        score += 0.3
    return score


def _label_matches(candidate: dict, target: dict) -> bool:
    if candidate["kind"] != target["kind"]:
        return False
    if number_key(candidate["number"]) != number_key(target["number"]):
        return False
    if bool(candidate.get("supplementary")) != bool(target.get("supplementary")):
        return False
    return True


def _pick_caption(captions: list[dict], target: dict, body_size: float):
    matches = [c for c in captions if _label_matches(c, target)]
    if not matches:
        # Relax supplementary flag if needed
        matches = [
            c
            for c in captions
            if c["kind"] == target["kind"]
            and number_key(c["number"]) == number_key(target["number"])
        ]
    if not matches:
        return None
    return max(matches, key=lambda c: _caption_score(c, body_size))


# ---------------------------------------------------------------------------
# Geometry helpers for crop region detection
# ---------------------------------------------------------------------------

GRAPHIC_MIN_AREA = 4.0
EDGE_EXCLUDE = 30.0  # header/footer band ignored for tiny rules


def expanded(rect: fitz.Rect, d: float) -> fitz.Rect:
    return fitz.Rect(rect.x0 - d, rect.y0 - d, rect.x1 + d, rect.y1 + d)


def r_area(rect: fitz.Rect) -> float:
    """Rect area compatible with PyMuPDF versions lacking Rect.area."""
    try:
        return float(rect.get_area())
    except Exception:
        return float(rect.width) * float(rect.height)


def rects_close(a: fitz.Rect, b: fitz.Rect, gap: float) -> bool:
    """True if two rects are within `gap` points of each other."""
    if expanded(a, gap).intersects(b):
        return True
    # Stacked thin horizontal rules (booktabs tables): allow larger vertical gaps
    for thin, other in ((a, b), (b, a)):
        if thin.height <= 3.5 and thin.width >= 8:
            ov = min(a.x1, b.x1) - max(a.x0, b.x0)
            min_w = max(1.0, min(a.width, b.width))
            if ov > 0.4 * min_w:
                vdist = max(
                    0.0,
                    max(other.y0 - thin.y1, thin.y0 - other.y1),
                )
                if vdist <= 60.0:
                    return True
    return False


def x_compatible(rect: fitz.Rect, caption: fitz.Rect, pad: float = 22.0) -> bool:
    """Horizontal alignment with the caption (same column / centered figure)."""
    if min(rect.x1, caption.x1 + pad) - max(rect.x0, caption.x0 - pad) > 0.5:
        return True
    # Caption centered inside a wide figure or vice versa
    cap_cx = (caption.x0 + caption.x1) / 2.0
    r_cx = (rect.x0 + rect.x1) / 2.0
    return abs(cap_cx - r_cx) <= max(rect.width, caption.width) * 0.15


def collect_graphics(page) -> list[fitz.Rect]:
    """Collect image blocks and vector drawing bboxes on a page."""
    page_rect = page.rect
    page_area = max(r_area(page_rect), 1.0)
    rects: list[fitz.Rect] = []

    try:
        for info in page.get_image_info(xrefs=True):
            try:
                r = fitz.Rect(info.get("bbox"))
            except Exception:
                continue
            if not r.is_valid or r.is_empty:
                continue
            r = r & page_rect
            if r.is_empty or r_area(r) < GRAPHIC_MIN_AREA:
                continue
            if r_area(r) > 0.92 * page_area:
                continue
            rects.append(r)
    except Exception:
        pass

    try:
        drawings = page.get_drawings()
    except Exception:
        drawings = []
    for d in drawings:
        try:
            r = fitz.Rect(d.get("rect"))
        except Exception:
            continue
        if not r.is_valid:
            continue
        # Zero-height/width rects (lines/rules) are flagged empty by PyMuPDF:
        # give them a tiny thickness so they survive clipping and area checks.
        if r.width <= 0 and r.height > 0:
            r = fitz.Rect(r.x0 - 0.5, r.y0, r.x1 + 0.5, r.y1)
        elif r.height <= 0 and r.width > 0:
            r = fitz.Rect(r.x0, r.y0 - 0.5, r.x1, r.y1 + 0.5)
        else:
            if r.width <= 0 or r.height <= 0:
                continue
        r = r & page_rect
        if r.is_empty:
            continue
        if r_area(r) < GRAPHIC_MIN_AREA and not (
            r.width >= 8 or r.height >= 8
        ):
            continue
        if r_area(r) > 0.92 * page_area:
            continue
        # Ignore tiny header/footer rules far from content
        if r.height <= 4 and (r.y1 < EDGE_EXCLUDE or r.y0 > page_rect.height - EDGE_EXCLUDE):
            if r.width > 0.5 * page_rect.width:
                continue
        rects.append(r)

    return rects


def looks_like_prose(text: str, size: float, body_size: float) -> bool:
    t = (text or "").strip()
    if len(t) < 28:
        return False
    if body_size and abs(size - body_size) > 0.7:
        return False
    words = re.findall(r"[A-Za-z]+|[一-鿿]", t)
    if len(words) < 4:
        return False
    letters = sum(ch.isalpha() for ch in t)
    if t.endswith((".", "。", "!", "?", "！", "？")) and len(t) >= 35:
        return True
    if letters >= 25 and len(t) >= 40:
        return True
    return False


def _caption_overlap_line(line: fitz.Rect, caption_boxes: list[fitz.Rect]) -> bool:
    for cb in caption_boxes:
        inter = line & cb
        if not inter.is_empty and r_area(inter) > 0.35 * max(1.0, r_area(line)):
            return True
    return False


def _graphics_region(
    rects: list[fitz.Rect], cap: fitz.Rect, page_rect: fitz.Rect
) -> tuple[fitz.Rect | None, list[str]]:
    """Find the graphic region adjacent to a caption (above or below)."""
    warnings: list[str] = []
    if not rects:
        return None, warnings

    sides = {
        "above": lambda r: r.y1 <= cap.y1 + 2.0 and r.y0 < cap.y0 + min(cap.height, 10.0),
        "below": lambda r: r.y0 >= cap.y0 - 2.0,
    }

    side_results: dict[str, dict] = {}
    for side, side_filter in sides.items():
        side_rects = [r for r in rects if side_filter(r) and x_compatible(r, cap)]

        def vert_gap(r: fitz.Rect) -> float:
            if side == "above":
                return cap.y0 - r.y1
            return r.y0 - cap.y1

        # Seed: graphics directly adjacent to the caption on this side
        seeds = [r for r in side_rects if -min(cap.height, 10.0) <= vert_gap(r) <= 48.0]
        if not seeds:
            continue

        union = fitz.Rect(seeds[0])
        for r in seeds[1:]:
            union |= r

        included = list(seeds)
        # Grow the region over connected graphics on the same side
        for _ in range(80):
            changed = False
            for r in side_rects:
                if any(r == inc for inc in included):
                    continue
                if not rects_close(union, r, gap=16.0):
                    continue
                if not x_compatible(r, union, pad=16.0):
                    continue
                union |= r
                included.append(r)
                changed = True
            if not changed:
                break

        side_results[side] = {
            "union": union,
            "count": len(included),
            "gap": min(vert_gap(r) for r in seeds),
        }

    if not side_results:
        return None, warnings

    # Pick the side with the larger graphic region (prefer closer when similar)
    def _side_score(item):
        _, info = item
        return r_area(info["union"]) + info["count"] * 10.0 - max(info["gap"], 0.0) * 2.0

    best_side, best = max(side_results.items(), key=_side_score)
    return best["union"], warnings


def column_bounds_for_caption(
    page_rect: fitz.Rect, lines: list[dict], cap: fitz.Rect, body_size: float
) -> fitz.Rect:
    """Approximate column bounds containing the caption (handles 2-column pages)."""
    width = page_rect.width
    if width <= 0:
        return fitz.Rect(page_rect)
    body_lines = [
        l
        for l in lines
        if (abs(l["size"] - body_size) <= 0.6 and len(l["text"]) >= 30)
    ]
    left = [l for l in body_lines if (l["bbox"].x0 + l["bbox"].x1) / 2.0 < width * 0.5]
    right = [l for l in body_lines if (l["bbox"].x0 + l["bbox"].x1) / 2.0 >= width * 0.5]
    two_col = False
    left_edge = right_edge = 0.0
    if len(left) >= 4 and len(right) >= 4:
        left_edge = sorted(l["bbox"].x1 for l in left)[len(left) // 2]
        right_edge = sorted(l["bbox"].x0 for l in right)[len(right) // 2]
        if (
            left_edge < width * 0.58
            and right_edge > width * 0.42
            and left_edge < right_edge
        ):
            two_col = True
    if not two_col:
        return fitz.Rect(page_rect)

    gutter = (left_edge + right_edge) / 2.0
    if cap.x1 <= gutter + 2.0:
        x0 = min([l["bbox"].x0 for l in left] + [cap.x0]) - 6.0
        x1 = max([l["bbox"].x1 for l in left] + [cap.x1]) + 10.0
        return fitz.Rect(
            max(page_rect.x0, x0), page_rect.y0, min(gutter, x1), page_rect.y1
        )
    if cap.x0 >= gutter - 2.0:
        x0 = min([l["bbox"].x0 for l in right] + [cap.x0]) - 10.0
        x1 = max([l["bbox"].x1 for l in right] + [cap.x1]) + 6.0
        return fitz.Rect(
            max(gutter, x0), page_rect.y0, min(page_rect.x1, x1), page_rect.y1
        )
    return fitz.Rect(page_rect)


def _text_region(
    lines: list[dict],
    cap: fitz.Rect,
    body_size: float,
    all_caption_boxes: list[fitz.Rect],
    page_rect: fitz.Rect,
) -> fitz.Rect | None:
    """Text-only table/diagram fallback region adjacent to a caption."""
    col_bounds = column_bounds_for_caption(page_rect, lines, cap, body_size)
    # Candidate lines excluding captions and prose
    usable: list[dict] = []
    for line in lines:
        b = line["bbox"]
        if b.x1 < col_bounds.x0 - 2.0 or b.x0 > col_bounds.x1 + 2.0:
            continue
        if _caption_overlap_line(b, all_caption_boxes):
            continue
        if parse_caption_line(line["text"]):
            continue
        if looks_like_prose(line["text"], line["size"], body_size):
            continue
        usable.append(line)

    best_region: fitz.Rect | None = None
    for side in ("below", "above"):
        side_lines = []
        for line in usable:
            b = line["bbox"]
            if side == "below":
                if b.y0 < cap.y1 - 2.0:
                    continue
                gap = b.y0 - cap.y1
            else:
                if b.y1 > cap.y0 + 2.0:
                    continue
                gap = cap.y0 - b.y1
            if gap < -2.0 or gap > 420.0:
                continue
            side_lines.append((gap, line))
        if not side_lines:
            continue

        if side == "below":
            side_lines.sort(key=lambda item: (item[1]["bbox"].y0, item[1]["bbox"].x0))
        else:
            side_lines.sort(key=lambda item: (-item[1]["bbox"].y1, item[1]["bbox"].x0))

        # Group lines into rows
        rows: list[dict] = []
        for _, line in side_lines:
            b = line["bbox"]
            placed = False
            for row in rows:
                rb = row["bbox"]
                if min(rb.y1, b.y1) - max(rb.y0, b.y0) > 0.4 * max(1.0, min(rb.height, b.height)):
                    row["bbox"] |= b
                    row["lines"].append(line)
                    placed = True
                    break
            if not placed:
                rows.append({"bbox": fitz.Rect(b), "lines": [line]})

        rows.sort(key=lambda row: row["bbox"].y0 if side == "below" else -row["bbox"].y1)

        # First row must be close to the caption
        if not rows:
            continue
        first_gap = (
            rows[0]["bbox"].y0 - cap.y1
            if side == "below"
            else cap.y0 - rows[0]["bbox"].y1
        )
        if first_gap > 30.0:
            continue

        region = fitz.Rect(rows[0]["bbox"])
        count = 0
        for idx, row in enumerate(rows):
            rb = row["bbox"]
            if idx > 0:
                row_gap = (
                    rb.y0 - region.y1 if side == "below" else region.y0 - rb.y1
                )
                if row_gap > 28.0:
                    break
                if rb.y0 < region.y0 - 2.0 and side == "below":
                    break
                if rb.y1 > region.y1 + 2.0 and side == "above":
                    break
                # Stop at a prose row that looks like body text
                row_text = " ".join(l["text"] for l in row["lines"])
                max_size = max(l["size"] for l in row["lines"])
                if idx > 0 and looks_like_prose(row_text, max_size, body_size):
                    break
            region |= rb
            count += 1

        if count < 2 and region.height < 8.0:
            continue
        # Sanity: shouldn't be nearly the whole page
        if r_area(region) > 0.85 * r_area(page_rect):
            continue
        if best_region is None or r_area(region) > r_area(best_region):
            best_region = region

    return best_region


def detect_crop_region(
    page,
    caption: dict,
    all_captions: list[dict],
    lines: list[dict],
    body_size: float,
    margin: float = 10.0,
):
    """Return (clip_rect, mode, uncertain, warnings) for auto crop."""
    page_rect = page.rect
    cap = fitz.Rect(caption["bbox"])
    all_caption_boxes = [_cluster_rect(c) for c in all_captions if c is not caption]
    warnings: list[str] = []

    graphics = collect_graphics(page)
    graphic_union, g_warn = _graphics_region(graphics, cap, page_rect)
    warnings.extend(g_warn)

    content: fitz.Rect | None = None
    if graphic_union is not None:
        content = fitz.Rect(graphic_union)
        # Include nearby non-prose text labels belonging to the figure/table
        side_above = (content.y0 + content.y1) < (cap.y0 + cap.y1)
        for _ in range(10):
            changed = False
            for line in lines:
                lb = line["bbox"]
                if line["size"] <= 0:
                    continue
                if _caption_overlap_line(lb, [cap]):
                    continue
                if parse_caption_line(line["text"]):
                    continue
                if looks_like_prose(line["text"], line["size"], body_size):
                    continue
                if line["size"] > body_size + 1.5 and len(line["text"]) > 25:
                    continue
                if side_above and lb.y0 < cap.y0 - 2.0 and lb.y1 > cap.y0 + 2.0:
                    continue
                if not side_above and lb.y1 > cap.y1 + 2.0 and lb.y0 < cap.y1 - 2.0:
                    continue
                if side_above and lb.y0 > cap.y0 + 2.0:
                    continue
                if (not side_above) and lb.y1 < cap.y1 - 2.0:
                    continue
                if r_area(content & lb) >= 0.6 * max(1.0, r_area(lb)):
                    continue
                if not expanded(content, 12.0).intersects(lb):
                    continue
                if not x_compatible(lb, content, pad=10.0):
                    continue
                content |= lb
                changed = True
            if not changed:
                break
    else:
        content = _text_region(lines, cap, body_size, [cap] + all_caption_boxes, page_rect)
        if content is not None:
            warnings.append("未检测到图形块，按文字型表格/图示区域裁剪")

    if content is None:
        return None, "full_page", True, ["未能自动定位图表区域，已回退为整页截图"]

    bbox = fitz.Rect(content) | cap
    bbox = expanded(bbox, margin) & page_rect

    uncertain = False
    # Check whether another caption sits inside the crop
    for other in all_captions:
        if other is caption:
            continue
        ob = _cluster_rect(other)
        center = fitz.Point((ob.x0 + ob.x1) / 2.0, (ob.y0 + ob.y1) / 2.0)
        if bbox.contains(center) or r_area(bbox & ob) > 0.3 * max(1.0, r_area(ob)):
            warnings.append(f"裁剪区域可能包含另一个图表（{other['label']}），请人工检查")
            uncertain = True
            break

    coverage = r_area(bbox) / max(1.0, r_area(page_rect))
    if coverage > 0.88:
        return page_rect, "full_page", True, warnings + [
            "裁剪区域超过页面 88%，已回退为整页截图"
        ]
    if coverage > 0.7:
        warnings.append("裁剪区域较大（超过页面 70%），请人工检查")

    return bbox, "auto", uncertain, warnings


# ---------------------------------------------------------------------------
# Rendering
# ---------------------------------------------------------------------------

def render_clip(page, clip: fitz.Rect | None, dpi: int, out_path: Path) -> tuple[int, int]:
    page_rect = page.rect
    if clip is None:
        clip = page_rect
    clip = fitz.Rect(clip) & page_rect
    zoom = dpi / 72.0
    matrix = fitz.Matrix(zoom, zoom)
    pix = page.get_pixmap(matrix=matrix, clip=clip, alpha=False)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    pix.save(str(out_path))
    return pix.width, pix.height


def safe_tag(value: str) -> str:
    s = re.sub(r'[\\/:*?"<>|\s]+', "_", str(value or "").strip())
    s = s.strip("._")
    return s or "paper"


def figure_token(parsed: dict) -> str:
    token_kind = "Fig" if parsed["kind"] == "figure" else "Table"
    num = parsed["number"]
    if parsed.get("supplementary") and not num.upper().startswith("S"):
        num = "S" + num
    return f"{token_kind}{safe_tag(num)}"


# ---------------------------------------------------------------------------
# Commands
# ---------------------------------------------------------------------------

def open_pdf(path: Path):
    if not path.exists():
        raise FileNotFoundError(f"PDF 不存在: {path}")
    doc = fitz.open(str(path))
    if getattr(doc, "needs_pass", False):
        doc.close()
        raise ValueError(f"PDF 已加密，无法读取: {path}")
    return doc


def cmd_list(args) -> int:
    pdf_path = Path(args.pdf)
    try:
        doc = open_pdf(pdf_path)
    except Exception as exc:
        sys.stderr.write(f"错误: {exc}\n")
        return 2

    all_captions: list[dict] = []
    page_count = 0
    try:
        page_count = doc.page_count
        for idx in range(page_count):
            page = doc[idx]
            lines = page_lines(page)
            captions = detect_captions(lines, idx + 1)
            all_captions.extend(captions)
    finally:
        doc.close()

    payload = {
        "pdf": str(pdf_path.resolve()),
        "page_count": page_count,
        "captions": all_captions,
    }

    if args.json:
        out = Path(args.json)
        out.parent.mkdir(parents=True, exist_ok=True)
        out.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")

    print(f"PDF: {pdf_path} (页数: {payload['page_count']})，识别到 {len(all_captions)} 个图注候选：")
    for c in all_captions:
        bbox = ", ".join(f"{v:.1f}" for v in c["bbox"])
        caption = c["caption"].replace("\n", " ")
        if len(caption) > 120:
            caption = caption[:117] + "..."
        print(f"p{c['page']} | {c['label']} | [{bbox}] | {caption}")
    if args.json:
        print(f"已写入: {Path(args.json).resolve()}")
    return 0


def cmd_crop(args) -> int:
    selection_path = Path(args.selection)
    if not selection_path.exists():
        sys.stderr.write(f"错误: 找不到 selection 文件: {selection_path}\n")
        return 2
    try:
        selection = json.loads(selection_path.read_text(encoding="utf-8"))
    except Exception as exc:
        sys.stderr.write(f"错误: selection 文件不是有效 JSON: {exc}\n")
        return 2

    papers = selection.get("papers", [])
    if not isinstance(papers, list) or not papers:
        sys.stderr.write("错误: selection.json 中 'papers' 为空或格式不正确\n")
        return 2

    sel_dir = selection_path.parent
    out_dir = Path(args.out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    manifest_path = (
        Path(args.manifest) if args.manifest else out_dir / "figures_manifest.json"
    )
    manifest_path.parent.mkdir(parents=True, exist_ok=True)

    dpi = int(args.dpi)
    margin = float(args.margin)

    items: list[dict] = []
    errors: list[dict] = []
    used_filenames: set[str] = set()

    for paper in papers:
        raw_pdf = paper.get("pdf")
        paper_id = safe_tag(paper.get("paper_id") or paper.get("author_year") or "paper")
        figures = paper.get("figures", [])
        if not raw_pdf or not figures:
            errors.append(
                {
                    "paper_id": paper_id,
                    "error": "缺少 pdf 或 figures 字段，已跳过",
                }
            )
            continue
        pdf_path = Path(raw_pdf)
        if not pdf_path.is_absolute():
            pdf_path = (sel_dir / pdf_path).resolve()
        try:
            doc = open_pdf(pdf_path)
        except Exception as exc:
            errors.append({"paper_id": paper_id, "pdf": str(pdf_path), "error": str(exc)})
            sys.stderr.write(f"错误: {paper_id}: {exc}\n")
            continue

        try:
            line_cache: dict[int, tuple[list[dict], float]] = {}

            def get_page_data(page_index: int):
                if page_index not in line_cache:
                    p = doc[page_index]
                    lines = page_lines(p)
                    body = body_font_size(lines)
                    captions = detect_captions(lines, page_index + 1)
                    line_cache[page_index] = (lines, body, captions)
                return line_cache[page_index]

            for fig in figures:
                label_raw = str(fig.get("label") or "").strip()
                target = parse_target_label(label_raw)
                reason = str(fig.get("reason") or "")
                if not target:
                    errors.append(
                        {
                            "paper_id": paper_id,
                            "label": label_raw,
                            "error": "无法解析图表编号 label（应类似 'Figure 3'、'Table 1'、'图3'）",
                        }
                    )
                    sys.stderr.write(
                        f"错误: {paper_id} 的 label 无法解析: {label_raw!r}\n"
                    )
                    continue

                canonical_label = make_label(
                    target["kind"], target["number"], target.get("supplementary", False)
                )
                token = figure_token(target)
                base_name = f"{paper_id}_{token}.png"
                filename = base_name
                counter = 2
                while filename in used_filenames:
                    filename = f"{paper_id}_{token}_{counter}.png"
                    counter += 1
                used_filenames.add(filename)
                out_png = (out_dir / filename).resolve()

                requested_page = fig.get("page")
                req_page_int = None
                if isinstance(requested_page, (int, float)) and int(requested_page) >= 1:
                    req_page_int = int(requested_page)

                warnings: list[str] = []
                mode = "auto"
                needs_manual = bool(fig.get("needs_manual_crop", False))
                caption_text = str(fig.get("caption") or "")
                actual_page = req_page_int or 1
                caption_found = None
                lines_cur: list[dict] = []
                body_cur = 10.0
                captions_cur: list[dict] = []

                if fig.get("full_page"):
                    mode = "full_page"
                    if req_page_int and 1 <= req_page_int <= doc.page_count:
                        actual_page = req_page_int
                    else:
                        actual_page = 1
                        warnings.append("未提供有效页码，已使用第 1 页整页截图")
                        needs_manual = True
                    if not caption_text:
                        caption_text = canonical_label
                else:
                    # Locate caption: requested page first, then whole document
                    search_pages: list[int] = []
                    if req_page_int and 1 <= req_page_int <= doc.page_count:
                        search_pages.append(req_page_int - 1)
                    for pi in range(doc.page_count):
                        if pi not in search_pages:
                            search_pages.append(pi)

                    found = None
                    for pi in search_pages:
                        lines_i, body_i, caps_i = get_page_data(pi)
                        cand = _pick_caption(caps_i, target, body_i)
                        if cand is not None:
                            found = (pi, lines_i, body_i, caps_i, cand)
                            break
                    if found is not None:
                        pi, lines_cur, body_cur, captions_cur, caption_found = found
                        actual_page = pi + 1
                        if req_page_int and req_page_int != actual_page:
                            warnings.append(
                                f"page_mismatch: 指定的第 {req_page_int} 页未找到图注，实际位于第 {actual_page} 页"
                            )
                        if not caption_text:
                            caption_text = caption_found["caption"]
                    else:
                        # Fallback full page
                        needs_manual = True
                        mode = "full_page"
                        if req_page_int and 1 <= req_page_int <= doc.page_count:
                            actual_page = req_page_int
                            lines_cur, body_cur, captions_cur = get_page_data(actual_page - 1)
                        else:
                            actual_page = 1
                            lines_cur, body_cur, captions_cur = get_page_data(0)
                        warnings.append(f"未找到 {canonical_label} 的图注，已截取整页")
                        if not caption_text:
                            caption_text = (
                                f"{canonical_label}（图注未自动识别）"
                            )

                page_obj = doc[actual_page - 1]
                final_bbox = None

                if mode == "full_page":
                    clip = fitz.Rect(page_obj.rect)
                    final_bbox = [clip.x0, clip.y0, clip.x1, clip.y1]
                elif fig.get("bbox"):
                    try:
                        x0, y0, x1, y1 = [float(v) for v in fig["bbox"]]
                        manual = fitz.Rect(
                            min(x0, x1), min(y0, y1), max(x0, x1), max(y0, y1)
                        )
                        manual = manual & page_obj.rect
                        if manual.is_empty or manual.width < 2 or manual.height < 2:
                            raise ValueError("bbox 面积为 0 或超出页面范围")
                        clip = expanded(manual, margin) & page_obj.rect
                        mode = "manual"
                        final_bbox = [clip.x0, clip.y0, clip.x1, clip.y1]
                    except Exception as exc:
                        warnings.append(f"手动 bbox 无效（{exc}），改为自动定位")
                        mode = "auto"
                        fig = dict(fig)
                        fig["bbox"] = None

                if mode == "auto":
                    if caption_found is None:
                        clip = fitz.Rect(page_obj.rect)
                        final_bbox = [clip.x0, clip.y0, clip.x1, clip.y1]
                        mode = "full_page"
                        needs_manual = True
                    else:
                        region, det_mode, uncertain, det_warn = detect_crop_region(
                            page_obj,
                            caption_found,
                            captions_cur,
                            lines_cur,
                            body_cur,
                            margin=margin,
                        )
                        warnings.extend(det_warn)
                        if region is None or det_mode == "full_page":
                            clip = fitz.Rect(page_obj.rect)
                            mode = "full_page"
                            final_bbox = [clip.x0, clip.y0, clip.x1, clip.y1]
                            needs_manual = True
                        else:
                            clip = fitz.Rect(region) & page_obj.rect
                            mode = "auto"
                            final_bbox = [clip.x0, clip.y0, clip.x1, clip.y1]
                            if uncertain:
                                needs_manual = True

                width_px, height_px = render_clip(page_obj, clip, dpi, out_png)

                # Relative path wrt manifest directory when possible
                try:
                    rel = out_png.relative_to(manifest_path.parent.resolve())
                    image_field = str(rel)
                except ValueError:
                    image_field = str(out_png)

                items.append(
                    {
                        "paper_id": paper_id,
                        "label": canonical_label,
                        "kind": target["kind"],
                        "number": target["number"],
                        "page": actual_page,
                        "requested_page": req_page_int,
                        "caption": caption_text,
                        "reason": reason,
                        "image": image_field,
                        "image_abs": str(out_png),
                        "bbox": [round(v, 2) for v in final_bbox],
                        "width_px": width_px,
                        "height_px": height_px,
                        "dpi": dpi,
                        "mode": mode,
                        "needs_manual_crop": bool(needs_manual),
                        "warnings": warnings,
                    }
                )
                status = "OK" if not needs_manual and not warnings else "CHECK"
                print(
                    f"[{status}] {paper_id} {canonical_label} p{actual_page} "
                    f"-> {out_png.name} ({width_px}x{height_px}px, mode={mode})"
                )
                for w in warnings:
                    print(f"    ! {w}")
        finally:
            doc.close()

    manifest = {
        "generated_at": time.strftime("%Y-%m-%d %H:%M:%S"),
        "dpi": dpi,
        "margin_pt": margin,
        "items": items,
        "errors": errors,
    }
    manifest_path.write_text(
        json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    print(f"完成: {len(items)} 个图表截图，manifest 写入 {manifest_path.resolve()}")
    if errors:
        print(f"有 {len(errors)} 个错误，请查看 manifest 的 errors 字段", file=sys.stderr)
        return 1
    return 0


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="列举 PDF 图/表图注并裁剪选定图表（PyMuPDF，200 dpi）"
    )
    sub = parser.add_subparsers(dest="command", required=True)

    p_list = sub.add_parser("list", help="列出 PDF 中的图/表图注候选")
    p_list.add_argument("pdf", help="PDF 文件路径")
    p_list.add_argument("--json", default=None, help="将候选图注写入 JSON 文件")
    p_list.set_defaults(func=cmd_list)

    p_crop = sub.add_parser("crop", help="按 selection.json 裁剪核心图表")
    p_crop.add_argument("--selection", required=True, help="selection.json 路径")
    p_crop.add_argument("--out-dir", required=True, help="PNG 输出目录")
    p_crop.add_argument("--dpi", type=int, default=200, help="渲染 dpi（默认 200）")
    p_crop.add_argument(
        "--margin", type=float, default=10.0, help="四周留白（PDF 点，默认 10）"
    )
    p_crop.add_argument(
        "--manifest", default=None, help="manifest 输出路径（默认 <out-dir>/figures_manifest.json）"
    )
    p_crop.set_defaults(func=cmd_crop)
    return parser


def main(argv=None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    return args.func(args)


if __name__ == "__main__":
    raise SystemExit(main())
