"""
PDF Document Validation Tool — Enhanced Edition
Features:
  • GUI with filter tabs: Headers, Data, Footers, Field-wise, Employee-wise, Full Report
  • Excel output matching the reference report format (multi-sheet)
  • HTML report with high-level design showing matched/mismatched items
  • Per-section comparison with color-coded status
"""

import argparse
import json
import re
import sys
import os
import webbrowser
import tempfile
from collections import defaultdict
from dataclasses import asdict, dataclass
from pathlib import Path
from typing import Any, List, Optional
from datetime import datetime

try:
    import tkinter as tk
    from tkinter import ttk, Button, Entry, Label, StringVar, Tk, filedialog, messagebox, Frame
    HAS_TK = True
except ImportError:
    HAS_TK = False

try:
    import pdfplumber
except ImportError:
    pdfplumber = None

try:
    import openpyxl
    from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    openpyxl = None


# ── Constants ─────────────────────────────────────────────────────────────────
HEADER_RATIO = 0.15
FOOTER_RATIO = 0.15
DEFAULT_BROWSE_PATH = os.path.expanduser("~")

# ── Colour palette (matches reference report) ─────────────────────────────────
_C_DARK_BLUE  = "1A5276"
_C_MID_BLUE   = "2471A3"
_C_DARK_GREY  = "2C3E50"
_C_ROW_KEY    = "F2F3F4"
_C_GREEN_BG   = "D5F5E3"
_C_GREEN_FG   = "1E8449"
_C_ORANGE_BG  = "FDEBD0"
_C_ORANGE_FG  = "D35400"
_C_RED_BG     = "FADBD8"
_C_RED_FG     = "C0392B"
_C_LIGHT_RED  = "F9EBEA"
_C_WHITE      = "FFFFFF"
_C_DARK_TEXT  = "1C2833"
_C_BLUE_ROW   = "D6EAF8"
_C_NOTE_BG    = "F8F9FA"
_C_NOTE_FG    = "566573"
_C_GREY_TEXT  = "999999"
_C_HEADER_BG  = "EBF5FB"
_C_FOOTER_BG  = "FEF9E7"
_C_DATA_BG    = "F4ECF7"
_C_EMP_BG     = "E8F8F5"

# Keywords that identify summary/signature rows — never merge these as continuations
_SUMMARY_ROW_KW = frozenset([
    'total', 'grand total', 'subtotal', 'sub total', 'net total',
    'signature', 'authorised', 'authorized', 'certified',
])


# ══════════════════════════════════════════════════════════════════════════════
# Data model
# ══════════════════════════════════════════════════════════════════════════════

@dataclass
class Difference:
    section: str        # header / footer / row / column / field / employee
    page: int
    location: str
    expected: Any
    actual: Any
    field_name: str = ""
    employee_id: str = ""
    is_match: bool = False


# ══════════════════════════════════════════════════════════════════════════════
# Text helpers
# ══════════════════════════════════════════════════════════════════════════════

def normalize_text(value):
    if value is None:
        return ""
    return " ".join(str(value).replace("\xa0", " ").split())

def normalize_cell(value):
    return normalize_text(value)

def normalize_row(row):
    return [normalize_cell(cell) for cell in row]

def clean_table(table):
    cleaned = []
    for row in (table or []):
        cr = normalize_row(row)
        if any(cr):
            cleaned.append(cr)
    return _merge_continuation_rows(cleaned)

def _is_summary_row(row):
    """Return True if any cell contains a summary/signature keyword.
    These rows must never be absorbed as a continuation of the preceding employee row."""
    text = ' '.join(str(c or '').strip().lower() for c in row)
    return any(kw in text for kw in _SUMMARY_ROW_KW)


def normalize_for_comparison(value):
    """Aggressive normalisation for fuzzy matching: strip punctuation/dashes, lowercase.
    Handles cases like 'FORM - V' vs 'FORM V'."""
    s = normalize_text(str(value) if value is not None else "")
    s = re.sub(r'[\-–—:.,;]', ' ', s)  # replace dashes and common punctuation with space
    s = ' '.join(s.split())
    return s.lower()

def format_value(val):
    """Format a row (list) or scalar for display — no Python list/comma syntax."""
    if isinstance(val, list):
        parts = [normalize_cell(str(c)) for c in val]
        return " | ".join(p for p in parts if p)
    return str(val) if val is not None else ""


def _merge_continuation_rows(rows):
    """
    pdfplumber sometimes splits a single logical table row (whose cells contain
    wrapped text) into multiple extracted rows.  Continuation rows are identified
    by having an empty first cell while at least one other cell carries content.
    This function merges those continuation lines back into the preceding row by
    appending the text (space-separated) to the matching column.
    """
    if not rows:
        return rows
    result = []
    for row in rows:
        first_cell = (row[0] if row else "") or ""
        has_content = any((c or "") for c in row)
        if not str(first_cell).strip() and has_content and result and not _is_summary_row(row):
            # Continuation — merge each non-empty cell into the previous row
            prev = result[-1]
            for ci, cell in enumerate(row):
                cell_str = str(cell or "").strip()
                if not cell_str:
                    continue
                if ci < len(prev):
                    if prev[ci]:
                        # If both sides of the join are alpha the continuation is
                        # the tail of a word the PDF wrapped mid-character (e.g.
                        # "COLLECTION" + "S" → "COLLECTIONS").  Join without space.
                        # Otherwise keep the space (e.g. "ENGINEERING" + "TEAM").
                        sep = "" if prev[ci][-1].isalpha() and cell_str[0].isalpha() else " "
                        prev[ci] = (prev[ci] + sep + cell_str).strip()
                    else:
                        prev[ci] = cell_str
                else:
                    while len(prev) < ci:
                        prev.append("")
                    prev.append(cell_str)
        elif has_content:
            result.append([str(c or "").strip() for c in row])
    return result


def _apply_vertical_merges(ws, start_row, end_row, max_col):
    """
    After writing a table block to the worksheet, scan each column for runs of
    empty cells that immediately follow a non-empty cell.  Merge those empty cells
    with the non-empty cell above them so the Excel sheet mirrors the PDF's
    row-spanning (rowspan) appearance.

    A row is only eligible to be merged upward if it is a "pure continuation" —
    ALL of its cells across every column are empty.  Rows that have content
    anywhere (e.g. Total, Signature rows) are standalone and must not be merged.
    """
    if start_row >= end_row:
        return

    # Pre-compute: is every cell in this row empty?  If yes → PDF rowspan placeholder.
    # If any cell has content → it's a distinct row (Total, Signature, etc.) — do not merge.
    def _pure_continuation(r):
        return not any(
            ws.cell(row=r, column=ci).value and str(ws.cell(row=r, column=ci).value).strip()
            for ci in range(1, max_col + 1)
        )

    cont = {r: _pure_continuation(r) for r in range(start_row, end_row + 1)}

    for ci in range(1, max_col + 1):
        span_start = None
        for r in range(start_row, end_row + 1):
            val = ws.cell(row=r, column=ci).value
            has_content = bool(val and str(val).strip())
            if has_content:
                # Close any previous span
                if span_start is not None and r - 1 > span_start:
                    try:
                        ws.merge_cells(start_row=span_start, start_column=ci,
                                       end_row=r - 1, end_column=ci)
                        ws.cell(row=span_start, column=ci).alignment = \
                            _xalign("left", "center", wrap=True)
                    except Exception:
                        pass
                span_start = r
            else:
                # Only extend the span into pure-continuation rows
                if span_start is not None and not cont.get(r, True):
                    # This row has content elsewhere → it's a standalone row; close span
                    if r - 1 > span_start:
                        try:
                            ws.merge_cells(start_row=span_start, start_column=ci,
                                           end_row=r - 1, end_column=ci)
                            ws.cell(row=span_start, column=ci).alignment = \
                                _xalign("left", "center", wrap=True)
                        except Exception:
                            pass
                    span_start = None

        # Close a trailing span (runs to the end of the table)
        if span_start is not None and end_row > span_start:
            if all(cont.get(r, True) for r in range(span_start + 1, end_row + 1)):
                try:
                    ws.merge_cells(start_row=span_start, start_column=ci,
                                   end_row=end_row, end_column=ci)
                    ws.cell(row=span_start, column=ci).alignment = \
                        _xalign("left", "center", wrap=True)
                except Exception:
                    pass


def _rot_is_ccw(chars):
    """
    Determine rotation direction from the b-component (index 1) of the PDF
    character matrix:
      matrix[1] > 0  →  90° CCW  →  read bottom→top  (return True)
      matrix[1] < 0  →  90° CW   →  read top→bottom  (return False)
    Defaults to CCW when the sign is ambiguous or no rotated chars present.
    """
    b_vals = [c.get('matrix', (0, 1, 0, 0, 0, 0))[1]
              for c in chars if not c.get('upright', True)]
    if not b_vals:
        return True
    return sum(1 for b in b_vals if b > 0) >= sum(1 for b in b_vals if b < 0)


def _sorted_cell_text(page, cell_bbox):
    """
    Extract text from a cell bounding box with correct reading order:
    • Horizontal text  (x-spread ≥ y-spread) — left → right within each line
    • Vertical text    (y-spread >  x-spread) — bottom → top  (the PDF stacks
      digits from the bottom upward, so the first digit visually is at the bottom)
    This fixes both reversed horizontal numbers AND reversed vertical digit stacks.
    """
    try:
        x0, top, x1, bottom = cell_bbox
        cropped = page.crop((x0, top + 1, x1, bottom - 1), strict=True)

        # ── Rotated-text fast path ────────────────────────────────────────────
        # Truly rotated characters (e.g. 90° CCW in Total rows) have upright=False.
        # extract_words() assembles them in top→bottom order (wrong); skip it
        # entirely and sort chars by descending top (bottom→top), which matches
        # the natural reading direction for 90° CCW rotated text.
        _all_chars = cropped.chars
        if _all_chars:
            _n_rot = sum(1 for c in _all_chars if not c.get('upright', True))
            if _n_rot > len(_all_chars) * 0.5:
                _ccw = _rot_is_ccw(_all_chars)
                _rot_sorted = sorted(_all_chars, key=lambda c: -c['top'] if _ccw else c['top'])
                _rot_text = normalize_text(''.join(c['text'] for c in _rot_sorted))
                if _rot_text:
                    return _rot_text

        # ── Primary: word-based extraction ───────────────────────────────────
        # Individual characters can straddle the column boundary when the PDF's
        # table-line separator is to the right of where words actually start
        # (e.g. "S" from "Sameer" sits at x=58 but the detected column line is
        # at x=70, so char-based extraction pulls "S" into the serial column and
        # produces "2S").  Words are separated by inter-column whitespace (22+ pts
        # gap), so extract_words() keeps "2" and "Sameer Hans" as distinct tokens.
        # Filtering by word-centre-x then reliably assigns each word to the
        # correct column regardless of where the table line falls.
        words = cropped.extract_words(x_tolerance=3, y_tolerance=3,
                                      keep_blank_chars=False)
        def _in_cell(w):
            # Horizontal: word centre-x must be within the column's x-range
            if not (x0 <= (w['x0'] + w['x1']) / 2 <= x1):
                return False
            # Vertical: at least 50 % of the word's height must overlap the
            # cell's y-range.  A word that merely "touches" the row separator
            # (the next row's text bleeding up) has only a few-pt overlap out
            # of ~10 pt height → < 50 % → excluded.
            word_h  = max(w['bottom'] - w['top'], 1)
            overlap = max(0, min(w['bottom'], bottom) - max(w['top'], top))
            return overlap / word_h >= 0.75

        words = [w for w in words if _in_cell(w)]
        if words:
            HGAP = 20   # horizontal gap threshold (inter-column bleed)
            VGAP = 6    # vertical gap threshold (inter-row bleed)
            from collections import defaultdict as _dd

            # Group words into lines by rounded top coordinate
            by_line = _dd(list)
            for w in words:
                by_line[round(w['top'] / 3) * 3].append(w)

            # Detect vertical layout: y-spread >> x-spread → read bottom-to-top
            _x_sp = max(w['x1'] for w in words) - min(w['x0'] for w in words)
            _y_sp = max(w['bottom'] for w in words) - min(w['top'] for w in words)
            _vert = _y_sp > _x_sp * 2

            kept = []
            prev_line_bottom = None
            for lk in sorted(by_line, reverse=_vert):
                lw = sorted(by_line[lk], key=lambda w: w['x0'])

                # Vertical gap detection: if the gap between the bottom of the
                # previous line and the top of this line exceeds VGAP, the
                # remaining lines belong to the next table row (pdfplumber
                # failed to detect the row separator and merged two rows into
                # one cell bbox).  Stop here.
                # Legitimate word-wrap has leading of 2-4 pts; a missing row
                # separator leaves a gap of 6+ pts.
                line_top = min(w['top'] for w in lw)
                if prev_line_bottom is not None and (line_top - prev_line_bottom) > VGAP:
                    break

                # Horizontal gap detection: stop at first large x-gap on this line
                line_kept = [lw[0]]
                for i in range(1, len(lw)):
                    if lw[i]['x0'] - lw[i - 1]['x1'] > HGAP:
                        break
                    line_kept.append(lw[i])
                kept.extend(line_kept)
                prev_line_bottom = max(w['bottom'] for w in line_kept)

            words_sorted = sorted(kept, key=lambda w: (-round(w['top']) if _vert else round(w['top']), w['x0']))

            # Build joined text with smart word-wrap detection.
            # Same-line words always get a space ("ENGINEERING TEAM").
            # Cross-line joins where the trailing fragment is ≤ 3 alpha chars
            # are word-wrap tails ("COLLECTION" + "S" → "COLLECTIONS").
            # Longer cross-line fragments are real words and keep the space
            # ("INFORMATION" + "MANAGEMENT" → "INFORMATION MANAGEMENT").
            text_parts = []
            for idx, w in enumerate(words_sorted):
                if idx == 0:
                    text_parts.append(w['text'])
                    continue
                prev_w  = words_sorted[idx - 1]
                curr_txt = w['text']
                prev_txt = prev_w['text']
                cross_line = round(prev_w['top']) != round(w['top'])
                if (cross_line
                        and prev_txt[-1:].isalpha()
                        and curr_txt[:1].isalpha()
                        and len(curr_txt) <= 3):
                    text_parts[-1] += curr_txt   # fuse word-wrap tail, no space
                else:
                    text_parts.append(curr_txt)

            if not _vert:
                return normalize_text(' '.join(text_parts))
            # _vert=True: words were assembled top→bottom by extract_words;
            # fall through to char-based path which sorts bottom→top correctly.

        # ── Fallback: char-based (single chars, rotated/stacked digits) ──────
        chars = cropped.chars
        if not chars:
            return ""

        x_range = max(c['x0'] for c in chars) - min(c['x0'] for c in chars)
        y_range = max(c['top'] for c in chars) - min(c['top'] for c in chars)

        if y_range > x_range * 2:
            # Rotated/stacked digits: direction determined by character matrix
            _ccw = _rot_is_ccw(chars)
            chars_sorted = sorted(chars, key=lambda c: -c['top'] if _ccw else c['top'])
        else:
            # Horizontal: left-to-right within the same line → ascending (top, x0)
            chars_sorted = sorted(chars, key=lambda c: (round(c['top'] * 4) / 4, c['x0']))

        return normalize_text(''.join(c['text'] for c in chars_sorted))
    except Exception:
        return ""


def _extract_table_rows_safe(page, t):
    """
    Extract table rows with correct character ordering for rotated/stacked numbers.

    Strategy:
      1. t.extract()  — gives row/column grid structure and fallback text.
      2. t.cells      — flat list of cell bboxes.  Group them by row (rounded top
                        coordinate) so we never rely on a strict count equality check
                        that can silently fall back to the unordered t.extract() text.
      3. _sorted_cell_text() is called for every cell that has a valid bbox.
    """
    try:
        extracted = t.extract() or []
    except Exception:
        return []

    if not extracted:
        return []

    n_rows = len(extracted)
    n_cols = max((len(r) for r in extracted), default=0)
    if not n_cols:
        return []

    # Build a row→[cell_bbox, …] grid from t.cells.
    # Group by rounded top value so slight y-variations inside the same PDF row
    # don't split cells into phantom extra rows.
    cell_grid = None   # list of lists: cell_grid[row_idx][col_idx] = bbox or None
    try:
        flat = [c for c in t.cells]          # may contain None for missing cells
        non_null = [c for c in flat if c is not None]
        if non_null:
            from collections import defaultdict
            row_buckets = defaultdict(list)
            for bbox in non_null:
                key = round(bbox[1] / 2) * 2   # bucket top to nearest 2 units
                row_buckets[key].append(bbox)

            # Sort rows top→bottom; cells within each row left→right
            grid = []
            for key in sorted(row_buckets):
                row_cells = sorted(row_buckets[key], key=lambda b: b[0])
                # Clip x1 of each cell to x0 of the next cell in the same row.
                # PDF cell bboxes often overlap slightly at shared borders, which
                # causes the first character of the right cell to bleed into the
                # left cell (e.g. serial "2" + "S" from "Sameer" → "2S").
                for i in range(len(row_cells) - 1):
                    curr = row_cells[i]
                    nxt  = row_cells[i + 1]
                    if curr[2] > nxt[0]:   # x1 of curr > x0 of next
                        row_cells[i] = (curr[0], curr[1], nxt[0], curr[3])
                grid.append(row_cells)

            # Clip each row's cell bottoms to the top of the next row so that
            # vertical bleeding (characters from the row below entering the crop
            # region of the row above) is eliminated.
            if len(grid) > 1:
                for row_idx in range(len(grid) - 1):
                    curr_row = grid[row_idx]
                    next_row = grid[row_idx + 1]
                    next_row_top = min(b[1] for b in next_row)
                    grid[row_idx] = [
                        (b[0], b[1], b[2], min(b[3], next_row_top - 1))
                        for b in curr_row
                    ]

            # Only accept the grid when its row count matches t.extract() row count.
            # A mismatch means pdfplumber merged rows differently in cells vs text
            # extraction.  Using cell_grid[ri] for the wrong logical row gives a
            # bbox from a different physical row, which causes _in_cell to exclude
            # all words, falls through to char-based, and produces scrambled text.
            if grid and len(grid) == n_rows:
                cell_grid = grid
    except Exception:
        cell_grid = None

    raw = []
    for ri in range(n_rows):
        row_data = extracted[ri] if ri < len(extracted) else []
        cr = []
        for ci in range(n_cols):
            default_val = (normalize_text(str(row_data[ci]))
                           if ci < len(row_data) and row_data[ci] is not None else "")

            # Only use bbox-based extraction when this row has the full column count.
            # Rows with merged cells produce fewer physical boxes than n_cols, making
            # the physical-index → logical-column mapping wrong. t.extract() already
            # handles merged cells correctly, so fall back to it for those rows.
            row_cell_count = len(cell_grid[ri]) if (cell_grid and ri < len(cell_grid)) else 0
            use_bbox = row_cell_count >= n_cols and ci < row_cell_count

            if use_bbox:
                bbox = cell_grid[ri][ci]
                sorted_text = _sorted_cell_text(page, bbox)
                cr.append(sorted_text if sorted_text else default_val)
            else:
                cr.append(default_val)

        if any(cr):
            raw.append(cr)

    return raw


def _words_to_line_pairs(words):
    """Group word dicts (from pdfplumber extract_words) into sorted (y_bucket, line_text) pairs."""
    buckets = {}
    for ww in words:
        bucket = round(ww['top'] / 4) * 4
        if bucket not in buckets:
            buckets[bucket] = []
        buckets[bucket].append(ww)
    result = []
    for y_key in sorted(buckets.keys()):
        line_words = sorted(buckets[y_key], key=lambda ww: ww['x0'])
        line_text = normalize_text(' '.join(ww['text'] for ww in line_words))
        if line_text:
            result.append((y_key, line_text))
    return result


def _words_to_lines(words):
    """Return list of text line strings from a list of pdfplumber word dicts."""
    return [text for _, text in _words_to_line_pairs(words)]


# ══════════════════════════════════════════════════════════════════════════════
# PDF extraction
# ══════════════════════════════════════════════════════════════════════════════

def extract_region_text(page, top, bottom):
    cropped = page.crop((0, top, page.width, bottom))
    text = cropped.extract_text(x_tolerance=1, y_tolerance=3) or ""
    return [normalize_text(l) for l in text.splitlines() if normalize_text(l)]


def extract_page_data(page):
    height = page.height
    hdr_bottom = height * HEADER_RATIO
    ftr_top    = height * (1 - FOOTER_RATIO)

    tables = []
    for t in page.extract_tables() or []:
        c = clean_table(t)
        if c:
            tables.append(c)

    full_text = page.extract_text(x_tolerance=1, y_tolerance=3) or ""
    text_rows = [normalize_text(l) for l in full_text.splitlines() if normalize_text(l)]

    # Extract fields as key-value pairs (colon-separated lines)
    fields = {}
    for line in text_rows:
        if ":" in line:
            k, _, v = line.partition(":")
            k = k.strip()
            v = v.strip()
            if k:
                fields[k] = v

    return {
        "header": extract_region_text(page, 0, hdr_bottom),
        "footer": extract_region_text(page, ftr_top, height),
        "tables": tables,
        "rows":   tables[0] if tables else [[l] for l in text_rows],
        "fields": fields,
        "text_rows": text_rows,
    }


def extract_pdf_data(pdf_path):
    if pdfplumber is None:
        raise RuntimeError("pdfplumber is required. Install: pip install pdfplumber")
    path = Path(pdf_path)
    if not path.exists():
        raise FileNotFoundError(f"PDF not found: {path}")
    if path.suffix.lower() != ".pdf":
        raise ValueError(f"Expected a PDF file: {path}")
    with pdfplumber.open(path) as pdf:
        return [extract_page_data(page) for page in pdf.pages]


# ══════════════════════════════════════════════════════════════════════════════
# PDF → Excel extraction helpers (improved table + vertical-text support)
# ══════════════════════════════════════════════════════════════════════════════

_PTE_STRATEGIES = [
    {"vertical_strategy": "lines", "horizontal_strategy": "lines",
     "intersection_tolerance": 3, "snap_tolerance": 3, "join_tolerance": 3, "edge_min_length": 3},
    {"vertical_strategy": "lines", "horizontal_strategy": "text",
     "intersection_tolerance": 3, "snap_tolerance": 3},
    {"vertical_strategy": "text",  "horizontal_strategy": "text",
     "intersection_tolerance": 5, "snap_tolerance": 5},
]


def _pte_n(v):
    if v is None:
        return ""
    return re.sub(r"\s+", " ", str(v)).strip()


def _pte_cell_text(page, bbox):
    """Extract text from a cell bbox; handles 90° CCW-rotated chars."""
    try:
        crop = page.crop(bbox)
    except Exception:
        return ""
    chars = crop.chars
    if not chars:
        return ""
    n_rot = sum(1 for c in chars if not c.get("upright", True))
    if n_rot > len(chars) * 0.5:
        _ccw = _rot_is_ccw(chars)
        return "".join(
            c["text"] for c in sorted(chars, key=lambda c: -c["top"] if _ccw else c["top"])
        ).strip()
    words = crop.extract_words(x_tolerance=3, y_tolerance=3)
    if not words:
        return "".join(c["text"] for c in chars).strip()
    by_line: dict = {}
    for w in words:
        by_line.setdefault(round(w["top"] / 3) * 3, []).append(w)
    return "\n".join(
        " ".join(w["text"] for w in sorted(ws_r, key=lambda w: w["x0"]))
        for ws_r in (by_line[k] for k in sorted(by_line))
    ).strip()


def _pte_patch_vertical(page, cells_flat, extracted):
    """Re-extract only cells containing rotated chars; leaves horizontal text untouched."""
    by_top: dict = {}
    for bbox in cells_flat:
        by_top.setdefault(round(bbox[1]), []).append(bbox)
    sorted_rows = [sorted(by_top[k], key=lambda c: c[0]) for k in sorted(by_top)]

    ri_real = 0
    for ri in range(len(extracted)):
        row = extracted[ri]
        non_none = [(ci, v) for ci, v in enumerate(row) if v is not None]
        if not non_none:
            continue
        if ri_real >= len(sorted_rows):
            break
        row_bboxes = sorted_rows[ri_real]
        ri_real += 1
        for idx, (ci, _) in enumerate(non_none):
            if idx >= len(row_bboxes):
                break
            bbox = row_bboxes[idx]
            try:
                crop  = page.crop(bbox)
                chars = crop.chars
                n_rot = sum(1 for c in chars if not c.get("upright", True))
                if chars and n_rot > len(chars) * 0.5:
                    new = _pte_cell_text(page, bbox)
                    if new:
                        extracted[ri][ci] = new
            except Exception:
                pass


def _pte_page_rows(page):
    """Return list[list[str|None]] for the largest table on the page."""
    for settings in _PTE_STRATEGIES:
        try:
            found = page.find_tables(table_settings=settings)
        except Exception:
            found = []
        if not found:
            continue
        tbl = max(found, key=lambda t: (t.bbox[2]-t.bbox[0]) * (t.bbox[3]-t.bbox[1]))
        try:
            extracted = tbl.extract()
        except Exception:
            extracted = None
        if not extracted:
            continue
        cells_flat = getattr(tbl, "cells", None)
        _first_cell = next((c for c in (cells_flat or []) if c is not None), None)
        if (_first_cell and isinstance(_first_cell, tuple)
                and len(_first_cell) == 4
                and isinstance(_first_cell[0], (int, float))):
            _pte_patch_vertical(page, [c for c in cells_flat if c is not None], extracted)
        return extracted
    try:
        tables = page.extract_tables()
        return tables[0] if tables else []
    except Exception:
        return []


def _pte_rows_eq(a, b):
    return len(a) == len(b) and all(_pte_n(x) == _pte_n(y) for x, y in zip(a, b))


def _pte_find_hdr_count(rows, max_hdr=8):
    """Return number of header rows by finding the first genuine employee-data row."""
    for i, row in enumerate(rows[:max_hdr]):
        nonempty = [_pte_n(c) for c in row if _pte_n(c)]
        if len(nonempty) < 3:
            continue
        clean_first = re.sub(r"[^0-9.]", "", nonempty[0])
        if not clean_first:
            continue
        try:
            n = int(float(clean_first))
        except ValueError:
            continue
        if not (1 <= n <= 9999):
            continue
        name_like = sum(
            1 for v in nonempty
            if len(re.sub(r"[0-9()\[\].,\-\s/]", "", v)) >= 2
        )
        if name_like >= 2:
            return i
    return min(len(rows), max_hdr)


# ══════════════════════════════════════════════════════════════════════════════
# PDF → Excel intermediate conversion
# ══════════════════════════════════════════════════════════════════════════════

def pdf_to_excel_intermediate(pdf_path, out_path=None):
    """
    Convert a PDF to an intermediate Excel file for comparison.
    pdf_path may be a file path string/Path OR an io.BytesIO object.
    All pages are merged into one sheet; headers written once, repeated
    page headers skipped automatically.
    Returns the output path as a string.
    """
    if openpyxl is None:
        raise RuntimeError("openpyxl required.  Install: pip install openpyxl")
    if pdfplumber is None:
        raise RuntimeError("pdfplumber required.  Install: pip install pdfplumber")

    import io as _io
    from openpyxl import Workbook

    if isinstance(pdf_path, _io.BytesIO):
        if out_path is None:
            raise ValueError("out_path must be provided when pdf_path is a BytesIO object")
    else:
        pdf_path = Path(pdf_path)
        if out_path is None:
            out_path = pdf_path.with_name(pdf_path.stem + "_extracted.xlsx")

    with pdfplumber.open(pdf_path) as pdf:
        all_page_rows = [_pte_page_rows(p) for p in pdf.pages]
    all_page_rows = [p for p in all_page_rows if p]

    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"

    if not all_page_rows:
        wb.save(out_path)
        return str(out_path)

    first   = all_page_rows[0]
    hdr_cnt = max(_pte_find_hdr_count(first), 1)
    hdrs    = first[:hdr_cnt]

    combined = list(hdrs)
    for pi, rows in enumerate(all_page_rows):
        for i, row in enumerate(rows):
            if pi == 0 and i < hdr_cnt:
                continue
            if any(_pte_rows_eq(row, h) for h in hdrs):
                continue
            combined.append(row)

    combined = [r for r in combined if any(_pte_n(c) for c in r)]

    for row in combined:
        ws.append([_pte_n(v) if _pte_n(v) else None for v in row])

    wb.save(out_path)
    return str(out_path)


def _read_excel_intermediate(excel_path):
    """
    Read an intermediate Excel (written by pdf_to_excel_intermediate) back into
    the page-data list used by compare_pdf_data.
    Each sheet → one page dict with keys: header, footer, rows, tables, fields, text_rows.
    """
    if openpyxl is None:
        raise RuntimeError("openpyxl required.")

    from openpyxl import load_workbook

    wb = load_workbook(excel_path, data_only=True)
    pages = []

    for ws in wb.worksheets:
        header_lines, data_rows, footer_lines = [], [], []
        current = None

        for row_cells in ws.iter_rows(values_only=True):
            cells = [normalize_cell(str(c) if c is not None else "") for c in row_cells]
            first = cells[0] if cells else ""

            if first == "SECTION: HEADER":
                current = "header"; continue
            if first == "SECTION: TABLE DATA":
                current = "data";   continue
            if first == "SECTION: FOOTER":
                current = "footer"; continue

            # Skip blank rows and section-label continuations (merged cells → empty)
            non_empty = [v for v in cells if v]
            if not non_empty:
                continue

            if current == "header":
                header_lines.append(first)
            elif current == "data":
                # Trim trailing empty cells
                row_clean = list(cells)
                while row_clean and not row_clean[-1]:
                    row_clean.pop()
                if any(row_clean):
                    data_rows.append(row_clean)
            elif current == "footer":
                footer_lines.append(first)

        # Build field map from data rows (key : value in first two cells)
        fields = {}
        for r in data_rows:
            if len(r) >= 2 and r[0] and r[1]:
                fields[r[0]] = r[1]
            elif r and ":" in str(r[0]):
                k, _, v = str(r[0]).partition(":")
                if k.strip():
                    fields[k.strip()] = v.strip()

        pages.append({
            "header":    header_lines,
            "footer":    footer_lines,
            "tables":    [data_rows] if data_rows else [],
            "rows":      data_rows,
            "fields":    fields,
            "text_rows": header_lines + [" | ".join(r) for r in data_rows] + footer_lines,
        })

    return pages


# ══════════════════════════════════════════════════════════════════════════════
# Comparison engine
# ══════════════════════════════════════════════════════════════════════════════

def _add(diffs, section, page, location, expected, actual,
         field_name="", employee_id=""):
    exp_str = normalize_text(str(expected) if expected is not None else "")
    act_str = normalize_text(str(actual) if actual is not None else "")

    # Skip when reference has no real content (empty or <missing> placeholder).
    # Rule: if ref is empty we have nothing to validate against.
    # Exception: if ref has a value but actual is empty, we still want to show it.
    exp_is_blank = (not exp_str) or ("<missing>" in exp_str.lower())
    if exp_is_blank:
        return

    is_match = (expected == actual) and "<missing>" not in str(actual).lower()

    # Fuzzy fallback: normalise punctuation/dashes before declaring mismatch
    # e.g. "FORM - V" vs "FORM V", or contains check for partial matches
    if not is_match:
        a_lower = str(actual).lower()
        if "<missing>" not in a_lower and act_str:
            en = normalize_for_comparison(str(expected))
            an = normalize_for_comparison(str(actual))
            if en and an and (en == an or en in an or an in en):
                is_match = True

    diffs.append(Difference(
        section=section, page=page, location=location,
        expected=expected, actual=actual,
        field_name=field_name, employee_id=employee_id,
        is_match=is_match,
    ))


def compare_line_list(diffs, section, page_num, exp_lines, act_lines, field_name=""):
    max_l = max(len(exp_lines), len(act_lines))
    for i in range(max_l):
        exp = exp_lines[i] if i < len(exp_lines) else "<missing>"
        act = act_lines[i] if i < len(act_lines) else "<missing>"
        _add(diffs, section, page_num, f"line {i+1}", exp, act, field_name=field_name)


def compare_rows(diffs, page_num, exp_rows, act_rows):
    max_r = max(len(exp_rows), len(act_rows))
    for ri in range(max_r):
        exp = exp_rows[ri] if ri < len(exp_rows) else ["<missing>"]
        act = act_rows[ri] if ri < len(act_rows) else ["<missing>"]
        _add(diffs, "row", page_num, f"row {ri+1}",
             format_value(exp), format_value(act))


def compare_columns(diffs, page_num, exp_rows, act_rows):
    max_col = max(
        (max((len(r) for r in exp_rows), default=0)),
        (max((len(r) for r in act_rows), default=0))
    )
    for ri in range(max(len(exp_rows), len(act_rows))):
        er = exp_rows[ri] if ri < len(exp_rows) else []
        ar = act_rows[ri] if ri < len(act_rows) else []
        for ci in range(max_col):
            exp = er[ci] if ci < len(er) else "<missing>"
            act = ar[ci] if ci < len(ar) else "<missing>"
            _add(diffs, "column", page_num, f"row {ri+1}, col {ci+1}", exp, act)


def compare_fields(diffs, page_num, exp_fields, act_fields):
    all_keys = set(exp_fields) | set(act_fields)
    for k in sorted(all_keys):
        exp = exp_fields.get(k, "<missing>")
        act = act_fields.get(k, "<missing>")
        _add(diffs, "field", page_num, k, exp, act, field_name=k)


def compare_employees(diffs, page_num, exp_rows, act_rows):
    """Try to detect employee rows (rows with emp code patterns) and compare."""
    def is_emp_row(row):
        for cell in row:
            c = str(cell).strip()
            if len(c) >= 4 and c[:2].isalpha() and c[2:].isalnum():
                return True
        return False

    exp_emp = [r for r in exp_rows if is_emp_row(r)]
    act_emp = [r for r in act_rows if is_emp_row(r)]

    # Build map by emp code (2nd cell typically)
    def emp_map(rows):
        m = {}
        for r in rows:
            if len(r) >= 2:
                key = str(r[1]).strip()
                if key:
                    m[key] = r
        return m

    exp_map = emp_map(exp_emp)
    act_map = emp_map(act_emp)

    all_emp = sorted(set(exp_map) | set(act_map))
    for emp_id in all_emp:
        er = exp_map.get(emp_id, ["<missing>"])
        ar = act_map.get(emp_id, ["<missing>"])
        if er == ["<missing>"]:
            _add(diffs, "employee", page_num, f"Employee {emp_id}",
                 "<missing>", format_value(ar), employee_id=emp_id)
        elif ar == ["<missing>"]:
            _add(diffs, "employee", page_num, f"Employee {emp_id}",
                 format_value(er), "<missing>", employee_id=emp_id)
        else:
            max_c = max(len(er), len(ar))
            for ci in range(max_c):
                ev = er[ci] if ci < len(er) else "<missing>"
                av = ar[ci] if ci < len(ar) else "<missing>"
                _add(diffs, "employee", page_num, f"Employee {emp_id} col {ci+1}",
                     ev, av, employee_id=emp_id)


def compare_pdf_data(exp_data, act_data,
                     check_headers=True, check_footers=True,
                     check_data=True, check_fields=True,
                     check_employees=True):
    diffs = []
    max_pages = max(len(exp_data), len(act_data))

    for pi in range(max_pages):
        pn = pi + 1
        ep = exp_data[pi] if pi < len(exp_data) else None
        ap = act_data[pi] if pi < len(act_data) else None

        if ep is None or ap is None:
            _add(diffs, "page", pn, "page count",
                 "present" if ep else "<missing>",
                 "present" if ap else "<missing>")
            continue

        if check_headers:
            compare_line_list(diffs, "header", pn,
                              ep["header"], ap["header"], field_name="Header")
        if check_footers:
            compare_line_list(diffs, "footer", pn,
                              ep["footer"], ap["footer"], field_name="Footer")
        if check_data:
            compare_rows(diffs, pn, ep["rows"], ap["rows"])
            compare_columns(diffs, pn, ep["rows"], ap["rows"])
        if check_fields:
            compare_fields(diffs, pn, ep["fields"], ap["fields"])
        if check_employees:
            compare_employees(diffs, pn, ep["rows"], ap["rows"])

    return diffs


# ══════════════════════════════════════════════════════════════════════════════
# Excel report builder  (matches reference format exactly)
# ══════════════════════════════════════════════════════════════════════════════

def _xfill(hex_color):
    return PatternFill(fill_type="solid", fgColor=hex_color)

def _xfont(bold=False, color=_C_DARK_TEXT, size=11, name="Arial"):
    return Font(bold=bold, color=color, size=size, name=name)

def _xalign(h="left", v="center", wrap=False):
    return Alignment(horizontal=h, vertical=v, wrap_text=wrap)

_TOP_LEFT_WRAP = _xalign("left", "top", wrap=True)
_CENTER        = _xalign("center")

def _xtitle(ws, row, col, text, bg=_C_DARK_BLUE, span_end=None):
    c = ws.cell(row=row, column=col, value=text)
    c.font      = _xfont(bold=True, color=_C_WHITE, size=13)
    c.fill      = _xfill(bg)
    c.alignment = _xalign("left", "center")
    if span_end:
        ws.merge_cells(start_row=row, start_column=col,
                       end_row=row, end_column=span_end)

def _xheader(ws, row, cols_values):
    for col, text in cols_values:
        c = ws.cell(row=row, column=col, value=text)
        c.font      = _xfont(bold=True, color=_C_WHITE, size=11)
        c.fill      = _xfill(_C_DARK_GREY)
        c.alignment = _CENTER

def _xkey(ws, row, col, text):
    c = ws.cell(row=row, column=col, value=text)
    c.fill      = _xfill(_C_ROW_KEY)
    c.font      = _xfont(bold=True)
    c.alignment = _xalign("left", "center")

def _xstatus(ws, row, col, text, bg, fg):
    c = ws.cell(row=row, column=col, value=text)
    c.fill      = _xfill(bg)
    c.font      = _xfont(bold=True, color=fg)
    c.alignment = _CENTER

def _resolve_status(diff):
    act = str(diff.actual or "").lower()
    exp = str(diff.expected or "").lower()
    if diff.is_match:
        return "✅ MATCH", _C_GREEN_BG, _C_GREEN_FG
    if "<missing>" in act or "not present" in act:
        return "❌ MISSING",  _C_RED_BG, _C_RED_FG
    if "<missing>" in exp:
        return "❌ EXTRA",    _C_RED_BG, _C_RED_FG
    return "❌ MISMATCH", _C_RED_BG, _C_RED_FG


# --- Sheet builders ---

def _sheet_overview(wb, exp_pdf, act_pdf, diffs):
    ws = wb.active
    ws.title = "1. Overview"
    ws.column_dimensions["A"].width = 3
    ws.column_dimensions["B"].width = 6
    ws.column_dimensions["C"].width = 38
    ws.column_dimensions["D"].width = 45
    ws.column_dimensions["E"].width = 20
    ws.row_dimensions[1].height = 28

    _xtitle(ws, 1, 2, "PDF VALIDATION REPORT", span_end=5)

    for r, label, value in [
        (3, "Reference PDF (Expected)", str(exp_pdf)),
        (4, "Actual PDF (Being Tested)", str(act_pdf)),
        (5, "Period", ""),
        (6, "Report Generated", datetime.now().strftime("%d %b %Y %H:%M")),
    ]:
        _xkey(ws, r, 2, label)
        c = ws.cell(row=r, column=3, value=value)
        c.font = _xfont(); c.alignment = _xalign("left", "center")
        ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=5)

    _xkey(ws, 8, 2, "Overall Result")
    if diffs:
        fail_cnt = sum(1 for d in diffs if not d.is_match)
        _xstatus(ws, 8, 3, f"❌  FAILED — {fail_cnt} issue(s) found",
                 _C_LIGHT_RED, _C_RED_FG)
    else:
        _xstatus(ws, 8, 3, "✅  PASSED — Documents match", _C_GREEN_BG, _C_GREEN_FG)

    _xtitle(ws, 10, 2, "VALIDATION SUMMARY BY SECTION",
            bg=_C_MID_BLUE, span_end=5)
    _xheader(ws, 11, [(2, "#"), (3, "Validation Section"),
                      (4, "Description"), (5, "Result")])

    by_section = defaultdict(list)
    for d in diffs:
        by_section[d.section].append(d)

    section_meta = {
        "header":   ("Header Fields",        "Form title, header lines"),
        "footer":   ("Footer Lines",          "Footer text lines"),
        "row":      ("Data Rows",             "Row-by-row comparison"),
        "column":   ("Data Columns",          "Column-by-column comparison"),
        "field":    ("Field-wise",            "Key-value field pairs"),
        "employee": ("Employee-wise",         "Per-employee attendance data"),
        "page":     ("Page Count",            "Total page comparison"),
    }

    row = 12
    for idx, (sec, sec_diffs) in enumerate(by_section.items()):
        letter = chr(65 + idx) if idx < 26 else str(idx + 1)
        mismatches = sum(1 for d in sec_diffs if not d.is_match)
        matches    = sum(1 for d in sec_diffs if d.is_match)
        total      = len(sec_diffs)

        if mismatches == 0:
            bg, fg, status = _C_GREEN_BG, _C_GREEN_FG, "✅ ALL MATCH"
        elif mismatches <= 3:
            bg, fg, status = _C_ORANGE_BG, _C_ORANGE_FG, f"⚠ {mismatches} ISSUE(S)"
        else:
            bg, fg, status = _C_RED_BG, _C_RED_FG, f"❌ {mismatches} ISSUES"

        meta = section_meta.get(sec, (sec.title(), ""))
        _xkey(ws, row, 2, letter)
        c3 = ws.cell(row=row, column=3, value=meta[0])
        c3.fill = _xfill(bg); c3.font = _xfont(bold=True); c3.alignment = _TOP_LEFT_WRAP
        c4 = ws.cell(row=row, column=4, value=f"{meta[1]} — {matches}/{total} matched")
        c4.fill = _xfill(bg); c4.font = _xfont(); c4.alignment = _TOP_LEFT_WRAP
        _xstatus(ws, row, 5, status, bg, fg)
        row += 1

    # Stats row
    row += 1
    total_items = len(diffs)
    matched = sum(1 for d in diffs if d.is_match)
    mismatched = total_items - matched
    _xtitle(ws, row, 2, f"Total: {total_items} items | ✅ {matched} matched | ❌ {mismatched} mismatched",
            bg=_C_DARK_GREY, span_end=5)


def _sheet_differences(wb, diffs):
    ws = wb.create_sheet("2. All Differences")
    for col, w in [("A",12),("B",8),("C",32),("D",52),("E",52),("F",18)]:
        ws.column_dimensions[col].width = w

    _xtitle(ws, 1, 1, "ALL DIFFERENCES", span_end=6)
    _xheader(ws, 2, [(1,"Section"),(2,"Page"),(3,"Location"),
                     (4,"Expected"),(5,"Actual"),(6,"Status")])

    for i, d in enumerate(diffs, start=3):
        bg = "DCE6F1" if i % 2 == 0 else "FFFFFF"
        st, st_bg, st_fg = _resolve_status(d)
        for col, val in [(1,d.section),(2,d.page),(3,d.location),
                         (4,str(d.expected)),(5,str(d.actual))]:
            c = ws.cell(row=i, column=col, value=val)
            c.number_format = '@'
            c.fill = _xfill(bg); c.font = _xfont(); c.alignment = _TOP_LEFT_WRAP
        _xstatus(ws, i, 6, st, st_bg, st_fg)


def _sheet_headers(wb, diffs):
    hdr_diffs = [d for d in diffs if d.section == "header"]
    ws = wb.create_sheet("2. Document & Header")
    for col, w in [("A",4),("B",30),("C",50),("D",50),("E",18)]:
        ws.column_dimensions[col].width = w

    _xtitle(ws, 1, 2, "SECTION — HEADER VALIDATION", span_end=5)
    _xheader(ws, 2, [(2,"Page / Location"),(3,"Expected"),(4,"Actual"),(5,"Status")])

    for ri, d in enumerate(hdr_diffs, start=3):
        st, st_bg, st_fg = _resolve_status(d)
        _xkey(ws, ri, 2, f"p{d.page} — {d.location}")
        for col, val in [(3,str(d.expected)),(4,str(d.actual))]:
            c = ws.cell(row=ri, column=col, value=val)
            c.number_format = '@'
            c.fill = _xfill(st_bg); c.font = _xfont(); c.alignment = _TOP_LEFT_WRAP
        _xstatus(ws, ri, 5, st, st_bg, st_fg)

    if not hdr_diffs:
        c = ws.cell(row=3, column=2, value="✅ All header lines match")
        c.fill = _xfill(_C_GREEN_BG); c.font = _xfont(color=_C_GREEN_FG, bold=True)


def _sheet_footers(wb, diffs):
    ftr_diffs = [d for d in diffs if d.section == "footer"]
    ws = wb.create_sheet("6. Totals & Footer")
    for col, w in [("A",4),("B",30),("C",50),("D",50),("E",18)]:
        ws.column_dimensions[col].width = w

    _xtitle(ws, 1, 2, "SECTION — FOOTER VALIDATION", span_end=5)
    _xheader(ws, 2, [(2,"Page / Location"),(3,"Expected"),(4,"Actual"),(5,"Status")])

    for ri, d in enumerate(ftr_diffs, start=3):
        st, st_bg, st_fg = _resolve_status(d)
        _xkey(ws, ri, 2, f"p{d.page} — {d.location}")
        for col, val in [(3,str(d.expected)),(4,str(d.actual))]:
            c = ws.cell(row=ri, column=col, value=val)
            c.number_format = '@'
            c.fill = _xfill(st_bg); c.font = _xfont(); c.alignment = _TOP_LEFT_WRAP
        _xstatus(ws, ri, 5, st, st_bg, st_fg)

    if not ftr_diffs:
        c = ws.cell(row=3, column=2, value="✅ All footer lines match")
        c.fill = _xfill(_C_GREEN_BG); c.font = _xfont(color=_C_GREEN_FG, bold=True)


def _sheet_fields(wb, diffs):
    fld_diffs = [d for d in diffs if d.section == "field"]
    ws = wb.create_sheet("3. Establishment Details")
    for col, w in [("A",4),("B",34),("C",50),("D",50),("E",18)]:
        ws.column_dimensions[col].width = w

    _xtitle(ws, 1, 2, "SECTION C & D — ESTABLISHMENT & FIELD VALIDATION", span_end=5)
    _xheader(ws, 2, [(2,"Field Name"),(3,"Expected Value (Reference)"),
                     (4,"Actual Value"),(5,"Status")])

    for ri, d in enumerate(fld_diffs, start=3):
        st, st_bg, st_fg = _resolve_status(d)
        _xkey(ws, ri, 2, d.field_name or d.location)
        for col, val in [(3,str(d.expected)),(4,str(d.actual))]:
            c = ws.cell(row=ri, column=col, value=val)
            c.number_format = '@'
            c.fill = _xfill(st_bg); c.font = _xfont(); c.alignment = _TOP_LEFT_WRAP
        _xstatus(ws, ri, 5, st, st_bg, st_fg)

    if not fld_diffs:
        c = ws.cell(row=3, column=2, value="✅ All fields match")
        c.fill = _xfill(_C_GREEN_BG); c.font = _xfont(color=_C_GREEN_FG, bold=True)


def _sheet_table_headers(wb, diffs):
    """Sheet for column/table header differences."""
    col_diffs = [d for d in diffs if d.section == "column"]
    ws = wb.create_sheet("4. Table Headers")
    for col, w in [("A",4),("B",30),("C",50),("D",50),("E",18)]:
        ws.column_dimensions[col].width = w

    _xtitle(ws, 1, 2, "SECTION E — ATTENDANCE TABLE COLUMN / DATA COMPARISON", span_end=5)
    _xheader(ws, 2, [(2,"Location"),(3,"Expected"),(4,"Actual"),(5,"Status")])

    for ri, d in enumerate(col_diffs, start=3):
        st, st_bg, st_fg = _resolve_status(d)
        _xkey(ws, ri, 2, f"p{d.page} — {d.location}")
        for col, val in [(3,str(d.expected)),(4,str(d.actual))]:
            c = ws.cell(row=ri, column=col, value=val)
            c.number_format = '@'
            c.fill = _xfill(st_bg); c.font = _xfont(); c.alignment = _TOP_LEFT_WRAP
        _xstatus(ws, ri, 5, st, st_bg, st_fg)

    if not col_diffs:
        c = ws.cell(row=3, column=2, value="✅ All columns match")
        c.fill = _xfill(_C_GREEN_BG); c.font = _xfont(color=_C_GREEN_FG, bold=True)


def _sheet_employees(wb, diffs):
    emp_diffs = [d for d in diffs if d.section == "employee"]
    ws = wb.create_sheet("5. Employee Attendance")
    ws.column_dimensions["A"].width = 16
    ws.column_dimensions["B"].width = 14
    ws.column_dimensions["C"].width = 55
    ws.column_dimensions["D"].width = 55
    ws.column_dimensions["E"].width = 18

    _xtitle(ws, 1, 1, "SECTION F–K — EMPLOYEE ATTENDANCE VALIDATION", span_end=5)
    _xheader(ws, 2, [(1,"Employee ID"),(2,"Page"),(3,"Expected"),
                     (4,"Actual"),(5,"Status")])

    by_emp = defaultdict(list)
    for d in emp_diffs:
        by_emp[d.employee_id or d.location].append(d)

    row = 3
    for emp_id, ediffs in by_emp.items():
        # Employee header row
        c = ws.cell(row=row, column=1, value=f"  Emp: {emp_id}")
        c.font = _xfont(bold=True, color=_C_WHITE, size=11)
        c.fill = _xfill(_C_MID_BLUE)
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=5)
        row += 1

        for d in ediffs:
            st, st_bg, st_fg = _resolve_status(d)
            c1 = ws.cell(row=row, column=1, value=emp_id)
            c1.fill = _xfill(_C_ROW_KEY); c1.font = _xfont(bold=True)
            c2 = ws.cell(row=row, column=2, value=d.page)
            c2.font = _xfont(); c2.alignment = _CENTER
            for col, val in [(3,str(d.expected)),(4,str(d.actual))]:
                c = ws.cell(row=row, column=col, value=val)
                c.number_format = '@'
                c.fill = _xfill(st_bg); c.font = _xfont(); c.alignment = _TOP_LEFT_WRAP
            _xstatus(ws, row, 5, st, st_bg, st_fg)
            row += 1

    if not emp_diffs:
        c = ws.cell(row=3, column=1, value="✅ All employee records match")
        c.fill = _xfill(_C_GREEN_BG); c.font = _xfont(color=_C_GREEN_FG, bold=True)
        ws.merge_cells(start_row=3, start_column=1, end_row=3, end_column=5)


def _sheet_summary(wb, exp_pdf, act_pdf, diffs):
    ws = wb.create_sheet("Summary")
    ws.column_dimensions["A"].width = 26
    ws.column_dimensions["B"].width = 80

    _xheader(ws, 1, [(1, "Field"), (2, "Value")])

    matched    = sum(1 for d in diffs if d.is_match)
    mismatched = sum(1 for d in diffs if not d.is_match)
    total      = len(diffs)
    passed     = mismatched == 0

    for r, field, value in [
        (2, "Reference PDF",     str(exp_pdf)),
        (3, "Actual PDF",        str(act_pdf)),
        (4, "Report Generated",  datetime.now().strftime("%d %b %Y %H:%M")),
        (5, "Result",            "PASSED" if passed else "FAILED"),
        (6, "Total Compared",    total),
        (7, "Matched",           matched),
        (8, "Mismatched",        mismatched),
    ]:
        ck = ws.cell(row=r, column=1, value=field)
        ck.font = _xfont(bold=True)
        cv = ws.cell(row=r, column=2, value=value)
        if field == "Result":
            cv.fill = _xfill(_C_GREEN_BG if passed else _C_RED_BG)
            cv.font = _xfont(bold=True, color=_C_GREEN_FG if passed else _C_RED_FG)
        else:
            cv.font = _xfont()


def write_excel_report(report_path, exp_pdf, act_pdf, diffs,
                       filter_mode="full"):
    """
    Write multi-sheet Excel report matching the reference format.
    filter_mode: 'full' | 'headers' | 'data' | 'footers' | 'fields' | 'employees'
    """
    if openpyxl is None:
        raise RuntimeError("openpyxl required. Install: pip install openpyxl")

    from openpyxl import Workbook
    wb = Workbook()

    if filter_mode == "full":
        _sheet_overview(wb, exp_pdf, act_pdf, diffs)
        _sheet_headers(wb, diffs)
        _sheet_fields(wb, diffs)
        _sheet_table_headers(wb, diffs)
        _sheet_employees(wb, diffs)
        _sheet_footers(wb, diffs)
        _sheet_differences(wb, diffs)
        _sheet_summary(wb, exp_pdf, act_pdf, diffs)
    elif filter_mode == "headers":
        wb.active.title = "Header Comparison"
        _xtitle(wb.active, 1, 1, "HEADER COMPARISON REPORT", span_end=5)
        _sheet_headers(wb, diffs)
        _sheet_summary(wb, exp_pdf, act_pdf,
                       [d for d in diffs if d.section == "header"])
    elif filter_mode == "footers":
        wb.active.title = "Footer Comparison"
        _xtitle(wb.active, 1, 1, "FOOTER COMPARISON REPORT", span_end=5)
        _sheet_footers(wb, diffs)
        _sheet_summary(wb, exp_pdf, act_pdf,
                       [d for d in diffs if d.section == "footer"])
    elif filter_mode == "data":
        wb.active.title = "Data Comparison"
        _xtitle(wb.active, 1, 1, "DATA COMPARISON REPORT", span_end=5)
        _sheet_table_headers(wb, diffs)
        _sheet_summary(wb, exp_pdf, act_pdf,
                       [d for d in diffs if d.section in ("row","column")])
    elif filter_mode == "fields":
        wb.active.title = "Field Comparison"
        _xtitle(wb.active, 1, 1, "FIELD-WISE COMPARISON REPORT", span_end=5)
        _sheet_fields(wb, diffs)
        _sheet_summary(wb, exp_pdf, act_pdf,
                       [d for d in diffs if d.section == "field"])
    elif filter_mode == "employees":
        wb.active.title = "Employee Comparison"
        _xtitle(wb.active, 1, 1, "EMPLOYEE-WISE COMPARISON REPORT", span_end=5)
        _sheet_employees(wb, diffs)
        _sheet_summary(wb, exp_pdf, act_pdf,
                       [d for d in diffs if d.section == "employee"])

    wb.save(report_path)


# ══════════════════════════════════════════════════════════════════════════════
# HTML report builder
# ══════════════════════════════════════════════════════════════════════════════

def write_html_report(html_path, exp_pdf, act_pdf, diffs):
    matched    = [d for d in diffs if d.is_match]
    mismatched = [d for d in diffs if not d.is_match]
    total      = len(diffs)
    pct = round(len(matched) / total * 100) if total else 100

    by_section = defaultdict(list)
    for d in diffs:
        by_section[d.section].append(d)

    def status_badge(d):
        if d.is_match:
            return '<span class="badge badge-match">✅ MATCH</span>'
        act = str(d.actual).lower()
        exp = str(d.expected).lower()
        if "<missing>" in act:
            return '<span class="badge badge-missing">❌ MISSING</span>'
        if "<missing>" in exp:
            return '<span class="badge badge-extra">❌ EXTRA</span>'
        return '<span class="badge badge-mismatch">❌ MISMATCH</span>'

    def esc(text):
        return str(text).replace("&","&amp;").replace("<","&lt;").replace(">","&gt;")

    def section_table(sec_name, sec_diffs):
        rows = ""
        for d in sec_diffs:
            cls = "row-match" if d.is_match else "row-mismatch"
            rows += f"""
            <tr class="{cls}">
              <td>{esc(d.page)}</td>
              <td>{esc(d.location)}</td>
              <td class="val-cell">{esc(d.expected)}</td>
              <td class="val-cell">{esc(d.actual)}</td>
              <td>{status_badge(d)}</td>
            </tr>"""
        return f"""
        <div class="section-card" id="sec-{sec_name}">
          <div class="section-header">
            <span class="section-title">{sec_name.upper()}</span>
            <span class="section-stats">
              ✅ {sum(1 for d in sec_diffs if d.is_match)} matched &nbsp;|&nbsp;
              ❌ {sum(1 for d in sec_diffs if not d.is_match)} mismatched
            </span>
          </div>
          <div class="table-wrap">
            <table>
              <thead><tr>
                <th>Page</th><th>Location</th>
                <th>Expected</th><th>Actual</th><th>Status</th>
              </tr></thead>
              <tbody>{rows}</tbody>
            </table>
          </div>
        </div>"""

    sections_html = ""
    for sec, sec_diffs in by_section.items():
        sections_html += section_table(sec, sec_diffs)

    # Summary cards
    cards = ""
    sec_icons = {
        "header": "📄", "footer": "📋", "row": "📊",
        "column": "🗂", "field": "🔍", "employee": "👤", "page": "📃",
    }
    for sec, sec_diffs in by_section.items():
        m = sum(1 for d in sec_diffs if d.is_match)
        mm = len(sec_diffs) - m
        icon = sec_icons.get(sec, "📌")
        color = "green" if mm == 0 else ("orange" if mm <= 3 else "red")
        cards += f"""
        <div class="summary-card card-{color}" onclick="showSection('{sec}')">
          <div class="card-icon">{icon}</div>
          <div class="card-title">{sec.upper()}</div>
          <div class="card-stats">
            <span class="matched">{m} matched</span>
            <span class="slash">/</span>
            <span class="mismatched">{mm} issues</span>
          </div>
        </div>"""

    html = f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>PDF Validation Report</title>
<style>
  :root {{
    --primary: #1A5276; --secondary: #2471A3; --dark: #2C3E50;
    --green-bg: #D5F5E3; --green-fg: #1E8449;
    --orange-bg: #FDEBD0; --orange-fg: #D35400;
    --red-bg: #FADBD8; --red-fg: #C0392B;
    --light-bg: #F8F9FA; --border: #DEE2E6;
    --text: #1C2833; --muted: #566573;
    --match-row: #EAFAF1; --mismatch-row: #FEF9E7;
  }}
  * {{ box-sizing: border-box; margin: 0; padding: 0; }}
  body {{
    font-family: 'Segoe UI', Arial, sans-serif;
    background: #F0F3F7; color: var(--text); font-size: 14px;
  }}

  /* ── Top bar ── */
  .topbar {{
    background: linear-gradient(135deg, var(--primary) 0%, var(--secondary) 100%);
    color: white; padding: 20px 32px;
    display: flex; justify-content: space-between; align-items: center;
    box-shadow: 0 2px 12px rgba(0,0,0,0.2);
  }}
  .topbar h1 {{ font-size: 22px; font-weight: 700; letter-spacing: 0.5px; }}
  .topbar .subtitle {{ font-size: 12px; opacity: 0.8; margin-top: 4px; }}
  .topbar .badge-result {{
    padding: 8px 20px; border-radius: 24px; font-weight: 700;
    font-size: 14px; letter-spacing: 0.5px;
  }}
  .badge-pass {{ background: var(--green-bg); color: var(--green-fg); }}
  .badge-fail {{ background: var(--red-bg); color: var(--red-fg); }}

  /* ── Meta info ── */
  .meta-bar {{
    background: white; padding: 14px 32px;
    display: flex; gap: 32px; flex-wrap: wrap;
    border-bottom: 2px solid var(--primary); font-size: 13px;
  }}
  .meta-item span {{ font-weight: 600; color: var(--primary); }}

  /* ── Progress bar ── */
  .progress-bar {{
    background: white; padding: 18px 32px; border-bottom: 1px solid var(--border);
  }}
  .progress-label {{ display: flex; justify-content: space-between; margin-bottom: 6px; }}
  .progress-label .pct {{ font-weight: 700; font-size: 18px; color: var(--primary); }}
  .progress-track {{
    height: 16px; background: var(--red-bg); border-radius: 8px; overflow: hidden;
  }}
  .progress-fill {{
    height: 100%;
    background: linear-gradient(90deg, var(--green-fg) 0%, #27AE60 100%);
    border-radius: 8px; transition: width 0.5s;
    width: {pct}%;
  }}
  .progress-counts {{ margin-top: 6px; font-size: 12px; color: var(--muted); }}

  /* ── Summary cards ── */
  .cards-section {{ padding: 24px 32px; }}
  .cards-section h2 {{
    font-size: 15px; font-weight: 700; color: var(--dark);
    margin-bottom: 16px; text-transform: uppercase; letter-spacing: 0.5px;
  }}
  .cards-grid {{
    display: grid; grid-template-columns: repeat(auto-fill, minmax(160px, 1fr));
    gap: 14px;
  }}
  .summary-card {{
    background: white; border-radius: 10px; padding: 16px 12px;
    text-align: center; cursor: pointer;
    box-shadow: 0 2px 8px rgba(0,0,0,0.07);
    border-top: 4px solid transparent;
    transition: transform 0.15s, box-shadow 0.15s;
  }}
  .summary-card:hover {{ transform: translateY(-3px); box-shadow: 0 6px 16px rgba(0,0,0,0.12); }}
  .card-green {{ border-top-color: var(--green-fg); }}
  .card-orange {{ border-top-color: var(--orange-fg); }}
  .card-red {{ border-top-color: var(--red-fg); }}
  .card-icon {{ font-size: 28px; margin-bottom: 8px; }}
  .card-title {{ font-size: 11px; font-weight: 700; color: var(--dark); text-transform: uppercase; letter-spacing: 0.5px; }}
  .card-stats {{ margin-top: 8px; font-size: 12px; }}
  .matched {{ color: var(--green-fg); font-weight: 600; }}
  .mismatched {{ color: var(--red-fg); font-weight: 600; }}
  .slash {{ color: var(--muted); margin: 0 2px; }}

  /* ── Filter tabs ── */
  .tabs-bar {{
    background: white; padding: 0 32px;
    border-bottom: 2px solid var(--primary);
    display: flex; gap: 4px; flex-wrap: wrap;
  }}
  .tab-btn {{
    padding: 10px 18px; border: none; background: none; cursor: pointer;
    font-size: 13px; font-weight: 600; color: var(--muted);
    border-bottom: 3px solid transparent; margin-bottom: -2px;
    transition: color 0.15s, border-color 0.15s;
  }}
  .tab-btn:hover {{ color: var(--secondary); }}
  .tab-btn.active {{ color: var(--primary); border-bottom-color: var(--primary); }}

  /* ── Sections ── */
  .sections-container {{ padding: 24px 32px; }}
  .section-card {{
    background: white; border-radius: 10px; margin-bottom: 20px;
    box-shadow: 0 2px 8px rgba(0,0,0,0.07); overflow: hidden;
    display: none;
  }}
  .section-card.active {{ display: block; }}
  .section-header {{
    background: linear-gradient(135deg, var(--dark) 0%, #34495E 100%);
    color: white; padding: 14px 20px;
    display: flex; justify-content: space-between; align-items: center;
  }}
  .section-title {{ font-weight: 700; font-size: 14px; letter-spacing: 0.5px; }}
  .section-stats {{ font-size: 12px; opacity: 0.85; }}
  .table-wrap {{ overflow-x: auto; }}
  table {{ width: 100%; border-collapse: collapse; }}
  thead tr {{ background: #EBF0F5; }}
  th {{
    padding: 10px 14px; text-align: left; font-size: 12px;
    font-weight: 700; color: var(--dark); text-transform: uppercase;
    letter-spacing: 0.4px; border-bottom: 2px solid var(--border);
    position: sticky; top: 0; background: #EBF0F5;
  }}
  td {{
    padding: 9px 14px; font-size: 13px; border-bottom: 1px solid var(--border);
    vertical-align: top; max-width: 320px; word-break: break-word;
  }}
  tr.row-match {{ background: #FAFFFE; }}
  tr.row-mismatch {{ background: #FFFDF8; }}
  tr:hover {{ background: #F4F8FF; }}
  .val-cell {{ font-family: monospace; font-size: 12px; color: #333; }}

  /* ── Badges ── */
  .badge {{
    display: inline-block; padding: 3px 10px; border-radius: 12px;
    font-size: 11px; font-weight: 700; white-space: nowrap;
  }}
  .badge-match    {{ background: var(--green-bg); color: var(--green-fg); }}
  .badge-mismatch {{ background: var(--red-bg); color: var(--red-fg); }}
  .badge-missing  {{ background: #F8E; color: #900; }}
  .badge-extra    {{ background: #EEF; color: #33C; }}

  /* ── Footer ── */
  .page-footer {{
    text-align: center; padding: 20px; color: var(--muted);
    font-size: 12px; border-top: 1px solid var(--border); background: white;
  }}
</style>
</head>
<body>

<div class="topbar">
  <div>
    <div class="h1" style="font-size:22px;font-weight:700;">📄 PDF VALIDATION REPORT</div>
    <div class="subtitle">Document comparison analysis — {datetime.now().strftime("%d %b %Y %H:%M")}</div>
  </div>
  <div class="badge-result {'badge-pass' if not mismatched else 'badge-fail'}">
    {'✅ PASSED' if not mismatched else '❌ FAILED'}
  </div>
</div>

<div class="meta-bar">
  <div class="meta-item"><span>Reference PDF:</span> {esc(exp_pdf)}</div>
  <div class="meta-item"><span>Actual PDF:</span> {esc(act_pdf)}</div>
  <div class="meta-item"><span>Total Items:</span> {total}</div>
</div>

<div class="progress-bar">
  <div class="progress-label">
    <span>Match Rate</span>
    <span class="pct">{pct}%</span>
  </div>
  <div class="progress-track"><div class="progress-fill"></div></div>
  <div class="progress-counts">
    ✅ {len(matched)} matched &nbsp;·&nbsp; ❌ {len(mismatched)} mismatched &nbsp;·&nbsp; {total} total
  </div>
</div>

<div class="cards-section">
  <h2>Comparison Summary</h2>
  <div class="cards-grid">{cards}</div>
</div>

<div class="tabs-bar">
  <button class="tab-btn active" onclick="filterTab('all')">All Sections</button>
  <button class="tab-btn" onclick="filterTab('header')">Headers</button>
  <button class="tab-btn" onclick="filterTab('footer')">Footers</button>
  <button class="tab-btn" onclick="filterTab('row')">Data Rows</button>
  <button class="tab-btn" onclick="filterTab('column')">Columns</button>
  <button class="tab-btn" onclick="filterTab('field')">Field-wise</button>
  <button class="tab-btn" onclick="filterTab('employee')">Employee-wise</button>
  <button class="tab-btn" onclick="filterTab('mismatch-only')">Mismatches Only</button>
</div>

<div class="sections-container" id="sections-container">
{sections_html}
</div>

<div class="page-footer">
  Generated by PDF Document Validation Tool &nbsp;|&nbsp; {datetime.now().strftime("%Y-%m-%d %H:%M")}
</div>

<script>
const allSections = document.querySelectorAll('.section-card');

function filterTab(tab) {{
  document.querySelectorAll('.tab-btn').forEach(b => b.classList.remove('active'));
  event.target.classList.add('active');

  allSections.forEach(card => {{
    const secId = card.id.replace('sec-', '');
    if (tab === 'all') {{
      card.classList.add('active');
    }} else if (tab === 'mismatch-only') {{
      const hasMismatch = card.querySelector('.row-mismatch') !== null;
      card.classList.toggle('active', hasMismatch);
    }} else {{
      card.classList.toggle('active', secId === tab);
    }}
  }});
}}

function showSection(sec) {{
  allSections.forEach(card => {{
    card.classList.toggle('active', card.id === 'sec-' + sec);
  }});
  document.getElementById('sections-container').scrollIntoView({{behavior:'smooth'}});
  document.querySelectorAll('.tab-btn').forEach(b => b.classList.remove('active'));
}}

// Show all on load
document.addEventListener('DOMContentLoaded', () => {{
  allSections.forEach(c => c.classList.add('active'));
}});
</script>
</body>
</html>"""

    Path(html_path).write_text(html, encoding="utf-8")


# ══════════════════════════════════════════════════════════════════════════════
# JSON report
# ══════════════════════════════════════════════════════════════════════════════

def write_json_report(report_path, exp_pdf, act_pdf, diffs):
    payload = {
        "expected_pdf": str(exp_pdf),
        "actual_pdf":   str(act_pdf),
        "passed":       not any(not d.is_match for d in diffs),
        "total":        len(diffs),
        "matched":      sum(1 for d in diffs if d.is_match),
        "mismatched":   sum(1 for d in diffs if not d.is_match),
        "differences":  [asdict(d) for d in diffs],
    }
    Path(report_path).write_text(json.dumps(payload, indent=2), encoding="utf-8")


# ══════════════════════════════════════════════════════════════════════════════
# Console helpers
# ══════════════════════════════════════════════════════════════════════════════

def print_differences(diffs, limit=None):
    if not diffs:
        print("Validation passed. Both PDF documents match.")
        return
    mis = [d for d in diffs if not d.is_match]
    print(f"Validation: {len(diffs)} items | {sum(1 for d in diffs if d.is_match)} matched | {len(mis)} mismatched")
    visible = mis[:limit] if limit else mis
    for d in visible:
        print("-" * 80)
        print(f"Section : {d.section}")
        print(f"Page    : {d.page}")
        print(f"Location: {d.location}")
        print(f"Expected: {d.expected}")
        print(f"Actual  : {d.actual}")
    if limit and len(mis) > limit:
        print(f"\nOnly first {limit} mismatches shown.")


def build_result_message(diffs, limit=10):
    mis = [d for d in diffs if not d.is_match]
    mat = [d for d in diffs if d.is_match]
    if not mis:
        return "✅ Validation passed. Both PDFs match."
    lines = [
        f"❌ Validation failed.",
        f"   Total: {len(diffs)} | Matched: {len(mat)} | Mismatched: {len(mis)}",
        "",
    ]
    for d in mis[:limit]:
        lines += [
            f"Section : {d.section}",
            f"Page    : {d.page}",
            f"Location: {d.location}",
            f"Expected: {d.expected}",
            f"Actual  : {d.actual}",
            "-" * 50,
        ]
    if len(mis) > limit:
        lines.append(f"(Only first {limit} mismatches shown.)")
    return "\n".join(lines)


def validate_pdfs(exp_pdf, act_pdf,
                  check_headers=True, check_footers=True,
                  check_data=True, check_fields=True,
                  check_employees=True):
    exp_data = extract_pdf_data(Path(exp_pdf))
    act_data = extract_pdf_data(Path(act_pdf))
    return compare_pdf_data(exp_data, act_data,
                            check_headers=check_headers,
                            check_footers=check_footers,
                            check_data=check_data,
                            check_fields=check_fields,
                            check_employees=check_employees)


def validate_pdfs_via_excel(exp_pdf, act_pdf,
                             check_headers=True, check_footers=True,
                             check_data=True, check_fields=True,
                             check_employees=True,
                             status_cb=None):
    """
    Two-step workflow:
      1. Convert each PDF to a structured intermediate Excel file.
      2. Read those Excel files and compare them.
    Returns (diffs, exp_excel_path, act_excel_path).
    status_cb(msg) is called with progress strings if provided.
    """
    def _status(msg):
        if status_cb:
            status_cb(msg)

    exp_path = Path(exp_pdf)
    act_path = Path(act_pdf)
    exp_xl = str(exp_path.with_name(exp_path.stem + "_extracted.xlsx"))
    act_xl = str(act_path.with_name(act_path.stem + "_extracted.xlsx"))

    _status(f"Step 1/3 — Converting reference PDF to Excel: {exp_xl}")
    pdf_to_excel_intermediate(exp_pdf, exp_xl)

    _status(f"Step 2/3 — Converting actual PDF to Excel: {act_xl}")
    pdf_to_excel_intermediate(act_pdf, act_xl)

    _status("Step 3/3 — Comparing extracted Excel data …")
    exp_data = _read_excel_intermediate(exp_xl)
    act_data = _read_excel_intermediate(act_xl)

    diffs = compare_pdf_data(exp_data, act_data,
                             check_headers=check_headers,
                             check_footers=check_footers,
                             check_data=check_data,
                             check_fields=check_fields,
                             check_employees=check_employees)
    _status("Done.")
    return diffs, exp_xl, act_xl


# ══════════════════════════════════════════════════════════════════════════════
# GUI
# ══════════════════════════════════════════════════════════════════════════════

_FILTER_FLAGS = {
    "Full Report":   dict(check_headers=True,  check_footers=True,  check_data=True,  check_fields=True,  check_employees=True),
    "Headers":       dict(check_headers=True,  check_footers=False, check_data=False, check_fields=False, check_employees=False),
    "Footers":       dict(check_headers=False, check_footers=True,  check_data=False, check_fields=False, check_employees=False),
    "Data":          dict(check_headers=False, check_footers=False, check_data=True,  check_fields=False, check_employees=False),
    "Field-wise":    dict(check_headers=False, check_footers=False, check_data=False, check_fields=True,  check_employees=False),
    "Employee-wise": dict(check_headers=False, check_footers=False, check_data=False, check_fields=False, check_employees=True),
}
_FILTER_MODE_MAP = {
    "Full Report": "full", "Headers": "headers", "Footers": "footers",
    "Data": "data", "Field-wise": "fields", "Employee-wise": "employees",
}


def browse_pdf(var):
    f = filedialog.askopenfilename(
        title="Select PDF file",
        initialdir=DEFAULT_BROWSE_PATH,
        filetypes=[("PDF files", "*.pdf"), ("All files", "*.*")],
    )
    if f:
        var.set(f)


def _upd(lbl, msg):
    lbl.config(text=msg)
    lbl.update_idletasks()


def run_gui_convert_and_compare(exp_pdf_var, act_pdf_var, filter_var, status_lbl):
    """
    Single-button handler:
      1. Ask where to save Reference Excel → convert + save.
      2. Ask where to save Actual Excel    → convert + save.
      3. Compare the two Excel files.
      4. Ask where to save the comparison report → save + open.
    PDFs are only read during conversion (steps 1-2);
    the comparison (step 3) reads only the saved Excel files.
    """
    exp_pdf = exp_pdf_var.get().strip()
    act_pdf = act_pdf_var.get().strip()

    if not exp_pdf or not act_pdf:
        messagebox.showwarning("Missing PDFs", "Please select both PDF files.")
        return
    for lbl, path in [("Reference PDF", exp_pdf), ("Actual PDF", act_pdf)]:
        if not Path(path).exists():
            messagebox.showerror("File not found", f"{lbl} not found:\n{path}")
            return

    # ── Step 1: Save location for Reference Excel ─────────────────────────────
    exp_p = Path(exp_pdf)
    _upd(status_lbl, "Choose where to save the Reference (Expected) Excel file …")
    exp_xl = filedialog.asksaveasfilename(
        title="Save Reference (Expected) Excel",
        initialdir=str(exp_p.parent),
        initialfile=exp_p.stem + "_extracted.xlsx",
        defaultextension=".xlsx",
        filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")],
    )
    if not exp_xl:
        _upd(status_lbl, "Cancelled.")
        return

    # ── Step 2: Save location for Actual Excel ────────────────────────────────
    act_p = Path(act_pdf)
    _upd(status_lbl, "Choose where to save the Actual Excel file …")
    act_xl = filedialog.asksaveasfilename(
        title="Save Actual Excel",
        initialdir=str(act_p.parent),
        initialfile=act_p.stem + "_extracted.xlsx",
        defaultextension=".xlsx",
        filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")],
    )
    if not act_xl:
        _upd(status_lbl, "Cancelled.")
        return

    # ── Convert both PDFs → Excel ─────────────────────────────────────────────
    try:
        _upd(status_lbl, "Converting Reference PDF → Excel …")
        pdf_to_excel_intermediate(exp_pdf, exp_xl)

        _upd(status_lbl, "Converting Actual PDF → Excel …")
        pdf_to_excel_intermediate(act_pdf, act_xl)
    except Exception as exc:
        _upd(status_lbl, "Error during PDF conversion.")
        messagebox.showerror("Conversion error", f"{type(exc).__name__}: {exc}")
        return

    messagebox.showinfo(
        "Excel Files Saved",
        f"Both extracted Excel files saved:\n\n"
        f"  Reference : {exp_xl}\n"
        f"  Actual    : {act_xl}\n\n"
        f"You can open these files to review the extracted data.\n"
        f"Proceeding to compare …",
    )

    # ── Compare Excel files (PDFs not re-read from this point) ────────────────
    try:
        _upd(status_lbl, "Reading Reference Excel …")
        exp_data = _read_excel_intermediate(exp_xl)

        _upd(status_lbl, "Reading Actual Excel …")
        act_data = _read_excel_intermediate(act_xl)

        _upd(status_lbl, "Comparing …")
        flags = _FILTER_FLAGS.get(filter_var.get(), _FILTER_FLAGS["Full Report"])
        diffs = compare_pdf_data(exp_data, act_data, **flags)
    except Exception as exc:
        _upd(status_lbl, "Error during comparison.")
        messagebox.showerror("Comparison error", f"{type(exc).__name__}: {exc}")
        return

    _upd(status_lbl, "Comparison complete — choose where to save the report.")
    msg = build_result_message(diffs)
    if any(not d.is_match for d in diffs):
        messagebox.showwarning("Comparison Result", msg)
    else:
        messagebox.showinfo("Comparison Result", msg)

    # ── Save report ───────────────────────────────────────────────────────────
    report_path = filedialog.asksaveasfilename(
        title="Save Comparison Report",
        defaultextension=".xlsx",
        filetypes=[
            ("Excel report", "*.xlsx"),
            ("HTML report",  "*.html"),
            ("JSON report",  "*.json"),
            ("All files",    "*.*"),
        ],
    )
    if not report_path:
        _upd(status_lbl, "Report not saved.")
        return

    excel_mode = _FILTER_MODE_MAP.get(filter_var.get(), "full")
    try:
        _upd(status_lbl, "Saving report …")
        if report_path.lower().endswith(".json"):
            write_json_report(report_path, exp_pdf, act_pdf, diffs)
        elif report_path.lower().endswith(".html"):
            write_html_report(report_path, exp_pdf, act_pdf, diffs)
            webbrowser.open(f"file://{Path(report_path).resolve()}")
        else:
            write_excel_report(report_path, exp_pdf, act_pdf, diffs,
                               filter_mode=excel_mode)
            html_path = str(Path(report_path).with_suffix(".html"))
            write_html_report(html_path, exp_pdf, act_pdf, diffs)
            webbrowser.open(f"file://{Path(html_path).resolve()}")
    except Exception as exc:
        _upd(status_lbl, "Error saving report.")
        messagebox.showerror("Save error", f"{type(exc).__name__}: {exc}")
        return

    _upd(status_lbl, f"Done — report saved: {report_path}")
    messagebox.showinfo("Report Saved", f"Report saved:\n{report_path}")


def open_gui():
    root = Tk()
    root.title("PDF Document Validation Tool")
    root.geometry("860x295")
    root.resizable(False, False)
    root.configure(bg="#F0F3F7")

    # ── Header ────────────────────────────────────────────────────────────────
    hdr = Frame(root, bg="#1A5276", pady=10)
    hdr.pack(fill="x")
    Label(hdr,
          text="📄  PDF Document Validation Tool",
          bg="#1A5276", fg="white",
          font=("Segoe UI", 13, "bold")).pack(side="left", padx=20)

    # ── Content ───────────────────────────────────────────────────────────────
    ct = Frame(root, bg="#F0F3F7", padx=20, pady=12)
    ct.pack(fill="both", expand=True)

    exp_pdf_var = StringVar()
    act_pdf_var = StringVar()
    filter_var  = StringVar(value="Full Report")
    _slbl       = []          # holds status_lbl reference for button lambda

    ENTRY_W = 68

    # PDF file selectors
    for ri, (lbl, var) in enumerate([
        ("Reference PDF (Expected):", exp_pdf_var),
        ("Actual PDF (Being Tested):", act_pdf_var),
    ]):
        Label(ct, text=lbl, bg="#F0F3F7", font=("Segoe UI", 10, "bold"),
              width=26, anchor="w").grid(row=ri, column=0, padx=6, pady=7, sticky="w")
        Entry(ct, textvariable=var, width=ENTRY_W,
              font=("Segoe UI", 10)).grid(row=ri, column=1, padx=6, pady=7)
        Button(ct, text="Browse…", bg="#2471A3", fg="white", relief="flat",
               font=("Segoe UI", 9), width=10,
               command=lambda v=var: browse_pdf(v)
               ).grid(row=ri, column=2, padx=6, pady=7)

    # Comparison filter
    Label(ct, text="Comparison Filter:", bg="#F0F3F7",
          font=("Segoe UI", 10, "bold")).grid(row=2, column=0, padx=6, pady=5, sticky="w")
    ff = Frame(ct, bg="#F0F3F7")
    ff.grid(row=2, column=1, columnspan=2, sticky="w", pady=5)
    for fopt in ["Full Report", "Headers", "Footers", "Data", "Field-wise", "Employee-wise"]:
        tk.Radiobutton(ff, text=fopt, variable=filter_var, value=fopt,
                       bg="#F0F3F7", font=("Segoe UI", 9),
                       activebackground="#D6EAF8").pack(side="left", padx=5)

    # Single action button
    Button(ct,
           text="  ▶  Convert PDFs to Excel & Compare  ",
           bg="#1A5276", fg="white", relief="flat",
           font=("Segoe UI", 11, "bold"), padx=14, pady=7,
           command=lambda: run_gui_convert_and_compare(
               exp_pdf_var, act_pdf_var, filter_var, _slbl[0]
           )).grid(row=3, column=0, columnspan=3, pady=10)

    # Status bar
    status_lbl = Label(ct,
                       text="Ready — select both PDF files and click Convert & Compare.",
                       bg="#EBF5FB", fg="#1A5276",
                       font=("Segoe UI", 9, "italic"),
                       anchor="w", relief="groove", padx=10, pady=4)
    status_lbl.grid(row=4, column=0, columnspan=3, sticky="ew")
    _slbl.append(status_lbl)

    # ── Footer ────────────────────────────────────────────────────────────────
    ftr = Frame(root, bg="#2C3E50", pady=5)
    ftr.pack(fill="x", side="bottom")
    Label(ftr,
          text="Converts PDFs to Excel (you choose save location) → "
               "Compares Excel data → Saves comparison report",
          bg="#2C3E50", fg="#BDC3C7",
          font=("Segoe UI", 9)).pack()

    root.mainloop()


# ══════════════════════════════════════════════════════════════════════════════
# CLI entry point
# ══════════════════════════════════════════════════════════════════════════════

def parse_args():
    p = argparse.ArgumentParser(
        description="Validate two PDF documents — converts to Excel first, then compares.")
    p.add_argument("expected_pdf", nargs="?")
    p.add_argument("actual_pdf",   nargs="?")
    p.add_argument("--report",     help="JSON report path")
    p.add_argument("--excel",      help="Excel (.xlsx) comparison report path")
    p.add_argument("--html",       help="HTML comparison report path")
    p.add_argument("--filter",     choices=["full","headers","footers","data","fields","employees"],
                   default="full")
    p.add_argument("--limit",      type=int, default=50)
    p.add_argument("--direct",     action="store_true",
                   help="Skip intermediate Excel conversion and compare PDFs directly.")
    # Web-server CLI modes
    p.add_argument("--convert",    metavar="PDF",
                   help="Convert a single PDF to Excel and write to --out path.")
    p.add_argument("--ref",        metavar="PDF",
                   help="Reference PDF for web-server comparison mode.")
    p.add_argument("--actual",     metavar="PDF",
                   help="Actual PDF for web-server comparison mode.")
    p.add_argument("--out",        metavar="XLSX",
                   help="Output Excel path for --convert or --ref/--actual modes.")
    return p.parse_args()


def main():
    args = parse_args()

    # ── Web-server convert mode: python "Doc Validation.py" --convert x.pdf --out y.xlsx
    if args.convert:
        out = args.out or str(Path(args.convert).with_suffix(".xlsx"))
        try:
            pdf_to_excel_intermediate(args.convert, out)
            print(f"Converted: {out}")
        except Exception as exc:
            print(f"Convert error: {exc}", file=sys.stderr)
            return 2
        return 0

    # ── Web-server compare mode: python "Doc Validation.py" --ref r.pdf --actual a.pdf --out report.xlsx
    if args.ref or args.actual:
        if not args.ref or not args.actual:
            print("Provide both --ref and --actual.", file=sys.stderr)
            return 2
        out = args.out or "Validation_Report.xlsx"
        try:
            diffs, _, _ = validate_pdfs_via_excel(
                args.ref, args.actual,
                check_headers=True, check_footers=True, check_data=True,
                check_fields=True, check_employees=True,
                status_cb=lambda msg: print(f"  {msg}")
            )
            write_excel_report(out, args.ref, args.actual, diffs, filter_mode="full")
            print(f"Report written: {out}")
        except Exception as exc:
            print(f"Compare error: {exc}", file=sys.stderr)
            return 2
        return 0

    # ── Interactive / CLI mode (original behaviour) ───────────────────────────
    if not args.expected_pdf and not args.actual_pdf:
        if HAS_TK:
            open_gui()
        else:
            print("Tkinter not available. Provide PDF paths as arguments.")
        return 0

    if not args.expected_pdf or not args.actual_pdf:
        print("Provide both PDF files, or neither to open the GUI.")
        return 2

    filter_flags = {
        "full":      dict(check_headers=True, check_footers=True, check_data=True, check_fields=True, check_employees=True),
        "headers":   dict(check_headers=True, check_footers=False, check_data=False, check_fields=False, check_employees=False),
        "footers":   dict(check_headers=False, check_footers=True, check_data=False, check_fields=False, check_employees=False),
        "data":      dict(check_headers=False, check_footers=False, check_data=True, check_fields=False, check_employees=False),
        "fields":    dict(check_headers=False, check_footers=False, check_data=False, check_fields=True, check_employees=False),
        "employees": dict(check_headers=False, check_footers=False, check_data=False, check_fields=False, check_employees=True),
    }
    flags = filter_flags.get(args.filter, filter_flags["full"])

    try:
        if args.direct:
            diffs = validate_pdfs(args.expected_pdf, args.actual_pdf, **flags)
            exp_xl = act_xl = None
        else:
            diffs, exp_xl, act_xl = validate_pdfs_via_excel(
                args.expected_pdf, args.actual_pdf, **flags,
                status_cb=lambda msg: print(f"  {msg}")
            )
            print(f"\nIntermediate Excel files:")
            print(f"  Reference : {exp_xl}")
            print(f"  Actual    : {act_xl}")
    except Exception as exc:
        print(f"Validation error: {type(exc).__name__}: {exc}")
        return 2

    print()
    print_differences(diffs, limit=args.limit or None)

    if args.report:
        write_json_report(args.report, args.expected_pdf, args.actual_pdf, diffs)
        print(f"JSON report written: {args.report}")

    if args.excel:
        write_excel_report(args.excel, args.expected_pdf, args.actual_pdf,
                           diffs, filter_mode=args.filter)
        print(f"Excel report written: {args.excel}")

    if args.html:
        write_html_report(args.html, args.expected_pdf, args.actual_pdf, diffs)
        print(f"HTML report written: {args.html}")

    return 1 if any(not d.is_match for d in diffs) else 0


if __name__ == "__main__":
    sys.exit(main())
