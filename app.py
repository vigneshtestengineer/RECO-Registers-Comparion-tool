"""
Flask web server for the PDF Document Validation Tool.
  POST /upload   — save an uploaded PDF, return its server id
  POST /compare  — convert both PDFs to Excel, compare with pandas, return report

Comparison strategy (value-availability, not positional):
  For each column in the converted Excel, collect the full set of non-empty values
  from both Reference and Actual.  A Reference value is "Matched" if it appears
  anywhere in the same Actual column, regardless of which row it sits on.
"""

import os
import re
import sys
import uuid
import tempfile
import threading
import webbrowser
from difflib import SequenceMatcher
from pathlib import Path

__version__ = "1.2"

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

import io

from flask import Flask, request, jsonify, send_file, send_from_directory
from flask_cors import CORS

# ── paths — handle both normal Python and PyInstaller frozen exe ───────────────
if getattr(sys, 'frozen', False):
    _BUNDLE_DIR = Path(sys._MEIPASS)
else:
    _BUNDLE_DIR = Path(__file__).parent

# ── import the converter ───────────────────────────────────────────────────────
sys.path.insert(0, str(_BUNDLE_DIR))
import doc_validation as _dv
pdf_to_excel_intermediate = _dv.pdf_to_excel_intermediate

# ── colours ────────────────────────────────────────────────────────────────────
_GREEN_FILL  = PatternFill("solid", fgColor="D5F5E3")
_RED_FILL    = PatternFill("solid", fgColor="FADBD8")
_ORANGE_FILL = PatternFill("solid", fgColor="FDEBD0")
_BLUE_FILL   = PatternFill("solid", fgColor="D6EAF8")
_HEADER_FILL = PatternFill("solid", fgColor="1A5276")
_GREY_FILL   = PatternFill("solid", fgColor="F2F3F4")

_WHITE_FONT  = Font(bold=True, color="FFFFFF", size=11)
_BOLD_FONT   = Font(bold=True, size=10)
_NORM_FONT   = Font(size=10)
_RED_FONT    = Font(bold=True, color="C0392B", size=10)
_GREEN_FONT  = Font(bold=True, color="1E8449", size=10)

_CENTER  = Alignment(horizontal="center", vertical="center", wrap_text=True)
_LEFT    = Alignment(horizontal="left",   vertical="center", wrap_text=True)

_THIN = Side(style="thin", color="BDC3C7")
_BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)

app = Flask(__name__, static_folder="static", static_url_path="/static")
CORS(app)   # allow requests from VS Code Live Server (port 5500) to Flask (port 5000)

# In-memory result store: uid → {validation, ref, actual} paths
_results: dict = {}


# ══════════════════════════════════════════════════════════════════════════════
# Helpers
# ══════════════════════════════════════════════════════════════════════════════

def _norm(val) -> str:
    """Normalise a cell value to a comparable string."""
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return ""
    return " ".join(str(val).replace("\xa0", " ").split()).strip()


def _allowed(filename: str) -> bool:
    return Path(filename).suffix.lower() == ".pdf"


# In-memory upload store: upload_id → raw PDF bytes (never written to disk)
_uploads: dict = {}


def _is_password_protected(pdf_bytes: bytes) -> bool:
    """Return True if the PDF requires a password to open."""
    try:
        # Explicit import of the pdfminer exception so we catch it directly
        from pdfminer.pdfdocument import PDFPasswordIncorrect
    except ImportError:
        PDFPasswordIncorrect = None

    try:
        import pdfplumber
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            _ = len(pdf.pages)   # triggers decryption check
        return False
    except Exception as exc:
        if PDFPasswordIncorrect and isinstance(exc, PDFPasswordIncorrect):
            return True
        name = type(exc).__name__
        msg  = str(exc).lower()
        return ('password' in msg or 'encrypt' in msg or
                'Password' in name or 'Encrypt' in name)


def _set_col_widths(ws):
    for col in ws.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            try:
                val = str(cell.value or "")
                max_len = max(max_len, len(val))
            except Exception:
                pass
        ws.column_dimensions[col_letter].width = min(max(max_len + 4, 12), 60)


# ══════════════════════════════════════════════════════════════════════════════
# Pandas comparison  (value-availability, not positional)
# ══════════════════════════════════════════════════════════════════════════════

def _clean_df(df: pd.DataFrame) -> pd.DataFrame:
    """Normalise all cell values: strip whitespace, collapse runs."""
    if df is None or df.empty:
        return pd.DataFrame()
    return df.fillna("").apply(
        lambda col: col.map(lambda x: " ".join(str(x).replace("\xa0", " ").split()))
    )


def _col_value_map(df: pd.DataFrame, col_idx: int) -> dict:
    """Return {value: first_row_number (1-based)} for non-empty values in df column col_idx."""
    if df.empty or col_idx >= df.shape[1]:
        return {}
    result = {}
    for ri, v in enumerate(df.iloc[:, col_idx].tolist()):
        if v and v not in result:
            result[v] = ri + 1
    return result


def _key(val: str) -> str:
    """Aggressively normalise a value for fuzzy comparison.
    Also maps visually confusable characters that PDF fonts encode differently:
      l (ell) ↔ I (eye),  0 (zero) ↔ o (oh),  1 ↔ i
    So 'SI No.' and 'Sl.No' both become 'sino'.
    """
    s = re.sub(r'[^a-z0-9]', '', val.lower())
    s = s.replace('l', 'i')   # lowercase l  ↔  uppercase I
    s = s.replace('0', 'o')   # digit zero   ↔  letter o
    return s


def _norm_kw(val: str) -> str:
    """Normalize for keyword matching: lowercase, keep only alphanumeric chars.
    Ignores case, spaces, and special characters (., _, -, /, (, ), etc.)
    so 'Emp.Code', 'Emp Code', 'EMP_CODE' all normalize to 'empcode'.
    """
    return re.sub(r'[^a-z0-9]', '', val.lower())


def _fuzzy_match(ref_val: str, act_val: str) -> bool:
    """Return True if two values should be considered the same."""
    if ref_val == act_val:
        return True
    rk, ak = _key(ref_val), _key(act_val)
    if rk == ak:
        return True
    # Allow up to ~20% character difference (handles I vs l, O vs 0, etc.)
    if rk and ak:
        return SequenceMatcher(None, rk, ak).ratio() >= 0.82
    return False


def _best_fuzzy_match(ref_val: str, act_list: list) -> str | None:
    """Return the best matching actual value for ref_val, or None."""
    best_val, best_ratio = None, 0.0
    rk = _key(ref_val)
    for av in act_list:
        if _fuzzy_match(ref_val, av):
            ratio = SequenceMatcher(None, rk, _key(av)).ratio()
            if ratio > best_ratio:
                best_val, best_ratio = av, ratio
    return best_val


# Values too common/trivial to use for cross-column fallback matching
_COMMON_VALUES = frozenset([
    '0', '0.00', '0.0', '-', 'nil', 'none', '', 'na', 'n/a',
    '1', '2', '3', '4', '5', '6', '7', '8', '9',
])


def _is_common(v: str) -> bool:
    """Return True for values too frequent across columns to reliably cross-match."""
    s = v.strip().lower()
    if s in _COMMON_VALUES:
        return True
    # Pure zero patterns: 0, 0.0, 0.00, 00, 000.00 etc.
    if re.match(r'^0+\.?0*$', s):
        return True
    # Very short purely numeric strings (single/double digit)
    if re.match(r'^\d{1,2}$', s):
        return True
    return False


def _get_col_headers(sheets: dict) -> dict:
    """Return {col_idx: header_name} by scanning the reference sheets for the
    employee table header row (which contains column names like Emp Code, Name, etc.)."""
    for df in sheets.values():
        df = _clean_df(df)
        if df.empty:
            continue
        hdrs = _find_all_emp_headers(df)
        if hdrs:
            _, _, _, col_names = hdrs[0]
            return {i: name for i, name in enumerate(col_names) if name}
    return {}


def _write_report_row(ws, row_num: int, col_label: str, ref_row: str, act_row: str,
                      hdr_name: str, ref_val: str, act_val: str, status: str):
    """Write one data row into a comparison sheet with colour coding.
    Columns: Column | Ref File Row | Act File Row | Header Name | Reference Value | Actual Value | Status
    """
    fill_map = {"Match": _GREEN_FILL, "Missing": _RED_FILL, "Extra": _ORANGE_FILL}
    font_map = {
        "Match":   _GREEN_FONT,
        "Missing": _RED_FONT,
        "Extra":   Font(bold=True, color="D35400", size=10),
    }
    fill = fill_map.get(status, _GREY_FILL)
    font = font_map.get(status, _NORM_FONT)

    values = [col_label, ref_row, act_row, hdr_name, ref_val, act_val, status]
    for ci, val in enumerate(values, 1):
        c = ws.cell(row=row_num, column=ci, value=val or None)
        c.fill          = fill
        c.border        = _BORDER
        c.alignment     = _CENTER if ci in (1, 2, 3, 7) else _LEFT
        c.number_format = "@"
        c.font          = font if ci == 7 else _NORM_FONT
    ws.row_dimensions[row_num].height = 18


def _is_total_row(row_values: list) -> bool:
    """Return True if any cell in the row starts with 'total' (case-insensitive)."""
    for v in row_values:
        s = str(v).strip().lower()
        if s and s not in ('nan', 'none') and s.startswith('total'):
            return True
    return False


def _extract_total_rows(df: pd.DataFrame) -> list:
    """Return [(row_num_1based, pd.Series)] for every Total/summary row."""
    rows = []
    for ri in range(len(df)):
        row = df.iloc[ri]
        if _is_total_row([str(v) for v in row.tolist()]):
            rows.append((ri + 1, row))
    return rows


def _merge_all_sheets(sheets: dict) -> dict:
    """
    Merge every sheet's DataFrame into one combined pool per column index.
    Returns {col_index: {value: first_row_number}} across ALL pages.
    Total/summary rows are excluded so they don't pollute per-column comparisons.
    """
    from collections import defaultdict
    pool = defaultdict(dict)
    for df in sheets.values():
        df = _clean_df(df)
        if df.empty:
            continue
        for c in range(df.shape[1]):
            for ri, v in enumerate(df.iloc[:, c].tolist()):
                if not v:
                    continue
                row_vals = [str(x) for x in df.iloc[ri].tolist()]
                if _is_total_row(row_vals):
                    continue  # skip total rows from main column pool
                if v not in pool[c]:
                    pool[c][v] = ri + 1
    return pool


def _write_total_section_emp(ws, erow: int,
                              ref_total_rows: list, act_total_rows: list,
                              col_names: list, max_c: int) -> int:
    """Append a Total Row Comparison section to the Employee wise sheet (8-col format)."""
    if not ref_total_rows and not act_total_rows:
        return erow
    N = 8
    erow += 1
    _write_band(ws, erow, "  Total Row Comparison", N, "117A65")
    erow += 1
    hdrs = ["Emp Code", "Emp Name", "Excel Row", "Column", "Header Name",
            "Reference Value", "Actual Value", "Status"]
    for ci, h in enumerate(hdrs, 1):
        c = ws.cell(row=erow, column=ci, value=h)
        c.fill = _HEADER_FILL; c.font = _WHITE_FONT
        c.alignment = _CENTER; c.border = _BORDER
    ws.row_dimensions[erow].height = 20
    erow += 1

    n_pairs = max(len(ref_total_rows), len(act_total_rows))
    for i in range(n_pairs):
        ref_row_num, ref_series = ref_total_rows[i] if i < len(ref_total_rows) else (None, None)
        act_row_num, act_series = act_total_rows[i] if i < len(act_total_rows) else (None, None)
        for ci in range(max_c):
            col_name = col_names[ci] if ci < len(col_names) else f"Col {ci+1}"
            rv = _cell(ref_series.iloc[ci]) if ref_series is not None and ci < len(ref_series) else ''
            av = _cell(act_series.iloc[ci]) if act_series is not None and ci < len(act_series) else ''
            if not rv and not av:
                continue
            if not rv:
                status, fill, sfont = "Extra",    _ORANGE_FILL, Font(bold=True, color="D35400", size=10)
            elif not av:
                status, fill, sfont = "Missing",  _RED_FILL,    _RED_FONT
            elif _fuzzy_match(rv, av):
                status, fill, sfont = "Match",    _GREEN_FILL,  _GREEN_FONT
            else:
                status, fill, sfont = "Mismatch", _RED_FILL,    _RED_FONT
            ref_row_str = f"Row {ref_row_num}" if ref_row_num else ""
            row_vals = ["Total", "", ref_row_str, f"Col {ci+1}", col_name,
                        rv or "— not found —", av or "— not found —", status]
            for col_i, val in enumerate(row_vals, 1):
                c = ws.cell(row=erow, column=col_i, value=val)
                c.fill = fill; c.border = _BORDER; c.number_format = "@"
                c.alignment = _CENTER if col_i in (3, 4, 8) else _LEFT
                c.font = sfont if col_i == 8 else _NORM_FONT
            ws.row_dimensions[erow].height = 18
            erow += 1
    return erow


def _write_total_section_comparison(ws, erow: int,
                                     ref_total_rows: list, act_total_rows: list,
                                     col_names_list: list, max_cols: int) -> int:
    """Append a Total Row Comparison section to the Comparison sheet (7-col format)."""
    if not ref_total_rows and not act_total_rows:
        return erow
    N = 7
    erow += 1
    _write_band(ws, erow, "  Total Row Comparison", N, "117A65")
    erow += 1
    hdrs = ["Column", "Ref File Row", "Act File Row", "Header Name",
            "Reference Value", "Actual Value", "Status"]
    for ci, h in enumerate(hdrs, 1):
        c = ws.cell(row=erow, column=ci, value=h)
        c.fill = _HEADER_FILL; c.font = _WHITE_FONT
        c.alignment = _CENTER; c.border = _BORDER
    ws.row_dimensions[erow].height = 20
    erow += 1

    n_pairs = max(len(ref_total_rows), len(act_total_rows))
    for i in range(n_pairs):
        ref_row_num, ref_series = ref_total_rows[i] if i < len(ref_total_rows) else (None, None)
        act_row_num, act_series = act_total_rows[i] if i < len(act_total_rows) else (None, None)
        for ci in range(max_cols):
            col_name = col_names_list[ci] if ci < len(col_names_list) else f"Col {ci+1}"
            rv = _cell(ref_series.iloc[ci]) if ref_series is not None and ci < len(ref_series) else ''
            av = _cell(act_series.iloc[ci]) if act_series is not None and ci < len(act_series) else ''
            if not rv and not av:
                continue
            if not rv:
                status, fill, sfont = "Extra",    _ORANGE_FILL, Font(bold=True, color="D35400", size=10)
            elif not av:
                status, fill, sfont = "Missing",  _RED_FILL,    _RED_FONT
            elif _fuzzy_match(rv, av):
                status, fill, sfont = "Match",    _GREEN_FILL,  _GREEN_FONT
            else:
                status, fill, sfont = "Mismatch", _RED_FILL,    _RED_FONT
            ref_row_str = f"Row {ref_row_num}" if ref_row_num else ""
            act_row_str = f"Row {act_row_num}" if act_row_num else ""
            row_vals = [f"Col {ci+1}", ref_row_str, act_row_str, col_name,
                        rv, av or "— not found —", status]
            for col_i, val in enumerate(row_vals, 1):
                c = ws.cell(row=erow, column=col_i, value=val)
                c.fill = fill; c.border = _BORDER; c.number_format = "@"
                c.alignment = _CENTER if col_i in (1, 2, 3, 7) else _LEFT
                c.font = sfont if col_i == 7 else _NORM_FONT
            ws.row_dimensions[erow].height = 18
            erow += 1
    return erow


def compare_excel_files(ref_xl: str, act_xl: str, out_path: str):
    """
    Value-availability comparison across ALL pages combined:
      All sheets (pages) from both files are merged into one value pool per column.
      A Reference value is MATCHED if it appears in that column anywhere across
      all Actual pages — row order and page order are both irrelevant.
    Total/summary rows are extracted separately and shown in a dedicated section.
    """
    ref_sheets = pd.read_excel(ref_xl, sheet_name=None, header=None, dtype=str)
    act_sheets = pd.read_excel(act_xl, sheet_name=None, header=None, dtype=str)

    # Build concatenated DataFrames and extract total rows before column comparison
    ref_frames = [_clean_df(df) for df in ref_sheets.values() if df is not None and not df.empty]
    act_frames = [_clean_df(df) for df in act_sheets.values() if df is not None and not df.empty]
    ref_all = pd.concat(ref_frames, ignore_index=True) if ref_frames else pd.DataFrame()
    act_all = pd.concat(act_frames, ignore_index=True) if act_frames else pd.DataFrame()
    ref_total_rows = _extract_total_rows(ref_all)
    act_total_rows = _extract_total_rows(act_all)

    # Merge all pages into one pool per column (total rows filtered out inside)
    ref_pool = _merge_all_sheets(ref_sheets)   # {col_idx: {value: row_num}}
    act_pool = _merge_all_sheets(act_sheets)

    # Column header names from the reference (for display in Comparison sheet)
    col_headers = _get_col_headers(ref_sheets)  # {col_idx: header_name}

    max_cols = max(
        (max(ref_pool.keys()) + 1) if ref_pool else 0,
        (max(act_pool.keys()) + 1) if act_pool else 0,
    )
    # Track the highest column index that actually exists in actual
    max_act_col = (max(act_pool.keys()) + 1) if act_pool else 0

    wb = Workbook()
    wb.remove(wb.active)

    # ── Comparison sheet ──────────────────────────────────────────────────────
    ws = wb.create_sheet(title="Comparison")

    for ci, hdr in enumerate(["Column", "Ref File Row", "Act File Row", "Header Name", "Reference Value", "Actual Value", "Status"], 1):
        cell = ws.cell(row=1, column=ci, value=hdr)
        cell.fill = _HEADER_FILL; cell.font = _WHITE_FONT
        cell.alignment = _CENTER; cell.border = _BORDER
    ws.row_dimensions[1].height = 24

    erow = 2
    matched = missing = extra = 0

    def _rn(row_str):
        """Return the integer inside 'Row N'; blank → large sentinel so it sorts last."""
        if row_str:
            m = re.search(r'\d+', row_str)
            if m:
                return int(m.group())
        return 10 ** 9

    for c in range(max_cols):
        col_label = f"Col {c + 1}"
        hdr_name  = col_headers.get(c, "")    # actual column header (e.g. "Emp Code")
        ref_map   = ref_pool.get(c, {})        # {value: row_num}
        act_map   = act_pool.get(c, {})
        ref_list  = sorted(ref_map.keys())
        act_list  = sorted(act_map.keys())

        matched_act = set()   # actual values already consumed by a ref match
        col_rows   = []       # collect (ref_row, act_row, hdr_name, ref_val, act_val, status)

        # ── Check every ref value against actual ──────────────────────────
        for rv in ref_list:
            ref_row_str = f"Row {ref_map[rv]}"
            best = None
            best_ratio = 0.0
            for av in act_list:
                if av in matched_act:
                    continue
                if _fuzzy_match(rv, av):
                    ratio = SequenceMatcher(None, _key(rv), _key(av)).ratio()
                    if ratio > best_ratio:
                        best, best_ratio = av, ratio

            if best is not None:
                matched_act.add(best)
                act_row_str = f"Row {act_map[best]}" if best in act_map else ""
                col_rows.append((ref_row_str, act_row_str, hdr_name, rv, best, "Match"))
                matched += 1
            else:
                # Cross-column fallback: when ref column is beyond actual's range,
                # search every actual column for this value (handles PDFs where one
                # file extracts more columns due to multi-row spanning cells).
                cross_av = None
                cross_act_c = None
                if c >= max_act_col and not _is_common(rv):
                    for act_c, act_c_pool in act_pool.items():
                        for av_candidate in act_c_pool.keys():
                            if _fuzzy_match(rv, av_candidate):
                                cross_av = av_candidate
                                cross_act_c = act_c
                                break
                        if cross_av is not None:
                            break
                if cross_av is not None:
                    col_rows.append((ref_row_str, f"(Act Col {cross_act_c + 1})",
                                     hdr_name, rv, cross_av, "Match"))
                    matched += 1
                else:
                    col_rows.append((ref_row_str, "", hdr_name, rv, "", "Missing"))
                    missing += 1

        # ── Actual values with no ref match → Extra ───────────────────────
        for av in act_list:
            if av not in matched_act:
                act_row_str = f"Row {act_map[av]}" if av in act_map else ""
                col_rows.append(("", act_row_str, hdr_name, "", av, "Extra"))
                extra += 1

        # ── Sort by Ref File Row asc, then Act File Row asc ───────────────
        col_rows.sort(key=lambda r: (_rn(r[0]), _rn(r[1])))

        for ref_row, act_row, h, rv, av, st in col_rows:
            _write_report_row(ws, erow, col_label, ref_row, act_row, h, rv, av, st)
            erow += 1

    _set_col_widths(ws)

    # ── Summary sheet ─────────────────────────────────────────────────────────
    ws_sum = wb.create_sheet(title="Summary", index=0)
    total  = matched + missing
    pct    = round(matched / total * 100, 1) if total else 0.0

    sum_hdrs = ["Total Values", "Matched", "Missing in Actual", "Extra in Actual", "Match %"]
    for ci, h in enumerate(sum_hdrs, 1):
        c = ws_sum.cell(row=1, column=ci, value=h)
        c.fill = _HEADER_FILL; c.font = _WHITE_FONT
        c.alignment = _CENTER; c.border = _BORDER
    ws_sum.row_dimensions[1].height = 24

    summary_vals = [total, matched, missing, extra, f"{pct}%"]
    for ci, val in enumerate(summary_vals, 1):
        c = ws_sum.cell(row=2, column=ci, value=val)
        c.alignment = _CENTER; c.border = _BORDER; c.font = _BOLD_FONT
        key = sum_hdrs[ci - 1]
        if key == "Match %":
            if pct == 100:
                c.fill = _GREEN_FILL; c.font = _GREEN_FONT
            elif pct >= 80:
                c.fill = _ORANGE_FILL
            else:
                c.fill = _RED_FILL; c.font = _RED_FONT
        elif key == "Missing in Actual" and missing > 0:
            c.fill = _RED_FILL; c.font = _RED_FONT
        elif key == "Matched":
            c.fill = _GREEN_FILL; c.font = _GREEN_FONT
        elif key == "Extra in Actual" and extra > 0:
            c.fill = _ORANGE_FILL
    ws_sum.row_dimensions[2].height = 22

    # ── Employee wise validation sheet ───────────────────────────────────────
    emp_sheet_built = _build_employee_wise_sheet(
        wb, ref_sheets, act_sheets, ref_total_rows, act_total_rows
    )

    # If no employee wise sheet was created, write Total section to Comparison sheet
    if not emp_sheet_built and (ref_total_rows or act_total_rows):
        col_names_list = [col_headers.get(i, f"Col {i+1}") for i in range(max_cols)]
        erow = _write_total_section_comparison(
            ws, erow, ref_total_rows, act_total_rows, col_names_list, max_cols
        )
        _set_col_widths(ws)

    _set_col_widths(ws_sum)
    wb.save(out_path)


# ══════════════════════════════════════════════════════════════════════════════
# Employee-wise validation
# ══════════════════════════════════════════════════════════════════════════════

# Employee column detection keywords — covers "Emp.Code", "Emp Code", etc.
_EMP_CODE_KW = ['emp.code', 'emp. code', 'employee code', 'emp code', 'empcode',
                'emp no', 'employee no', 'employee id', 'emp id',
                'staff code', 'worker code', 'empno',
                'sl. no. in employee register', 'sl no in employee register',
                'sl no. in employee register', 'sl.no.in employee register',
                'sl no in emp register', 'sl no. in emp register']
_EMP_NAME_KW = ['name of the employee', 'name of employee', 'employee name',
                'emp name', 'worker name', 'staff name', 'name']

# Pre-normalized versions used for robust header detection
_EMP_CODE_KW_N = [_norm_kw(k) for k in _EMP_CODE_KW]
_EMP_NAME_KW_N = [_norm_kw(k) for k in _EMP_NAME_KW]


def _find_all_emp_headers(df: pd.DataFrame):
    """
    Scan the ENTIRE dataframe for rows that look like an employee table header.
    Returns a list of (row_idx, code_col, name_col, col_names) for every match.
    This handles PDFs where the header row repeats on every page.

    For forms with multi-row headers (e.g. Form XXIII: group header "Wages Payable"
    spanning several columns + sub-header "Basic", "HRA", "Other Auth Ded", ...),
    the sub-header row immediately after is merged into col_names so each column
    gets its specific name rather than the group label.
    """
    headers = []
    for ri in range(len(df)):
        row_norm  = [_norm_kw(str(v)) for v in df.iloc[ri].tolist()]
        code_col  = next((ci for ci, v in enumerate(row_norm)
                          if any(kw in v for kw in _EMP_CODE_KW_N)), None)
        name_col  = next((ci for ci, v in enumerate(row_norm)
                          if any(kw in v for kw in _EMP_NAME_KW_N)), None)
        if code_col is not None or name_col is not None:
            col_names = [str(v).strip() for v in df.iloc[ri].tolist()]

            # Sub-header detection: check the next row for specific column labels.
            # A sub-header has no emp-code/name keywords, at least 2 non-empty cells,
            # and its first non-empty cell is not a pure serial number (data row).
            if ri + 1 < len(df):
                next_row = [str(v or '').strip() for v in df.iloc[ri + 1].tolist()]
                next_norm = [_norm_kw(v) for v in next_row]
                has_emp_kw = any(
                    any(kw in v for kw in _EMP_CODE_KW_N + _EMP_NAME_KW_N)
                    for v in next_norm if v
                )
                non_empty_next = [v for v in next_row if v]
                first_nz = non_empty_next[0] if non_empty_next else ''
                is_data_row = bool(re.match(r'^\d+$', first_nz) and int(first_nz) <= 9999)
                if not has_emp_kw and len(non_empty_next) >= 2 and not is_data_row:
                    # Supplement: where the group header is blank, fill from sub-header
                    for ci, sub_val in enumerate(next_row):
                        if not sub_val:
                            continue
                        if ci < len(col_names):
                            existing = col_names[ci]
                            if not existing or existing.lower() in ('nan', 'none', ''):
                                col_names[ci] = sub_val
                        else:
                            while len(col_names) < ci:
                                col_names.append('')
                            col_names.append(sub_val)

            headers.append((ri, code_col, name_col, col_names))
    return headers


def _cell(v) -> str:
    s = str(v).strip()
    return '' if s.lower() in ('nan', 'none', '') else s


def _extract_emp_rows_segment(df: pd.DataFrame, hdr_idx: int,
                               code_col, name_col, stop_before: int):
    """
    Extract employee rows from hdr_idx+1 up to stop_before (exclusive).
    Stops early on 3 consecutive rows with no identifier.
    Returns list of (excel_row_num, emp_code, emp_name, pd.Series).
    """
    records      = []
    empty_streak = 0
    for ri in range(hdr_idx + 1, min(stop_before, len(df))):
        row  = df.iloc[ri]
        code = _cell(row.iloc[code_col]) if code_col is not None and code_col < len(row) else ''
        name = _cell(row.iloc[name_col]) if name_col is not None and name_col < len(row) else ''
        if code or name:
            empty_streak = 0
            records.append((ri + 1, code, name, row))
        else:
            empty_streak += 1
            if empty_streak >= 3:
                break
    return records


def _extract_all_emp_rows(df: pd.DataFrame, headers: list):
    """
    Extract employee rows from ALL header segments (handles multi-page tables).
    Deduplicates by employee key so a row appearing in both pages isn't doubled.
    Returns (records, first_code_col, first_name_col, first_col_names).
    """
    if not headers:
        return [], None, None, None

    all_records = []
    seen_keys   = set()

    for i, (hdr_idx, code_col, name_col, col_names) in enumerate(headers):
        # Boundary: scan up to the next header row (or end of df)
        stop = headers[i + 1][0] if i + 1 < len(headers) else len(df)
        for rec in _extract_emp_rows_segment(df, hdr_idx, code_col, name_col, stop):
            k = _emp_match_key(rec[1], rec[2])
            if k and k not in seen_keys:
                seen_keys.add(k)
                all_records.append(rec)

    first = headers[0]
    return all_records, first[1], first[2], first[3]


def _emp_match_key(code: str, name: str) -> str:
    """Key used for fuzzy employee matching: prefer code, fall back to name."""
    return code.strip() if code.strip() else name.strip()


def _write_band(ws, row_num: int, text: str, n_cols: int, color: str):
    ws.merge_cells(start_row=row_num, start_column=1,
                   end_row=row_num, end_column=n_cols)
    c = ws.cell(row=row_num, column=1, value=text)
    c.fill = PatternFill("solid", fgColor=color)
    c.font = Font(bold=True, color="FFFFFF", size=11)
    c.alignment = Alignment(horizontal="left", vertical="center")
    c.border = _BORDER
    ws.row_dimensions[row_num].height = 22


def _build_employee_wise_sheet(wb: Workbook, ref_sheets: dict, act_sheets: dict,
                                ref_total_rows=None, act_total_rows=None) -> bool:
    """
    'Employee wise validation' sheet:
    • Only rows where Employee Code / Name is present are compared.
    • Shows actual Excel row numbers (not generic Row 1, Row 2).
    • Each employee gets its own colour-banded section (Code | Name).
    • A 'Missing Employees' table is appended at the bottom.
    • A 'Total Row Comparison' section is appended if total rows are present.
    Returns True if the sheet was created, False otherwise.
    """
    ref_frames = [_clean_df(df) for df in ref_sheets.values() if df is not None and not df.empty]
    act_frames = [_clean_df(df) for df in act_sheets.values() if df is not None and not df.empty]
    if not ref_frames or not act_frames:
        return False

    ref_all = pd.concat(ref_frames, ignore_index=True)
    act_all = pd.concat(act_frames, ignore_index=True)

    # Find ALL employee table header rows (one per page when the table spans pages)
    ref_headers = _find_all_emp_headers(ref_all)
    act_headers = _find_all_emp_headers(act_all)
    if not ref_headers:
        return False
    if not act_headers:
        act_headers = ref_headers  # fall back to ref column layout

    ref_records, code_c,  name_c,  col_names  = _extract_all_emp_rows(ref_all, ref_headers)
    act_records, code_ca, name_ca, col_names_a = _extract_all_emp_rows(act_all, act_headers)

    max_c = max(ref_all.shape[1], act_all.shape[1])

    def _pad(names, n):
        names = [str(v).strip() if v else '' for v in (names or [])]
        while len(names) < n:
            names.append(f"Col {len(names)+1}")
        return names

    col_names   = _pad(col_names,   max_c)
    col_names_a = _pad(col_names_a, max_c)

    # Build normalized-name → col_idx map for actual so we can align columns by
    # header name rather than position.  This fixes wrong values when two PDFs of
    # the same form extract different numbers of columns (e.g. Form XXIII where
    # multi-row merged-cell headers cause pdfplumber to produce 12 vs 14 columns).
    act_name_map: dict = {}
    for ci_a, cn in enumerate(col_names_a):
        nk = _norm_kw(cn) if cn else ''
        if nk and nk not in ('nan', 'none', '') and nk not in act_name_map:
            act_name_map[nk] = ci_a

    if not ref_records:
        return False

    # Index actual records for fuzzy lookup using primary key (code preferred, else name)
    act_index = {}
    for rec in act_records:
        k = _emp_match_key(rec[1], rec[2])
        if k:
            act_index[k] = rec

    # ── Create sheet ──────────────────────────────────────────────────────────
    ws = wb.create_sheet(title="Employee wise validation")
    COLS = ["Emp Code", "Emp Name", "Excel Row", "Column", "Header Name",
            "Reference Value", "Actual Value", "Status"]
    N = len(COLS)

    for ci, h in enumerate(COLS, 1):
        cell = ws.cell(row=1, column=ci, value=h)
        cell.fill = _HEADER_FILL; cell.font = _WHITE_FONT
        cell.alignment = _CENTER; cell.border = _BORDER
    ws.row_dimensions[1].height = 24

    erow = 2
    matched_act_keys = set()

    for ref_row_num, ref_code, ref_name, ref_series in ref_records:
        # Primary match key: use code if available, else name
        ref_mkey = _emp_match_key(ref_code, ref_name)

        # Fuzzy-find the matching actual employee record
        act_rec = None
        for ak, arec in act_index.items():
            if _fuzzy_match(ref_mkey, ak):
                act_rec = arec
                break

        act_series = act_rec[3] if act_rec else pd.Series(dtype=str)
        if act_rec:
            matched_act_keys.add(_emp_match_key(act_rec[1], act_rec[2]))

        # Band: show code if available, else name — not "—" for missing fields
        band_id   = ref_code if ref_code else ref_name
        band_text = f"  {band_id}"
        if ref_code and ref_name:
            band_text = f"  {ref_code}  |  {ref_name}"
        band_color = "2471A3" if act_rec else "C0392B"
        _write_band(ws, erow, band_text, N, band_color)
        erow += 1

        # Compare every column for this employee's single row
        for ci in range(max_c):
            col_name = col_names[ci] if ci < len(col_names) and col_names[ci] else f"Col {ci+1}"

            rv = _cell(ref_series.iloc[ci]) if ci < len(ref_series) else ''

            # Name-based column alignment: look up the actual column by header name
            # rather than by position.  This fixes wrong values when two PDFs of the
            # same form extract different numbers of columns (Form XXIII multi-row
            # merged-cell headers).  Falls back to positional when name not found.
            col_name_nk = _norm_kw(col_name) if col_name and not col_name.startswith('Col ') else ''
            act_ci = act_name_map.get(col_name_nk, ci) if col_name_nk else ci
            av = ''
            if act_rec:
                if act_ci < len(act_series):
                    av = _cell(act_series.iloc[act_ci])
                elif ci < len(act_series):
                    av = _cell(act_series.iloc[ci])

            # Cross-column fallback: if rv is distinctive and doesn't match av
            # (whether av is empty OR has a wrong positional value), search all
            # actual columns for rv.  This fixes 1-column (or N-column) shifts
            # that arise when two PDFs of the same form extract different column
            # counts — the ref value IS present in the actual row, just at a
            # different column index.
            if rv and not _is_common(rv) and act_rec and not _fuzzy_match(rv, av):
                act_all_vals = [_cell(act_series.iloc[j]) for j in range(len(act_series))]
                cross_match = _best_fuzzy_match(rv, act_all_vals)
                if cross_match:
                    av = cross_match

            if not rv and not av:
                continue

            if not rv:
                status, fill, sfont = "Mismatched", _RED_FILL, _RED_FONT
            elif not av:
                status, fill, sfont = "Missing",    _ORANGE_FILL, Font(bold=True, color="D35400", size=10)
            elif _fuzzy_match(rv, av):
                status, fill, sfont = "Matched",    _GREEN_FILL, _GREEN_FONT
            else:
                status, fill, sfont = "Mismatched", _RED_FILL, _RED_FONT

            # Emp Code column: fill code if available, else empty
            # Emp Name column: fill name if available, else empty
            disp_code = ref_code if ref_code else ''
            disp_name = ref_name if ref_name else ''

            row_label = f"Row {ref_row_num}"
            col_label = f"Col {ci + 1}"
            for col_i, val in enumerate(
                    [disp_code, disp_name, row_label, col_label, col_name,
                     rv, av or "— not found —", status], 1):
                c = ws.cell(row=erow, column=col_i, value=val)
                c.fill = fill; c.border = _BORDER; c.number_format = "@"
                c.alignment = _CENTER if col_i in (3, 4, 8) else _LEFT
                c.font = sfont if col_i == 8 else _NORM_FONT
            ws.row_dimensions[erow].height = 18
            erow += 1

        erow += 1   # blank gap between employees

    # ── Employees in Actual but not in Reference ──────────────────────────────
    missing_in_ref = [rec for rec in act_records
                      if _emp_match_key(rec[1], rec[2]) not in matched_act_keys
                      and not any(_fuzzy_match(_emp_match_key(rec[1], rec[2]),
                                               _emp_match_key(r[1], r[2]))
                                  for r in ref_records)]

    if missing_in_ref:
        erow += 1
        _write_band(ws, erow, "  Employees in Actual but NOT in Reference", N, "C0392B")
        erow += 1
        miss_hdrs = ["Emp Code", "Emp Name", "Excel Row", "Remark"]
        for ci, h in enumerate(miss_hdrs, 1):
            c = ws.cell(row=erow, column=ci, value=h)
            c.fill = _HEADER_FILL; c.font = _WHITE_FONT
            c.alignment = _CENTER; c.border = _BORDER
        erow += 1
        for _, ac, an, arow in missing_in_ref:
            dc, dn = (ac, an) if ac else ('', an)
            for ci, val in enumerate([dc, dn, f"Row {arow}", "Not in Reference"], 1):
                c = ws.cell(row=erow, column=ci, value=val)
                c.fill = _ORANGE_FILL; c.border = _BORDER
                c.font = Font(bold=True, color="D35400", size=10); c.alignment = _LEFT
            erow += 1

    # ── Employees in Reference but not in Actual ──────────────────────────────
    ref_missing = [rec for rec in ref_records
                   if not any(_fuzzy_match(_emp_match_key(rec[1], rec[2]),
                                           _emp_match_key(ar[1], ar[2]))
                              for ar in act_records)]
    if ref_missing:
        erow += 1
        _write_band(ws, erow, "  Employees in Reference but NOT in Actual", N, "922B21")
        erow += 1
        miss_hdrs = ["Emp Code", "Emp Name", "Excel Row", "Remark"]
        for ci, h in enumerate(miss_hdrs, 1):
            c = ws.cell(row=erow, column=ci, value=h)
            c.fill = _HEADER_FILL; c.font = _WHITE_FONT
            c.alignment = _CENTER; c.border = _BORDER
        erow += 1
        for _, rc, rn, rrow in ref_missing:
            dc, dn = (rc, rn) if rc else ('', rn)
            for ci, val in enumerate([dc, dn, f"Row {rrow}", "Missing in Actual"], 1):
                c = ws.cell(row=erow, column=ci, value=val)
                c.fill = _RED_FILL; c.border = _BORDER
                c.font = _RED_FONT; c.alignment = _LEFT
            erow += 1

    # ── Total Row Comparison section ──────────────────────────────────────────
    _write_total_section_emp(
        ws, erow,
        ref_total_rows or [], act_total_rows or [],
        col_names, max_c
    )

    _set_col_widths(ws)
    return True


# ══════════════════════════════════════════════════════════════════════════════
# Flask routes
# ══════════════════════════════════════════════════════════════════════════════

@app.route("/", methods=["GET"])
def index():
    return send_from_directory(str(_BUNDLE_DIR), "index.html")


@app.route("/health", methods=["GET"])
def health():
    return jsonify(status="ok")


@app.route("/version", methods=["GET"])
def version():
    return jsonify(version=__version__)


@app.route("/upload", methods=["POST"])
def upload():
    if "file" not in request.files:
        return jsonify(error="No file field"), 400
    f = request.files["file"]
    if not f.filename or not _allowed(f.filename):
        return jsonify(error="Only PDF files are accepted"), 400
    upload_id = uuid.uuid4().hex[:12]
    _uploads[upload_id] = f.read()   # hold bytes in RAM — nothing written to disk
    return jsonify(id=upload_id, filename=f.filename)


@app.route("/compare", methods=["POST"])
def compare():
    """
    1. Convert reference PDF → Excel
    2. Convert actual PDF → Excel
    3. Pandas cell-by-cell comparison → colour-coded report Excel
    """
    data      = request.get_json(force=True) or {}
    ref_id    = data.get("ref_id", "")
    actual_id = data.get("actual_id", "")

    ref_bytes    = _uploads.get(ref_id)
    actual_bytes = _uploads.get(actual_id)

    if not ref_bytes:
        return jsonify(error="Reference file not found — upload it first"), 404
    if not actual_bytes:
        return jsonify(error="Actual file not found — upload it first"), 404

    # Password-protection check — before any heavy processing
    if _is_password_protected(ref_bytes):
        return jsonify(error="Password-protected files are not supported. Please upload an unprotected file.",
                       password_protected=True, file="reference"), 400
    if _is_password_protected(actual_bytes):
        return jsonify(error="Password-protected files are not supported. Please upload an unprotected file.",
                       password_protected=True, file="actual"), 400

    uid = uuid.uuid4().hex[:8]
    tmp = Path(tempfile.gettempdir())
    ref_xl    = tmp / f"ref_{uid}.xlsx"
    actual_xl = tmp / f"actual_{uid}.xlsx"
    out_name  = f"Validation_Report_{uid}.xlsx"
    out_path  = tmp / out_name

    try:
        from pdfminer.pdfdocument import PDFPasswordIncorrect as _PPE
    except ImportError:
        _PPE = None

    try:
        pdf_to_excel_intermediate(io.BytesIO(ref_bytes),    str(ref_xl))
        pdf_to_excel_intermediate(io.BytesIO(actual_bytes), str(actual_xl))
        compare_excel_files(str(ref_xl), str(actual_xl), str(out_path))
    except Exception as exc:
        import traceback as _tb
        tb_str = _tb.format_exc()

        # Detect password-protected PDF via exception type, message, or traceback
        is_pw = bool(_PPE and isinstance(exc, _PPE))
        if not is_pw:
            name = type(exc).__name__
            msg  = str(exc).lower()
            is_pw = ('password' in msg or 'encrypt' in msg or
                     'Password' in name or 'Encrypt' in name)
        if not is_pw:
            # Specific pdfplumber traceback signature for encrypted PDFs
            is_pw = 'PDFParser(stream), password=' in tb_str

        if is_pw:
            return jsonify(
                error="Password-protected files are not supported. Please upload an unprotected file.",
                password_protected=True
            ), 400
        return jsonify(error=str(exc), detail=tb_str), 500
    finally:
        # Free the in-memory PDF bytes immediately after conversion
        _uploads.pop(ref_id, None)
        _uploads.pop(actual_id, None)

    # Store paths so each file can be downloaded individually on demand
    _results[uid] = {
        'validation': str(out_path),
        'ref':        str(ref_xl),
        'actual':     str(actual_xl),
    }

    return jsonify(
        result_id=uid,
        validation_name=out_name,
        ref_name=ref_xl.name,
        actual_name=actual_xl.name,
    )


@app.route("/download/<result_id>/<file_type>", methods=["GET"])
def download_result(result_id, file_type):
    rec = _results.get(result_id)
    if not rec:
        return jsonify(error="Result not found — run the comparison again"), 404

    name_map = {
        'validation': (rec['validation'], 'Validation_Report.xlsx'),
        'ref':        (rec['ref'],        'Reference_Converted.xlsx'),
        'actual':     (rec['actual'],     'Actual_Converted.xlsx'),
    }
    if file_type not in name_map:
        return jsonify(error="Invalid file type"), 400

    path, fallback = name_map[file_type]
    if not Path(path).exists():
        return jsonify(error="File not found on server"), 404

    return send_file(
        path,
        as_attachment=True,
        download_name=Path(path).name,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )


if __name__ == "__main__":
    # Open browser automatically once Flask is ready.
    # WERKZEUG_RUN_MAIN is set on the reloader child process — skip the open there
    # so the browser only launches once, not twice.
    if not os.environ.get("WERKZEUG_RUN_MAIN"):
        threading.Timer(1.5, lambda: webbrowser.open("http://127.0.0.1:5000")).start()
    app.run(host="0.0.0.0", debug=True, port=5000)
