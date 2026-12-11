import os
import re
import sys
import shutil
import datetime
import threading
import traceback
from tkinter import filedialog, messagebox

import openpyxl

try:
    import customtkinter as ctk
except ImportError:
    import tkinter as tk
    _root = tk.Tk()
    _root.withdraw()
    messagebox.showerror(
        "مكتبة ناقصة",
        "يرجى تثبيت مكتبة CustomTkinter أولاً عبر الأمر:\n\npip install customtkinter",
    )
    sys.exit(1)

# Make Arabic output work in the console when the app is started from the command line
if hasattr(sys.stdout, "reconfigure"):
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass


# =========================================================
# 1) Arabic text normalisation, number parsing and hidden row/column helpers
# =========================================================
def norm_ar(text):
    if text is None:
        return ""
    s = str(text).strip()
    s = re.sub(r"[إأآا]", "ا", s)
    s = s.replace("ى", "ي").replace("ة", "ه")
    s = re.sub(r"[\u064B-\u0652\u0640]", "", s)  # Strip Arabic diacritics and tatweel
    s = re.sub(r"[^\w\s\u0600-\u06FF]", " ", s)  # Turn punctuation into spaces
    s = re.sub(r"\s+", " ", s)
    return s.strip()


def norm_ar_loose(text):
    """Extra normalisation that drops the definite article at the start of words (including the conjunction plus article prefix), for a looser match against the Lookup sheet."""
    s = norm_ar(text)
    words = []
    for w in s.split():
        if w.startswith("وال") and len(w) > 4:
            words.append("و" + w[3:])
        elif w.startswith("ال") and len(w) > 3:
            words.append(w[2:])
        else:
            words.append(w)
    return " ".join(words)


def sanitize_filename(name):
    """Clean the output file name of invalid characters and hidden control characters."""
    if not name:
        return "qayd_output"
    cleaned = re.sub(r"[\x00-\x1f\x7f\u200e\u200f\u202a-\u202e\ufffd]", "", str(name))
    cleaned = re.sub(r'[<>:"/\\|?*]', "_", cleaned)
    cleaned = re.sub(r"\s+", " ", cleaned).strip(" .")
    return cleaned or "qayd_output"


def is_row_hidden(ws, r):
    """Return True when the row is hidden or has zero height in the Excel file."""
    dim = ws.row_dimensions.get(r)
    if not dim:
        return False
    if dim.hidden:
        return True
    if dim.height is not None and dim.height <= 0.5:
        return True
    return False


def is_col_hidden(ws, c):
    """Return True when the column is hidden in the Excel file."""
    col_letter = openpyxl.utils.get_column_letter(c)
    dim = ws.column_dimensions.get(col_letter)
    if not dim:
        return False
    if dim.hidden:
        return True
    if dim.width is not None and dim.width <= 0.1:
        return True
    return False


def format_cell_for_note(val):
    """Format a cell value cleanly for use inside the disclosure text."""
    if val is None or isinstance(val, bool):
        return ""
    if isinstance(val, (int, float)):
        f = float(val)
        if abs(f) < 1e-9:
            return "-"
        if f.is_integer():
            iv = int(round(f))
            # No thousands separators for years or small note numbers
            if (2000 <= iv <= 2100) or (0 < iv < 100):
                return str(iv)
            return f"{iv:,}"
        return f"{f:,.2f}"
    s = str(val).strip()
    if s.startswith("#"):
        return ""
    return s


def to_num(val):
    if val is None or isinstance(val, bool):
        return 0.0
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip().replace(",", "").replace(" ", "")
    if not s or s.startswith("#") or s in ("-", "—", "–"):
        return 0.0
    if s.startswith("(") and s.endswith(")"):
        s = "-" + s[1:-1]
    try:
        return float(s)
    except ValueError:
        return 0.0


def unblock_file_windows(filepath):
    """Remove the Windows internet-block marker (Zone.Identifier) so the macro runs without the red bar."""
    try:
        ads_path = f"{filepath}:Zone.Identifier"
        if os.path.exists(ads_path):
            os.remove(ads_path)
    except Exception:
        pass


def find_sheet(wb, keywords, required=True):
    if isinstance(keywords, str):
        keywords = [keywords]
    for kw in keywords:
        key = norm_ar(kw)
        for name in wb.sheetnames:
            if key in norm_ar(name):
                return wb[name]
    if required:
        raise KeyError(f"لم يتم العثور على شيت يحتوي على: {' / '.join(keywords)}")
    return None


def find_year_columns(ws, start_row=7, max_row=16, max_col=9):
    """Locate the current and prior year columns inside the financial statement table only (side margins and hidden rows ignored)."""
    for r in range(start_row, min(max_row, ws.max_row) + 1):
        if is_row_hidden(ws, r):
            continue
        years = []
        for c in range(1, min(ws.max_column + 1, max_col + 1)):
            if is_col_hidden(ws, c):
                continue
            v = ws.cell(r, c).value
            if isinstance(v, (int, float)) and not isinstance(v, bool):
                if 2000 <= int(v) <= 2100 and float(v).is_integer():
                    years.append((int(v), c))
        if len(years) >= 2:
            years.sort(key=lambda x: x[0], reverse=True)
            return years[0][0], years[0][1], years[1][0], years[1][1]
    for r in range(1, min(start_row, ws.max_row) + 1):
        if is_row_hidden(ws, r):
            continue
        years = []
        for c in range(1, min(ws.max_column + 1, max_col + 1)):
            if is_col_hidden(ws, c):
                continue
            v = ws.cell(r, c).value
            if isinstance(v, (int, float)) and not isinstance(v, bool):
                if 2000 <= int(v) <= 2100 and float(v).is_integer():
                    years.append((int(v), c))
        if len(years) >= 2:
            years.sort(key=lambda x: x[0], reverse=True)
            return years[0][0], years[0][1], years[1][0], years[1][1]
    raise ValueError(f"تعذر تحديد أعمدة السنوات المالية في شيت: {ws.title}")


# =========================================================
# 2) Read the approved label lists and the disclosure rules from the Qayd template
# =========================================================
def load_template_metadata(template_xlsm):
    """
    Reads from the Qayd template:
    1) The approved literal label lists (Lookup), so matching is exact
    2) The active disclosure rules (MUST_EXIST and REQUIRED_IF_PRESENT) from the validations sheet,
       so no disclosure is shown for a line that is missing or hidden in the company workbook
    """
    wb_t = openpyxl.load_workbook(template_xlsm, data_only=True, read_only=True)
    lookups = {}

    def read_col_labels(sheet_name, col_idx):
        labels = []
        if sheet_name not in wb_t.sheetnames:
            return labels
        ws = wb_t[sheet_name]
        for row in ws.iter_rows(min_row=3, max_col=col_idx, values_only=True):
            if len(row) >= col_idx:
                val = row[col_idx - 1]
                if val is not None and str(val).strip():
                    labels.append(str(val))
        return labels

    lookups["fp_current_assets"] = read_col_labels("Lookup Financial Position", 2)
    lookups["fp_noncurrent_assets"] = read_col_labels("Lookup Financial Position", 6)
    lookups["fp_equity"] = read_col_labels("Lookup Financial Position", 10)
    lookups["fp_noncurrent_liab"] = read_col_labels("Lookup Financial Position", 14)
    lookups["fp_current_liab"] = read_col_labels("Lookup Financial Position", 18)

    lookups["pl_revenues"] = read_col_labels("Lookup Profit or Loss", 1)
    lookups["pl_expenses"] = read_col_labels("Lookup Profit or Loss", 6)

    lookups["cf_adjustments"] = read_col_labels("Lookup Cash Flows", 1)
    lookups["cf_working_capital"] = read_col_labels("Lookup Cash Flows", 6)
    lookups["cf_investing"] = read_col_labels("Lookup Cash Flows", 11)
    lookups["cf_financing"] = read_col_labels("Lookup Cash Flows", 16)
    lookups["cf_other_operating"] = read_col_labels("Lookup Cash Flows", 22)

    always_required_discs = set()
    tag_to_required_discs = {}

    if "validations" in wb_t.sheetnames:
        ws_v = wb_t["validations"]
        for row in ws_v.iter_rows(min_row=2, max_col=12, values_only=True):
            if not row or len(row) < 8:
                continue
            enabled = str(row[2] or "").strip().upper()
            if enabled != "Y":
                continue
            rule_kind = str(row[3] or "").strip().upper()
            v1_sheet = str(row[6] or "").strip()
            v1_tag = str(row[7] or "").strip()
            v2_sheet = str(row[9] or "").strip() if len(row) > 9 else ""
            v2_tag = str(row[10] or "").strip() if len(row) > 10 else ""

            if rule_kind == "MUST_EXIST" and v1_sheet == "sheet_disclosure" and v1_tag:
                always_required_discs.add(v1_tag)
            elif rule_kind == "REQUIRED_IF_PRESENT" and v2_sheet == "sheet_disclosure" and v1_tag and v2_tag:
                key = (v1_sheet.lower(), v1_tag)
                tag_to_required_discs.setdefault(key, set()).add(v2_tag)

    wb_t.close()
    return lookups, always_required_discs, tag_to_required_discs


def resolve_exact_label(desired_label, allowed_labels):
    """Confirm the exact literal text exists in the template drop-down list."""
    if not allowed_labels:
        return desired_label
    if desired_label in allowed_labels:
        return desired_label
    n_target = norm_ar(desired_label)
    for lbl in allowed_labels:
        if norm_ar(lbl) == n_target:
            return lbl
    l_target = norm_ar_loose(desired_label)
    for lbl in allowed_labels:
        if norm_ar_loose(lbl) == l_target:
            return lbl
    return desired_label


# =========================================================
# 3) Extract line items, merge duplicates and pull the disclosure text, hidden rows respected
# =========================================================
SKIP_SUBTOTAL_WORDS = [
    norm_ar(w)
    for w in [
        "مجموع",
        "اجمالي",
        "مجمل",
        "صافي",
        "ربح التشغيل",
        "ربح السنه",
        "خساره السنه",
        "الدخل الشامل",
        "رصيد النقد",
        "الايضاحات المرفقه",
        "الشريك المدير",
        "دينار كويتي",
        "التدفقات النقديه من",
        "المطلوبات وحقوق الملكيه",
        "يخصم المصروفات",
    ]
]


def extract_rows_by_keywords(
    ws,
    col_cy,
    col_py,
    rules,
    start_row,
    end_row,
    allowed_labels=None,
    section_name="",
    matched_rows_tracker=None,
    unmatched_list=None,
):
    ordered_targets = []
    agg = {}

    for r in range(start_row, min(end_row, ws.max_row) + 1):
        if is_row_hidden(ws, r):
            continue
        if matched_rows_tracker is not None and r in matched_rows_tracker:
            continue
        raw_lbl = ws.cell(r, 1).value
        label = norm_ar(raw_lbl)
        if not label:
            continue
        if any(sw in label for sw in SKIP_SUBTOTAL_WORDS):
            continue

        cy = to_num(ws.cell(r, col_cy).value)
        py = to_num(ws.cell(r, col_py).value)
        if abs(cy) < 1e-9 and abs(py) < 1e-9:
            continue

        matched = False
        for keywords, target_label, sign_mode in rules:
            if all(norm_ar(k) in label for k in keywords):
                exact_lbl = resolve_exact_label(target_label, allowed_labels)
                val_cy, val_py = cy, py
                if sign_mode == "neg":
                    val_cy = -abs(val_cy) if val_cy != 0 else 0.0
                    val_py = -abs(val_py) if val_py != 0 else 0.0
                elif sign_mode == "pos":
                    val_cy = abs(val_cy)
                    val_py = abs(val_py)

                if exact_lbl not in agg:
                    ordered_targets.append(exact_lbl)
                    agg[exact_lbl] = [val_cy, val_py]
                else:
                    agg[exact_lbl][0] += val_cy
                    agg[exact_lbl][1] += val_py

                if matched_rows_tracker is not None:
                    matched_rows_tracker.add(r)
                matched = True
                break

        if not matched and unmatched_list is not None:
            unmatched_list.append((section_name, r, str(raw_lbl).strip(), cy, py))

    return [(t, round(agg[t][0], 3), round(agg[t][1], 3)) for t in ordered_targets]


def collect_unmatched_in_range(ws, col_cy, col_py, start_row, end_row, matched_rows, section_name, unmatched_list):
    for r in range(start_row, min(end_row, ws.max_row) + 1):
        if is_row_hidden(ws, r):
            continue
        if r in matched_rows:
            continue
        raw_lbl = ws.cell(r, 1).value
        label = norm_ar(raw_lbl)
        if not label or any(sw in label for sw in SKIP_SUBTOTAL_WORDS):
            continue
        cy = to_num(ws.cell(r, col_cy).value)
        py = to_num(ws.cell(r, col_py).value)
        if abs(cy) < 1e-9 and abs(py) < 1e-9:
            continue
        unmatched_list.append((section_name, r, str(raw_lbl).strip(), cy, py))


def trim_clean(text, max_chars):
    """Trim text at a line or word boundary without cutting a word in half."""
    text = text.strip()
    if len(text) <= max_chars:
        return text
    cut = text[:max_chars]
    last_nl = cut.rfind("\n")
    if last_nl > int(max_chars * 0.65):
        return cut[:last_nl].strip()
    last_sp = cut.rfind(" ")
    if last_sp > int(max_chars * 0.75):
        return cut[:last_sp].strip()
    return cut.strip()


def extract_sheet_text(ws, max_chars=4500):
    """Read the whole sheet text while skipping hidden rows and columns."""
    if ws is None:
        return ""
    lines = []
    max_c = min(ws.max_column, 15)
    for r in range(1, ws.max_row + 1):
        if is_row_hidden(ws, r):
            continue
        row_txt = []
        for c in range(1, max_c + 1):
            if is_col_hidden(ws, c):
                continue
            val = format_cell_for_note(ws.cell(r, c).value)
            if val:
                row_txt.append(val)
        if row_txt:
            lines.append(" | ".join(row_txt))
    return trim_clean("\n".join(lines), max_chars)


def _is_heading_line(raw_line, norm_line):
    """Tell disclosure headings apart from long body paragraphs so extraction does not stop early."""
    if not norm_line or len(norm_line) > 95:
        return False
    # Skip lines that read like narrative paragraphs: over 60 characters and ending with a full stop
    if len(norm_line) > 60 and raw_line.rstrip().endswith("."):
        return False
    return True


def _extract_note_number_prefix(raw_line):
    """Pull the note number at the start of the line when there is one (such as 4 | - | ... or 3-1) or 9/2)."""
    m = re.match(r"^\s*(\d+(?:[-/]\d+)?)\s*(?:[)\-/.:]|\|\s*[-/])", raw_line)
    if m:
        return m.group(1)
    return None


def extract_note_section(
    ws,
    start_kws,
    stop_kws=None,
    max_chars=5000,
    stop_on_numbered_heading=False,
    allow_subnumbers=False,
):
    """
    Extract the full note text from the sheet while:
    - fully ignoring hidden rows and columns
    - looking first for the real note heading (a short heading line), so a passing mention inside a paragraph is not picked up
    - stopping only at the next section headings (not when the word appears inside an explanation line)
    - never cutting the text after three or four words or in the middle of a word
    """
    if ws is None:
        return ""

    if isinstance(start_kws, str):
        start_kws = [start_kws]
    s_kws = [norm_ar(k) for k in start_kws if k]
    stops = [norm_ar(k) for k in (stop_kws or []) if k]

    # Read visible rows only (hidden rows fully ignored)
    visible_rows = []
    max_c = min(ws.max_column, 15)
    for r in range(1, ws.max_row + 1):
        if is_row_hidden(ws, r):
            continue
        row_vals = []
        for c in range(1, max_c + 1):
            if is_col_hidden(ws, c):
                continue
            val = format_cell_for_note(ws.cell(r, c).value)
            if val:
                row_vals.append(val)
        if not row_vals:
            continue
        line = " | ".join(row_vals)
        nline = norm_ar(line)
        visible_rows.append((r, line, nline))

    if not visible_rows:
        return ""

    # 1) First try to find the start of the note as a real heading line
    start_idx = None
    for idx, (_, line, nline) in enumerate(visible_rows):
        if _is_heading_line(line, nline) and any(sk in nline for sk in s_kws):
            start_idx = idx
            break

    # 2) Fallback when no matching short heading line is found
    if start_idx is None:
        for idx, (_, line, nline) in enumerate(visible_rows):
            if any(sk in nline for sk in s_kws):
                start_idx = idx
                break

    if start_idx is None:
        return ""

    start_line = visible_rows[start_idx][1]
    start_num = _extract_note_number_prefix(start_line)
    start_major = re.split(r"[-/]", start_num)[0] if start_num else None

    collected = [start_line]
    total_len = len(start_line)

    for idx in range(start_idx + 1, len(visible_rows)):
        _, line, nline = visible_rows[idx]
        is_head = _is_heading_line(line, nline)

        if is_head:
            # Stop at an explicit stop word when it appears in a heading line
            if any(st in nline for st in stops):
                break
            # Stop automatically at the start of a different numbered note
            if stop_on_numbered_heading:
                num_pref = _extract_note_number_prefix(line)
                if num_pref and num_pref != start_num:
                    major = re.split(r"[-/]", num_pref)[0]
                    if allow_subnumbers and start_major and major == start_major:
                        pass  # Same parent note (3-1 and 3-2 both belong under 3)
                    else:
                        break

        collected.append(line)
        total_len += len(line) + 1
        if total_len >= max_chars:
            break

    # If only the heading line was captured with no real content (every row under it hidden), return an empty text
    if len(collected) == 1 and _is_heading_line(collected[0], norm_ar(collected[0])):
        return ""

    return trim_clean("\n".join(collected), max_chars)


def find_row_by_keywords(ws, keywords, start_row=1, end_row=80, exclude_keywords=None, default_row=None):
    kws = [norm_ar(k) for k in keywords]
    ex_kws = [norm_ar(k) for k in (exclude_keywords or [])]
    for r in range(start_row, min(end_row, ws.max_row) + 1):
        if is_row_hidden(ws, r):
            continue
        lbl = norm_ar(ws.cell(r, 1).value)
        if not lbl:
            continue
        if all(k in lbl for k in kws) and not any(ek in lbl for ek in ex_kws):
            return r
    return default_row


# =========================================================
# 4) Read the whole company workbook (extended Kuwaiti chart-of-accounts dictionary, hidden rows ignored)
# =========================================================
def parse_company_workbook(source_xlsx, lookups):
    wb = openpyxl.load_workbook(source_xlsx, data_only=True)
    data = {"unmatched": []}

    # 1) Statement of financial position (balance sheet)
    ws_bs = find_sheet(wb, ["ميزانيه", "المركز المالي", "المركز المالى"])
    cy_year, bs_cy, py_year, bs_py = find_year_columns(ws_bs)
    data["cy_year"] = cy_year
    data["py_year"] = py_year

    r_tot_assets = (
        find_row_by_keywords(ws_bs, ["مجموع", "الموجودات"], 10, 50, exclude_keywords=["متداوله", "غير"])
        or find_row_by_keywords(ws_bs, ["اجمالي", "الموجودات"], 10, 50, exclude_keywords=["متداوله", "غير"])
        or 22
    )
    r_liab_start = find_row_by_keywords(ws_bs, ["المطلوبات"], r_tot_assets + 1, 55, default_row=r_tot_assets + 1)
    r_tot_liab = (
        find_row_by_keywords(ws_bs, ["مجموع", "المطلوبات"], r_liab_start, 65, exclude_keywords=["متداوله", "غير", "حقوق"])
        or find_row_by_keywords(ws_bs, ["اجمالي", "المطلوبات"], r_liab_start, 65, exclude_keywords=["متداوله", "غير", "حقوق"])
        or 33
    )
    r_eq_start = find_row_by_keywords(ws_bs, ["حقوق", "الملكيه"], r_tot_liab + 1, 70, default_row=r_tot_liab + 1)
    r_tot_eq = (
        find_row_by_keywords(ws_bs, ["مجموع", "حقوق"], r_eq_start, 80, exclude_keywords=["مطلوبات", "خصوم"])
        or find_row_by_keywords(ws_bs, ["اجمالي", "حقوق"], r_eq_start, 80, exclude_keywords=["مطلوبات", "خصوم"])
        or 41
    )

    bs_matched = set()

    data["fp_noncurrent_assets"] = extract_rows_by_keywords(
        ws_bs, bs_cy, bs_py,
        [
            (["ممتلكات", "معدات"], "الممتلكات والمنشآت والمعدات", "raw"),
            (["اصول", "ثابته"], "الممتلكات والمنشآت والمعدات", "raw"),
            (["استثمارات", "عقاريه"], "العقارات الاستثمارية", "raw"),
            (["عقارات", "استثماريه"], "العقارات الاستثمارية", "raw"),
            (["شهره"], "الشهرة", "raw"),
            (["غير ملموسه"], "الأصول غير الملموسة بخلاف الشهرة", "raw"),
            (["حق", "انتفاع"], "اصول حق الاستخدام", "raw"),
            (["حق", "استخدام"], "اصول حق الاستخدام", "raw"),
            (["شركات", "زميله"], "استثمارات في شركات زميلة باستخدام طريقة حقوق الملكية", "raw"),
            (["شركات", "تابعه"], "استثمارات في شركات تابعة", "raw"),
            (["مشاريع", "مشتركه"], "استثمارات في مشاريع مشتركة (في القوائم المالية المنفصلة)", "raw"),
            (["القيمه العادله", "الدخل الشامل"], "موجودات مالية غير متداولة بالقيمة العادلة من خلال بيان الدخل الشامل الآخر", "raw"),
            (["القيمه العادله", "الارباح"], "موجودات مالية غير متداولة بالقيمة العادلة من خلال الأرباح أو الخسائر", "raw"),
            (["ودائع", "غير متداوله"], "ودائع لأجل - غير متداولة", "raw"),
            (["نقد", "محتجز"], "نقد محتجز", "raw"),
            (["مشروعات", "تحت التنفيذ"], "موجودات غير متداولة أخرى", "raw"),
        ],
        start_row=9, end_row=r_tot_assets,
        allowed_labels=lookups.get("fp_noncurrent_assets"),
        section_name="المركز المالي - الموجودات",
        matched_rows_tracker=bs_matched,
    )

    data["fp_current_assets"] = extract_rows_by_keywords(
        ws_bs, bs_cy, bs_py,
        [
            (["نقد", "معادل"], "نقد ونقد معادل", "raw"),
            (["النقد", "البنوك"], "نقد ونقد معادل", "raw"),
            (["صندوق", "بنوك"], "نقد ونقد معادل", "raw"),
            (["ذمم", "مدينه"], "مدينون وأرصدة مدينة أخرى", "raw"),
            (["مدينون"], "مدينون وأرصدة مدينة أخرى", "raw"),
            (["مخزون"], "المخزون المتداول", "raw"),
            (["بضاعه"], "المخزون المتداول", "raw"),
            (["مستحق", "من", "اطراف"], "مستحقات متداولة من أطراف ذات صلة", "raw"),
            (["اطراف", "ذات", "صله"], "مستحقات متداولة من أطراف ذات صلة", "raw"),
            (["مدفوعات", "مقدما"], "مدفوعات مقدماً", "raw"),
            (["مصروفات", "مقدمه"], "مدفوعات مقدماً", "raw"),
            (["عقارات", "متاجره"], "عقارات بغرض المتاجرة", "raw"),
            (["ودائع", "لاجل"], "ودائع لاجل - متداولة", "raw"),
            (["موجودات", "متداوله", "اخري"], "موجودات متداولة أخرى", "raw"),
        ],
        start_row=9, end_row=r_tot_assets,
        allowed_labels=lookups.get("fp_current_assets"),
        section_name="المركز المالي - الموجودات",
        matched_rows_tracker=bs_matched,
    )
    collect_unmatched_in_range(ws_bs, bs_cy, bs_py, 9, r_tot_assets, bs_matched, "المركز المالي - الموجودات", data["unmatched"])

    r_cur_liab_end = find_row_by_keywords(ws_bs, ["مجموع", "المطلوبات المتداوله"], r_liab_start, r_tot_liab, default_row=r_tot_liab)
    data["fp_noncurrent_liab"] = extract_rows_by_keywords(
        ws_bs, bs_cy, bs_py,
        [
            (["نهايه", "الخدمه"], "مخصصات غير المتداولة لمزايا الموظفين", "raw"),
            (["مزايا", "الموظفين"], "مخصصات غير المتداولة لمزايا الموظفين", "raw"),
            (["قروض", "طويله"], "قروض طويلة الأجل / مطلوبات تمويلية غير متداولة", "raw"),
            (["تاجير", "غير متداوله"], "مطلوبات تأجير غير المتداولة", "raw"),
            (["ايجار", "غير متداوله"], "مطلوبات تأجير غير المتداولة", "raw"),
        ],
        start_row=r_liab_start, end_row=r_tot_liab,
        allowed_labels=lookups.get("fp_noncurrent_liab"),
        section_name="المركز المالي - المطلوبات",
        matched_rows_tracker=bs_matched,
    )
    if r_cur_liab_end < r_tot_liab:
        extra_ncl = extract_rows_by_keywords(
            ws_bs, bs_cy, bs_py,
            [
                (["دائنون", "تمويل"], "القروض وذمم التمويل الإسلامي الدائنة، غير المتداولة", "raw"),
                (["مرابحه"], "القروض وذمم التمويل الإسلامي الدائنة، غير المتداولة", "raw"),
            ],
            start_row=r_cur_liab_end + 1, end_row=r_tot_liab,
            allowed_labels=lookups.get("fp_noncurrent_liab"),
            section_name="المركز المالي - المطلوبات",
            matched_rows_tracker=bs_matched,
        )
        data["fp_noncurrent_liab"].extend(extra_ncl)

    data["fp_current_liab"] = extract_rows_by_keywords(
        ws_bs, bs_cy, bs_py,
        [
            (["ذمم", "دائنه"], "دائنون وأرصدة دائنة أخرى", "raw"),
            (["دائنون", "ارصده"], "دائنون وأرصدة دائنة أخرى", "raw"),
            (["موردون"], "دائنون وأرصدة دائنة أخرى", "raw"),
            (["مستحق", "الي", "اطراف"], "مبالغ مستحقة إلى أطراف ذات علاقة، جارية", "raw"),
            (["اطراف", "ذات", "صله"], "مبالغ مستحقة إلى أطراف ذات علاقة، جارية", "raw"),
            (["بنوك", "دائنه"], "السحوبات على المكشوف بالبنك", "raw"),
            (["سحب", "مكشوف"], "السحوبات على المكشوف بالبنك", "raw"),
            (["دائنون", "تمويل"], "القروض وذمم التمويل الإسلامي الدائنة، الجارية", "raw"),
            (["قروض", "قصيره"], "قروض قصيرة الأجل", "raw"),
            (["تاجير"], "مطلوبات تأجير المتداولة", "raw"),
            (["مطلوبات", "متداوله", "اخري"], "مطلوبات متداولة أخرى", "raw"),
        ],
        start_row=r_liab_start, end_row=r_tot_liab,
        allowed_labels=lookups.get("fp_current_liab"),
        section_name="المركز المالي - المطلوبات",
        matched_rows_tracker=bs_matched,
    )
    collect_unmatched_in_range(ws_bs, bs_cy, bs_py, r_liab_start, r_tot_liab, bs_matched, "المركز المالي - المطلوبات", data["unmatched"])

    data["fp_equity"] = extract_rows_by_keywords(
        ws_bs, bs_cy, bs_py,
        [
            (["راس", "المال"], "رأس المال المصدر", "raw"),
            (["احتياطي", "قانوني"], "احتياطي إجباري/ قانوني", "raw"),
            (["احتياطي", "اجباري"], "احتياطي إجباري/ قانوني", "raw"),
            (["احتياطي", "اختياري"], "احتياطي اختياري", "raw"),
            (["جاري", "الشركاء"], "جاري الشركاء", "raw"),
            (["ارباح", "مرحله"], "الأرباح المرحلة / الخسائر المتراكمة", "raw"),
            (["خسائر", "متراكمه"], "الأرباح المرحلة / الخسائر المتراكمة", "raw"),
            (["اعاده", "تقييم"], "فائض إعادة تقييم", "raw"),
            (["ترجمه", "عملات"], "احتياطي ترجمة عملات أجنبية", "raw"),
            (["احتياطي", "اخر"], "احتياطي اخر", "raw"),
        ],
        start_row=r_eq_start, end_row=r_tot_eq,
        allowed_labels=lookups.get("fp_equity"),
        section_name="المركز المالي - حقوق الملكية",
        matched_rows_tracker=bs_matched,
        unmatched_list=data["unmatched"],
    )

    # 2) Statement of profit or loss (income statement)
    ws_pl = find_sheet(wb, ["بيان الدخل", "الارباح والخسائر", "الارباح او الخسائر"])
    _, pl_cy, _, pl_py = find_year_columns(ws_pl)
    r_pl_end = (
        find_row_by_keywords(ws_pl, ["صافي", "ربح"], 15, 55)
        or find_row_by_keywords(ws_pl, ["صافي", "خساره"], 15, 55)
        or 30
    )
    pl_matched = set()

    data["pl_revenues"] = extract_rows_by_keywords(
        ws_pl, pl_cy, pl_py,
        [
            (["ايرادات", "النشاط"], "الإيرادات من عقود العملاء", "pos"),
            (["المبيعات"], "الإيرادات من عقود العملاء", "pos"),
            (["ايرادات", "المبيعات"], "الإيرادات من عقود العملاء", "pos"),
            (["ايرادات", "خدمات"], "الإيرادات من عقود العملاء", "pos"),
            (["ايرادات", "ايجار"], "إيرادات الإيجارات", "pos"),
            (["ايرادات", "فوائد"], "إيرادات الفوائد", "pos"),
            (["توزيعات", "ارباح"], "إيرادات توزيعات أرباح", "pos"),
            (["اتعاب", "عمولات"], "إيرادات أتعاب وعمولات", "pos"),
            (["ايرادات", "اخري"], "إيرادات تشغيليّة أخرى", "pos"),
        ],
        start_row=9, end_row=r_pl_end,
        allowed_labels=lookups.get("pl_revenues"),
        section_name="بيان الدخل - الإيرادات",
        matched_rows_tracker=pl_matched,
    )

    data["pl_expenses"] = extract_rows_by_keywords(
        ws_pl, pl_cy, pl_py,
        [
            (["تكلفه", "النشاط"], "تكلفة المبيعات والخدمات", "neg"),
            (["تكلفه", "المبيعات"], "تكلفة المبيعات والخدمات", "neg"),
            (["تكلفه", "الايرادات"], "تكلفة المبيعات والخدمات", "neg"),
            (["اداريه", "عموميه"], "مصروفات عمومية وإدارية", "neg"),
            (["مبيعات", "توزيع"], "مصروفات مبيعات وتوزيع", "neg"),
            (["تسويق"], "مصروفات مبيعات وتوزيع", "neg"),
            (["استهلاك", "ممتلكات"], "الاستهلاك على الممتلكات والمنشآت والمعدات", "neg"),
            (["استهلاك", "اصول", "ثابته"], "الاستهلاك على الممتلكات والمنشآت والمعدات", "neg"),
            (["استهلاك", "حق"], "الاستهلاك على أصول حق الاستخدام", "neg"),
            (["اطفاء"], "استهلاك الأصول غير الملموسة", "neg"),
            (["ديون", "مشكوك"], "صافي خسائر (عكس) انخفاض قيمة أخرى", "neg"),
            (["خسائر", "ائتمانيه"], "صافي خسائر (عكس) انخفاض قيمة أخرى", "neg"),
            (["بضاعه", "تالفه"], "صافي مصروف (رد) مخصصات على المخزون بطيء الحركة والمتقادم", "neg"),
            (["مخصص", "مخزون"], "صافي مصروف (رد) مخصصات على المخزون بطيء الحركة والمتقادم", "neg"),
            (["نهايه", "الخدمه"], "الرواتب ومصروفات الموظفين", "neg"),
            (["رواتب", "اجور"], "الرواتب ومصروفات الموظفين", "neg"),
            (["تكاليف", "تمويل"], "تكاليف تمويل اخري", "neg"),
            (["فوائد", "تمويل"], "تكاليف تمويل اخري", "neg"),
            (["مصروفات", "اخري"], "مصروفات تشغيليّة أخرى", "neg"),
        ],
        start_row=9, end_row=r_pl_end,
        allowed_labels=lookups.get("pl_expenses"),
        section_name="بيان الدخل - المصروفات",
        matched_rows_tracker=pl_matched,
    )
    collect_unmatched_in_range(ws_pl, pl_cy, pl_py, 9, r_pl_end, pl_matched, "بيان الدخل", data["unmatched"])

    # 3) Statement of cash flows
    ws_cf = find_sheet(wb, ["بيان التدفقات", "التدفقات النقديه"])
    _, cf_cy, _, cf_py = find_year_columns(ws_cf)

    r_cf_wc_start = find_row_by_keywords(ws_cf, ["ربح", "التشغيل"], 12, 30, default_row=18)
    r_cf_inv_start = find_row_by_keywords(ws_cf, ["الاستثماريه"], 18, 45, exclude_keywords=["صافي"], default_row=27)
    r_cf_fin_start = find_row_by_keywords(ws_cf, ["التمويليه"], 22, 55, exclude_keywords=["صافي"], default_row=32)
    r_cf_fin_end = find_row_by_keywords(ws_cf, ["اول", "السنه"], r_cf_fin_start, 65, default_row=41)

    cf_matched = set()

    data["cf_adjustments"] = extract_rows_by_keywords(
        ws_cf, cf_cy, cf_py,
        [
            (["استهلاك", "ممتلكات"], "التعديلات لتسويات استهلاك الممتلكات والمنشآت والمعدات", "raw"),
            (["اطفاء"], "التعديلات لتسوية إطفاء موجودات غير ملموسة", "raw"),
            (["استهلاك", "حق"], "التعديلات لتسويات استهلاك موجودات حق الاستخدام", "raw"),
            (["ديون", "مشكوك"], "التعديلات لمخصص (رد مخصص) لمدينون تجاريون وأرصدة مدينة أخرى", "raw"),
            (["خسائر", "ائتمانيه"], "التعديلات لمخصص (رد مخصص) لمدينون تجاريون وأرصدة مدينة أخرى", "raw"),
            (["بضاعه", "تالفه"], "التعديلات لتحميل (رد) مخصص مخزون بطيء الحركة ومتقادم", "raw"),
            (["مخصص", "مخزون"], "التعديلات لتحميل (رد) مخصص مخزون بطيء الحركة ومتقادم", "raw"),
            (["نهايه", "الخدمه"], "التعديلات لمخصص نهاية الخدمة للموظفين", "raw"),
            (["تكاليف", "تمويل"], "التعديلات لبند تكاليف التمويل", "raw"),
        ],
        start_row=12, end_row=r_cf_wc_start,
        allowed_labels=lookups.get("cf_adjustments"),
        section_name="التدفقات النقدية - التسويات",
        matched_rows_tracker=cf_matched,
        unmatched_list=data["unmatched"],
    )

    data["cf_working_capital"] = extract_rows_by_keywords(
        ws_cf, cf_cy, cf_py,
        [
            (["ذمم", "مدينه"], "التعديلات للانخفاض (الزيادة) في بند مدينون تجاريون وأرصدة مدينة أخرى (باستثناء الأطراف ذات العلاقة)", "raw"),
            (["مدينون"], "التعديلات للانخفاض (الزيادة) في بند مدينون تجاريون وأرصدة مدينة أخرى (باستثناء الأطراف ذات العلاقة)", "raw"),
            (["مخزون"], "التعديلات للانخفاض (الزيادة) في بند المخزون", "raw"),
            (["ذمم", "دائنه"], "التعديلات للزيادة (الانخفاض) في بند دائنون تجاريين وأرصدة دائنة أخرى (باستثناء الأطراف ذات العلاقة)", "raw"),
            (["دائنون"], "التعديلات للزيادة (الانخفاض) في بند دائنون تجاريين وأرصدة دائنة أخرى (باستثناء الأطراف ذات العلاقة)", "raw"),
            (["مستحق", "من", "اطراف"], "التغير في المبالغ المستحقة من أطراف ذات علاقة (تشغيلي)", "raw"),
            (["مستحق", "الي", "اطراف"], "التغير في المبالغ المستحقة إلى أطراف ذات علاقة (تشغيلي)", "raw"),
        ],
        start_row=r_cf_wc_start, end_row=r_cf_inv_start,
        allowed_labels=lookups.get("cf_working_capital"),
        section_name="التدفقات النقدية - رأس المال العامل",
        matched_rows_tracker=cf_matched,
    )

    data["cf_other_operating"] = extract_rows_by_keywords(
        ws_cf, cf_cy, cf_py,
        [
            (["مسدد", "نهايه", "الخدمه"], "مخصص نهاية الخدمة المدفوع للموظفين", "neg"),
            (["مدفوع", "نهايه", "الخدمه"], "مخصص نهاية الخدمة المدفوع للموظفين", "neg"),
            (["فوائد", "مدفوعه"], "فوائد مدفوعة  في الأنشطة التشغيلية", "neg"),
            (["ضرائب", "مدفوعه"], "ضرائب مدفوعة (مستردة)", "neg"),
            (["زكاه", "مدفوعه"], "زكاة مدفوعة", "neg"),
        ],
        start_row=r_cf_wc_start, end_row=r_cf_inv_start,
        allowed_labels=lookups.get("cf_other_operating"),
        section_name="التدفقات النقدية - تشغيلية أخرى",
        matched_rows_tracker=cf_matched,
    )
    collect_unmatched_in_range(ws_cf, cf_cy, cf_py, r_cf_wc_start, r_cf_inv_start, cf_matched, "التدفقات النقدية - تشغيلية", data["unmatched"])

    data["cf_investing"] = extract_rows_by_keywords(
        ws_cf, cf_cy, cf_py,
        [
            (["ممتلكات", "معدات"], "المدفوعات لشراء الممتلكات والآلات والمعدات", "raw"),
            (["اصول", "ثابته"], "المدفوعات لشراء الممتلكات والآلات والمعدات", "raw"),
            (["غير ملموسه"], "المدفوعات لشراء الأصول غير الملموسة", "raw"),
            (["عقارات", "استثماريه"], "المدفوعات لشراء عقارات استثمارية", "raw"),
        ],
        start_row=r_cf_inv_start, end_row=r_cf_fin_start,
        allowed_labels=lookups.get("cf_investing"),
        section_name="التدفقات النقدية - استثمارية",
        matched_rows_tracker=cf_matched,
        unmatched_list=data["unmatched"],
    )

    data["cf_financing"] = extract_rows_by_keywords(
        ws_cf, cf_cy, cf_py,
        [
            (["توزيعات", "ارباح"], "توزيعات أرباح مدفوعة", "neg"),
            (["جاري", "الشركاء"], "الحركة على حسابات الشركاء الجارية", "raw"),
            (["دائنون", "تمويل"], "المتحصلات من قروض ودائني تمويل إسلامي", "raw"),
            (["سداد", "قروض"], "المدفوعات لسداد القروض", "neg"),
            (["قروض"], "المتحصلات من الاقتراض", "raw"),
            (["ايجار"], "المدفوعات لالتزامات الإيجار", "neg"),
            (["تكاليف", "تمويل"], "تكاليف تمويل مدفوعة", "neg"),
        ],
        start_row=r_cf_fin_start, end_row=r_cf_fin_end,
        allowed_labels=lookups.get("cf_financing"),
        section_name="التدفقات النقدية - تمويلية",
        matched_rows_tracker=cf_matched,
        unmatched_list=data["unmatched"],
    )

    open_cash_cy, open_cash_py = 0.0, 0.0
    for r in range(r_cf_fin_start, ws_cf.max_row + 1):
        if is_row_hidden(ws_cf, r):
            continue
        lbl = norm_ar(ws_cf.cell(r, 1).value)
        if ("اول" in lbl or "بدايه" in lbl) and "نقد" in lbl:
            open_cash_cy = to_num(ws_cf.cell(r, cf_cy).value)
            open_cash_py = to_num(ws_cf.cell(r, cf_py).value)
            break
    data["cf_opening_cash"] = (open_cash_cy, open_cash_py)

    # 4) Statement of changes in equity (with the partners' current account transfer line, hidden rows ignored)
    ws_eq = find_sheet(wb, ["بيان التغيرات", "حقوق الملكيه"])
    eq_cols = {}
    header_row = 8
    for r in range(6, 12):
        if is_row_hidden(ws_eq, r):
            continue
        found = {}
        for c in range(1, ws_eq.max_column + 1):
            if is_col_hidden(ws_eq, c):
                continue
            h = norm_ar(ws_eq.cell(r, c).value)
            if "راس المال" in h:
                found["capital"] = c
            elif "قانوني" in h or "اجباري" in h:
                found["statutory"] = c
            elif "اختياري" in h:
                found["voluntary"] = c
            elif "جاري" in h:
                found["partners"] = c
            elif "مرحله" in h or "متراكمه" in h:
                found["retained"] = c
        if "capital" in found and "retained" in found:
            eq_cols = found
            header_row = r
            break

    balance_rows = [
        r for r in range(header_row + 1, min(header_row + 35, ws_eq.max_row + 1))
        if not is_row_hidden(ws_eq, r) and "الرصيد" in norm_ar(ws_eq.cell(r, 1).value)
    ]

    def read_eq_block(r_start, r_end):
        blk = {
            "open": {k: to_num(ws_eq.cell(r_start, col).value) for k, col in eq_cols.items()},
            "profit": 0.0,
            "dist_retained": 0.0,
            "partners_move": 0.0,
            "cap_inc": 0.0,
            "transfer_partners_ret": 0.0,
            "transfer_partners_part": 0.0,
            "transfer_reserve_stat": 0.0,
            "transfer_reserve_vol": 0.0,
            "transfer_reserve_ret": 0.0,
        }
        for r in range(r_start + 1, r_end):
            if is_row_hidden(ws_eq, r):
                continue
            lbl = norm_ar(ws_eq.cell(r, 1).value)
            if "ربح السنه" in lbl or "خساره السنه" in lbl or "صافي ربح" in lbl:
                blk["profit"] += to_num(ws_eq.cell(r, eq_cols["retained"]).value)
            elif "توزيعات" in lbl:
                blk["dist_retained"] += to_num(ws_eq.cell(r, eq_cols["retained"]).value)
            elif "محول" in lbl and ("جاري" in lbl or "شركاء" in lbl):
                blk["transfer_partners_ret"] += to_num(ws_eq.cell(r, eq_cols["retained"]).value)
                if "partners" in eq_cols:
                    blk["transfer_partners_part"] += to_num(ws_eq.cell(r, eq_cols["partners"]).value)
            elif "جاري الشركاء" in lbl and "partners" in eq_cols:
                blk["partners_move"] += to_num(ws_eq.cell(r, eq_cols["partners"]).value)
            elif "زياده راس المال" in lbl and "capital" in eq_cols:
                blk["cap_inc"] += to_num(ws_eq.cell(r, eq_cols["capital"]).value)
            elif "احتياط" in lbl and "محول" in lbl:
                if "statutory" in eq_cols:
                    blk["transfer_reserve_stat"] += to_num(ws_eq.cell(r, eq_cols["statutory"]).value)
                if "voluntary" in eq_cols:
                    blk["transfer_reserve_vol"] += to_num(ws_eq.cell(r, eq_cols["voluntary"]).value)
                blk["transfer_reserve_ret"] += to_num(ws_eq.cell(r, eq_cols["retained"]).value)
        return blk

    if len(balance_rows) >= 3:
        data["eq_py"] = read_eq_block(balance_rows[0], balance_rows[1])
        data["eq_cy"] = read_eq_block(balance_rows[1], balance_rows[2])
    else:
        raise ValueError("تعذر قراءة صفوف الأرصدة (3 صفوف) في شيت بيان التغيرات في حقوق الملكية.")

    # 5) Detailed disclosures (full extraction of visible lines only, hidden rows fully ignored)
    ws_n1 = find_sheet(wb, ["ايضاحات1", "ايضاحات 1", "ايضاحات"], required=False)
    ws_n2 = find_sheet(wb, ["ايضاحات 2", "ايضاحات2"], required=False) or ws_n1
    ws_fa = find_sheet(wb, ["اصول ثابته", "الممتلكات"], required=False)

    n_corp = extract_note_section(
        ws_n1,
        ["تاسيس وطبيعه نشاط", "التاسيس والنشاط", "تاسيس الشركه", "معلومات عامه", "طبيعه النشاط"],
        ["اساس الاعداد", "المعايير المصدره"],
        max_chars=5000,
        stop_on_numbered_heading=True,
    )
    n_basis = extract_note_section(
        ws_n1,
        ["اساس الاعداد", "بيان الامتثال"],
        ["المعايير المصدره", "ملخص لاهم السياسات", "التغيرات في السياسات"],
        max_chars=5000,
        stop_on_numbered_heading=True,
        allow_subnumbers=True,
    )
    n_standards = extract_note_section(
        ws_n1,
        ["المعايير المصدره", "معايير صادره", "المعايير الجديده"],
        ["ملخص لاهم السياسات", "الاراء والتقديرات"],
        max_chars=5000,
        stop_on_numbered_heading=True,
    )
    n_policies = extract_note_section(
        ws_n1,
        ["ملخص لاهم السياسات", "اهم السياسات المحاسبيه", "السياسات المحاسبيه الهامه"],
        ["النقد والنقد المعادل", "اداره المخاطر"],
        max_chars=6000,
        stop_on_numbered_heading=True,
        allow_subnumbers=True,
    )
    n_judg = extract_note_section(
        ws_n1,
        ["الاراء والتقديرات", "التقديرات والاحكام", "التقديرات المحاسبيه"],
        ["تحقيق الايراد", "الاعتراف بالايراد", "الادوات الماليه"],
        max_chars=5000,
        stop_on_numbered_heading=True,
    )
    n_rev_pol = extract_note_section(
        ws_n1,
        ["تحقيق الايراد", "الاعتراف بالايراد"],
        ["الغاء الاعتراف", "الادوات الماليه", "الممتلكات", "المخزون"],
        max_chars=5000,
        stop_on_numbered_heading=True,
    )
    n_going = extract_note_section(
        ws_n1,
        ["مبدا الاستمراريه", "الاستمراريه"],
        ["التقديرات والاحكام", "المعايير المصدره", "ملخص لاهم السياسات"],
        max_chars=3000,
    )
    n_fv = extract_note_section(
        ws_n1,
        ["قياس القيمه العادله", "القيمه العادله للادوات"],
        ["توزيعات الارباح", "اداره المخاطر", "احداث لاحقه"],
        max_chars=5000,
        stop_on_numbered_heading=True,
    )

    # Note disclosures for the financial line items in note 2 (stops automatically at the next numbered note and ignores hidden rows)
    n_cash = extract_note_section(
        ws_n2,
        ["النقد والنقد المعادل", "نقد ونقد معادل"],
        ["الذمم المدينه", "مدينون", "المخزون"],
        max_chars=4000,
        stop_on_numbered_heading=True,
    )
    n_rec = extract_note_section(
        ws_n2,
        ["الذمم المدينه", "مدينون وارصده مدينه"],
        ["المخزون", "مخزون", "مستحق من اطراف", "الذمم الدائنه"],
        max_chars=5000,
        stop_on_numbered_heading=True,
    )
    n_inv = (
        extract_note_section(
            ws_n2,
            ["مخزون", "المخزون"],
            ["مستحق من اطراف", "الذمم الدائنه", "الممتلكات", "راس المال"],
            max_chars=4000,
            stop_on_numbered_heading=True,
        )
        or extract_note_section(
            ws_n1,
            ["المخزون"],
            ["المدينون", "الذمم المدينه", "الممتلكات", "انخفاض قيمه"],
            max_chars=4000,
            stop_on_numbered_heading=True,
        )
    )
    n_rp = extract_note_section(
        ws_n2,
        ["مستحق من اطراف", "اطراف ذات صله", "المعاملات مع الاطراف"],
        ["الذمم الدائنه", "مخصص مكافاه", "راس المال", "مشروعات تحت التنفيذ"],
        max_chars=4500,
        stop_on_numbered_heading=True,
    )
    n_pay = extract_note_section(
        ws_n2,
        ["الذمم الدائنه", "دائنون وارصده دائنه"],
        ["مخصص مكافاه", "مستحق الي اطراف", "دائنون تمويل", "قروض", "راس المال"],
        max_chars=4500,
        stop_on_numbered_heading=True,
    )
    n_prov = extract_note_section(
        ws_n2,
        ["مخصص مكافاه نهايه الخدمه", "مخصص نهايه الخدمه", "مزايا الموظفين"],
        ["دائنون تمويل", "قروض", "راس المال", "احتياطي قانوني", "اداره المخاطر"],
        max_chars=4500,
        stop_on_numbered_heading=True,
    )
    n_borrow = extract_note_section(
        ws_n2,
        ["دائنون تمويل", "قروض", "تسهيلات ائتمانيه", "تمويل اسلامي"],
        ["راس المال", "احتياطي قانوني", "اداره المخاطر", "الذمم الدائنه"],
        max_chars=4500,
        stop_on_numbered_heading=True,
    )
    n_leases = extract_note_section(
        ws_n2,
        ["حق انتفاع", "عقود الايجار", "التزامات التاجير", "مطلوبات تاجير"],
        ["الذمم الدائنه", "راس المال", "مخصص مكافاه", "اداره المخاطر"],
        max_chars=4500,
        stop_on_numbered_heading=True,
    )
    n_intang = extract_note_section(
        ws_n2,
        ["موجودات غير ملموسه", "اصول غير ملموسه"],
        ["حق انتفاع", "الذمم الدائنه", "راس المال", "مخصص مكافاه"],
        max_chars=4500,
        stop_on_numbered_heading=True,
    )
    n_cap = extract_note_section(
        ws_n2,
        ["راس المال"],
        ["احتياطي قانوني", "احتياطي اجباري", "احتياطي اختياري", "اداره المخاطر"],
        max_chars=4000,
        stop_on_numbered_heading=True,
    )
    n_res = extract_note_section(
        ws_n2,
        ["احتياطي قانوني", "احتياطي اجباري", "الاحتياطيات"],
        ["اداره المخاطر", "مخاطر الائتمان", "اداره راس المال"],
        max_chars=4500,
        stop_on_numbered_heading=True,
    )
    n_risk = extract_note_section(
        ws_n2,
        ["اداره المخاطر المتعلقه", "اداره المخاطر الماليه", "اداره المخاطر"],
        ["مخاطر الائتمان", "مخاطر السيوله", "مخاطر السوق", "اداره راس المال"],
        max_chars=4500,
        stop_on_numbered_heading=True,
    )
    n_credit = extract_note_section(
        ws_n2,
        ["مخاطر الائتمان"],
        ["مخاطر السيوله", "مخاطر السوق", "اداره راس المال"],
        max_chars=4500,
        stop_on_numbered_heading=True,
    )
    n_liq = extract_note_section(
        ws_n2,
        ["مخاطر السيوله"],
        ["مخاطر السوق", "مخاطر اسعار الفائده", "اداره راس المال"],
        max_chars=4500,
        stop_on_numbered_heading=True,
    )
    n_cap_risk = extract_note_section(
        ws_n2,
        ["اداره راس المال", "اداره مخاطر راس المال"],
        ["مخصص نهايه الخدمه", "القيمه العادله", "احداث لاحقه", "الارقام المقارنه"],
        max_chars=4500,
        stop_on_numbered_heading=True,
    )
    n_ppe = extract_sheet_text(ws_fa, max_chars=4500)

    # Exact fallback text for related parties when the row is hidden in the company workbook (the VAL_DISC_RELATED_PARTY_ALWAYS rule is mandatory)
    has_rp_balance = any(
        "اطراف" in norm_ar(lbl)
        for lbl, _, _ in (data["fp_current_assets"] + data["fp_current_liab"] + data["fp_noncurrent_assets"] + data["fp_noncurrent_liab"])
    )
    rp_text = n_rp or (
        "تم الإفصاح عن المعاملات والأرصدة مع الأطراف ذات الصلة ضمن البيانات المالية."
        if has_rp_balance
        else "لا توجد أرصدة أو معاملات جوهرية مع أطراف ذات صلة خلال السنة المالية."
    )

    cap_res_combined = "\n\n".join(x for x in [n_cap, n_res] if x)

    # Disclosure text dictionary: used only for the disclosures this company actually needs
    data["disclosures"] = {
        "moci:DisclosureOfCorporateInformationRegistrationAndActivitiesExplanatory": n_corp or "شركة ذات مسئولية محدودة تعمل في دولة الكويت وفقاً لقانون الشركات الكويتي.",
        "ifrs-full:DisclosureOfBasisOfPreparationOfFinancialStatementsExplanatory": n_basis or "تم إعداد البيانات المالية وفقاً للمعايير الدولية للتقارير المالية (IFRS) وبالدينار الكويتي.",
        "ifrs-full:DisclosureOfMaterialAccountingPolicyInformationExplanatory": n_policies or "تطبق الشركة السياسات المحاسبية الهامة المتوافقة مع المعايير الدولية للتقارير المالية.",
        "ifrs-full:DisclosureOfGoingConcernExplanatory": n_going or "أُعدت البيانات المالية على أساس مبدأ الاستمرارية، ولا توجد شكوك جوهرية حول قدرة الشركة على الاستمرار.",
        "moci:DisclosureOfStandardsIssuedButNotYetImplementedExplanatory": n_standards or "المعايير والتعديلات الصادرة ولم تسر بعد ليس لها أثر جوهري على القوائم المالية.",
        "ifrs-full:DisclosureOfAccountingJudgementsAndEstimatesExplanatory": n_judg or "يتطلب إعداد البيانات المالية استخدام تقديرات وافتراضات محاسبية هامة من قبل الإدارة.",
        "ifrs-full:DisclosureOfCashAndCashEquivalentsExplanatory": n_cash or "يمثل النقد بالصندوق ولدى البنوك كما هو وارد ببيان المركز المالي.",
        "ifrs-full:DisclosureOfPropertyPlantAndEquipmentExplanatory": n_ppe or "تدرج الممتلكات والمعدات بالتكلفة ناقصاً الاستهلاك المتراكم.",
        "ifrs-full:DisclosureOfIntangibleAssetsExplanatory": n_intang or "تدرج الأصول غير الملموسة بالتكلفة ناقصاً الإطفاء المتراكم وأي خسائر انخفاض في القيمة.",
        "ifrs-full:DisclosureOfInvestmentPropertyExplanatory": "تقاس العقارات الاستثمارية وفقاً للسياسة المحاسبية المعتمدة في البيانات المالية.",
        "moci:DisclosureofRightofUseAssetsAndLeaseLiabilitiesExplanatory": n_leases or "تُقاس أصول حق الاستخدام والتزامات الإيجار وفقاً للمعيار الدولي للتقارير المالية (IFRS 16).",
        "ifrs-full:DisclosureOfIssuedCapitalExplanatory": n_cap or "رأس المال المصرح به والمصدر والمدفوع بالكامل وفقاً لعقد التأسيس.",
        "ifrs-full:DisclosureOfReservesAndOtherEquityInterestExplanatory": n_res or "الاحتياطي القانوني والاحتياطي الاختياري وفقاً لقانون الشركات الكويتي وعقد تأسيس الشركة.",
        "moci:DisclosureOfOtherEquityComponentsExplanatory": "يشمل حساب جاري الشركاء وبنود حقوق الملكية الأخرى كما في تاريخ المركز المالي.",
        "moci:DisclosureOfStaffExpensesExplanatory": "تشمل تكاليف الموظفين ومخصص مكافأة نهاية الخدمة والإجازات وفقاً لقانون العمل الكويتي.",
        "ifrs-full:DisclosureOfGeneralAndAdministrativeExpenseExplanatory": "تشمل المصاريف الإدارية والعمومية المرتبطة بتشغيل وإدارة نشاط الشركة خلال السنة.",
        "moci:DisclosureOfDepreciationAndAmortisationExpenseExplanatory": "يمثل مصروف الاستهلاك والإطفاء المحمل على السنة المالية وفقاً لجدول الأصول.",
        "moci:DisclosureOfOtherImpairmentChargeOrReversalExplanatory": "يمثل مخصص الخسائر الائتمانية المتوقعة وخسائر انخفاض القيمة المحملة خلال السنة المالية.",
        "ifrs-full:DisclosureOfRelatedPartyExplanatory": rp_text,
        "moci:DisclosureOfFinancialRiskManagementExplanatory": n_risk or "تدير الشركة المخاطر المالية الناتجة عن نشاطها الاعتيادي عبر سياسات وإجراءات إدارة المخاطر المعتمدة.",
        "ifrs-full:DisclosureOfCreditRiskExplanatory": n_credit or "تتم مراقبة مخاطر الائتمان للذمم المدينة والأرصدة لدى البنوك بشكل دوري.",
        "ifrs-full:DisclosureOfLiquidityRiskExplanatory": n_liq or "تدير الشركة مخاطر السيولة من خلال الاحتفاظ برصيد نقدي كافٍ لمواجهة الالتزامات عند استحقاقها.",
        "moci:DisclosureOfCapitalRiskManagementObjectivesExplanatory": n_cap_risk or "تهدف الإدارة عند إدارة رأس المال إلى حماية قدرة الشركة على الاستمرار وتحقيق عائد للشركاء.",
        "ifrs-full:DisclosureOfFairValueOfFinancialInstrumentsExplanatory": n_fv or "تقارب القيمة الدفترية للأدوات المالية قيمتها العادلة نظراً لقصر أجل استحقاقها.",
        "ifrs-full:DisclosureOfExpensesExplanatory": "تم عرض المصروفات حسب طبيعتها في بيان الأرباح أو الخسائر شاملة تكلفة النشاط والمصاريف الإدارية والاستهلاك والمخصصات.",
        "ifrs-full:DisclosureOfInventoriesExplanatory": n_inv or "يتم تقييم المخزون بالتكلفة أو صافي القيمة القابلة للتحقق أيهما أقل.",
        "ifrs-full:DisclosureOfProfitLossFromOperatingActivitiesExplanatory": "يمثل صافي الربح الناتج من الأنشطة التشغيلية الرئيسية للشركة خلال السنة المالية.",
        "ifrs-full:DisclosureOfProvisionsExplanatory": n_prov or "تشمل مخصص مكافأة نهاية الخدمة للموظفين والمخصصات الأخرى المحملة وفقاً للمعايير الدولية.",
        "ifrs-full:DisclosureOfRevenueExplanatory": n_rev_pol or "يتم الاعتراف بالإيراد عند انتقال السيطرة على السلع والخدمات إلى العملاء.",
        "ifrs-full:DisclosureOfShareCapitalReservesAndOtherEquityInterestExplanatory": cap_res_combined or "رأس المال والاحتياطيات والأرباح المرحلة وفقاً لعقد التأسيس وقانون الشركات الكويتي.",
        "ifrs-full:DisclosureOfTradeAndOtherPayablesExplanatory": n_pay or "تمثل الذمم الدائنة والأرصدة الدائنة الأخرى التزامات الموردين والمصروفات المستحقة.",
        "ifrs-full:DisclosureOfTradeAndOtherReceivablesExplanatory": n_rec or "تظهر الذمم المدينة والأرصدة المدينة الأخرى بصافي القيمة القابلة للتحصيل.",
        "ifrs-full:DisclosureOfBorrowingsExplanatory": n_borrow or "تم الإفصاح عن القروض والتسهيلات التمويلية وشروط سدادها ضمن البيانات المالية.",
        "ifrs-full:DisclosureOfLeasesExplanatory": n_leases or "تلتزم الشركة بمتطلبات المعيار الدولي للتقارير المالية (IFRS 16) لعقود الإيجار.",
        "ifrs-full:DisclosureOfPrepaymentsAndOtherAssetsExplanatory": "تمثل المدفوعات المقدمة والأرصدة المدينة والأصول الأخرى كما في تاريخ المركز المالي.",
        "ifrs-full:DisclosureOfOtherOperatingIncomeExplanatory": "تشمل الإيرادات التشغيلية الأخرى المحققة خلال السنة المالية.",
        "moci:DisclosureOfOtherExpensesExplanatory": "تشمل المصروفات التشغيلية الأخرى المحملة على بيان الأرباح أو الخسائر خلال السنة.",
        "moci:DisclosureOfInterestExpenseOrFinanceCostAndDistributionToDepositorsExplanatory": "تمثل تكاليف التمويل المحملة على بيان الأرباح أو الخسائر خلال السنة.",
        "moci:DisclosureOfInterestIncomeAndIslamicFinancingIncomeExplanatory": "تمثل إيرادات الفوائد وعوائد التمويل المحققة خلال السنة المالية.",
        "moci:DisclosureOfDividendIncomeExplanatory": "تمثل إيرادات توزيعات الأرباح المحققة خلال السنة المالية.",
        "moci:DisclosureOfFeesAndCommissionIncomeExplanatory": "تمثل إيرادات الأتعاب والعمولات المحققة خلال السنة المالية.",
        "moci:DisclosureOfDueToBanksExplanatory": "تمثل السحوبات على المكشوف والتسهيلات المستحقة للبنوك كما في تاريخ المركز المالي.",
        "moci:DisclosureofTermDepositsExplanatory": "تمثل الودائع لأجل لدى البنوك المحلية وفقاً لمعدلات العائد السائدة.",
        "moci:DisclosureOfTradingPropertiesExplanatory": "تدرج العقارات بغرض المتاجرة بالتكلفة أو صافي القيمة القابلة للتحقق أيهما أقل.",
        "ifrs-full:DisclosureOfRestrictedCashAndCashEquivalentsExplanatory": "يمثل النقد المحتجز مقابل ضمانات أو التزامات محددة كما في تاريخ المركز المالي.",
        "ifrs-full:DisclosureOfGoodwillExplanatory": "تخضع الشهرة لاختبار انخفاض القيمة سنوياً وفقاً للمعيار الدولي (IAS 36).",
        "moci:DisclosureOfInvestmentsInAssociatesAndJointVenturesExplanatory": "تُحتسب الاستثمارات في الشركات الزميلة والمشاريع المشتركة وفقاً لطريقة حقوق الملكية.",
        "ifrs-full:DisclosureOfSignificantInvestmentsInSubsidiariesExplanatory": "تمثل الاستثمارات في الشركات التابعة كما في تاريخ المركز المالي.",
        "moci:DisclosureOfFinancialAssetsAtFairValueThroughOtherComprehensiveIncomeExplanatory": "تقاس الموجودات المالية المدرجة بالقيمة العادلة من خلال الدخل الشامل الآخر بالقيمة العادلة.",
        "ifrs-full:DisclosureOfFinancialInstrumentsAtFairValueThroughProfitOrLossExplanatory": "تقاس الموجودات المالية المدرجة بالقيمة العادلة من خلال الأرباح أو الخسائر بالقيمة العادلة.",
        "ifrs-full:DisclosureOfOtherAssetsExplanatory": "تمثل الموجودات الأخرى غير المصنفة في بنود مستقلة كما في تاريخ المركز المالي.",
        "ifrs-full:DisclosureOfOtherLiabilitiesExplanatory": "تمثل المطلوبات الأخرى غير المصنفة في بنود مستقلة كما في تاريخ المركز المالي.",
    }

    wb.close()
    return data


# =========================================================
# 5) Write into the Qayd template (XLSM) through Excel COM, keeping the macros fully intact
# =========================================================
def clear_block(ws, start_row, end_row):
    ws.Range(f"C{start_row}:E{end_row}").ClearContents()


def fill_block(ws, start_row, end_row, items):
    clear_block(ws, start_row, end_row)
    max_slots = end_row - start_row + 1
    if len(items) > max_slots:
        raise ValueError(f"عدد البنود ({len(items)}) يتجاوز الصفوف المتاحة ({max_slots}) في {ws.Name}")
    for idx, (label, cy, py) in enumerate(items):
        r = start_row + idx
        ws.Cells(r, 3).Value = label
        ws.Cells(r, 4).Value = cy
        ws.Cells(r, 5).Value = py


def collect_active_statement_tags(ws, sheet_code, start_row, end_row):
    """Read the actual XBRL tags of the non-zero line items after the formulas are calculated."""
    tags = set()
    for r in range(start_row, end_row + 1):
        b_val = ws.Cells(r, 2).Value
        if not b_val or ":" not in str(b_val):
            continue
        cy = to_num(ws.Cells(r, 4).Value)
        py = to_num(ws.Cells(r, 5).Value)
        if abs(cy) > 1e-9 or abs(py) > 1e-9:
            tags.add((sheet_code.lower(), str(b_val).strip()))
    return tags


def populate_qayd_template(template_xlsm, source_xlsx, output_xlsm, status_cb=None):
    import pythoncom
    import win32com.client as win32

    def log(msg):
        if status_cb:
            status_cb(msg)

    log("1/4 جاري قراءة قوائم الاعتماد (Lookup) وقواعد الإيضاحات من قالب قيد...")
    lookups, always_required_discs, tag_to_required_discs = load_template_metadata(template_xlsm)

    log("2/4 جاري تحليل القوائم المالية والإيضاحات الظاهرة من ملف الشركة...")
    data = parse_company_workbook(source_xlsx, lookups)

    log("3/4 جاري تجهيز ملف الإخراج وفتح Excel في الخلفية...")
    try:
        shutil.copy2(template_xlsm, output_xlsm)
    except PermissionError:
        raise PermissionError("الملف الناتج مفتوح حالياً في برنامج Excel. يرجى إغلاقه أولاً ثم إعادة المحاولة.")

    unblock_file_windows(output_xlsm)
    abs_out = os.path.abspath(output_xlsm)

    pythoncom.CoInitialize()
    excel = None
    try:
        excel = win32.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.ScreenUpdating = False

        wb = excel.Workbooks.Open(abs_out)

        # 1) Basic data (noon, so a time-zone difference cannot shift the date)
        ws_basic = wb.Worksheets("البيانات الاساسية")
        ws_basic.Range("C4").Value = datetime.datetime(data["cy_year"], 12, 31, 12, 0)

        # 2) Statement of financial position
        log("4/4 جاري نقل القوائم المالية والإيضاحات المطبقة وحساب المعادلات...")
        ws_fp = wb.Worksheets("المركز المالي")
        fill_block(ws_fp, 11, 37, data["fp_noncurrent_assets"])
        fill_block(ws_fp, 40, 68, data["fp_current_assets"])
        fill_block(ws_fp, 74, 94, data["fp_equity"])
        fill_block(ws_fp, 99, 124, data["fp_noncurrent_liab"])
        fill_block(ws_fp, 127, 148, data["fp_current_liab"])

        # 3) Statement of profit or loss
        ws_pl = wb.Worksheets("بيان الأرباح او الخسائر")
        fill_block(ws_pl, 10, 42, data["pl_revenues"])
        fill_block(ws_pl, 47, 78, data["pl_expenses"])

        # 4) Statement of cash flows
        ws_cf = wb.Worksheets("بيان التدفقات النقدية")
        fill_block(ws_cf, 13, 55, data["cf_adjustments"])
        fill_block(ws_cf, 60, 77, data["cf_working_capital"])
        fill_block(ws_cf, 81, 87, data["cf_other_operating"])
        fill_block(ws_cf, 91, 128, data["cf_investing"])
        fill_block(ws_cf, 132, 160, data["cf_financing"])
        ws_cf.Range("D167").Value = data["cf_opening_cash"][0]
        ws_cf.Range("E167").Value = data["cf_opening_cash"][1]

        def clear_eq_inputs(ws, rows):
            for r in rows:
                ws.Range(f"D{r}:J{r}").ClearContents()
                ws.Range(f"L{r}").ClearContents()

        # 5) Equity, prior period
        ws_eq_py = wb.Worksheets("حقوق الملكية الفترة السابقة")
        clear_eq_inputs(ws_eq_py, [9, 10, 13, 14, 17, 18, 19, 20, 21])
        op = data["eq_py"]["open"]
        ws_eq_py.Range("D9").Value = op.get("capital", 0)
        ws_eq_py.Range("E9").Value = op.get("statutory", 0)
        ws_eq_py.Range("F9").Value = op.get("voluntary", 0)
        ws_eq_py.Range("J9").Value = op.get("retained", 0)
        ws_eq_py.Range("L9").Value = op.get("partners", 0)
        ws_eq_py.Range("J13").Value = data["eq_py"]["profit"]
        if data["eq_py"]["cap_inc"]:
            ws_eq_py.Range("D17").Value = data["eq_py"]["cap_inc"]
        if data["eq_py"]["transfer_partners_ret"]:
            ws_eq_py.Range("J18").Value = data["eq_py"]["transfer_partners_ret"]
        if data["eq_py"]["transfer_partners_part"]:
            ws_eq_py.Range("L18").Value = data["eq_py"]["transfer_partners_part"]
        if data["eq_py"]["transfer_reserve_stat"]:
            ws_eq_py.Range("E19").Value = data["eq_py"]["transfer_reserve_stat"]
        if data["eq_py"]["transfer_reserve_vol"]:
            ws_eq_py.Range("F19").Value = data["eq_py"]["transfer_reserve_vol"]
        if data["eq_py"]["transfer_reserve_ret"]:
            ws_eq_py.Range("J19").Value = data["eq_py"]["transfer_reserve_ret"]
        ws_eq_py.Range("J20").Value = data["eq_py"]["dist_retained"]
        ws_eq_py.Range("L20").Value = data["eq_py"]["partners_move"]

        # 6) Equity, current period (row 9 is formula-linked to the prior period, so it is left alone)
        ws_eq_cy = wb.Worksheets("حقوق الملكية الفترة الحالية")
        clear_eq_inputs(ws_eq_cy, [10, 13, 14, 17, 18, 19, 20, 21])
        ws_eq_cy.Range("J13").Value = data["eq_cy"]["profit"]
        if data["eq_cy"]["cap_inc"]:
            ws_eq_cy.Range("D17").Value = data["eq_cy"]["cap_inc"]
        if data["eq_cy"]["transfer_partners_ret"]:
            ws_eq_cy.Range("J18").Value = data["eq_cy"]["transfer_partners_ret"]
        if data["eq_cy"]["transfer_partners_part"]:
            ws_eq_cy.Range("L18").Value = data["eq_cy"]["transfer_partners_part"]
        if data["eq_cy"]["transfer_reserve_stat"]:
            ws_eq_cy.Range("E19").Value = data["eq_cy"]["transfer_reserve_stat"]
        if data["eq_cy"]["transfer_reserve_vol"]:
            ws_eq_cy.Range("F19").Value = data["eq_cy"]["transfer_reserve_vol"]
        if data["eq_cy"]["transfer_reserve_ret"]:
            ws_eq_cy.Range("J19").Value = data["eq_cy"]["transfer_reserve_ret"]
        ws_eq_cy.Range("J20").Value = data["eq_cy"]["dist_retained"]
        ws_eq_cy.Range("L20").Value = data["eq_cy"]["partners_move"]

        # Evaluate the XLOOKUP formulas first to learn which tags actually exist for this company
        excel.CalculateFullRebuild()

        active_tags = set()
        active_tags |= collect_active_statement_tags(ws_fp, "sheet_fp", 11, 151)
        active_tags |= collect_active_statement_tags(ws_pl, "sheet_pl", 10, 97)

        needed_disclosures = set(always_required_discs)
        for key in active_tags:
            if key in tag_to_required_discs:
                needed_disclosures |= tag_to_required_discs[key]

        # 7) Disclosure list: fill only the disclosures that apply and clear the rest safely
        ws_notes = wb.Worksheets("قائمة الإيضاحات")

        filled_notes = 0
        for r in range(10, 112):
            tag = ws_notes.Cells(r, 2).Value
            if not tag:
                continue
            tag_str = str(tag).strip()
            if needed_disclosures and tag_str not in needed_disclosures:
                if not ws_notes.Cells(r, 4).Locked:
                    ws_notes.Cells(r, 4).ClearContents()
                continue
            if tag_str in data["disclosures"] and data["disclosures"][tag_str]:
                ws_notes.Cells(r, 4).Value = data["disclosures"][tag_str]
                filled_notes += 1

        excel.CalculateFullRebuild()

        company_name = ws_basic.Range("C2").Value or ""

        summary = {
            "output_path": abs_out,
            "company_name": str(company_name).strip(),
            "cy_year": data["cy_year"],
            "py_year": data["py_year"],
            "assets_cy": to_num(ws_fp.Range("D70").Value),
            "assets_py": to_num(ws_fp.Range("E70").Value),
            "eq_liab_cy": to_num(ws_fp.Range("D151").Value),
            "eq_liab_py": to_num(ws_fp.Range("E151").Value),
            "profit_cy": to_num(ws_pl.Range("D81").Value),
            "profit_py": to_num(ws_pl.Range("E81").Value),
            "cf_cash_cy": to_num(ws_cf.Range("D168").Value),
            "cf_cash_py": to_num(ws_cf.Range("E168").Value),
            "fp_cash_cy": sum(v[1] for v in data["fp_current_assets"] if "نقد" in norm_ar(v[0])),
            "fp_cash_py": sum(v[2] for v in data["fp_current_assets"] if "نقد" in norm_ar(v[0])),
            "eq_end_cy": to_num(ws_eq_cy.Range("M23").Value),
            "eq_end_py": to_num(ws_eq_py.Range("M23").Value),
            "fp_eq_cy": to_num(ws_fp.Range("D95").Value),
            "fp_eq_py": to_num(ws_fp.Range("E95").Value),
            "filled_notes": filled_notes,
            "unmatched": data["unmatched"],
        }

        wb.Save()
        wb.Close(SaveChanges=True)
        unblock_file_windows(abs_out)
        return summary
    finally:
        if excel is not None:
            try:
                excel.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()


# =========================================================
# 6) Desktop interface (CustomTkinter)
# =========================================================
class MetricCard(ctk.CTkFrame):
    """A clear numeric display card with no Arabic/English overlap."""

    def __init__(self, master, title, **kwargs):
        super().__init__(
            master,
            corner_radius=12,
            border_width=1,
            border_color=("#E2E8F0", "#334155"),
            fg_color=("#FFFFFF", "#1E293B"),
            **kwargs,
        )
        self.grid_columnconfigure(0, weight=1)

        top = ctk.CTkFrame(self, fg_color="transparent")
        top.grid(row=0, column=0, sticky="ew", padx=14, pady=(12, 6))
        top.grid_columnconfigure(1, weight=1)

        self.badge = ctk.CTkLabel(
            top,
            text="بانتظار النقل",
            font=ctk.CTkFont(family="Segoe UI", size=11, weight="bold"),
            fg_color=("#F1F5F9", "#334155"),
            text_color=("#64748B", "#CBD5E1"),
            corner_radius=8,
            width=96,
            height=24,
        )
        self.badge.grid(row=0, column=0, sticky="w")

        self.title_lbl = ctk.CTkLabel(
            top,
            text=title,
            font=ctk.CTkFont(family="Segoe UI", size=13, weight="bold"),
            text_color=("#0F172A", "#F8FAFC"),
            anchor="e",
        )
        self.title_lbl.grid(row=0, column=1, sticky="e")

        self.row_cy = self._make_value_row(1, "السنة الحالية")
        self.row_py = self._make_value_row(2, "السنة السابقة", bottom_pad=12)

    def _make_value_row(self, row_idx, default_lbl, bottom_pad=4):
        frame = ctk.CTkFrame(self, fg_color="transparent")
        frame.grid(row=row_idx, column=0, sticky="ew", padx=14, pady=(2, bottom_pad))
        frame.grid_columnconfigure(0, weight=1)

        val_lbl = ctk.CTkLabel(
            frame,
            text="—",
            font=ctk.CTkFont(family="Consolas", size=13, weight="bold"),
            text_color=("#1E293B", "#E2E8F0"),
            anchor="w",
        )
        val_lbl.grid(row=0, column=0, sticky="w")

        key_lbl = ctk.CTkLabel(
            frame,
            text=default_lbl,
            font=ctk.CTkFont(family="Segoe UI", size=12),
            text_color=("#64748B", "#94A3B8"),
            anchor="e",
        )
        key_lbl.grid(row=0, column=1, sticky="e", padx=(10, 0))
        return key_lbl, val_lbl

    def reset(self):
        self.badge.configure(
            text="بانتظار النقل",
            fg_color=("#F1F5F9", "#334155"),
            text_color=("#64748B", "#CBD5E1"),
        )
        self.row_cy[0].configure(text="السنة الحالية")
        self.row_cy[1].configure(text="—")
        self.row_py[0].configure(text="السنة السابقة")
        self.row_py[1].configure(text="—")

    def update_data(self, cy_label, cy_value, py_label, py_value, status="ok", badge_text=None):
        self.row_cy[0].configure(text=cy_label)
        self.row_cy[1].configure(text=cy_value)
        self.row_py[0].configure(text=py_label)
        self.row_py[1].configure(text=py_value)

        if status == "ok":
            self.badge.configure(
                text=badge_text or "متوازن ✓",
                fg_color=("#DCFCE7", "#14532D"),
                text_color=("#166534", "#86EFAC"),
            )
        elif status == "info":
            self.badge.configure(
                text=badge_text or "تم النقل ✓",
                fg_color=("#DBEAFE", "#1E3A8A"),
                text_color=("#1D4ED8", "#93C5FD"),
            )
        else:
            self.badge.configure(
                text=badge_text or "يحتاج مراجعة ✗",
                fg_color=("#FEE2E2", "#7F1D1D"),
                text_color=("#B91C1C", "#FCA5A5"),
            )


class QaydApp(ctk.CTk):
    def __init__(self):
        super().__init__()
        ctk.set_appearance_mode("light")
        ctk.set_default_color_theme("blue")

        self.title("منظومة قيد (XBRL) — أداة النقل التلقائي للقوائم المالية")
        self.geometry("920x740")
        self.minsize(840, 680)
        self.configure(fg_color=("#F1F5F9", "#0F172A"))

        self.source_var = ctk.StringVar()
        self.template_var = ctk.StringVar()
        self.output_var = ctk.StringVar()
        self.theme_var = ctk.StringVar(value="light")
        self.last_output_path = None
        self.custom_output_chosen = False

        self._build_ui()
        self._center_window()

    def _center_window(self):
        self.update_idletasks()
        w, h = 920, 740
        sw = self.winfo_screenwidth()
        sh = self.winfo_screenheight()
        x = max(0, (sw - w) // 2)
        y = max(0, (sh - h) // 2 - 20)
        self.geometry(f"{w}x{h}+{x}+{y}")

    def _build_ui(self):
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(1, weight=1)

        header = ctk.CTkFrame(self, fg_color=("#0F355D", "#0B223D"), corner_radius=0, height=84)
        header.grid(row=0, column=0, sticky="ew")
        header.grid_columnconfigure(1, weight=1)
        header.grid_propagate(False)

        theme_switch = ctk.CTkSwitch(
            header,
            text="الوضع الليلي",
            font=ctk.CTkFont(family="Segoe UI", size=12),
            text_color="#E2E8F0",
            variable=self.theme_var,
            onvalue="dark",
            offvalue="light",
            progress_color="#38BDF8",
            command=self._toggle_theme,
        )
        theme_switch.grid(row=0, column=0, padx=24, pady=24, sticky="w")

        title_box = ctk.CTkFrame(header, fg_color="transparent")
        title_box.grid(row=0, column=1, padx=24, pady=12, sticky="e")

        ctk.CTkLabel(
            title_box,
            text="أداة النقل التلقائي لمنظومة قيد (XBRL)",
            font=ctk.CTkFont(family="Segoe UI", size=20, weight="bold"),
            text_color="#FFFFFF",
            anchor="e",
        ).pack(anchor="e")

        ctk.CTkLabel(
            title_box,
            text="تعبئة القوائم المالية والإيضاحات في قالب وزارة التجارة مع الحفاظ على الماكرو وقواعد التحقق",
            font=ctk.CTkFont(family="Segoe UI", size=12),
            text_color="#CBD5E1",
            anchor="e",
        ).pack(anchor="e", pady=(2, 0))

        main = ctk.CTkFrame(self, fg_color="transparent")
        main.grid(row=1, column=0, sticky="nsew", padx=22, pady=16)
        main.grid_columnconfigure(0, weight=1)
        main.grid_rowconfigure(2, weight=1)

        files_card = ctk.CTkFrame(
            main,
            corner_radius=14,
            border_width=1,
            border_color=("#E2E8F0", "#334155"),
            fg_color=("#FFFFFF", "#1E293B"),
        )
        files_card.grid(row=0, column=0, sticky="ew", pady=(0, 12))
        files_card.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(
            files_card,
            text="1. تحديد ملفات الشركة وقالب الوزارة",
            font=ctk.CTkFont(family="Segoe UI", size=14, weight="bold"),
            text_color=("#0F355D", "#93C5FD"),
            anchor="e",
        ).grid(row=0, column=0, columnspan=3, sticky="e", padx=16, pady=(12, 8))

        self._add_file_row(
            files_card,
            row_idx=1,
            label_text="ملف القوائم المالية للشركة (.xlsx)",
            placeholder="اختر ملف الإكسيل الخاص بالشركة...",
            var=self.source_var,
            btn_text="اختيار ملف",
            cmd=self._pick_source,
        )
        self._add_file_row(
            files_card,
            row_idx=2,
            label_text="ملف قالب منظومة قيد (.xlsm)",
            placeholder="اختر قالب قيد الرسمي المحمّل من الوزارة...",
            var=self.template_var,
            btn_text="اختيار قالب",
            cmd=self._pick_template,
        )
        self._add_file_row(
            files_card,
            row_idx=3,
            label_text="مسار حفظ الملف الجاهز (.xlsm)",
            placeholder="يُنشأ تلقائياً بجانب ملف الشركة (يمكن تغييره)",
            var=self.output_var,
            btn_text="تغيير المسار",
            cmd=self._pick_output,
            bottom_pad=14,
            subtle=True,
        )

        action_card = ctk.CTkFrame(
            main,
            corner_radius=14,
            border_width=1,
            border_color=("#E2E8F0", "#334155"),
            fg_color=("#FFFFFF", "#1E293B"),
        )
        action_card.grid(row=1, column=0, sticky="ew", pady=(0, 12))
        action_card.grid_columnconfigure(0, weight=1)

        btn_row = ctk.CTkFrame(action_card, fg_color="transparent")
        btn_row.grid(row=0, column=0, sticky="ew", padx=16, pady=(12, 8))

        self.run_btn = ctk.CTkButton(
            btn_row,
            text="▶  بدء نقل البيانات وتجهيز ملف قيد",
            font=ctk.CTkFont(family="Segoe UI", size=14, weight="bold"),
            fg_color="#16803C",
            hover_color="#11632E",
            text_color="#FFFFFF",
            corner_radius=10,
            height=42,
            width=260,
            command=self._start_transfer,
        )
        self.run_btn.pack(side="right")

        self.open_excel_btn = ctk.CTkButton(
            btn_row,
            text="فتح الملف الناتج في Excel",
            font=ctk.CTkFont(family="Segoe UI", size=13, weight="bold"),
            fg_color="#0F355D",
            hover_color="#0A2542",
            text_color="#FFFFFF",
            corner_radius=10,
            height=42,
            width=195,
            state="disabled",
            command=self._open_output_excel,
        )
        self.open_excel_btn.pack(side="right", padx=(0, 10))

        self.open_folder_btn = ctk.CTkButton(
            btn_row,
            text="فتح مجلد الحفظ",
            font=ctk.CTkFont(family="Segoe UI", size=13),
            fg_color=("#E2E8F0", "#334155"),
            hover_color=("#CBD5E1", "#475569"),
            text_color=("#1E293B", "#F8FAFC"),
            corner_radius=10,
            height=42,
            width=135,
            state="disabled",
            command=self._open_output_folder,
        )
        self.open_folder_btn.pack(side="right", padx=(0, 10))

        self.status_lbl = ctk.CTkLabel(
            action_card,
            text="جاهز — اختر ملف الشركة وقالب قيد ثم اضغط بدء النقل.",
            font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
            text_color=("#475569", "#CBD5E1"),
            anchor="e",
        )
        self.status_lbl.grid(row=1, column=0, sticky="ew", padx=16, pady=(0, 4))

        self.progress = ctk.CTkProgressBar(
            action_card,
            height=8,
            corner_radius=4,
            progress_color="#16803C",
            fg_color=("#E2E8F0", "#334155"),
        )
        self.progress.grid(row=2, column=0, sticky="ew", padx=16, pady=(0, 12))
        self.progress.set(0)

        self.tabs = ctk.CTkTabview(
            main,
            corner_radius=14,
            fg_color=("#FFFFFF", "#1E293B"),
            border_width=1,
            border_color=("#E2E8F0", "#334155"),
            segmented_button_selected_color="#0F355D",
            segmented_button_selected_hover_color="#0A2542",
            segmented_button_unselected_color=("#64748B", "#334155"),
            segmented_button_unselected_hover_color=("#475569", "#475569"),
            text_color="#FFFFFF",
        )
        self.tabs.grid(row=2, column=0, sticky="nsew")

        tab_summary = self.tabs.add("ملخص التوازن")
        tab_details = self.tabs.add("تفاصيل البنود والملاحظات")
        self.tabs.set("ملخص التوازن")

        tab_summary.grid_columnconfigure(0, weight=1)
        tab_summary.grid_columnconfigure(1, weight=1)

        self.card_pl = MetricCard(tab_summary, "بيان الأرباح أو الخسائر (صافي الربح)")
        self.card_pl.grid(row=0, column=0, sticky="nsew", padx=(6, 6), pady=(6, 6))

        self.card_bs = MetricCard(tab_summary, "المركز المالي (الموجودات = الحقوق والخصوم)")
        self.card_bs.grid(row=0, column=1, sticky="nsew", padx=(6, 6), pady=(6, 6))

        self.card_eq = MetricCard(tab_summary, "حقوق الملكية آخر الفترة")
        self.card_eq.grid(row=1, column=0, sticky="nsew", padx=(6, 6), pady=(6, 6))

        self.card_cf = MetricCard(tab_summary, "النقد آخر الفترة (التدفقات = الميزانية)")
        self.card_cf.grid(row=1, column=1, sticky="nsew", padx=(6, 6), pady=(6, 6))

        footer_bar = ctk.CTkFrame(
            tab_summary,
            corner_radius=10,
            fg_color=("#F8FAFC", "#0F172A"),
            border_width=1,
            border_color=("#E2E8F0", "#334155"),
        )
        footer_bar.grid(row=2, column=0, columnspan=2, sticky="ew", padx=6, pady=(6, 4))
        footer_bar.grid_columnconfigure(0, weight=1)
        footer_bar.grid_columnconfigure(1, weight=1)

        self.match_pill = ctk.CTkLabel(
            footer_bar,
            text="حالة مطابقة البنود: بانتظار التشغيل",
            font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
            text_color=("#475569", "#CBD5E1"),
            anchor="w",
        )
        self.match_pill.grid(row=0, column=0, sticky="w", padx=14, pady=10)

        self.notes_pill = ctk.CTkLabel(
            footer_bar,
            text="الإيضاحات التفصيلية المعبأة: —",
            font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
            text_color=("#0F355D", "#93C5FD"),
            anchor="e",
        )
        self.notes_pill.grid(row=0, column=1, sticky="e", padx=14, pady=10)

        tab_details.grid_columnconfigure(0, weight=1)
        tab_details.grid_rowconfigure(0, weight=1)

        self.details_scroll = ctk.CTkScrollableFrame(
            tab_details,
            fg_color=("#F8FAFC", "#0F172A"),
            corner_radius=10,
        )
        self.details_scroll.grid(row=0, column=0, sticky="nsew", padx=6, pady=6)
        self.details_scroll.grid_columnconfigure(0, weight=1)

        self._render_details_placeholder("سيظهر هنا تقرير تفصيلي لأي بند يحتاج مراجعة أو تفاصيل التنفيذ بعد بدء النقل.")

    def _add_file_row(self, parent, row_idx, label_text, placeholder, var, btn_text, cmd, bottom_pad=6, subtle=False):
        btn_fg = ("#E2E8F0", "#334155") if subtle else ("#0F355D", "#2563EB")
        btn_hover = ("#CBD5E1", "#475569") if subtle else ("#0A2542", "#1D4ED8")
        btn_txt = ("#1E293B", "#F8FAFC") if subtle else "#FFFFFF"

        ctk.CTkButton(
            parent,
            text=btn_text,
            font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
            fg_color=btn_fg,
            hover_color=btn_hover,
            text_color=btn_txt,
            corner_radius=8,
            width=106,
            height=34,
            command=cmd,
        ).grid(row=row_idx, column=0, padx=(16, 8), pady=(3, bottom_pad))

        ctk.CTkEntry(
            parent,
            textvariable=var,
            placeholder_text=placeholder,
            font=ctk.CTkFont(family="Segoe UI", size=12),
            height=34,
            corner_radius=8,
            justify="left",
        ).grid(row=row_idx, column=1, padx=4, pady=(3, bottom_pad), sticky="ew")

        ctk.CTkLabel(
            parent,
            text=label_text,
            font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
            text_color=("#334155", "#E2E8F0"),
            width=195,
            anchor="e",
        ).grid(row=row_idx, column=2, padx=(8, 16), pady=(3, bottom_pad), sticky="e")

    def _toggle_theme(self):
        ctk.set_appearance_mode(self.theme_var.get())

    def _clear_details(self):
        for child in self.details_scroll.winfo_children():
            child.destroy()

    def _render_details_placeholder(self, text, is_error=False, is_success=False):
        self._clear_details()
        color = ("#B91C1C", "#FCA5A5") if is_error else (("#15803D", "#86EFAC") if is_success else ("#64748B", "#94A3B8"))
        ctk.CTkLabel(
            self.details_scroll,
            text=text,
            font=ctk.CTkFont(family="Segoe UI", size=13, weight="bold" if (is_error or is_success) else "normal"),
            text_color=color,
            justify="right",
            anchor="e",
            wraplength=760,
        ).grid(row=0, column=0, sticky="ew", padx=14, pady=18)

    def _pick_source(self):
        path = filedialog.askopenfilename(
            title="اختر ملف القوائم المالية للشركة",
            filetypes=[("Excel Files", "*.xlsx")],
        )
        if path:
            self.source_var.set(path)
            if not self.custom_output_chosen or not self.output_var.get().strip():
                folder = os.path.dirname(path)
                base = sanitize_filename(os.path.splitext(os.path.basename(path))[0])
                self.output_var.set(os.path.join(folder, f"{base}_قيد_جاهز.xlsm"))

    def _pick_template(self):
        path = filedialog.askopenfilename(
            title="اختر قالب منظومة قيد (.xlsm)",
            filetypes=[("Excel Macro-Enabled", "*.xlsm")],
        )
        if path:
            self.template_var.set(path)

    def _pick_output(self):
        path = filedialog.asksaveasfilename(
            title="حدد مكان واسم الملف الناتج",
            defaultextension=".xlsm",
            filetypes=[("Excel Macro-Enabled", "*.xlsm")],
        )
        if path:
            self.custom_output_chosen = True
            self.output_var.set(path)

    def _set_status(self, text, tone="neutral"):
        colors = {
            "neutral": ("#475569", "#CBD5E1"),
            "working": ("#0F355D", "#93C5FD"),
            "success": ("#15803D", "#86EFAC"),
            "error": ("#B91C1C", "#FCA5A5"),
        }
        self.status_lbl.configure(text=text, text_color=colors.get(tone, colors["neutral"]))

    def _start_transfer(self):
        src = self.source_var.get().strip()
        tpl = self.template_var.get().strip()
        out = self.output_var.get().strip()

        if not src or not os.path.exists(src):
            messagebox.showwarning("تنبيه", "يرجى اختيار ملف القوائم المالية للشركة (.xlsx) أولاً.")
            return
        if not tpl or not os.path.exists(tpl):
            messagebox.showwarning("تنبيه", "يرجى اختيار ملف قالب منظومة قيد (.xlsm) أولاً.")
            return

        if not out:
            folder = os.path.dirname(src)
            base = sanitize_filename(os.path.splitext(os.path.basename(src))[0])
            out = os.path.join(folder, f"{base}_قيد_جاهز.xlsm")
            self.output_var.set(out)
        else:
            folder = os.path.dirname(out) or os.path.dirname(src)
            fname = sanitize_filename(os.path.splitext(os.path.basename(out))[0]) + ".xlsm"
            out = os.path.join(folder, fname)
            self.output_var.set(out)

        if os.path.abspath(out) == os.path.abspath(tpl):
            messagebox.showerror("خطأ", "لا يمكن الكتابة فوق القالب الأصلي مباشرة. يرجى اختيار اسم مختلف للملف الناتج.")
            return

        self.run_btn.configure(state="disabled")
        self.open_excel_btn.configure(state="disabled")
        self.open_folder_btn.configure(state="disabled")
        self.card_bs.reset()
        self.card_pl.reset()
        self.card_cf.reset()
        self.card_eq.reset()
        self.match_pill.configure(text="جاري فحص البنود...", text_color=("#475569", "#CBD5E1"))
        self.notes_pill.configure(text="جاري تعبئة الإيضاحات...")
        self._render_details_placeholder("جاري تنفيذ النقل وحساب معادلات Excel في الخلفية... يرجى الانتظار.")

        self.progress.configure(mode="indeterminate")
        self.progress.start()
        self._set_status("جاري بدء عملية النقل...", "working")

        thread = threading.Thread(target=self._worker, args=(tpl, src, out), daemon=True)
        thread.start()

    def _worker(self, tpl, src, out):
        try:
            summary = populate_qayd_template(
                tpl,
                src,
                out,
                status_cb=lambda m: self.after(0, lambda msg=m: self._set_status(msg, "working")),
            )
            self.after(0, lambda res=summary: self._on_success(res))
        except Exception as exc:
            err_msg = str(exc)
            err_detail = traceback.format_exc()
            self.after(0, lambda m=err_msg, d=err_detail: self._on_error(m, d))

    def _on_success(self, s):
        self.progress.stop()
        self.progress.configure(mode="determinate")
        self.progress.set(1.0)

        self.run_btn.configure(state="normal")
        self.open_excel_btn.configure(state="normal")
        self.open_folder_btn.configure(state="normal")
        self.last_output_path = s["output_path"]

        cy, py = s["cy_year"], s["py_year"]

        bal_cy = abs(s["assets_cy"] - s["eq_liab_cy"]) < 0.01
        bal_py = abs(s["assets_py"] - s["eq_liab_py"]) < 0.01
        cash_cy = abs(s["cf_cash_cy"] - s["fp_cash_cy"]) < 0.01
        cash_py = abs(s["cf_cash_py"] - s["fp_cash_py"]) < 0.01
        eq_cy = abs(s["eq_end_cy"] - s["fp_eq_cy"]) < 0.01
        eq_py = abs(s["eq_end_py"] - s["fp_eq_py"]) < 0.01

        self.card_bs.update_data(
            f"سنة {cy}",
            f"{s['assets_cy']:,.2f}  |  {s['eq_liab_cy']:,.2f}",
            f"سنة {py}",
            f"{s['assets_py']:,.2f}  |  {s['eq_liab_py']:,.2f}",
            status="ok" if (bal_cy and bal_py) else "err",
            badge_text="متوازن ✓" if (bal_cy and bal_py) else "فرق توازن ✗",
        )

        self.card_pl.update_data(
            f"صافي ربح {cy}",
            f"{s['profit_cy']:,.2f}",
            f"صافي ربح {py}",
            f"{s['profit_py']:,.2f}",
            status="info",
            badge_text="تم النقل ✓",
        )

        self.card_cf.update_data(
            f"سنة {cy}",
            f"{s['cf_cash_cy']:,.2f}  |  {s['fp_cash_cy']:,.2f}",
            f"سنة {py}",
            f"{s['cf_cash_py']:,.2f}  |  {s['fp_cash_py']:,.2f}",
            status="ok" if (cash_cy and cash_py) else "err",
            badge_text="مطابق ✓" if (cash_cy and cash_py) else "فرق نقد ✗",
        )

        self.card_eq.update_data(
            f"سنة {cy}",
            f"{s['eq_end_cy']:,.2f}  |  {s['fp_eq_cy']:,.2f}",
            f"سنة {py}",
            f"{s['eq_end_py']:,.2f}  |  {s['fp_eq_py']:,.2f}",
            status="ok" if (eq_cy and eq_py) else "err",
            badge_text="مطابق ✓" if (eq_cy and eq_py) else "فرق حقوق ✗",
        )

        self.notes_pill.configure(text=f"الإيضاحات التفصيلية المعبأة: {s['filled_notes']} إيضاحاً")

        if s["unmatched"]:
            self.match_pill.configure(
                text=f"تنبيه: توجد {len(s['unmatched'])} بنود غير مصنفة — راجع تبويب التفاصيل",
                text_color=("#B45309", "#FCD34D"),
            )
            self._render_unmatched_items(s["unmatched"], cy, py)
            self.tabs.set("تفاصيل البنود والملاحظات")
        else:
            self.match_pill.configure(
                text="حالة المطابقة: جميع البنود الظاهرة مطابقة بالكامل ✓",
                text_color=("#15803D", "#86EFAC"),
            )
            self._render_details_placeholder(
                "تمت مطابقة كافة البنود الظاهرة غير الصفرية في القوائم المالية وتعبئة الإيضاحات المطبقة بنجاح.\n"
                "الخطوة التالية: اضغط (فتح الملف الناتج في Excel) ثم اضغط زر (التحقق من البيانات المالية المدخلة) في شيت البيانات الاساسية.",
                is_success=True,
            )
            self.tabs.set("ملخص التوازن")

        self._set_status("تم نقل البيانات وحفظ ملف قيد بنجاح — يمكنك فتحه الآن في Excel للتحقق.", "success")
        messagebox.showinfo(
            "تم بنجاح",
            "تم نقل القوائم المالية والإيضاحات وحفظ الملف بنجاح.\nيمكنك الآن فتح الملف والضغط على زر التحقق في شيت البيانات الاساسية.",
        )

    def _render_unmatched_items(self, items, cy, py):
        self._clear_details()
        ctk.CTkLabel(
            self.details_scroll,
            text=f"البنود التالية تحتوي على أرقام في ملف الشركة ولم تتطابق تلقائياً مع القاموس ({len(items)} بند):",
            font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
            text_color=("#B45309", "#FCD34D"),
            anchor="e",
        ).grid(row=0, column=0, sticky="e", padx=12, pady=(8, 8))

        for idx, (sec, row_i, lbl, cy_v, py_v) in enumerate(items, start=1):
            row_card = ctk.CTkFrame(
                self.details_scroll,
                corner_radius=8,
                fg_color=("#FFFFFF", "#1E293B"),
                border_width=1,
                border_color=("#FDE68A", "#78350F"),
            )
            row_card.grid(row=idx, column=0, sticky="ew", padx=10, pady=4)
            row_card.grid_columnconfigure(1, weight=1)

            ctk.CTkLabel(
                row_card,
                text=f"{cy}: {cy_v:,.2f}   |   {py}: {py_v:,.2f}",
                font=ctk.CTkFont(family="Consolas", size=12, weight="bold"),
                text_color=("#0F172A", "#F8FAFC"),
                anchor="w",
            ).grid(row=0, column=0, sticky="w", padx=12, pady=8)

            ctk.CTkLabel(
                row_card,
                text=f"{lbl}   ({sec} - صف {row_i})",
                font=ctk.CTkFont(family="Segoe UI", size=12),
                text_color=("#334155", "#E2E8F0"),
                anchor="e",
            ).grid(row=0, column=1, sticky="e", padx=12, pady=8)

    def _on_error(self, msg, detail):
        self.progress.stop()
        self.progress.configure(mode="determinate")
        self.progress.set(0.0)
        self.run_btn.configure(state="normal")
        self._set_status(f"حدث خطأ: {msg}", "error")

        self._clear_details()
        ctk.CTkLabel(
            self.details_scroll,
            text=f"تعذر إتمام عملية النقل:\n{msg}",
            font=ctk.CTkFont(family="Segoe UI", size=13, weight="bold"),
            text_color=("#B91C1C", "#FCA5A5"),
            anchor="e",
            justify="right",
            wraplength=760,
        ).grid(row=0, column=0, sticky="ew", padx=12, pady=(10, 6))

        err_box = ctk.CTkTextbox(
            self.details_scroll,
            font=ctk.CTkFont(family="Consolas", size=11),
            height=140,
            corner_radius=8,
        )
        err_box.grid(row=1, column=0, sticky="ew", padx=12, pady=(0, 10))
        err_box.insert("1.0", detail)
        err_box.configure(state="disabled")

        self.tabs.set("تفاصيل البنود والملاحظات")
        messagebox.showerror(
            "خطأ أثناء التنفيذ",
            f"تعذر إتمام النقل:\n{msg}\n\nتأكد من إغلاق ملفات Excel المفتوحة ثم حاول مرة أخرى.",
        )

    def _open_output_excel(self):
        if self.last_output_path and os.path.exists(self.last_output_path):
            os.startfile(self.last_output_path)

    def _open_output_folder(self):
        if self.last_output_path and os.path.exists(self.last_output_path):
            os.startfile(os.path.dirname(self.last_output_path))


if __name__ == "__main__":
    app = QaydApp()
    app.mainloop()
