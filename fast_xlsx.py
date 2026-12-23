"""
fast_xlsx.py
قراءة وتصدير سريع لملفات Excel عبر مكتبتين مفتوحتي المصدر:
- python-calamine: قراءة قيم ملفات xlsx بسرعة كبيرة (قيم مخزنة فقط، بدون تنسيقات).
- xlsxwriter: تصدير مصنف كامل (قيم + معادلات + قيم محسوبة مخزنة) بسرعة.

لا يعتمد على Qt عند الاستيراد، ويعمل بدون المكتبتين مع رسائل واضحة.
"""

from __future__ import annotations

import datetime
import os
import re
from typing import Any

try:
    from python_calamine import CalamineWorkbook as _CalamineWorkbook
    HAS_CALAMINE = True
except Exception:  # pragma: no cover
    _CalamineWorkbook = None
    HAS_CALAMINE = False

try:
    import xlsxwriter as _xlsxwriter
    HAS_XLSXWRITER = True
except Exception:  # pragma: no cover
    _xlsxwriter = None
    HAS_XLSXWRITER = False

MAX_READ_ROWS = 50000
MAX_READ_COLS = 200
MAX_EXPORT_CELLS = 200000
NUM_RE = re.compile(r"^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$")
INVALID_SHEET_CHARS = re.compile(r"[:\\/?*\[\]]")


def capabilities() -> dict:
    return {"calamine": HAS_CALAMINE, "xlsxwriter": HAS_XLSXWRITER}


def format_cell_value(value: Any) -> str:
    """تحويل قيمة خلية من calamine إلى نص مناسب للعرض."""
    if value is None:
        return ""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, float):
        if value != value or value in (float("inf"), float("-inf")):
            return str(value)
        if value.is_integer():
            return str(int(value))
        return format(value, ".15g")
    if isinstance(value, datetime.datetime):
        if value.hour == 0 and value.minute == 0 and value.second == 0:
            return value.strftime("%Y-%m-%d")
        return value.strftime("%Y-%m-%d %H:%M")
    if isinstance(value, datetime.date):
        return value.strftime("%Y-%m-%d")
    if isinstance(value, datetime.time):
        return value.strftime("%H:%M:%S")
    return str(value)


# ==============================================================================
# القراءة السريعة (python-calamine)
# ==============================================================================

def _trim_rows(rows: list[list[Any]]) -> list[list[Any]]:
    while rows and not any(v not in (None, "") for v in rows[-1]):
        rows.pop()
    if not rows:
        return []
    max_len = 0
    for row in rows:
        last = len(row)
        while last > 0 and row[last - 1] in (None, ""):
            last -= 1
        if last > max_len:
            max_len = last
    return [list(row[:max_len]) for row in rows]


def read_workbook_matrices(path: str, *, max_rows: int = MAX_READ_ROWS,
                           max_cols: int = MAX_READ_COLS) -> list[tuple[str, list[list[Any]]]]:
    """
    قراءة كل أوراق ملف xlsx وإرجاع [(اسم الورقة، الصفوف)].
    القيم فقط (cached values)؛ المعادلات غير المحسوبة قد تظهر فارغة.
    """
    target = os.fspath(path)
    if not os.path.exists(target):
        raise FileNotFoundError(target)
    if not HAS_CALAMINE:
        raise RuntimeError("مكتبة python-calamine غير مثبتة.")
    wb = _CalamineWorkbook.from_path(target)
    try:
        names = list(wb.sheet_names)
    except Exception:
        names = []
    result: list[tuple[str, list[list[Any]]]] = []
    for name in names:
        try:
            sheet = wb.get_sheet_by_name(name)
            rows = sheet.to_python(skip_empty_area=False)
        except Exception:
            rows = []
        if max_cols and rows:
            rows = [r[:max_cols] for r in rows]
        if max_rows and len(rows) > max_rows:
            rows = rows[:max_rows]
        result.append((str(name), _trim_rows(rows)))
    try:
        wb.close()
    except Exception:
        pass
    return result


def workbook_to_text(path: str, *, max_sheets: int = 3, max_rows: int = 80,
                     max_cols: int = 20, max_chars: int = 12000) -> str:
    """نص مختصر لمحتوى ملف xlsx (لإرفاقه مع رسائل الذكاء الاصطناعي)."""
    sheets = read_workbook_matrices(path, max_rows=max_rows, max_cols=max_cols)
    sections: list[str] = []
    for name, rows in sheets[:max_sheets]:
        lines: list[str] = []
        for row in rows[:max_rows]:
            vals = [format_cell_value(v) for v in row[:max_cols]]
            if any(v.strip() for v in vals):
                lines.append(" | ".join(vals))
        if lines:
            sections.append(f"[{name}]\n" + "\n".join(lines))
    return "\n\n".join(sections)[:max_chars]


# ==============================================================================
# التصدير السريع (xlsxwriter)
# ==============================================================================

def _safe_sheet_name(name: str, fallback: str, used: set[str]) -> str:
    base = INVALID_SHEET_CHARS.sub("_", str(name or "")).strip()[:31] or fallback
    candidate = base
    k = 2
    while candidate.lower() in used:
        suffix = f" ({k})"
        candidate = base[:31 - len(suffix)] + suffix
        k += 1
    used.add(candidate.lower())
    return candidate


def _write_cell_value(ws, r: int, c: int, raw: str) -> None:
    s = str(raw or "")
    if s == "":
        return
    stripped = s.strip()
    if NUM_RE.match(stripped):
        try:
            ws.write_number(r, c, float(stripped) if any(ch in stripped for ch in ".eE") else int(stripped))
            return
        except (ValueError, OverflowError):
            pass
    upper = stripped.upper()
    if upper in ("TRUE", "FALSE") and stripped == upper:
        ws.write_boolean(r, c, upper == "TRUE")
        return
    if stripped.startswith("="):
        ws.write_string(r, c, s)
        return
    ws.write_string(r, c, s)


def _formula_cached_value(display: str) -> Any:
    s = str(display or "").strip()
    if s == "":
        return ""
    if NUM_RE.match(s):
        try:
            return float(s) if any(ch in s for ch in ".eE") else int(s)
        except (ValueError, OverflowError):
            return s
    upper = s.upper()
    if upper in ("TRUE", "FALSE"):
        return upper == "TRUE"
    return s


def export_workbook_fast_xlsx(editor, path: str) -> str:
    """
    تصدير كل أوراق المحرر إلى xlsx بسرعة عبر xlsxwriter.
    يكتب القيم والمعادلات (مع ترجمة الأسماء العربية إن أمكن) والقيمة المعروضة كمخزنة.
    لا ينسخ التنسيقات أو الصور؛ مخصص للتصدير السريع والملفات الكبيرة.
    """
    if not HAS_XLSXWRITER:
        raise RuntimeError("مكتبة xlsxwriter غير مثبتة.")
    from formualizer_bridge import translate_formula
    target = os.fspath(path)
    if not target.lower().endswith(".xlsx"):
        target += ".xlsx"
    tabs = editor.sheets_tabs
    wb = _xlsxwriter.Workbook(target)
    used_names: set[str] = set()
    written = 0
    truncated = False
    try:
        for idx in range(int(tabs.count())):
            table = tabs.widget(idx)
            if table is None:
                continue
            ws = wb.add_worksheet(_safe_sheet_name(tabs.tabText(idx), f"Sheet{idx + 1}", used_names))
            n_rows = min(int(table.rowCount()), 100000)
            n_cols = min(int(table.columnCount()), 1000)
            for r in range(n_rows):
                for c in range(n_cols):
                    it = table.item(r, c)
                    if it is None:
                        continue
                    raw = ""
                    try:
                        raw = table.get_raw_cell_text(r, c) if hasattr(table, "get_raw_cell_text") else it.text()
                    except Exception:
                        raw = ""
                    if raw == "":
                        continue
                    if written >= MAX_EXPORT_CELLS:
                        truncated = True
                        break
                    if str(raw).startswith("="):
                        formula = translate_formula(str(raw))
                        cached = _formula_cached_value(it.text())
                        ws.write_formula(r, c, formula, None, cached)
                    else:
                        _write_cell_value(ws, r, c, raw)
                    written += 1
                if truncated:
                    break
            if truncated:
                break
    finally:
        wb.close()
    return target


# ==============================================================================
# الفتح السريع (قيم فقط) داخل الجداول
# ==============================================================================

def open_xlsx_fast_values(editor, path: str) -> int:
    """
    فتح سريع لملف xlsx: يملأ أوراق المحرر بالقيم المخزنة فقط (بدون تنسيقات ولا صور).
    يرجع عدد الأوراق التي فُتحت. لا يستخدمه إلا عند طلب المستخدم الفتح السريع.
    """
    from PySide6.QtWidgets import QTableWidgetItem
    sheets = read_workbook_matrices(path)
    if not sheets:
        raise ValueError("الملف لا يحتوي على أوراق قابلة للقراءة.")
    tabs = editor.sheets_tabs
    while tabs.count() > 0:
        w = tabs.widget(0)
        tabs.removeTab(0)
        if w is not None:
            w.deleteLater()
    opened = 0
    for name, rows in sheets:
        if not rows:
            rows = [[""]]
        n_cols = max(len(r) for r in rows)
        n_rows = len(rows)
        if n_rows > MAX_READ_ROWS or n_cols > MAX_READ_COLS:
            raise ValueError("حجم الورقة يتجاوز الحد الآمن للفتح السريع.")
        table = editor.add_new_sheet(name)
        try:
            if n_rows + 15 > table.rowCount():
                table.setRowCount(n_rows + 15)
            if n_cols + 5 > table.columnCount():
                table.setColumnCount(n_cols + 5)
                table.refresh_headers()
        except Exception:
            pass
        for r, row in enumerate(rows):
            for c, value in enumerate(row):
                text = format_cell_value(value)
                if text == "":
                    continue
                table.setItem(r, c, QTableWidgetItem(text))
        opened += 1
    return opened
