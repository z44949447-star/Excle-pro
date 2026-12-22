"""
duckdb_engine.py
محرك البيانات الضخمة والتحليل السريع والاتصالات الخارجية:
1) الجداول المحورية الفورية (Smart Pivot Table) + PivotTables الموصى بها + تحويل النطاق لجدول (Table).
2) التنظيف الفوري للبيانات ومدقق صحة البيانات (Data Health Check).
3) استعلام واستعراض ملفات CSV / Parquet / JSON الضخمة عبر SQL داخل QThread مع إلغاء فوري.
4) استيراد البيانات من الويب (JSON / CSV / HTML Tables) + تحديث الكل (Refresh All) وإدارة الاتصالات.
5) الربط بتبويبي إدراج (ribbon_pages[1]) وبيانات (ribbon_pages[3]) وأدوات الذكاء.
"""

from __future__ import annotations

import csv
import datetime
from decimal import Decimal, ROUND_HALF_UP, localcontext
from html.parser import HTMLParser
import io
import json
import math
import os
import re
import urllib.request

from PySide6.QtCore import QThread, Qt, Signal
from PySide6.QtGui import QColor
from PySide6.QtWidgets import (
    QCheckBox,
    QComboBox,
    QDialog,
    QFileDialog,
    QFormLayout,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMessageBox,
    QPushButton,
    QTableWidget,
    QTableWidgetItem,
    QTextEdit,
    QVBoxLayout,
)

from excel_features import ROLE_BORDER, ROLE_FORMULA
from formulas_engine import col_index_to_letter
from i18n import is_rtl
from theme_icons import get_dialog_stylesheet

try:
    import duckdb
    HAS_DUCKDB = True
except ImportError:
    HAS_DUCKDB = False


_EXCEL_ERROR_TOKENS = (
    "#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A",
    "#NUM!", "#NULL!", "#ERROR!", "#CALC!", "#SPILL!",
)
MAX_WEB_BYTES = 5 * 1024 * 1024


# ==============================================================================
# 1. دوال استخراج وتحميل جدول الورقة إلى DuckDB
# ==============================================================================

def _round_half_up(value: float, digits: int = 2) -> float:
    with localcontext() as context:
        context.prec = 400
        return float(Decimal(str(value)).quantize(Decimal(1).scaleb(-digits), rounding=ROUND_HALF_UP))


def _to_num_or_none(val: str) -> float | None:
    s = str(val or "").strip()
    is_percent = s.endswith("%")
    for token in (",", "ر.س", "SAR", "USD", "$", "%", "€", "£"):
        s = s.replace(token, "")
    s = s.strip()
    if not s:
        return None
    try:
        n = float(s)
        if not math.isfinite(n):
            return None
        return n / 100.0 if is_percent else n
    except ValueError:
        return None


def _parse_date_iso(val: str) -> str | None:
    s = str(val or "").strip()
    if not s:
        return None
    for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%d-%m-%Y", "%d/%m/%Y", "%m/%d/%Y", "%d.%m.%Y"):
        try:
            return datetime.datetime.strptime(s, fmt).strftime("%Y-%m-%d")
        except ValueError:
            pass
    return None


def _unique_sheet_name(editor, base_name: str) -> str:
    existing = {editor.sheets_tabs.tabText(i).strip().lower() for i in range(editor.sheets_tabs.count())}
    if base_name.strip().lower() not in existing:
        return base_name
    n = 2
    while f"{base_name} ({n})".lower() in existing:
        n += 1
    return f"{base_name} ({n})"


def _detect_table_bounds(table) -> tuple[int, int, int, int] | None:
    if table is None:
        return None
    ranges = table.selectedRanges()
    if ranges and (ranges[0].rowCount() > 1 or ranges[0].columnCount() > 1):
        rng = ranges[0]
        r1, c1, r2, c2 = rng.topRow(), rng.leftColumn(), rng.bottomRow(), rng.rightColumn()
        if r2 - r1 >= 2 and table.columnSpan(r1, c1) > 1 and table.columnSpan(r1, c1) >= (c2 - c1 + 1):
            r1 += 1
        return r1, c1, r2, c2

    r_lim = min(table.rowCount(), 5000)
    c_lim = min(table.columnCount(), 60)
    non_empty = [
        (r, c)
        for r in range(r_lim)
        for c in range(c_lim)
        if table.item(r, c) and table.item(r, c).text().strip()
    ]
    if not non_empty:
        return None
    r1 = min(r for r, _ in non_empty)
    r2 = max(r for r, _ in non_empty)
    c1 = min(c for _, c in non_empty)
    c2 = max(c for _, c in non_empty)
    if r2 - r1 >= 2 and table.columnSpan(r1, c1) > 1 and table.columnSpan(r1, c1) >= (c2 - c1 + 1):
        r1 += 1
    return r1, c1, r2, c2


def _extract_headers_and_rows(table) -> tuple[list[str], list[list[str]], tuple[int, int, int, int]] | None:
    bounds = _detect_table_bounds(table)
    if not bounds:
        return None
    r1, c1, r2, c2 = bounds
    if r2 <= r1:
        return None

    headers: list[str] = []
    used: set[str] = set()
    for c in range(c1, c2 + 1):
        it = table.item(r1, c)
        name = (it.text().strip() if it and it.text().strip() else f"Col_{col_index_to_letter(c)}")
        base = name
        n = 2
        while name in used:
            name = f"{base}_{n}"
            n += 1
        used.add(name)
        headers.append(name)

    rows: list[list[str]] = []
    for r in range(r1 + 1, r2 + 1):
        row_vals = [table.item(r, c).text().strip() if table.item(r, c) else "" for c in range(c1, c2 + 1)]
        if not any(row_vals):
            continue
        if row_vals[0] in ("الإجمالي", "الاجمالي", "المجموع", "Total", "TOTAL"):
            continue
        rows.append(row_vals)

    return headers, rows, (r1, c1, r2, c2)


def _quote_ident(name: str) -> str:
    return '"' + str(name).replace('"', '""') + '"'


def _build_duckdb_conn(headers: list[str], rows: list[list[str]], sandbox: bool = False):
    if not HAS_DUCKDB:
        raise RuntimeError("مكتبة duckdb غير مثبتة. شغّل: pip install duckdb")
    config = {"enable_external_access": "false", "allow_unsigned_extensions": "false", "threads": "1", "memory_limit": "256MB", "max_temp_directory_size": "0B"} if sandbox else {}
    con = duckdb.connect(":memory:", config=config)
    col_defs: list[str] = []
    numeric_flags: list[bool] = []

    for idx, h in enumerate(headers):
        vals = [r[idx] for r in rows if r[idx] != ""]
        num_cnt = sum(1 for v in vals if _to_num_or_none(v) is not None)
        is_num = bool(vals) and (num_cnt >= len(vals) * 0.7)
        numeric_flags.append(is_num)
        col_defs.append(f"{_quote_ident(h)} {'DOUBLE' if is_num else 'VARCHAR'}")

    con.execute(f"CREATE TABLE sheet_data ({', '.join(col_defs)})")
    placeholders = ", ".join(["?"] * len(headers))
    typed_rows = []
    for r in rows:
        t_row = []
        for idx, val in enumerate(r):
            if numeric_flags[idx]:
                t_row.append(_to_num_or_none(val))
            else:
                t_row.append(val if val != "" else None)
        typed_rows.append(t_row)
    if typed_rows:
        con.executemany(f"INSERT INTO sheet_data VALUES ({placeholders})", typed_rows)
    return con, numeric_flags


# ==============================================================================
# 2. الجداول المحورية الذكية + PivotTables الموصى بها
# ==============================================================================

def _compute_pivot_rows(headers: list[str], rows: list[list[str]], group_col: str, val_col: str, agg_up: str) -> list[tuple]:
    if HAS_DUCKDB:
        con, num_flags = _build_duckdb_conn(headers, rows)
        try:
            g_q = _quote_ident(group_col)
            v_q = _quote_ident(val_col)
            v_idx = headers.index(val_col)
            if agg_up != "COUNT" and not num_flags[v_idx]:
                cleaned_expr = (
                    f"TRY_CAST(TRIM(REPLACE(REPLACE(REPLACE(REPLACE(REPLACE({v_q}, ',', ''), 'ر.س', ''), '$', ''), '%', ''), '€', '')) AS DOUBLE)"
                )
                expr = f"{agg_up}({cleaned_expr})"
            else:
                expr = f"{agg_up}({v_q})"
            sql = (
                f"SELECT COALESCE(CAST({g_q} AS VARCHAR), '(فارغ)') AS grp, "
                f"ROUND({expr}, 2) AS val, COUNT(*) AS cnt "
                f"FROM sheet_data GROUP BY grp ORDER BY val DESC NULLS LAST"
            )
            return con.execute(sql).fetchall()
        finally:
            con.close()

    groups_nums: dict[str, list[float]] = {}
    groups_nonempty: dict[str, int] = {}
    groups_total: dict[str, int] = {}
    g_i, v_i = headers.index(group_col), headers.index(val_col)
    for r in rows:
        gk = r[g_i] or "(فارغ)"
        groups_nums.setdefault(gk, [])
        groups_nonempty.setdefault(gk, 0)
        groups_total[gk] = groups_total.get(gk, 0) + 1
        raw_v = r[v_i].strip()
        if raw_v != "":
            groups_nonempty[gk] += 1
        nv = _to_num_or_none(raw_v)
        if nv is not None:
            groups_nums[gk].append(nv)

    res_rows = []
    for gk, nums in groups_nums.items():
        if agg_up == "COUNT":
            val: float | None = float(groups_nonempty[gk])
        elif not nums:
            val = None
        elif agg_up == "SUM":
            val = _round_half_up(math.fsum(nums))
        elif agg_up == "AVG":
            val = _round_half_up(math.fsum(nums) / len(nums))
        elif agg_up == "MAX":
            val = _round_half_up(max(nums))
        else:
            val = _round_half_up(min(nums))
        res_rows.append((gk, val, groups_total[gk]))
    res_rows.sort(key=lambda x: (x[1] is not None, x[1] if x[1] is not None else float("-inf")), reverse=True)
    return res_rows


def _write_pivot_sheet(editor, group_col: str, val_col: str, agg_up: str, res_rows: list[tuple]) -> str:
    ar = (editor.lang == "ar")
    agg_ar = {"SUM": "مجموع", "AVG": "متوسط", "COUNT": "عدد", "MAX": "أكبر", "MIN": "أصغر"}.get(agg_up, agg_up)
    sheet_title = _unique_sheet_name(editor, f"محوري_{agg_ar}" if ar else f"Pivot_{agg_up}")
    dst = editor.add_new_sheet(sheet_title)
    if len(res_rows) + 5 > dst.rowCount():
        dst.setRowCount(len(res_rows) + 10)
    editor._updating = True
    try:
        hdrs = [group_col, f"{agg_ar} ({val_col})" if ar else f"{agg_up} ({val_col})", "عدد السجلات" if ar else "Count"]
        for c, h_txt in enumerate(hdrs):
            it = QTableWidgetItem(h_txt)
            it.setBackground(QColor("#107C41"))
            it.setForeground(QColor("#FFFFFF"))
            f = it.font()
            f.setBold(True)
            it.setFont(f)
            it.setData(ROLE_BORDER, {"edges": ["top", "bottom", "left", "right"], "color": "#107C41", "width": 1.4, "style": "solid"})
            dst.setItem(0, c, it)

        for idx, (gk, val, cnt) in enumerate(res_rows, start=1):
            bg = QColor("#ECFDF5") if idx % 2 == 1 else QColor("#FFFFFF")
            for c, cell_v in enumerate([str(gk), "" if val is None else str(val), str(cnt)]):
                it = QTableWidgetItem(cell_v)
                it.setBackground(bg)
                it.setForeground(QColor("#0F172A"))
                it.setData(ROLE_BORDER, {"edges": ["top", "bottom", "left", "right"], "color": "#CBD5E1", "width": 1.0, "style": "solid"})
                dst.setItem(idx, c, it)

        dst.resizeColumnsToContents()
        for c in range(3):
            dst.setColumnWidth(c, max(120, dst.columnWidth(c) + 20))
    finally:
        editor._updating = False
    editor.is_modified = True
    editor._refresh_contextual_states()
    return f"تم إنشاء الجدول المحوري ({len(res_rows)} مجموعة)." if ar else f"Pivot table created ({len(res_rows)} groups)."


def run_smart_pivot(editor, group_col: str, val_col: str, agg: str = "SUM") -> tuple[bool, str]:
    ar = (editor.lang == "ar")
    t = editor.current_table()
    parsed = _extract_headers_and_rows(t)
    if not parsed:
        return False, "الورقة لا تحتوي على جدول بيانات صالح." if ar else "No valid data table found."
    headers, rows, _ = parsed
    if group_col not in headers or val_col not in headers:
        return False, "لم يتم العثور على الأعمدة المحددة في الجدول." if ar else "Specified columns not found."
    agg_up = agg.upper()
    if agg_up not in ("SUM", "AVG", "COUNT", "MAX", "MIN"):
        agg_up = "SUM"
    res_rows = _compute_pivot_rows(headers, rows, group_col, val_col, agg_up)
    msg = _write_pivot_sheet(editor, group_col, val_col, agg_up, res_rows)
    return True, msg


class RecommendedPivotsDialog(QDialog):
    """تحليل الورقة النشطة واقتراح جداول محورية جاهزة بنقرة واحدة."""

    def __init__(self, editor, parent=None):
        super().__init__(parent or editor)
        self.editor = editor
        ar = (editor.lang == "ar")
        self.setWindowTitle("✨ جداول محورية موصى بها" if ar else "✨ Recommended PivotTables")
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft if is_rtl(editor.lang) else Qt.LayoutDirection.LeftToRight)
        self.resize(450, 320)
        self.setStyleSheet(get_dialog_stylesheet(editor.theme))

        v = QVBoxLayout(self)
        self.list_w = QListWidget(self)
        v.addWidget(self.list_w, 1)

        parsed = _extract_headers_and_rows(editor.current_table())
        self._recs: list[tuple[str, str, str]] = []
        if not parsed:
            self.list_w.addItem("الورقة الحالية لا تحتوي على جدول بيانات صالح." if ar else "No valid data table found.")
        else:
            headers, rows, _ = parsed
            text_cols: list[str] = []
            num_cols: list[str] = []
            for idx, h in enumerate(headers):
                vals = [r[idx] for r in rows if r[idx]]
                if not vals:
                    continue
                nums = sum(1 for x in vals if _to_num_or_none(x) is not None)
                if nums >= len(vals) * 0.7:
                    num_cols.append(h)
                else:
                    text_cols.append(h)

            for tc in text_cols[:3]:
                for nc in num_cols[:2]:
                    self._recs.append((tc, nc, "SUM"))
                    self._recs.append((tc, nc, "AVG"))
                if not num_cols:
                    self._recs.append((tc, tc, "COUNT"))

            for g_c, v_c, agg in self._recs:
                lbl = (
                    f"📊 مجموع [{v_c}] حسب [{g_c}]" if agg == "SUM"
                    else (f"📈 متوسط [{v_c}] حسب [{g_c}]" if agg == "AVG" else f"🔢 عدد [{g_c}]")
                ) if ar else f"📊 {agg} of [{v_c}] by [{g_c}]"
                it = QListWidgetItem(lbl)
                it.setData(Qt.ItemDataRole.UserRole, (g_c, v_c, agg))
                self.list_w.addItem(it)

            if self._recs:
                self.list_w.setCurrentRow(0)
                self.list_w.itemDoubleClicked.connect(lambda _i: self._create())

        b_go = QPushButton("إنشاء الجدول الموصى به ✓" if ar else "Create Pivot ✓", self)
        b_go.setEnabled(bool(self._recs))
        b_go.clicked.connect(self._create)
        v.addWidget(b_go)

    def _create(self) -> None:
        it = self.list_w.currentItem()
        if not it:
            return
        g_c, v_c, agg = it.data(Qt.ItemDataRole.UserRole)
        run_smart_pivot(self.editor, g_c, v_c, agg)
        self.accept()


class _PivotWorker(QThread):
    done = Signal(list)
    failed = Signal(str)

    def __init__(self, headers: list[str], rows: list[list[str]], group_col: str, val_col: str, agg: str, parent=None):
        super().__init__(parent)
        from runtime_safety import retain_worker
        retain_worker(self)
        self.headers = headers
        self.rows = rows
        self.group_col = group_col
        self.val_col = val_col
        self.agg = agg

    def run(self) -> None:
        try:
            res = _compute_pivot_rows(self.headers, self.rows, self.group_col, self.val_col, self.agg)
            self.done.emit(res)
        except Exception as e:
            self.failed.emit(str(e))


class SmartPivotDialog(QDialog):
    def __init__(self, editor, parent=None):
        super().__init__(parent or editor)
        self.editor = editor
        self.lang = editor.lang
        self._worker: _PivotWorker | None = None
        ar = (self.lang == "ar")
        self.setWindowTitle("⚡ جدول محوري فوري (DuckDB)" if ar else "⚡ Smart Pivot Table (DuckDB)")
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft if is_rtl(self.lang) else Qt.LayoutDirection.LeftToRight)
        self.setFixedSize(410, 230)
        self.setStyleSheet(get_dialog_stylesheet(editor.theme))

        self._parsed = _extract_headers_and_rows(editor.current_table())
        headers = self._parsed[0] if self._parsed else []

        v = QVBoxLayout(self)
        form = QFormLayout()
        self.c_group = QComboBox(self)
        self.c_val = QComboBox(self)
        self.c_agg = QComboBox(self)
        self.c_group.addItems(headers)
        self.c_val.addItems(headers)
        if len(headers) > 1:
            self.c_val.setCurrentIndex(1)

        for code, lbl in [("SUM", "مجموع (SUM)"), ("AVG", "متوسط (AVG)"), ("COUNT", "عدد (COUNT)"), ("MAX", "أكبر (MAX)"), ("MIN", "أصغر (MIN)")]:
            self.c_agg.addItem(lbl if ar else code, code)

        form.addRow("التجميع حسب:" if ar else "Group By:", self.c_group)
        form.addRow("عمود القيمة:" if ar else "Value Column:", self.c_val)
        form.addRow("العملية:" if ar else "Operation:", self.c_agg)
        v.addLayout(form)

        self.b_run = QPushButton("إنشاء الجدول المحوري ✓" if ar else "Create Pivot Table ✓", self)
        self.b_run.clicked.connect(self._run)
        v.addWidget(self.b_run)

    def _run(self) -> None:
        ar = (self.lang == "ar")
        if not self._parsed:
            QMessageBox.warning(self, "تنبيه" if ar else "Notice", "الورقة لا تحتوي على جدول بيانات صالح." if ar else "No valid data table found.")
            return
        headers, rows, _ = self._parsed
        g_col = self.c_group.currentText()
        v_col = self.c_val.currentText()
        agg = self.c_agg.currentData() or "SUM"
        if g_col not in headers or v_col not in headers:
            return

        self.b_run.setEnabled(False)
        self.b_run.setText("⏳ جاري التجميع..." if ar else "⏳ Computing...")
        w = _PivotWorker(headers, rows, g_col, v_col, agg, self)
        self._worker = w
        w.done.connect(lambda res: self._on_done(g_col, v_col, agg, res))
        w.failed.connect(self._on_failed)
        w.finished.connect(w.deleteLater)
        w.start()

    def _on_failed(self, err: str) -> None:
        ar = (self.lang == "ar")
        self._worker = None
        self.b_run.setEnabled(True)
        self.b_run.setText("إنشاء الجدول المحوري ✓" if ar else "Create Pivot Table ✓")
        QMessageBox.warning(self, "Error", err)

    def _on_done(self, g_col: str, v_col: str, agg: str, res_rows: list[tuple]) -> None:
        self._worker = None
        _write_pivot_sheet(self.editor, g_col, v_col, agg, res_rows)
        self.accept()

    def closeEvent(self, event) -> None:
        if self._worker is not None:
            for sig in (self._worker.done, self._worker.failed):
                try:
                    sig.disconnect()
                except Exception:
                    pass
            if self._worker.isRunning():
                self._worker.wait(1000)
        super().closeEvent(event)


# ==============================================================================
# 3. التنظيف الفوري للبيانات + مدقق صحة البيانات
# ==============================================================================

def clean_sheet_data(editor, modes: set[str]) -> dict[str, int] | None:
    t = editor.current_table()
    if not t:
        return None
    if t.is_locked:
        QMessageBox.warning(
            editor,
            "حماية الورقة" if editor.lang == "ar" else "Protected Sheet",
            "🔒 الورقة محمية ولا يمكن تنظيفها." if editor.lang == "ar" else "🔒 Sheet is protected.",
        )
        return None

    before = editor._capture_table_state(t)
    stats = {"trimmed": 0, "dates": 0, "numbers": 0, "dup_rows": 0, "cond_rules": 0}

    editor._updating = True
    try:
        for r in range(t.rowCount()):
            for c in range(t.columnCount()):
                it = t.item(r, c)
                if not it:
                    continue
                txt = it.text()
                if not txt or it.data(ROLE_FORMULA) or txt.strip().startswith("="):
                    continue
                new_txt = txt
                if "trim" in modes or "all" in modes:
                    cleaned = " ".join(new_txt.split())
                    if cleaned != new_txt:
                        new_txt = cleaned
                        stats["trimmed"] += 1
                if "dates" in modes or "all" in modes:
                    iso = _parse_date_iso(new_txt)
                    if iso and iso != new_txt:
                        new_txt = iso
                        stats["dates"] += 1
                if "numbers" in modes or "all" in modes:
                    stripped = new_txt.strip()
                    if re.fullmatch(r"[-+]?[\d,]+(?:\.\d+)?", stripped) and "," in stripped:
                        new_txt = stripped.replace(",", "")
                        stats["numbers"] += 1
                if new_txt != txt:
                    it.setText(new_txt)

        if "duplicates" in modes or "all" in modes:
            seen_rows: set[tuple[str, ...]] = set()
            to_clear: list[int] = []
            max_c = t.columnCount()
            for r in range(t.rowCount()):
                vals = tuple((t.item(r, c).text().strip() if t.item(r, c) else "") for c in range(max_c))
                if not any(vals):
                    continue
                if vals in seen_rows:
                    to_clear.append(r)
                else:
                    seen_rows.add(vals)
            for r in reversed(to_clear):
                t.removeRow(r)
                t.insertRow(t.rowCount())
                stats["dup_rows"] += 1

        if "cond_rules" in modes or "all" in modes:
            unique_rules = []
            seen_r = set()
            for rule in getattr(t, "cond_rules", []):
                sig = tuple(sorted((str(k), str(v)) for k, v in rule.items()))
                if sig not in seen_r:
                    seen_r.add(sig)
                    unique_rules.append(rule)
            removed_r = len(getattr(t, "cond_rules", [])) - len(unique_rules)
            if removed_r > 0:
                t.cond_rules = unique_rules
                stats["cond_rules"] = removed_r
    finally:
        editor._updating = False

    t.recalculate_all()
    t.refresh_duplicates_cache()
    editor._push_undo_snapshot(t, before)
    t.viewport().update()
    editor.is_modified = True
    editor._refresh_contextual_states()
    return stats


def audit_sheet_health(table, lang: str = "ar") -> dict:
    ar = (lang == "ar")
    report = {"errors": [], "text_nums": [], "blanks": [], "outliers": [], "dup_rows": 0}
    if not table:
        report["summary"] = ""
        return report

    bounds = _detect_table_bounds(table)
    if not bounds:
        report["summary"] = "الورقة فارغة." if ar else "Sheet is empty."
        return report
    r1, c1, r2, c2 = bounds
    data_start = r1 + 1 if r2 > r1 else r1
    seen_rows: set[tuple[str, ...]] = set()

    for c in range(c1, c2 + 1):
        col_nums: list[tuple[int, float]] = []
        for r in range(data_start, r2 + 1):
            it = table.item(r, c)
            txt = it.text().strip() if it else ""
            ref = f"{col_index_to_letter(c)}{r + 1}"
            up = txt.upper()
            if up.startswith(_EXCEL_ERROR_TOKENS):
                report["errors"].append(f"{ref} ({txt})")
                continue
            if not txt:
                report["blanks"].append(ref)
                continue
            if "," in txt and _to_num_or_none(txt) is not None and not it.data(ROLE_FORMULA):
                report["text_nums"].append(ref)
            nv = _to_num_or_none(txt)
            if nv is not None:
                col_nums.append((r, nv))

        if len(col_nums) >= 5:
            vals = [v for _, v in col_nums]
            mean = sum(vals) / len(vals)
            var = sum((v - mean) ** 2 for v in vals) / len(vals)
            std = math.sqrt(var)
            if std > 0:
                for rr, v in col_nums:
                    if abs(v - mean) > 3.0 * std:
                        report["outliers"].append(f"{col_index_to_letter(c)}{rr + 1}={v}")

    for r in range(data_start, r2 + 1):
        row_t = tuple((table.item(r, c).text().strip() if table.item(r, c) else "") for c in range(c1, c2 + 1))
        if any(row_t):
            if row_t in seen_rows:
                report["dup_rows"] += 1
            else:
                seen_rows.add(row_t)

    total_blanks = len(report["blanks"])
    if total_blanks > 25:
        report["blanks"] = report["blanks"][:15] + [f"... (+{total_blanks - 15})"]

    report["summary"] = (
        f"• معادلات بأخطاء: {len(report['errors'])} {report['errors'][:6]}\n"
        f"• أرقام بفواصل نصية: {len(report['text_nums'])} {report['text_nums'][:6]}\n"
        f"• صفوف مكررة بالكامل: {report['dup_rows']}\n"
        f"• قيم شاذة إحصائياً: {len(report['outliers'])} {report['outliers'][:6]}\n"
        f"• خلايا فارغة داخل النطاق: {total_blanks}"
        if ar else
        f"• Formula Errors: {len(report['errors'])}\n• Formatted Text Numbers: {len(report['text_nums'])}\n"
        f"• Duplicate Rows: {report['dup_rows']}\n• Statistical Outliers: {len(report['outliers'])}\n"
        f"• Blank Cells in Range: {total_blanks}"
    )
    return report


class InstantCleanDialog(QDialog):
    def __init__(self, editor, parent=None):
        super().__init__(parent or editor)
        self.editor = editor
        ar = (editor.lang == "ar")
        self.setWindowTitle("🧹 التنظيف الفوري للبيانات" if ar else "🧹 Instant Data Clean")
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft if is_rtl(editor.lang) else Qt.LayoutDirection.LeftToRight)
        self.setFixedSize(380, 270)
        self.setStyleSheet(get_dialog_stylesheet(editor.theme))

        v = QVBoxLayout(self)
        self.chk_trim = QCheckBox("حذف المسافات الزائدة داخل النصوص" if ar else "Trim extra spaces", self)
        self.chk_dates = QCheckBox("توحيد صيغ التواريخ إلى YYYY-MM-DD" if ar else "Normalize dates (YYYY-MM-DD)", self)
        self.chk_dups = QCheckBox("إزالة الصفوف المكررة بالكامل" if ar else "Remove duplicate rows", self)
        self.chk_nums = QCheckBox("تحويل الأرقام النصية ذات الفواصل إلى أرقام" if ar else "Fix comma-formatted text numbers", self)
        self.chk_cond = QCheckBox("تنظيف قواعد التنسيق الشرطي المكررة" if ar else "Clean duplicate conditional rules", self)
        for chk in (self.chk_trim, self.chk_dates, self.chk_dups, self.chk_nums, self.chk_cond):
            chk.setChecked(True)
            v.addWidget(chk)

        b_go = QPushButton("تنظيف الآن ✓" if ar else "Clean Now ✓", self)
        b_go.clicked.connect(self._execute)
        v.addWidget(b_go)

    def _execute(self) -> None:
        modes = set()
        if self.chk_trim.isChecked(): modes.add("trim")
        if self.chk_dates.isChecked(): modes.add("dates")
        if self.chk_dups.isChecked(): modes.add("duplicates")
        if self.chk_nums.isChecked(): modes.add("numbers")
        if self.chk_cond.isChecked(): modes.add("cond_rules")
        st = clean_sheet_data(self.editor, modes)
        if st is None:
            return
        ar = (self.editor.lang == "ar")
        QMessageBox.information(
            self,
            "تم التنظيف" if ar else "Cleaned",
            (
                f"مسافات: {st.get('trimmed',0)} | تواريخ: {st.get('dates',0)} | صفوف مكررة: {st.get('dup_rows',0)} | أرقام: {st.get('numbers',0)}"
                if ar else
                f"Trimmed: {st.get('trimmed',0)} | Dates: {st.get('dates',0)} | Duplicate Rows: {st.get('dup_rows',0)} | Numbers: {st.get('numbers',0)}"
            ),
        )
        self.accept()


class DataHealthDialog(QDialog):
    def __init__(self, editor, parent=None):
        super().__init__(parent or editor)
        self.editor = editor
        ar = (editor.lang == "ar")
        self.setWindowTitle("🩺 مدقق صحة البيانات" if ar else "🩺 Data Health Audit")
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft if is_rtl(editor.lang) else Qt.LayoutDirection.LeftToRight)
        self.resize(450, 310)
        self.setStyleSheet(get_dialog_stylesheet(editor.theme))

        v = QVBoxLayout(self)
        self.txt_report = QTextEdit(self)
        self.txt_report.setReadOnly(True)
        v.addWidget(self.txt_report, 1)

        row = QHBoxLayout()
        b_fix = QPushButton("⚡ إصلاح تلقائي (تنظيف)" if ar else "⚡ Auto-Fix Issues", self)
        b_fix.clicked.connect(self._auto_fix)
        b_recheck = QPushButton("🔄 إعادة الفحص" if ar else "🔄 Re-scan", self)
        b_recheck.clicked.connect(self._scan)
        row.addWidget(b_fix)
        row.addWidget(b_recheck)
        v.addLayout(row)
        self._scan()

    def _scan(self) -> None:
        rep = audit_sheet_health(self.editor.current_table(), self.editor.lang)
        self.txt_report.setPlainText(rep["summary"])

    def _auto_fix(self) -> None:
        if clean_sheet_data(self.editor, {"all"}) is not None:
            self._scan()


# ==============================================================================
# 4. استيراد البيانات من الويب وإدارة الاتصالات وتحديث الكل
# ==============================================================================

class _HTMLTableExtractor(HTMLParser):
    """استخراج كل جدول HTML على حدة واختيار الجدول الأكبر في الصفحة."""

    def __init__(self):
        super().__init__()
        self.tables: list[list[list[str]]] = []
        self._table_stack: list[list[list[str]]] = []
        self._in_tr = False
        self._in_cell = False
        self._cur_row: list[str] = []
        self._cur_cell: list[str] = []

    def handle_starttag(self, tag, attrs):
        t = tag.lower()
        if t == "table":
            self._table_stack.append([])
        elif t == "tr" and self._table_stack:
            self._in_tr = True
            self._cur_row = []
        elif t in ("td", "th") and self._in_tr:
            self._in_cell = True
            self._cur_cell = []

    def handle_endtag(self, tag):
        t = tag.lower()
        if t in ("td", "th") and self._in_cell:
            self._in_cell = False
            self._cur_row.append(" ".join("".join(self._cur_cell).split()))
        elif t == "tr" and self._in_tr:
            self._in_tr = False
            if self._table_stack and any(self._cur_row):
                self._table_stack[-1].append(self._cur_row)
        elif t == "table" and self._table_stack:
            tbl = self._table_stack.pop()
            if tbl:
                self.tables.append(tbl)

    def handle_data(self, data):
        if self._in_cell:
            self._cur_cell.append(data)

    def best_table(self) -> list[list[str]]:
        if not self.tables:
            return []
        return max(self.tables, key=lambda tbl: sum(len(r) for r in tbl))


def _parse_web_payload(raw_text: str) -> list[list[str]]:
    s = raw_text.strip()
    if not s:
        return []
    # 1) JSON
    if s.startswith("[") or s.startswith("{"):
        try:
            obj = json.loads(s)
            if isinstance(obj, dict):
                for k in ("data", "results", "items", "records", "rows"):
                    if isinstance(obj.get(k), list):
                        obj = obj[k]
                        break
            if isinstance(obj, list) and obj:
                if isinstance(obj[0], dict):
                    keys = list(obj[0].keys())
                    out = [keys]
                    for item in obj[:500]:
                        if isinstance(item, dict):
                            out.append(["" if item.get(k) is None else str(item.get(k)) for k in keys])
                    return out
                if isinstance(obj[0], list):
                    return [["" if c is None else str(c) for c in r] for r in obj[:500]]
            elif isinstance(obj, dict):
                return [["Key", "Value"]] + [[str(k), str(v)] for k, v in list(obj.items())[:200]]
        except Exception:
            pass
    # 2) HTML Table
    if "<table" in s.lower() or "<tr" in s.lower():
        parser = _HTMLTableExtractor()
        parser.feed(s)
        best = parser.best_table()
        if best:
            return best[:500]
    # 3) CSV
    reader = csv.reader(io.StringIO(s))
    return [row for row in reader if any(cell.strip() for cell in row)][:500]


class WebFetchWorker(QThread):
    fetched = Signal(str, list)
    failed = Signal(str)

    def __init__(self, url: str, parent=None):
        super().__init__(parent)
        from runtime_safety import retain_worker
        retain_worker(self)
        self.url = url.strip()
        self._cancelled = False

    def cancel(self) -> None:
        self._cancelled = True

    def run(self) -> None:
        try:
            if self._cancelled:
                return
            if not (self.url.lower().startswith("http://") or self.url.lower().startswith("https://")):
                raise ValueError("الرابط يجب أن يبدأ بـ http:// أو https://")
            req = urllib.request.Request(
                self.url,
                headers={"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)"},
                method="GET",
            )
            with urllib.request.urlopen(req, timeout=15) as r:
                raw = r.read(MAX_WEB_BYTES).decode("utf-8-sig", errors="replace")
            if self._cancelled:
                return
            rows = _parse_web_payload(raw)
            if not rows:
                raise ValueError("لم يتم العثور على جدول أو بيانات CSV/JSON صالحة في هذا الرابط.")
            if not self._cancelled:
                self.fetched.emit(self.url, rows)
        except Exception as e:
            if not self._cancelled:
                self.failed.emit(str(e))


def _write_rows_to_sheet(editor, table, rows: list[list[str]], clear_existing: bool = False) -> None:
    if not rows:
        return
    max_c = max(len(r) for r in rows)
    if len(rows) + 5 > table.rowCount():
        table.setRowCount(len(rows) + 10)
    if max_c > table.columnCount():
        table.setColumnCount(max_c + 3)
        table.refresh_headers()

    editor._updating = True
    try:
        if clear_existing:
            table.clearContents()
        for r_i, row in enumerate(rows):
            is_hdr = (r_i == 0 and len(rows) > 1)
            for c_i in range(max_c):
                val = row[c_i] if c_i < len(row) else ""
                it = QTableWidgetItem(val)
                if is_hdr:
                    it.setBackground(QColor("#107C41"))
                    it.setForeground(QColor("#FFFFFF"))
                    f = it.font()
                    f.setBold(True)
                    it.setFont(f)
                table.setItem(r_i, c_i, it)
        table.resizeColumnsToContents()
    finally:
        editor._updating = False
    editor.is_modified = True
    editor._refresh_contextual_states()


class WebDataImportDialog(QDialog):
    def __init__(self, editor, parent=None):
        super().__init__(parent or editor)
        self.editor = editor
        self._worker: WebFetchWorker | None = None
        ar = (editor.lang == "ar")
        self.setWindowTitle("🌐 استيراد بيانات من الويب" if ar else "🌐 Get Data From Web")
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft if is_rtl(editor.lang) else Qt.LayoutDirection.LeftToRight)
        self.setFixedSize(460, 175)
        self.setStyleSheet(get_dialog_stylesheet(editor.theme))

        v = QVBoxLayout(self)
        v.addWidget(QLabel("أدخل رابط CSV أو JSON API أو صفحة ويب تحتوي على جدول:" if ar else "Enter URL (CSV, JSON API, or HTML Table):", self))
        self.txt_url = QLineEdit(self)
        self.txt_url.setPlaceholderText("https://...")
        v.addWidget(self.txt_url)

        self.b_go = QPushButton("🌐 جلب وإدراج في ورقة جديدة" if ar else "🌐 Fetch & Import", self)
        self.b_go.clicked.connect(self._fetch)
        v.addWidget(self.b_go)

    def _fetch(self) -> None:
        url = self.txt_url.text().strip()
        if not url:
            return
        self.b_go.setEnabled(False)
        self.b_go.setText("⏳ جاري الجلب..." if self.editor.lang == "ar" else "⏳ Fetching...")
        w = WebFetchWorker(url, self)
        self._worker = w
        w.fetched.connect(self._on_fetched)
        w.failed.connect(self._on_failed)
        w.finished.connect(w.deleteLater)
        w.start()

    def _on_failed(self, err: str) -> None:
        ar = (self.editor.lang == "ar")
        self._worker = None
        self.b_go.setEnabled(True)
        self.b_go.setText("🌐 جلب وإدراج في ورقة جديدة" if ar else "🌐 Fetch & Import")
        QMessageBox.warning(self, "Web Error", err)

    def _on_fetched(self, url: str, rows: list) -> None:
        self._worker = None
        dst = self.editor.add_new_sheet(_unique_sheet_name(self.editor, "Web_Data"))
        _write_rows_to_sheet(self.editor, dst, rows)
        conns = getattr(self.editor, "_external_connections", None)
        if not isinstance(conns, list):
            conns = []
            self.editor._external_connections = conns
        conns.append({
            "url": url,
            "sheet_widget": dst,
            "sheet": self.editor.sheets_tabs.tabText(self.editor.sheets_tabs.currentIndex()),
            "updated_at": datetime.datetime.now().strftime("%Y-%m-%d %H:%M"),
        })
        self.accept()

    def closeEvent(self, event) -> None:
        if self._worker is not None:
            for sig in (self._worker.fetched, self._worker.failed):
                try:
                    sig.disconnect()
                except Exception:
                    pass
            self._worker.cancel()
            if self._worker.isRunning():
                self._worker.wait(1000)
        super().closeEvent(event)


class ConnectionsDialog(QDialog):
    def __init__(self, editor, parent=None):
        super().__init__(parent or editor)
        self.editor = editor
        ar = (editor.lang == "ar")
        self.setWindowTitle("🔗 الاتصالات الخارجية" if ar else "🔗 Workbook Connections")
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft if is_rtl(editor.lang) else Qt.LayoutDirection.LeftToRight)
        self.resize(450, 260)
        self.setStyleSheet(get_dialog_stylesheet(editor.theme))

        v = QVBoxLayout(self)
        self.list_w = QListWidget(self)
        conns = getattr(editor, "_external_connections", [])
        for c in conns:
            self.list_w.addItem(f"🌐 [{c['sheet']}]  {c['url']}  ({c['updated_at']})")
        if not conns:
            self.list_w.addItem("لا توجد اتصالات ويب مرتبطة حالياً." if ar else "No external web connections yet.")
        v.addWidget(self.list_w, 1)

        row = QHBoxLayout()
        b_ref = QPushButton("🔄 تحديث الكل الآن" if ar else "🔄 Refresh All", self)
        b_ref.clicked.connect(lambda: (_refresh_all_connections(editor), self.accept()))
        b_del = QPushButton("مسح الاتصالات" if ar else "Clear", self)
        b_del.setProperty("class", "DangerBtn")
        b_del.clicked.connect(lambda: (conns.clear(), self.list_w.clear()))
        row.addWidget(b_ref)
        row.addWidget(b_del)
        v.addLayout(row)


def _cleanup_editor_web_worker(editor, w: WebFetchWorker) -> None:
    workers = getattr(editor, "_active_web_workers", None)
    if isinstance(workers, list) and w in workers:
        workers.remove(w)
    w.deleteLater()


def _refresh_all_connections(editor) -> None:
    editor._recalculate_all_sheets()
    conns = getattr(editor, "_external_connections", [])
    if not conns:
        return
    if not hasattr(editor, "_active_web_workers"):
        editor._active_web_workers = []

    ar = (editor.lang == "ar")
    for conn in list(conns):
        w = WebFetchWorker(conn["url"], editor)
        editor._active_web_workers.append(w)

        def _upd(u, rows, target_w=conn.get("sheet_widget"), target_name=conn["sheet"], c_obj=conn):
            target_tab = None
            for i in range(editor.sheets_tabs.count()):
                tab_w = editor.sheets_tabs.widget(i)
                if (target_w is not None and tab_w is target_w) or editor.sheets_tabs.tabText(i) == target_name:
                    target_tab = tab_w
                    c_obj["sheet"] = editor.sheets_tabs.tabText(i)
                    break
            if target_tab is not None:
                _write_rows_to_sheet(editor, target_tab, rows, clear_existing=True)
                c_obj["updated_at"] = datetime.datetime.now().strftime("%Y-%m-%d %H:%M")

        def _err(err_msg, url=conn["url"]):
            if hasattr(editor, "status_info_label"):
                editor.status_info_label.setText(f"⚠️ فشل تحديث {url[:30]}: {err_msg}" if ar else f"⚠️ Refresh failed: {err_msg}")

        w.fetched.connect(_upd)
        w.failed.connect(_err)
        w.finished.connect(lambda wk=w: _cleanup_editor_web_worker(editor, wk))
        w.start()


# ==============================================================================
# 5. استعلام واستعراض الملفات الضخمة في QThread (DuckDB SQL Viewer)
# ==============================================================================

class DuckDBQueryWorker(QThread):
    """تشغيل استعلامات DuckDB الثقيلة في الخلفية لمنع تجميد الواجهة."""

    query_finished = Signal(list, list, int, bool)
    query_failed = Signal(str)

    def __init__(self, file_path: str, sql: str, max_rows: int = 1500, parent=None):
        super().__init__(parent)
        from runtime_safety import retain_worker
        retain_worker(self)
        self.file_path = file_path
        self.sql = sql
        self.max_rows = max_rows
        self._cancelled = False
        self._con = None

    def cancel(self) -> None:
        self._cancelled = True
        con = self._con
        if con is not None:
            try:
                con.interrupt()
            except Exception:
                pass

    def run(self) -> None:
        if not HAS_DUCKDB:
            self.query_failed.emit("مكتبة duckdb غير مثبتة. شغّل: pip install duckdb")
            return
        con = None
        try:
            safe_path = self.file_path.replace("'", "''")
            low = self.file_path.lower()
            loader = (
                f"read_parquet('{safe_path}')" if low.endswith(".parquet")
                else (f"read_json_auto('{safe_path}')" if low.endswith(".json") else f"read_csv_auto('{safe_path}')")
            )
            con = duckdb.connect(":memory:")
            self._con = con
            con.execute(f"CREATE VIEW data AS SELECT * FROM {loader}")
            total_cnt = int(con.execute("SELECT COUNT(*) FROM data").fetchone()[0])
            if self._cancelled:
                return
            cur = con.execute(self.sql)
            cols = [d[0] for d in cur.description] if cur.description else []
            fetched = cur.fetchmany(self.max_rows + 1)
            truncated = len(fetched) > self.max_rows
            rows = fetched[:self.max_rows]
            if not self._cancelled:
                self.query_finished.emit(cols, rows, total_cnt, truncated)
        except Exception as e:
            if not self._cancelled:
                self.query_failed.emit(str(e))
        finally:
            self._con = None
            if con is not None:
                try:
                    con.close()
                except Exception:
                    pass


class BigDataViewerDialog(QDialog):
    """فتح ملفات CSV / Parquet ضخمة جداً عبر DuckDB في QThread ثم تصدير النتيجة للجدول."""

    def __init__(self, editor, parent=None):
        super().__init__(parent or editor)
        self.editor = editor
        self.file_path = ""
        self._last_cols: list[str] = []
        self._last_rows: list[tuple] = []
        self._worker: DuckDBQueryWorker | None = None
        ar = (editor.lang == "ar")

        self.setWindowTitle("🗄️ محرك البيانات الضخمة (DuckDB SQL)" if ar else "🗄️ Big Data Query (DuckDB SQL)")
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft if is_rtl(editor.lang) else Qt.LayoutDirection.LeftToRight)
        self.resize(760, 500)
        self.setStyleSheet(get_dialog_stylesheet(editor.theme))
        self._build_ui()

    def _build_ui(self) -> None:
        ar = (self.editor.lang == "ar")
        v = QVBoxLayout(self)

        top = QHBoxLayout()
        self.lbl_file = QLabel("لم يتم اختيار ملف ضخم بعد (CSV / Parquet / JSON)" if ar else "No file loaded yet", self)
        self.b_pick = QPushButton("📂 فتح ملف ضخم..." if ar else "📂 Open Big File...", self)
        self.b_pick.clicked.connect(self._pick_file)
        top.addWidget(self.lbl_file, 1)
        top.addWidget(self.b_pick)
        v.addLayout(top)

        sql_row = QHBoxLayout()
        self.txt_sql = QLineEdit(self)
        self.txt_sql.setPlaceholderText("SELECT * FROM data LIMIT 500")
        self.txt_sql.returnPressed.connect(self._run_sql)
        self.b_run = QPushButton("▶ تنفيذ SQL" if ar else "▶ Run SQL", self)
        self.b_run.clicked.connect(self._run_sql)
        sql_row.addWidget(self.txt_sql, 1)
        sql_row.addWidget(self.b_run)
        v.addLayout(sql_row)

        self.preview_tbl = QTableWidget(self)
        v.addWidget(self.preview_tbl, 1)

        bot = QHBoxLayout()
        self.lbl_cnt = QLabel("", self)
        self.b_ins = QPushButton("📥 إدراج النتيجة في ورقة جديدة" if ar else "📥 Load Result to New Sheet", self)
        self.b_ins.setEnabled(False)
        self.b_ins.clicked.connect(self._send_to_sheet)
        bot.addWidget(self.lbl_cnt, 1)
        bot.addWidget(self.b_ins)
        v.addLayout(bot)

    def _pick_file(self) -> None:
        if not HAS_DUCKDB:
            QMessageBox.warning(self, "DuckDB", "مكتبة duckdb غير مثبتة. شغّل: pip install duckdb")
            return
        path, _ = QFileDialog.getOpenFileName(
            self,
            "اختر ملف بيانات ضخم" if self.editor.lang == "ar" else "Select Big Data File",
            "",
            "Big Data (*.csv *.parquet *.json);;All (*)",
        )
        if not path:
            return
        self.file_path = path
        self.lbl_file.setText(os.path.basename(path))
        self.txt_sql.setText("SELECT * FROM data LIMIT 300")
        self._run_sql()

    def _set_running(self, running: bool) -> None:
        ar = (self.editor.lang == "ar")
        self.b_run.setEnabled(not running)
        self.b_pick.setEnabled(not running)
        self.b_ins.setEnabled((not running) and bool(self._last_cols))
        if running:
            self.lbl_cnt.setText("⏳ جاري تشغيل استعلام DuckDB..." if ar else "⏳ Running DuckDB query...")

    def _run_sql(self) -> None:
        if not HAS_DUCKDB or not self.file_path or not os.path.exists(self.file_path):
            return
        if self._worker is not None and self._worker.isRunning():
            return
        q = self.txt_sql.text().strip() or "SELECT * FROM data LIMIT 300"
        self._set_running(True)

        w = DuckDBQueryWorker(self.file_path, q, max_rows=1500, parent=self)
        self._worker = w
        w.query_finished.connect(self._on_query_finished)
        w.query_failed.connect(self._on_query_failed)
        w.finished.connect(lambda: self._on_worker_cleanup(w))
        w.start()

    def _on_worker_cleanup(self, w: DuckDBQueryWorker) -> None:
        if self._worker is w:
            self._worker = None
        w.deleteLater()

    def _on_query_finished(self, cols: list, rows: list, total_cnt: int, truncated: bool) -> None:
        self._last_cols = cols
        self._last_rows = rows
        self._set_running(False)
        self.preview_tbl.clear()
        self.preview_tbl.setColumnCount(len(cols))
        self.preview_tbl.setHorizontalHeaderLabels(cols)
        self.preview_tbl.setRowCount(len(rows))
        for r_i, row in enumerate(rows):
            for c_i, val in enumerate(row):
                self.preview_tbl.setItem(r_i, c_i, QTableWidgetItem("" if val is None else str(val)))
        ar = (self.editor.lang == "ar")
        trunc_note = (" (محدود بأول 1,500 صف للمعاينة)" if ar else " (capped at 1,500 preview rows)") if truncated else ""
        self.lbl_cnt.setText(
            f"إجمالي صفوف الملف: {total_cnt:,} | المعروض الآن: {len(rows):,}{trunc_note}"
            if ar else f"Total rows: {total_cnt:,} | Shown: {len(rows):,}{trunc_note}"
        )

    def _on_query_failed(self, err_msg: str) -> None:
        self._set_running(False)
        self.lbl_cnt.setText("")
        QMessageBox.warning(self, "SQL Error", err_msg)

    def _send_to_sheet(self) -> None:
        if not self._last_cols:
            return
        base_name = os.path.splitext(os.path.basename(self.file_path))[0][:18] or "DuckDB"
        dst = self.editor.add_new_sheet(_unique_sheet_name(self.editor, base_name))
        if len(self._last_rows) + 5 > dst.rowCount():
            dst.setRowCount(len(self._last_rows) + 10)
        if len(self._last_cols) > dst.columnCount():
            dst.setColumnCount(len(self._last_cols) + 2)
            dst.refresh_headers()
        self.editor._updating = True
        try:
            for c_i, h in enumerate(self._last_cols):
                it = QTableWidgetItem(h)
                it.setBackground(QColor("#107C41"))
                it.setForeground(QColor("#FFFFFF"))
                f = it.font()
                f.setBold(True)
                it.setFont(f)
                dst.setItem(0, c_i, it)
            for r_i, row in enumerate(self._last_rows, start=1):
                for c_i, val in enumerate(row):
                    dst.setItem(r_i, c_i, QTableWidgetItem("" if val is None else str(val)))
        finally:
            self.editor._updating = False
        self.editor.is_modified = True
        self.editor._refresh_contextual_states()
        self.accept()

    def closeEvent(self, event) -> None:
        if self._worker is not None:
            for sig in (self._worker.query_finished, self._worker.query_failed):
                try:
                    sig.disconnect()
                except Exception:
                    pass
            self._worker.cancel()
            if self._worker.isRunning():
                self._worker.wait(1200)
        super().closeEvent(event)


# ==============================================================================
# 6. الربط بتبويبي إدراج وبيانات + الذكاء الاصطناعي
# ==============================================================================

def _ai_pivot_handler(editor, act: dict) -> None:
    run_smart_pivot(
        editor,
        str(act.get("group_by", "")).strip(),
        str(act.get("value_col", "")).strip(),
        str(act.get("agg", "SUM")).strip(),
    )


def _ai_clean_handler(editor, act: dict) -> None:
    mode = str(act.get("mode", "all")).strip().lower()
    clean_sheet_data(editor, {mode})


def _attach_duckdb_ui(editor) -> None:
    ar = (editor.lang == "ar")
    editor._external_connections = []
    editor._active_web_workers = []

    b_piv = editor._make_raw_btn("⚡ جدول محوري" if ar else "⚡ PivotTable", "pivot", lambda: SmartPivotDialog(editor, editor).exec())
    b_rpiv = editor._make_raw_btn("موصى بها" if ar else "Recommended", "pivot", lambda: RecommendedPivotsDialog(editor, editor).exec())
    b_tbl = editor._make_raw_btn("جدول" if ar else "Table", "table_style", editor.open_table_styles_gallery)

    b_web = editor._make_raw_btn("🌐 من الويب" if ar else "🌐 From Web", "web_data", lambda: WebDataImportDialog(editor, editor).exec())
    b_ref = editor._make_raw_btn("تحديث الكل" if ar else "Refresh All", "refresh_all", lambda: _refresh_all_connections(editor))
    b_con = editor._make_raw_btn("الاتصالات" if ar else "Connections", "link", lambda: ConnectionsDialog(editor, editor).exec())
    b_cln = editor._make_raw_btn("🧹 تنظيف فوري" if ar else "🧹 Instant Clean", "clear", lambda: InstantCleanDialog(editor, editor).exec())
    b_hlt = editor._make_raw_btn("🩺 مدقق البيانات" if ar else "🩺 Data Health", "stats", lambda: DataHealthDialog(editor, editor).exec())
    b_big = editor._make_raw_btn("🗄️ بيانات ضخمة" if ar else "🗄️ Big Data SQL", "search", lambda: BigDataViewerDialog(editor, editor).exec())

    editor._duckdb_btns = (b_piv, b_rpiv, b_tbl, b_web, b_ref, b_con, b_cln, b_hlt, b_big)
    editor._duckdb_groups = []

    try:
        ins_r1 = editor.ribbon_pages[1].layout().itemAt(0).layout()
        grp_tbls = editor._wrap_group([b_piv, b_rpiv, b_tbl], "جداول" if ar else "Tables")
        ins_r1.insertWidget(0, grp_tbls)

        data_r1 = editor.ribbon_pages[3].layout().itemAt(0).layout()
        grp_get = editor._wrap_group([b_web, b_big], "الحصول على البيانات" if ar else "Get Data", [b_ref, b_con])
        grp_clean = editor._wrap_group([b_cln, b_hlt], "تنظيف وصحة البيانات" if ar else "Clean & Health")
        data_r1.insertWidget(0, grp_get)
        data_r1.insertWidget(max(0, data_r1.count() - 1), grp_clean)

        editor._duckdb_groups = [
            (grp_tbls, "جداول", "Tables"),
            (grp_get, "الحصول على البيانات", "Get Data"),
            (grp_clean, "تنظيف وصحة البيانات", "Clean & Health"),
        ]
    except Exception:
        pass

    if hasattr(editor, "_command_registry"):
        editor._command_registry.extend([
            ("جدول محوري pivot table", b_piv.click),
            ("جداول موصى بها recommended pivots", b_rpiv.click),
            ("من الويب from web", b_web.click),
            ("تحديث الكل refresh all", b_ref.click),
            ("تنظيف فوري instant clean", b_cln.click),
            ("مدقق البيانات data health", b_hlt.click),
            ("بيانات ضخمة big data duckdb sql", b_big.click),
        ])


def enable_duckdb_engine(editor_cls) -> None:
    """تفعيل محرك DuckDB والاتصالات والأدوات الذكية في تبويبي إدراج وبيانات."""
    if getattr(editor_cls, "_duckdb_attached", False):
        return
    editor_cls._duckdb_attached = True

    try:
        from ai_bridge import register_ai_tool
        register_ai_tool(
            "pivot_table",
            "إنشاء جدول محوري ملخص للبيانات في ورقة جديدة",
            {"group_by": "اسم عمود التجميع", "value_col": "اسم عمود القيمة", "agg": "SUM | AVG | COUNT | MAX | MIN"},
            _ai_pivot_handler,
        )
        register_ai_tool(
            "clean_data",
            "تنظيف فوري للجدول (تكرارات، مسافات، تواريخ، أرقام نصية)",
            {"mode": "all | trim | dates | duplicates | numbers | cond_rules"},
            _ai_clean_handler,
        )
    except ImportError:
        pass

    orig_init = editor_cls.__init__
    orig_settings = editor_cls._on_settings_updated
    orig_close = editor_cls.closeEvent

    def wrapped_init(self, *args, **kwargs):
        orig_init(self, *args, **kwargs)
        _attach_duckdb_ui(self)

    def wrapped_settings(self, new_settings: dict):
        orig_settings(self, new_settings)
        if hasattr(self, "_duckdb_btns"):
            ar = (self.lang == "ar")
            b_piv, b_rpiv, b_tbl, b_web, b_ref, b_con, b_cln, b_hlt, b_big = self._duckdb_btns
            b_piv.setText("⚡ جدول محوري" if ar else "⚡ PivotTable")
            b_rpiv.setText("موصى بها" if ar else "Recommended")
            b_tbl.setText("جدول" if ar else "Table")
            b_web.setText("🌐 من الويب" if ar else "🌐 From Web")
            b_ref.setText("تحديث الكل" if ar else "Refresh All")
            b_con.setText("الاتصالات" if ar else "Connections")
            b_cln.setText("🧹 تنظيف فوري" if ar else "🧹 Instant Clean")
            b_hlt.setText("🩺 مدقق البيانات" if ar else "🩺 Data Health")
            b_big.setText("🗄️ بيانات ضخمة" if ar else "🗄️ Big Data SQL")
        for grp, ar_t, en_t in getattr(self, "_duckdb_groups", []):
            try:
                for lbl in grp.findChildren(QLabel):
                    if lbl.text() in (ar_t, en_t):
                        lbl.setText(ar_t if self.lang == "ar" else en_t)
            except Exception:
                pass

    def wrapped_close(self, event):
        orig_close(self, event)
        if event.isAccepted():
            for w in list(getattr(self, "_active_web_workers", [])):
                for sig in (w.fetched, w.failed):
                    try:
                        sig.disconnect()
                    except Exception:
                        pass
                w.cancel()
                if w.isRunning():
                    w.wait(800)

    editor_cls.__init__ = wrapped_init
    editor_cls._on_settings_updated = wrapped_settings
    editor_cls.closeEvent = wrapped_close
