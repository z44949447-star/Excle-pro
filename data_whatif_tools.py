"""
data_whatif_tools.py
أدوات البيانات والتصفية والتنبؤ وتحليل ماذا-لو:
1) التعبئة السريعة الذكية (Flash Fill) والتحقق من البيانات (Data Validation).
2) تحليل ماذا-لو: الاستهداف (Goal Seek)، مدير السيناريوهات، وجدول البيانات (Data Table).
3) ورقة التنبؤ بالسلاسل الزمنية (Forecast Sheet) بالانحدار الخطي.
4) الفرز المخصص متعدد المستويات + التصفية المتقدمة + دمج البيانات (Consolidate) + العلاقات (Relationships).
5) تجميع وفك تجميع الصفوف (Group / Ungroup) + المجاميع الفرعية (Subtotal).
6) مقسم العرض (Slicer) والمخطط الزمني (Timeline) المتكاملين دون تضارب.
"""

from __future__ import annotations

import datetime
from decimal import Decimal, ROUND_HALF_UP, localcontext
import math
import re

from PySide6.QtCore import QPoint, Qt
from PySide6.QtGui import QColor, QFont
from PySide6.QtWidgets import (
    QComboBox,
    QDialog,
    QFormLayout,
    QFrame,
    QHBoxLayout,
    QInputDialog,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMenu,
    QMessageBox,
    QPushButton,
    QScrollArea,
    QSpinBox,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from excel_features import ROLE_BORDER, ROLE_DROPDOWN, ROLE_FORMULA
from formulas_engine import col_index_to_letter, letter_to_col_index
from i18n import is_rtl
from theme_icons import get_dialog_stylesheet


def _parse_number(text) -> float:
    """Parse numbers typed by the user: commas, currency and % are supported."""
    raw = str(text or "").strip()
    is_percent = raw.endswith("%")
    s = raw.replace(",", "").replace("ر.س", "").replace("SAR", "").replace("$", "").replace("%", "").strip()
    if not s:
        raise ValueError("empty number")
    value = float(s)
    if not math.isfinite(value):
        raise ValueError("not finite")
    return value / 100.0 if is_percent else value


def _round_half_up(value: float, digits: int = 2) -> float:
    with localcontext() as context:
        context.prec = 400
        return float(Decimal(str(value)).quantize(Decimal(1).scaleb(-digits), rounding=ROUND_HALF_UP))


# ==============================================================================
# أدوات مساعدة مشتركة (حدود البيانات، أسماء الأوراق، وتنسيق إخفاء الصفوف)
# ==============================================================================

def _detect_data_rows_bounds(table) -> tuple[int, int]:
    max_r = 0
    found = False
    r_lim = min(table.rowCount(), 3000)
    c_lim = min(table.columnCount(), 50)
    for r in range(r_lim):
        for c in range(c_lim):
            it = table.item(r, c)
            if it and it.text().strip():
                max_r = max(max_r, r)
                found = True
    return (0, max_r) if found else (0, 0)


def _get_table_columns_list(table, max_cols: int = 50) -> list[tuple[int, str]]:
    cols: list[tuple[int, str]] = []
    if not table:
        return cols
    for c in range(min(table.columnCount(), max_cols)):
        it = table.item(0, c)
        hdr = it.text().strip() if (it and it.text().strip()) else ""
        lbl = f"{col_index_to_letter(c)} — {hdr}" if hdr else col_index_to_letter(c)
        cols.append((c, lbl))
    return cols


def _unique_sheet_name(editor, base_name: str) -> str:
    existing = {editor.sheets_tabs.tabText(i).strip().lower() for i in range(editor.sheets_tabs.count())}
    if base_name.strip().lower() not in existing:
        return base_name
    n = 2
    while f"{base_name} ({n})".lower() in existing:
        n += 1
    return f"{base_name} ({n})"


def _recompute_table_row_visibility(table) -> None:
    """دمج حالات الإخفاء من (المجموعات + التصفية المتقدمة + Slicer + Timeline) دون تضارب."""
    if not table:
        return
    hidden_rows: set[int] = set()

    for g in getattr(table, "_row_groups", []):
        if g.get("collapsed"):
            for r in range(g["r1"], g["r2"]):
                hidden_rows.add(r)

    hidden_rows.update(getattr(table, "_adv_filter_hidden", set()))

    active_widgets = [w for w in getattr(table, "_active_slicers", []) if w is not None]
    alive_widgets = []
    for w in active_widgets:
        try:
            _ = w.isVisible()
            alive_widgets.append(w)
            hidden_rows.update(w.get_hidden_rows())
        except RuntimeError:
            pass
    table._active_slicers = alive_widgets

    for r in range(table.rowCount()):
        table.setRowHidden(r, r in hidden_rows)


# ==============================================================================
# 1. التعبئة السريعة الذكية (Flash Fill)
# ==============================================================================

def _infer_flash_fill_fn(table, target_col: int, ex_row: int, ex_val: str):
    adj_cols = [c for c in range(min(table.columnCount(), 50)) if c != target_col]
    adj_vals: dict[int, str] = {}
    for c in adj_cols:
        it = table.item(ex_row, c)
        txt = it.text().strip() if it else ""
        if txt:
            adj_vals[c] = txt

    if not adj_vals:
        return None

    used_cols: list[tuple[int, str]] = []
    for c, v in adj_vals.items():
        if len(v) >= 1 and v in ex_val and v != ex_val:
            used_cols.append((c, v))
    if len(used_cols) >= 2:
        ordered = sorted(used_cols, key=lambda x: len(x[1]), reverse=True)
        template = ex_val
        tokens: list[tuple[str, int]] = []
        for idx, (c, v) in enumerate(ordered):
            marker = f"\x00FF_{idx}\x01"
            if v in template:
                template = template.replace(v, marker, 1)
                tokens.append((marker, c))
        if len(tokens) >= 2:
            def _tpl_fn(r: int) -> str:
                out = template
                for marker, c in tokens:
                    it = table.item(r, c)
                    out = out.replace(marker, it.text().strip() if it else "")
                return out.strip()
            return _tpl_fn

    for c, v in adj_vals.items():
        if ex_val == v.upper() and v != v.upper():
            return lambda r, col=c: (table.item(r, col).text().strip().upper() if table.item(r, col) else "")
        if ex_val == v.lower() and v != v.lower():
            return lambda r, col=c: (table.item(r, col).text().strip().lower() if table.item(r, col) else "")
        if ex_val == v.title() and v != v.title():
            return lambda r, col=c: (table.item(r, col).text().strip().title() if table.item(r, col) else "")

        digits_only = re.sub(r"\D", "", v)
        if digits_only and ex_val == digits_only and ex_val != v:
            return lambda r, col=c: re.sub(r"\D", "", table.item(r, col).text().strip() if table.item(r, col) else "")

        for delim in (" ", "-", "_", "/", "|", "@", ",", "،", ":"):
            if delim in v:
                parts = [p.strip() for p in v.split(delim) if p.strip()]
                if ex_val in parts:
                    p_idx = parts.index(ex_val)
                    def _split_fn(r: int, col=c, d=delim, idx=p_idx) -> str:
                        it = table.item(r, col)
                        s = it.text().strip() if it else ""
                        ps = [p.strip() for p in s.split(d) if p.strip()]
                        return ps[idx] if idx < len(ps) else ""
                    return _split_fn

        if len(ex_val) >= 2 and v.startswith(ex_val):
            n_chars = len(ex_val)
            return lambda r, col=c, n=n_chars: (table.item(r, col).text().strip()[:n] if table.item(r, col) else "")
        if len(ex_val) >= 2 and v.endswith(ex_val):
            n_chars = len(ex_val)
            return lambda r, col=c, n=n_chars: (table.item(r, col).text().strip()[-n:] if table.item(r, col) else "")

    return None


def run_flash_fill(editor) -> None:
    if not editor._check_not_locked():
        return
    t = editor.current_table()
    if not t:
        return
    ar = (editor.lang == "ar")
    cur_r, cur_c = max(0, t.currentRow()), max(0, t.currentColumn())

    ex_row = None
    ex_val = ""
    for rr in (cur_r, cur_r - 1, cur_r - 2):
        if 0 <= rr < t.rowCount():
            it = t.item(rr, cur_c)
            if it and it.text().strip():
                ex_row = rr
                ex_val = it.text().strip()
                break

    if ex_row is None:
        QMessageBox.information(
            editor,
            "التعبئة السريعة (Flash Fill)" if ar else "Flash Fill",
            "اكتب مثالاً واحداً في الخلية (مثل الاسم الأول أو استخراج رمز) ثم اضغط Flash Fill."
            if ar else "Enter at least one example value first, then click Flash Fill.",
        )
        return

    fn = _infer_flash_fill_fn(t, cur_c, ex_row, ex_val)
    if fn is None:
        QMessageBox.information(
            editor,
            "التعبئة السريعة" if ar else "Flash Fill",
            "لم يتم العثور على نمط واضح مطابق للأعمدة المجاورة."
            if ar else "Could not detect a clear pattern from adjacent columns.",
        )
        return

    _, max_r = _detect_data_rows_bounds(t)
    start_r = 1 if ex_row >= 1 else 0
    changes: list[tuple[int, int, str, str]] = []
    c_lim = min(t.columnCount(), 50)

    editor._updating = True
    try:
        for r in range(start_r, max_r + 1):
            if r == ex_row:
                continue
            has_adj = any(t.item(r, c) and t.item(r, c).text().strip() for c in range(c_lim) if c != cur_c)
            if not has_adj:
                continue
            existing = t.item(r, cur_c)
            if existing and existing.text().strip():
                continue
            nv = fn(r)
            if nv:
                old_v = t.get_raw_cell_text(r, cur_c)
                changes.append((r, cur_c, old_v, nv))
                it = existing or QTableWidgetItem()
                if existing is None:
                    t.setItem(r, cur_c, it)
                it.setData(ROLE_FORMULA, None)
                it.setText(nv)
    finally:
        editor._updating = False

    if changes:
        if t.formula_engine.auto_calc:
            t.recalculate_dependents([(r, c) for r, c, _, _ in changes])
        t.refresh_duplicates_cache()
        editor._push_delta_undo(t, changes)
        editor.is_modified = True
        editor._refresh_contextual_states()


# ==============================================================================
# 2. التحقق من البيانات (Data Validation)
# ==============================================================================

class DataValidationDialog(QDialog):
    def __init__(self, editor, parent=None):
        super().__init__(parent or editor)
        self.editor = editor
        ar = (editor.lang == "ar")
        self.setWindowTitle("🛡️ التحقق من صحة البيانات" if ar else "🛡️ Data Validation")
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft if is_rtl(editor.lang) else Qt.LayoutDirection.LeftToRight)
        self.setFixedSize(410, 270)
        self.setStyleSheet(get_dialog_stylesheet(editor.theme))

        v = QVBoxLayout(self)
        form = QFormLayout()

        self.c_type = QComboBox(self)
        for code, lbl in [
            ("any", "أي قيمة (إلغاء القيود)" if ar else "Any Value (Clear)"),
            ("int_between", "عدد صحيح بين قيمتين" if ar else "Whole Number Between"),
            ("num_gt", "رقم أكبر من أو يساوي (>=)" if ar else "Number >="),
            ("num_lt", "رقم أصغر من أو يساوي (<=)" if ar else "Number <="),
            ("list", "قائمة منسدلة (مفصولة بفاصلة)" if ar else "Dropdown List (comma-separated)"),
            ("text_len_max", "الحد الأقصى لطول النص" if ar else "Max Text Length"),
        ]:
            self.c_type.addItem(lbl, code)
        self.c_type.currentIndexChanged.connect(self._update_fields)

        self.txt_v1 = QLineEdit(self)
        self.txt_v2 = QLineEdit(self)
        self.lbl_v1 = QLabel("القيمة 1 / القائمة:" if ar else "Value 1 / List:", self)
        self.lbl_v2 = QLabel("القيمة 2:" if ar else "Value 2:", self)

        form.addRow("معيار السماح:" if ar else "Allow:", self.c_type)
        form.addRow(self.lbl_v1, self.txt_v1)
        form.addRow(self.lbl_v2, self.txt_v2)
        v.addLayout(form)

        row = QHBoxLayout()
        b_ok = QPushButton("تطبيق القيد ✓" if ar else "Apply ✓", self)
        b_ok.clicked.connect(self._apply)
        b_clr = QPushButton("مسح الكل" if ar else "Clear", self)
        b_clr.setProperty("class", "DangerBtn")
        b_clr.clicked.connect(lambda: (self.c_type.setCurrentIndex(0), self._apply()))
        row.addWidget(b_ok)
        row.addWidget(b_clr)
        v.addLayout(row)
        self._update_fields()

    def _update_fields(self) -> None:
        code = self.c_type.currentData()
        self.txt_v1.setVisible(code != "any")
        self.lbl_v1.setVisible(code != "any")
        need_v2 = (code == "int_between")
        self.txt_v2.setVisible(need_v2)
        self.lbl_v2.setVisible(need_v2)
        if code == "list":
            self.txt_v1.setPlaceholderText("مثال: مدفوع, معلق, ملغي" if self.editor.lang == "ar" else "e.g. Paid, Pending")
        else:
            self.txt_v1.setPlaceholderText("")

    def _apply(self) -> None:
        if not self.editor._check_not_locked():
            return
        t = self.editor.current_table()
        if not t:
            return
        if not hasattr(t, "_validation_rules"):
            t._validation_rules = {}

        ar = (self.editor.lang == "ar")
        code = self.c_type.currentData()
        v1 = self.txt_v1.text().strip()
        v2 = self.txt_v2.text().strip()

        parsed_rule = None
        if code == "list":
            opts = [x.strip() for x in v1.replace("،", ",").split(",") if x.strip()]
            if not opts:
                QMessageBox.warning(self, "تنبيه" if ar else "Notice", "أدخل عنصراً واحداً على الأقل في القائمة." if ar else "Enter at least one list item.")
                return
            parsed_rule = {"type": "list", "options": opts}
        elif code != "any":
            try:
                n1 = float(v1)
                n2 = float(v2) if code == "int_between" else 0.0
                if not math.isfinite(n1) or not math.isfinite(n2):
                    raise ValueError()
                if code == "text_len_max" and n1 < 0:
                    raise ValueError()
            except ValueError:
                QMessageBox.warning(self, "تنبيه" if ar else "Notice", "أدخل أرقاماً صحيحة للحدود." if ar else "Enter valid numeric bounds.")
                return
            parsed_rule = {"type": code, "v1": n1, "v2": n2}

        before = self.editor._capture_table_state(t)
        items = self.editor._iter_selected_items_ensure()
        self.editor._updating = True
        try:
            for it in items:
                rc = (it.row(), it.column())
                if code == "any":
                    t._validation_rules.pop(rc, None)
                    it.setData(ROLE_DROPDOWN, None)
                elif code == "list":
                    it.setData(ROLE_DROPDOWN, parsed_rule["options"])
                    t._validation_rules[rc] = dict(parsed_rule)
                else:
                    it.setData(ROLE_DROPDOWN, None)
                    t._validation_rules[rc] = dict(parsed_rule)
        finally:
            self.editor._updating = False

        self.editor._push_undo_snapshot(t, before)
        t.viewport().update()
        self.editor.is_modified = True
        self.editor._refresh_contextual_states()
        self.accept()


def _validate_item_edit(editor, table, item) -> bool:
    """التحقق من صحة الإدخال قبل تسجيل التراجع؛ يعيد True إذا كان سليماً وFalse إذا رُفض."""
    if getattr(editor, "_updating", False) or item is None:
        return True
    rules = getattr(table, "_validation_rules", None)
    if not rules:
        return True
    rule = rules.get((item.row(), item.column()))
    if not rule:
        return True

    txt = item.text().strip()
    existing_fx = item.data(ROLE_FORMULA)
    if not txt or txt.startswith("=") or (isinstance(existing_fx, str) and existing_fx.strip().startswith("=")):
        return True

    rtype = rule.get("type")
    ok = True
    ar = (editor.lang == "ar")
    err_msg = ""

    if rtype == "list":
        opts = rule.get("options", [])
        if txt not in opts:
            ok = False
            err_msg = f"القيمة يجب أن تكون من القائمة: {', '.join(opts)}" if ar else f"Value must be in: {', '.join(opts)}"
    elif rtype == "int_between":
        try:
            n = float(txt.replace(",", ""))
            lo, hi = min(rule["v1"], rule["v2"]), max(rule["v1"], rule["v2"])
            if not n.is_integer() or not (lo <= n <= hi):
                ok = False
                err_msg = f"أدخل عدداً صحيحاً بين {int(lo)} و {int(hi)}." if ar else f"Enter integer between {int(lo)} and {int(hi)}."
        except ValueError:
            ok = False
            err_msg = "القيمة يجب أن تكون رقماً صحيحاً." if ar else "Must be an integer."
    elif rtype == "num_gt":
        try:
            value = float(txt.replace(",", ""))
            if not math.isfinite(value) or value < rule["v1"]:
                ok = False
                err_msg = f"الرقم يجب أن يكون أكبر أو يساوي {rule['v1']}." if ar else f"Must be >= {rule['v1']}."
        except ValueError:
            ok = False
            err_msg = "القيمة يجب أن تكون رقماً." if ar else "Must be a number."
    elif rtype == "num_lt":
        try:
            value = float(txt.replace(",", ""))
            if not math.isfinite(value) or value > rule["v1"]:
                ok = False
                err_msg = f"الرقم يجب أن يكون أصغر أو يساوي {rule['v1']}." if ar else f"Must be <= {rule['v1']}."
        except ValueError:
            ok = False
            err_msg = "القيمة يجب أن تكون رقماً." if ar else "Must be a number."
    elif rtype == "text_len_max":
        max_l = int(rule["v1"])
        if len(txt) > max_l:
            ok = False
            err_msg = f"الحد الأقصى لطول النص هو {max_l} حرفاً." if ar else f"Max length is {max_l}."

    if ok:
        return True

    QMessageBox.warning(editor, "التحقق من البيانات" if ar else "Data Validation", err_msg)
    old_txt = getattr(editor, "_last_cell_text", "")
    editor._updating = True
    try:
        if old_txt.strip().startswith("="):
            item.setData(ROLE_FORMULA, old_txt.strip())
            item.setText(table.formula_engine.evaluate_cell(item.row(), item.column()))
        else:
            item.setData(ROLE_FORMULA, None)
            item.setText(old_txt)
        if item.row() == table.currentRow() and item.column() == table.currentColumn() and hasattr(editor, "formula_input"):
            editor.formula_input.setText(old_txt)
    finally:
        editor._updating = False
    return False


# ==============================================================================
# 3. تحليل ماذا-لو (Goal Seek, Scenario Manager, Data Table) + ورقة التنبؤ
# ==============================================================================

def _parse_single_cell(ref: str) -> tuple[int, int] | None:
    m = re.fullmatch(r"\$?([A-Za-z]+)\$?(\d+)", str(ref or "").strip())
    if not m:
        return None
    return max(0, int(m.group(2)) - 1), letter_to_col_index(m.group(1))


class GoalSeekDialog(QDialog):
    def __init__(self, editor, parent=None):
        super().__init__(parent or editor)
        self.editor = editor
        ar = (editor.lang == "ar")
        self.setWindowTitle("🎯 الاستهداف (Goal Seek)" if ar else "🎯 Goal Seek")
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft if is_rtl(editor.lang) else Qt.LayoutDirection.LeftToRight)
        self.setFixedSize(380, 210)
        self.setStyleSheet(get_dialog_stylesheet(editor.theme))

        t = editor.current_table()
        cur_ref = f"{col_index_to_letter(max(0, t.currentColumn()))}{max(0, t.currentRow()) + 1}" if t else "D2"

        v = QVBoxLayout(self)
        form = QFormLayout()
        self.txt_set = QLineEdit(cur_ref, self)
        self.txt_val = QLineEdit("1000", self)
        self.txt_chg = QLineEdit("B2", self)

        form.addRow("تعيين الخلية (الصيغة):" if ar else "Set cell (Formula):", self.txt_set)
        form.addRow("إلى القيمة المطلوبة:" if ar else "To value:", self.txt_val)
        form.addRow("بتغيير الخلية:" if ar else "By changing cell:", self.txt_chg)
        v.addLayout(form)

        b_run = QPushButton("🎯 حساب القيمة المطلوبة" if ar else "🎯 Solve", self)
        b_run.clicked.connect(self._solve)
        v.addWidget(b_run)

    def _solve(self) -> None:
        ar = (self.editor.lang == "ar")
        if not self.editor._check_not_locked():
            return
        t = self.editor.current_table()
        if not t:
            return
        set_rc = _parse_single_cell(self.txt_set.text())
        chg_rc = _parse_single_cell(self.txt_chg.text())
        if not set_rc or not chg_rc or set_rc == chg_rc:
            QMessageBox.warning(self, "تنبيه" if ar else "Notice", "تحقق من مراجع الخلايا." if ar else "Invalid cell references.")
            return
        try:
            target_val = _parse_number(self.txt_val.text())
        except ValueError:
            QMessageBox.warning(self, "تنبيه" if ar else "Notice", "أدخل رقماً صحيحاً للهدف." if ar else "Invalid target number.")
            return

        sr, sc = set_rc
        cr, cc = chg_rc
        if sr >= t.rowCount() or sc >= t.columnCount() or cr >= t.rowCount() or cc >= t.columnCount():
            QMessageBox.warning(self, "تنبيه", "مراجع الخلايا خارج الجدول.")
            return
        if not t.get_raw_cell_text(sr, sc).strip().startswith("="):
            QMessageBox.warning(self, "تنبيه" if ar else "Notice", "الخلية الهدف يجب أن تحتوي على معادلة." if ar else "Set cell must contain a formula.")
            return
        if t.get_raw_cell_text(cr, cc).strip().startswith("="):
            QMessageBox.warning(self, "تنبيه" if ar else "Notice", "الخلية المتغيرة يجب أن تحتوي على رقم وليس معادلة." if ar else "Changing cell must hold a value.")
            return

        had_orig_item = (t.item(cr, cc) is not None)
        orig_raw = t.get_raw_cell_text(cr, cc)
        try:
            x0 = _parse_number(orig_raw) if orig_raw.strip() else 1.0
        except ValueError:
            x0 = 1.0

        def _eval_at(x: float) -> float | None:
            if not math.isfinite(x):
                return None
            it = t.item(cr, cc)
            if it is None:
                it = QTableWidgetItem("")
                t.setItem(cr, cc, it)
            it.setData(ROLE_FORMULA, None)
            it.setText(str(x))
            t.formula_engine.invalidate_cell(cr, cc)
            t.recalculate_dependents([(cr, cc)])
            t.formula_engine.invalidate_cell(sr, sc)
            res = t.formula_engine.evaluate_cell(sr, sc)
            try:
                v_num = float(str(res).replace(",", ""))
                return v_num if math.isfinite(v_num) else None
            except ValueError:
                return None

        self.editor._updating = True
        solved_x = None
        try:
            x_prev = x0
            f_prev = _eval_at(x_prev)
            x_cur = x0 + (1.0 if abs(x0) < 1 else abs(x0) * 0.1)
            f_cur = _eval_at(x_cur)

            if f_prev is not None and f_cur is not None:
                for _ in range(90):
                    if abs(f_cur - target_val) <= 1e-6:
                        solved_x = x_cur
                        break
                    denom = f_cur - f_prev
                    if abs(denom) < 1e-12:
                        break
                    x_nxt = x_cur - (f_cur - target_val) * (x_cur - x_prev) / denom
                    if not math.isfinite(x_nxt) or abs(x_nxt) > 1e12:
                        break
                    f_nxt = _eval_at(x_nxt)
                    if f_nxt is None:
                        break
                    x_prev, f_prev = x_cur, f_cur
                    x_cur, f_cur = x_nxt, f_nxt
                if solved_x is None and abs(f_cur - target_val) <= 1e-3:
                    solved_x = x_cur

            # بديل التنصيف إذا فشلت طريقة القاطع (مثل الدوال غير الخطية)
            if solved_x is None:
                probes = [x0 + d for d in (-1e4, -1e3, -100, -10, -1, 0, 1, 10, 100, 1e3, 1e4)]
                samples = [(px, _eval_at(px)) for px in probes]
                valid = [(px, pv - target_val) for px, pv in samples if pv is not None]
                for (ax, af), (bx, bf) in zip(valid, valid[1:]):
                    if af == 0:
                        solved_x = ax
                        break
                    if af * bf <= 0:
                        lo, hi, flo = ax, bx, af
                        for _ in range(60):
                            mid = (lo + hi) / 2.0
                            fm = _eval_at(mid)
                            if fm is None:
                                break
                            err = fm - target_val
                            if abs(err) <= 1e-6 or abs(hi - lo) <= 1e-9:
                                solved_x = mid
                                break
                            if flo * err <= 0:
                                hi = mid
                            else:
                                lo, flo = mid, err
                        if solved_x is not None:
                            break
        finally:
            if had_orig_item and t.item(cr, cc) is not None:
                t.item(cr, cc).setText(orig_raw)
            elif not had_orig_item and t.item(cr, cc) is not None:
                t.takeItem(cr, cc)
            t.formula_engine.invalidate_cell(cr, cc)
            t.recalculate_all()
            self.editor._updating = False

        if solved_x is not None:
            final_str = format(solved_x, ".15g")
            self.editor._set_cell_value(t, cr, cc, final_str)
            QMessageBox.information(
                self, "🎯 Goal Seek",
                f"تم الوصول للهدف! القيمة المطلوبة في {self.txt_chg.text().upper()} هي: {final_str}"
                if ar else f"Solved! Value for {self.txt_chg.text().upper()} = {final_str}",
            )
            self.accept()
        else:
            QMessageBox.warning(self, "تنبيه" if ar else "Notice", "تعذر إيجاد حل عددي لهذه المعادلة." if ar else "Could not converge to a solution.")


class ScenarioManagerDialog(QDialog):
    """مدير السيناريوهات لحفظ ومقارنة وتبديل مجموعات قيم متغيرة."""

    def __init__(self, editor, parent=None):
        super().__init__(parent or editor)
        self.editor = editor
        ar = (editor.lang == "ar")
        self.setWindowTitle("🎭 مدير السيناريوهات (Scenarios)" if ar else "🎭 Scenario Manager")
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft if is_rtl(editor.lang) else Qt.LayoutDirection.LeftToRight)
        self.resize(440, 320)
        self.setStyleSheet(get_dialog_stylesheet(editor.theme))

        v = QVBoxLayout(self)
        self.list_w = QListWidget(self)
        v.addWidget(self.list_w, 1)

        row = QHBoxLayout()
        b_add = QPushButton("➕ حفظ التحديد كسيناريو" if ar else "➕ Add Scenario", self)
        b_add.clicked.connect(self._add_scenario)
        b_show = QPushButton("▶ تطبيق السيناريو" if ar else "▶ Show Scenario", self)
        b_show.clicked.connect(self._apply_scenario)
        b_del = QPushButton("🗑️ حذف" if ar else "🗑️ Delete", self)
        b_del.setProperty("class", "DangerBtn")
        b_del.clicked.connect(self._del_scenario)
        row.addWidget(b_add)
        row.addWidget(b_show)
        row.addWidget(b_del)
        v.addLayout(row)
        self._reload()

    def _get_store(self) -> list[dict]:
        t = self.editor.current_table()
        if not t:
            return []
        if not hasattr(t, "_scenarios"):
            t._scenarios = []
        return t._scenarios

    def _reload(self) -> None:
        ar = (self.editor.lang == "ar")
        self.list_w.clear()
        for idx, sc in enumerate(self._get_store()):
            unit = "خلية" if ar else "cells"
            it = QListWidgetItem(f"🎭 {sc['name']}  ({len(sc['values'])} {unit})")
            it.setData(Qt.ItemDataRole.UserRole, idx)
            self.list_w.addItem(it)

    def _add_scenario(self) -> None:
        t = self.editor.current_table()
        if not t:
            return
        ar = (self.editor.lang == "ar")
        ranges = t.selectedRanges()
        if not ranges:
            return
        name, ok = QInputDialog.getText(self, "سيناريو جديد" if ar else "New Scenario", "اسم السيناريو (مثال: متفائل / متحفظ):" if ar else "Scenario Name:")
        if not ok or not name.strip():
            return
        rng = ranges[0]
        vals = []
        for r in range(rng.topRow(), rng.bottomRow() + 1):
            for c in range(rng.leftColumn(), rng.rightColumn() + 1):
                vals.append((r, c, t.get_raw_cell_text(r, c)))
        before = self.editor._capture_table_state(t)
        self._get_store().append({"name": name.strip(), "values": vals})
        self.editor._push_undo_snapshot(t, before)
        self.editor.is_modified = True
        self._reload()

    def _apply_scenario(self) -> None:
        it = self.list_w.currentItem()
        t = self.editor.current_table()
        if not it or not t or not self.editor._check_not_locked():
            return
        idx = it.data(Qt.ItemDataRole.UserRole)
        store = self._get_store()
        if not (0 <= idx < len(store)):
            return
        changes = []
        for r, c, val in store[idx]["values"]:
            old_v = t.get_raw_cell_text(r, c)
            if old_v != val:
                changes.append((r, c, old_v, val))
                self.editor._set_cell_value(t, r, c, val, record_undo=False, recalc=False)
        if changes:
            if t.formula_engine.auto_calc:
                t.recalculate_dependents([(r, c) for r, c, _, _ in changes])
            self.editor._push_delta_undo(t, changes)
            self.editor.is_modified = True
            self.editor._refresh_contextual_states()
        self.accept()

    def _del_scenario(self) -> None:
        it = self.list_w.currentItem()
        store = self._get_store()
        if it:
            idx = it.data(Qt.ItemDataRole.UserRole)
            if 0 <= idx < len(store):
                t = self.editor.current_table()
                before = self.editor._capture_table_state(t)
                store.pop(idx)
                self.editor._push_undo_snapshot(t, before)
                self.editor.is_modified = True
                self._reload()


class DataTableWhatIfDialog(QDialog):
    """جدول البيانات (Data Table): يحسب نتائج صيغة عند تغيير قيمة خلية مدخلة عبر عدة قيم."""

    def __init__(self, editor, parent=None):
        super().__init__(parent or editor)
        self.editor = editor
        ar = (editor.lang == "ar")
        self.setWindowTitle("📊 جدول البيانات التحليلي (Data Table)" if ar else "📊 What-If Data Table")
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft if is_rtl(editor.lang) else Qt.LayoutDirection.LeftToRight)
        self.setFixedSize(410, 230)
        self.setStyleSheet(get_dialog_stylesheet(editor.theme))

        t = editor.current_table()
        cur_ref = f"{col_index_to_letter(max(0, t.currentColumn()))}{max(0, t.currentRow()) + 1}" if t else "D2"

        v = QVBoxLayout(self)
        form = QFormLayout()
        self.txt_formula = QLineEdit(cur_ref, self)
        self.txt_input_cell = QLineEdit("B2", self)
        self.txt_values = QLineEdit("100, 200, 300, 400, 500", self)
        form.addRow("خلية الصيغة:" if ar else "Formula Cell:", self.txt_formula)
        form.addRow("خلية الإدخال المتغيرة:" if ar else "Input Cell:", self.txt_input_cell)
        form.addRow("القيم التجريبية (مفصولة بفاصلة):" if ar else "Test Values:", self.txt_values)
        v.addLayout(form)

        b_go = QPushButton("توليد جدول الحساسية ✓" if ar else "Generate Data Table ✓", self)
        b_go.clicked.connect(self._run)
        v.addWidget(b_go)

    def _run(self) -> None:
        ar = (self.editor.lang == "ar")
        t = self.editor.current_table()
        f_rc = _parse_single_cell(self.txt_formula.text())
        in_rc = _parse_single_cell(self.txt_input_cell.text())
        if not t or not f_rc or not in_rc:
            QMessageBox.warning(self, "تنبيه" if ar else "Notice", "تحقق من مراجع الخلايا." if ar else "Invalid cell references.")
            return
        vals = [x.strip() for x in self.txt_values.text().replace("،", ",").split(",") if x.strip()]
        if not vals:
            return

        fr, fc = f_rc
        ir, ic = in_rc
        if not self.editor._check_not_locked():
            return
        if f_rc == in_rc or fr >= t.rowCount() or fc >= t.columnCount() or ir >= t.rowCount() or ic >= t.columnCount():
            QMessageBox.warning(self, "تنبيه", "مراجع الخلايا خارج الجدول أو متطابقة.")
            return
        if not t.get_raw_cell_text(fr, fc).strip().startswith("="):
            QMessageBox.warning(self, "تنبيه", "خلية النتيجة يجب أن تحتوي على صيغة.")
            return
        if len(vals) > 1000:
            QMessageBox.warning(self, "تنبيه", "عدد القيم التجريبية كبير جداً؛ الحد 1000.")
            return
        try:
            if any(not math.isfinite(float(value)) for value in vals):
                raise ValueError()
        except ValueError:
            QMessageBox.warning(self, "تنبيه", "القيم التجريبية يجب أن تكون أرقاماً محدودة.")
            return
        had_orig = (t.item(ir, ic) is not None)
        original_item = t.item(ir, ic).clone() if had_orig else None
        orig_raw = t.get_raw_cell_text(ir, ic)
        results: list[tuple[str, str]] = []

        self.editor._updating = True
        try:
            for val in vals:
                it = t.item(ir, ic)
                if it is None:
                    it = QTableWidgetItem("")
                    t.setItem(ir, ic, it)
                it.setData(ROLE_FORMULA, None)
                it.setText(val)
                t.formula_engine.invalidate_cell(ir, ic)
                t.recalculate_dependents([(ir, ic)])
                t.formula_engine.invalidate_cell(fr, fc)
                res = t.formula_engine.evaluate_cell(fr, fc)
                results.append((val, res))
        finally:
            if had_orig:
                t.setItem(ir, ic, original_item.clone())
            elif not had_orig and t.item(ir, ic) is not None:
                t.takeItem(ir, ic)
            t.formula_engine.invalidate_cell(ir, ic)
            t.recalculate_all()
            self.editor._updating = False

        dst = self.editor.add_new_sheet(_unique_sheet_name(self.editor, "جدول_البيانات" if ar else "Data_Table"))
        dst.setRowCount(max(dst.rowCount(), len(results) + 1))
        self.editor._updating = True
        try:
            hdrs = [f"{'قيمة' if ar else 'Input'} ({self.txt_input_cell.text().upper()})", f"{'النتيجة' if ar else 'Result'} ({self.txt_formula.text().upper()})"]
            for c_i, h in enumerate(hdrs):
                it = QTableWidgetItem(h)
                it.setBackground(QColor("#107C41"))
                it.setForeground(QColor("#FFFFFF"))
                f = it.font()
                f.setBold(True)
                it.setFont(f)
                dst.setItem(0, c_i, it)
            for r_i, (iv, rv) in enumerate(results, start=1):
                dst.setItem(r_i, 0, QTableWidgetItem(iv))
                dst.setItem(r_i, 1, QTableWidgetItem(rv))
            dst.resizeColumnsToContents()
        finally:
            self.editor._updating = False
        self.editor.is_modified = True
        self.editor._refresh_contextual_states()
        self.accept()


class ForecastSheetDialog(QDialog):
    """ورقة التنبؤ بالسلاسل الزمنية باستخدام الانحدار الخطي."""

    def __init__(self, editor, parent=None):
        super().__init__(parent or editor)
        self.editor = editor
        ar = (editor.lang == "ar")
        self.setWindowTitle("📈 ورقة التنبؤ (Forecast Sheet)" if ar else "📈 Forecast Sheet")
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft if is_rtl(editor.lang) else Qt.LayoutDirection.LeftToRight)
        self.setFixedSize(390, 210)
        self.setStyleSheet(get_dialog_stylesheet(editor.theme))

        headers = _get_table_columns_list(editor.current_table(), max_cols=50)

        v = QVBoxLayout(self)
        form = QFormLayout()
        self.c_col = QComboBox(self)
        for c_idx, lbl in headers:
            self.c_col.addItem(lbl, c_idx)
        if len(headers) > 1:
            self.c_col.setCurrentIndex(1)
        self.sp_periods = QSpinBox(self)
        self.sp_periods.setRange(1, 36)
        self.sp_periods.setValue(6)

        form.addRow("عمود القيم التاريخية:" if ar else "Historical Values Column:", self.c_col)
        form.addRow("عدد الفترات المستقبلية:" if ar else "Forecast Periods:", self.sp_periods)
        v.addLayout(form)

        b_go = QPushButton("توليد ورقة التنبؤ ✓" if ar else "Create Forecast Sheet ✓", self)
        b_go.clicked.connect(self._run)
        v.addWidget(b_go)

    def _run(self) -> None:
        ar = (self.editor.lang == "ar")
        t = self.editor.current_table()
        if not t or self.c_col.count() == 0:
            return
        col_i = int(self.c_col.currentData())
        _, max_r = _detect_data_rows_bounds(t)

        points: list[tuple[int, float]] = []
        for r in range(1, max_r + 1):
            it = t.item(r, col_i)
            s = it.text().replace(",", "").replace("ر.س", "").replace("$", "").strip() if it else ""
            try:
                v_num = float(s)
                if math.isfinite(v_num):
                    points.append((r, v_num))
            except ValueError:
                pass
        if len(points) < 2:
            QMessageBox.warning(self, "تنبيه" if ar else "Notice", "العمود المختار يجب أن يحتوي على قيمتين رقميتين على الأقل." if ar else "Need at least 2 numeric values.")
            return

        xs = [p[0] for p in points]
        ys = [p[1] for p in points]
        n = len(points)
        mean_x = sum(xs) / n
        mean_y = sum(ys) / n
        denom = sum((x - mean_x) ** 2 for x in xs) or 1.0
        slope = sum((x - mean_x) * (y - mean_y) for x, y in points) / denom
        intercept = mean_y - slope * mean_x

        dst = self.editor.add_new_sheet(_unique_sheet_name(self.editor, "التنبؤ" if ar else "Forecast"))
        periods = self.sp_periods.value()
        dst.setRowCount(max(dst.rowCount(), n + periods + 1))
        last_x = xs[-1]
        self.editor._updating = True
        try:
            hdrs = ["الفترة" if ar else "Period", "القيمة التاريخية" if ar else "Actual", "التنبؤ المتوقع" if ar else "Forecast"]
            for c_i, h in enumerate(hdrs):
                it = QTableWidgetItem(h)
                it.setBackground(QColor("#107C41"))
                it.setForeground(QColor("#FFFFFF"))
                f = it.font()
                f.setBold(True)
                it.setFont(f)
                dst.setItem(0, c_i, it)

            for idx, (x_val, y_val) in enumerate(points, start=1):
                dst.setItem(idx, 0, QTableWidgetItem(str(x_val)))
                dst.setItem(idx, 1, QTableWidgetItem(str(round(y_val, 2))))
                dst.setItem(idx, 2, QTableWidgetItem(""))

            for k in range(1, periods + 1):
                x_fut = last_x + k
                pred = intercept + slope * x_fut
                r_i = n + k
                it_p = QTableWidgetItem(str(x_fut))
                it_f = QTableWidgetItem(str(round(pred, 2)))
                it_f.setBackground(QColor("#DBEAFE"))
                it_f.setForeground(QColor("#1E3A8A"))
                f = it_f.font()
                f.setBold(True)
                it_f.setFont(f)
                dst.setItem(r_i, 0, it_p)
                dst.setItem(r_i, 1, QTableWidgetItem(""))
                dst.setItem(r_i, 2, it_f)
            dst.resizeColumnsToContents()
        finally:
            self.editor._updating = False
        self.editor.is_modified = True
        self.editor._refresh_contextual_states()
        self.accept()


# ==============================================================================
# 4. الفرز المخصص، التصفية المتقدمة، دمج البيانات، والعلاقات
# ==============================================================================

class MultiSortDialog(QDialog):
    def __init__(self, editor, parent=None):
        super().__init__(parent or editor)
        self.editor = editor
        ar = (editor.lang == "ar")
        self.setWindowTitle("⇅ فرز مخصص متعدد المستويات" if ar else "⇅ Custom Multi-Level Sort")
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft if is_rtl(editor.lang) else Qt.LayoutDirection.LeftToRight)
        self.setFixedSize(410, 210)
        self.setStyleSheet(get_dialog_stylesheet(editor.theme))

        cols = _get_table_columns_list(editor.current_table(), max_cols=50)

        v = QVBoxLayout(self)
        form = QFormLayout()
        self.c1 = QComboBox(self)
        self.o1 = QComboBox(self)
        self.c2 = QComboBox(self)
        self.o2 = QComboBox(self)
        for ci, lbl in cols:
            self.c1.addItem(lbl, ci)
            self.c2.addItem(lbl, ci)
        if len(cols) > 1:
            self.c2.setCurrentIndex(1)
        for o in (self.o1, self.o2):
            o.addItem("تصاعدي (A-Z / 0-9)" if ar else "Ascending", True)
            o.addItem("تنازلي (Z-A / 9-0)" if ar else "Descending", False)

        form.addRow("الفرز أولاً حسب:" if ar else "Sort by:", self.c1)
        form.addRow("الترتيب 1:" if ar else "Order 1:", self.o1)
        form.addRow("ثم حسب:" if ar else "Then by:", self.c2)
        form.addRow("الترتيب 2:" if ar else "Order 2:", self.o2)
        v.addLayout(form)

        b_go = QPushButton("تطبيق الفرز ✓" if ar else "Apply Sort ✓", self)
        b_go.clicked.connect(self._run)
        v.addWidget(b_go)

    def _sort_key(self, text: str):
        s = text.strip().replace(",", "").replace("ر.س", "").replace("$", "").strip()
        try:
            v_num = float(s)
            if math.isfinite(v_num):
                return (0, v_num, "")
        except ValueError:
            pass
        return (1, 0.0, text.strip().lower())

    def _run(self) -> None:
        t = self.editor.current_table()
        if not t or not self.editor._check_not_locked() or self.c1.count() == 0:
            return
        _, max_r = _detect_data_rows_bounds(t)
        if max_r < 2:
            return

        col1, asc1 = int(self.c1.currentData()), bool(self.o1.currentData())
        col2, asc2 = int(self.c2.currentData()), bool(self.o2.currentData())
        before = self.editor._capture_table_state(t)

        rows_items: list[list[QTableWidgetItem | None]] = []
        for r in range(1, max_r + 1):
            row_cells = [t.item(r, c).clone() if t.item(r, c) else None for c in range(t.columnCount())]
            if any(it and it.text().strip() for it in row_cells):
                rows_items.append(row_cells)

        def _val(row_cells, c_idx):
            it = row_cells[c_idx]
            return it.text() if it else ""

        rows_items.sort(key=lambda rc: self._sort_key(_val(rc, col2)), reverse=not asc2)
        rows_items.sort(key=lambda rc: self._sort_key(_val(rc, col1)), reverse=not asc1)

        self.editor._updating = True
        try:
            for r_off, row_cells in enumerate(rows_items, start=1):
                for c, it in enumerate(row_cells):
                    t.setItem(r_off, c, it)
            # مسح الصفوف المتبقية بعد إزالة الفراغات لمنع التكرار
            for r_clr in range(1 + len(rows_items), max_r + 1):
                for c in range(t.columnCount()):
                    if t.item(r_clr, c) is not None:
                        t.setItem(r_clr, c, None)
        finally:
            self.editor._updating = False
        t.recalculate_all()
        self.editor._push_undo_snapshot(t, before)
        self.editor.is_modified = True
        self.editor._refresh_contextual_states()
        self.accept()


class AdvancedFilterDialog(QDialog):
    def __init__(self, editor, parent=None):
        super().__init__(parent or editor)
        self.editor = editor
        ar = (editor.lang == "ar")
        self.setWindowTitle("🔍 تصفية متقدمة (Advanced Filter)" if ar else "🔍 Advanced Filter")
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft if is_rtl(editor.lang) else Qt.LayoutDirection.LeftToRight)
        self.setFixedSize(390, 210)
        self.setStyleSheet(get_dialog_stylesheet(editor.theme))

        cols = _get_table_columns_list(editor.current_table(), max_cols=50)

        v = QVBoxLayout(self)
        form = QFormLayout()
        self.c_col = QComboBox(self)
        for ci, lbl in cols:
            self.c_col.addItem(lbl, ci)
        self.c_op = QComboBox(self)
        for code, lbl in [
            ("contains", "يحتوي على" if ar else "Contains"),
            ("equals", "يطابق تماماً" if ar else "Equals"),
            (">", "أكبر من (>)"),
            ("<", "أصغر من (<)"),
            (">=", "أكبر أو يساوي (>=)"),
            ("<=", "أصغر أو يساوي (<=)"),
        ]:
            self.c_op.addItem(lbl, code)
        self.txt_val = QLineEdit(self)
        form.addRow("العمود:" if ar else "Column:", self.c_col)
        form.addRow("الشرط:" if ar else "Condition:", self.c_op)
        form.addRow("القيمة:" if ar else "Value:", self.txt_val)
        v.addLayout(form)

        row = QHBoxLayout()
        b_ok = QPushButton("تصفية ✓" if ar else "Filter ✓", self)
        b_ok.clicked.connect(self._apply)
        b_clr = QPushButton("إلغاء التصفية" if ar else "Clear Filter", self)
        b_clr.clicked.connect(self._clear)
        row.addWidget(b_ok)
        row.addWidget(b_clr)
        v.addLayout(row)

    def _clear(self) -> None:
        t = self.editor.current_table()
        before = self.editor._capture_table_state(t) if t else None
        if t:
            t._adv_filter_hidden = set()
            _recompute_table_row_visibility(t)
        self.editor.clear_all_filters()
        if t and before is not None:
            self.editor._push_undo_snapshot(t, before)
            self.editor.is_modified = True
        self.accept()

    def _apply(self) -> None:
        ar = (self.editor.lang == "ar")
        t = self.editor.current_table()
        if not t or self.c_col.count() == 0:
            return
        col_i = int(self.c_col.currentData())
        op = self.c_op.currentData()
        q = self.txt_val.text().strip()
        if not q:
            return

        rv = None
        if op in (">", "<", ">=", "<="):
            try:
                rv = _parse_number(q)
            except ValueError:
                QMessageBox.warning(self, "تنبيه" if ar else "Notice", "أدخل رقماً صحيحاً للمقارنة." if ar else "Enter a valid number for comparison.")
                return

        _, max_r = _detect_data_rows_bounds(t)
        hidden: set[int] = set()
        for r in range(1, max_r + 1):
            it = t.item(r, col_i)
            txt = it.text().strip() if it else ""
            show = True
            if op == "contains":
                show = q.lower() in txt.lower()
            elif op == "equals":
                show = q.lower() == txt.lower()
            else:
                try:
                    lv = _parse_number(txt)
                    if op == ">": show = lv > rv
                    elif op == "<": show = lv < rv
                    elif op == ">=": show = lv >= rv
                    elif op == "<=": show = lv <= rv
                except ValueError:
                    show = False
            if not show:
                hidden.add(r)
        before = self.editor._capture_table_state(t)
        t._adv_filter_hidden = hidden
        _recompute_table_row_visibility(t)
        self.editor._push_undo_snapshot(t, before)
        self.editor.is_modified = True
        self.accept()


class ConsolidateDialog(QDialog):
    """دمج وتجميع القيم الرقمية من عدة أوراق داخل المصنف في ورقة ملخصة."""

    def __init__(self, editor, parent=None):
        super().__init__(parent or editor)
        self.editor = editor
        ar = (editor.lang == "ar")
        self.setWindowTitle("🔗 دمج البيانات (Consolidate)" if ar else "🔗 Consolidate Sheets")
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft if is_rtl(editor.lang) else Qt.LayoutDirection.LeftToRight)
        self.resize(400, 300)
        self.setStyleSheet(get_dialog_stylesheet(editor.theme))

        v = QVBoxLayout(self)
        self.c_fn = QComboBox(self)
        for k, lbl in [
            ("SUM", "مجموع (SUM)"),
            ("AVERAGE", "متوسط (AVERAGE)"),
            ("COUNT", "عدد (COUNT)"),
            ("MAX", "أكبر (MAX)"),
            ("MIN", "أصغر (MIN)"),
        ]:
            self.c_fn.addItem(lbl if ar else k, k)
        v.addWidget(QLabel("الدالة:" if ar else "Function:", self))
        v.addWidget(self.c_fn)

        v.addWidget(QLabel("اختر الأوراق المراد دمجها:" if ar else "Select sheets to consolidate:", self))
        self.list_w = QListWidget(self)
        self.list_w.setSelectionMode(QListWidget.SelectionMode.MultiSelection)
        for i in range(editor.sheets_tabs.count()):
            it = QListWidgetItem(editor.sheets_tabs.tabText(i))
            it.setData(Qt.ItemDataRole.UserRole, i)
            it.setSelected(True)
            self.list_w.addItem(it)
        v.addWidget(self.list_w, 1)

        b_go = QPushButton("دمج في ورقة جديدة ✓" if ar else "Consolidate to New Sheet ✓", self)
        b_go.clicked.connect(self._run)
        v.addWidget(b_go)

    def _run(self) -> None:
        sel = [it.data(Qt.ItemDataRole.UserRole) for it in self.list_w.selectedItems()]
        if not sel:
            return
        fn = self.c_fn.currentData()
        cells_nums: dict[tuple[int, int], list[float]] = {}
        cells_txt: dict[tuple[int, int], str] = {}
        max_rows_needed, max_cols_needed = 1, 1

        for idx in sel:
            t = self.editor.sheets_tabs.widget(idx)
            if not t:
                continue
            r_lim = min(t.rowCount(), 2000)
            c_lim = min(t.columnCount(), 50)
            for r in range(r_lim):
                for c in range(c_lim):
                    it = t.item(r, c)
                    if not it or not it.text().strip():
                        continue
                    max_rows_needed = max(max_rows_needed, r + 1)
                    max_cols_needed = max(max_cols_needed, c + 1)
                    txt = it.text().strip()
                    try:
                        v_num = _parse_number(txt)
                        cells_nums.setdefault((r, c), []).append(v_num)
                    except ValueError:
                        cells_txt.setdefault((r, c), txt)

        ar = (self.editor.lang == "ar")
        dst = self.editor.add_new_sheet(_unique_sheet_name(self.editor, "دمج_البيانات" if ar else "Consolidated"))
        if max_rows_needed > dst.rowCount():
            dst.setRowCount(max_rows_needed)
        if max_cols_needed > dst.columnCount():
            dst.setColumnCount(max_cols_needed)
            dst.refresh_headers()

        self.editor._updating = True
        try:
            for (r, c), txt in cells_txt.items():
                dst.setItem(r, c, QTableWidgetItem(txt))
            for (r, c), nums in cells_nums.items():
                if fn == "AVERAGE": res = math.fsum(nums) / len(nums)
                elif fn == "COUNT": res = float(len(nums))
                elif fn == "MAX": res = max(nums)
                elif fn == "MIN": res = min(nums)
                else: res = math.fsum(nums)
                if not res.is_integer():
                    res = _round_half_up(res)
                dst.setItem(r, c, QTableWidgetItem(str(int(res) if res.is_integer() else res)))
            dst.resizeColumnsToContents()
        finally:
            self.editor._updating = False
        self.editor.is_modified = True
        self.editor._refresh_contextual_states()
        self.accept()


class RelationshipsDialog(QDialog):
    """إدارة علاقات الربط المنطقي بين جداول الأوراق داخل المصنف."""

    def __init__(self, editor, parent=None):
        super().__init__(parent or editor)
        self.editor = editor
        ar = (editor.lang == "ar")
        self.setWindowTitle("🔀 علاقات الجداول (Relationships)" if ar else "🔀 Data Model Relationships")
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft if is_rtl(editor.lang) else Qt.LayoutDirection.LeftToRight)
        self.resize(440, 290)
        self.setStyleSheet(get_dialog_stylesheet(editor.theme))

        if not hasattr(editor, "_model_relationships"):
            editor._model_relationships = []

        v = QVBoxLayout(self)
        self.list_w = QListWidget(self)
        v.addWidget(self.list_w, 1)

        row = QHBoxLayout()
        b_add = QPushButton("➕ إنشاء علاقة جديدة" if ar else "➕ New Relationship", self)
        b_add.clicked.connect(self._add_rel)
        b_del = QPushButton("حذف المحدد" if ar else "Delete", self)
        b_del.setProperty("class", "DangerBtn")
        b_del.clicked.connect(self._del_rel)
        row.addWidget(b_add)
        row.addWidget(b_del)
        v.addLayout(row)
        self._reload()

    def _reload(self) -> None:
        self.list_w.clear()
        for rel in self.editor._model_relationships:
            self.list_w.addItem(f"🔗 {rel['src']}  <==>  {rel['dst']}")

    def _add_rel(self) -> None:
        ar = (self.editor.lang == "ar")
        s1, ok1 = QInputDialog.getText(self, "الجدول الأساسي" if ar else "Source", "اسم الورقة والعمود (مثال: ورقة 1!A):" if ar else "Sheet!Col (e.g. Sheet1!A):")
        if not ok1 or not s1.strip():
            return
        s2, ok2 = QInputDialog.getText(self, "الجدول المرتبط" if ar else "Target", "الورقة والعمود المرتبط (مثال: ورقة 2!B):" if ar else "Target Sheet!Col:")
        if ok2 and s2.strip():
            self.editor._model_relationships.append({"src": s1.strip(), "dst": s2.strip()})
            self._reload()

    def _del_rel(self) -> None:
        r = self.list_w.currentRow()
        if 0 <= r < len(self.editor._model_relationships):
            self.editor._model_relationships.pop(r)
            self._reload()


# ==============================================================================
# 5. تجميع وفك تجميع الصفوف (Group / Ungroup) + المجاميع الفرعية (Subtotal)
# ==============================================================================

def _group_selected_rows(editor) -> None:
    t = editor.current_table()
    if not t:
        return
    ar = (editor.lang == "ar")
    ranges = t.selectedRanges()
    if not ranges or ranges[0].rowCount() < 2:
        QMessageBox.information(editor, "تجميع الصفوف" if ar else "Group Rows", "حدد صفّين فأكثر لتجميعها." if ar else "Select 2+ rows.")
        return
    rng = ranges[0]
    if not hasattr(t, "_row_groups"):
        t._row_groups = []
    r1, r2 = rng.topRow(), rng.bottomRow()
    for g in t._row_groups:
        if g["r1"] == r1 and g["r2"] == r2:
            g["collapsed"] = True
            _recompute_table_row_visibility(t)
            return
    t._row_groups.append({"r1": r1, "r2": r2, "collapsed": True})
    _recompute_table_row_visibility(t)


def _toggle_row_groups(editor) -> None:
    t = editor.current_table()
    groups = getattr(t, "_row_groups", None) if t else None
    if not groups:
        return
    cur_r = max(0, t.currentRow())
    target = next((g for g in reversed(groups) if g["r1"] <= cur_r <= g["r2"]), None)
    if target is not None:
        target["collapsed"] = not target["collapsed"]
    else:
        any_collapsed = any(g["collapsed"] for g in groups)
        for g in groups:
            g["collapsed"] = not any_collapsed
    _recompute_table_row_visibility(t)


def _ungroup_rows(editor) -> None:
    t = editor.current_table()
    groups = getattr(t, "_row_groups", None) if t else None
    if not groups:
        return
    ranges = t.selectedRanges()
    if ranges:
        sr1, sr2 = ranges[0].topRow(), ranges[0].bottomRow()
        remaining = [g for g in groups if g["r2"] < sr1 or g["r1"] > sr2]
        if len(remaining) < len(groups):
            t._row_groups = remaining
            _recompute_table_row_visibility(t)
            return
    t._row_groups.clear()
    _recompute_table_row_visibility(t)


class SubtotalDialog(QDialog):
    def __init__(self, editor, parent=None):
        super().__init__(parent or editor)
        self.editor = editor
        ar = (editor.lang == "ar")
        self.setWindowTitle("∑ المجاميع الفرعية (Subtotal)" if ar else "∑ Subtotal")
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft if is_rtl(editor.lang) else Qt.LayoutDirection.LeftToRight)
        self.setFixedSize(380, 220)
        self.setStyleSheet(get_dialog_stylesheet(editor.theme))

        headers = _get_table_columns_list(editor.current_table(), max_cols=50)

        v = QVBoxLayout(self)
        form = QFormLayout()
        self.c_grp = QComboBox(self)
        self.c_val = QComboBox(self)
        self.c_fn = QComboBox(self)
        for c_idx, lbl in headers:
            self.c_grp.addItem(lbl, c_idx)
            self.c_val.addItem(lbl, c_idx)
        if len(headers) > 1:
            self.c_val.setCurrentIndex(1)

        for fid, lbl in [("SUM", "مجموع (SUM)"), ("AVERAGE", "متوسط (AVERAGE)"), ("COUNT", "عدد (COUNT)"), ("MAX", "أكبر (MAX)"), ("MIN", "أصغر (MIN)")]:
            self.c_fn.addItem(lbl if ar else fid, fid)

        form.addRow("عند كل تغيير في:" if ar else "At each change in:", self.c_grp)
        form.addRow("استخدام الدالة:" if ar else "Use function:", self.c_fn)
        form.addRow("إضافة الإجمالي الفرعي إلى:" if ar else "Add subtotal to:", self.c_val)
        v.addLayout(form)

        b_go = QPushButton("تطبيق المجاميع الفرعية ✓" if ar else "Apply Subtotals ✓", self)
        b_go.clicked.connect(self._run)
        v.addWidget(b_go)

    def _run(self) -> None:
        ar = (self.editor.lang == "ar")
        t = self.editor.current_table()
        if not t or not self.editor._check_not_locked() or self.c_grp.count() == 0:
            return
        grp_col = int(self.c_grp.currentData())
        val_col = int(self.c_val.currentData())
        if grp_col == val_col:
            QMessageBox.warning(
                self,
                "تنبيه" if ar else "Notice",
                "اختر عموداً للقيمة يختلف عن عمود التجميع حتى لا يُمسح عنوان الإجمالي."
                if ar else "Please select a value column different from the grouping column.",
            )
            return

        fn_id = str(self.c_fn.currentData())
        _, max_r = _detect_data_rows_bounds(t)
        if max_r < 1:
            return

        before = self.editor._capture_table_state(t)
        val_col_l = col_index_to_letter(val_col)

        groups: list[tuple[str, int, int]] = []
        cur_key = None
        start_r = 1
        last_valid_r = 1
        for r in range(1, max_r + 1):
            it = t.item(r, grp_col)
            k = it.text().strip() if it else ""
            if not k:
                continue
            if cur_key is None:
                cur_key = k
                start_r = r
                last_valid_r = r
            elif k != cur_key:
                groups.append((cur_key, start_r, last_valid_r))
                cur_key = k
                start_r = r
                last_valid_r = r
            else:
                last_valid_r = r
        if cur_key is not None:
            groups.append((cur_key, start_r, last_valid_r))

        if not groups:
            return

        self.editor._updating = True
        offset = 0
        try:
            for g_name, r1, r2 in groups:
                ins_r = r2 + 1 + offset
                t.insertRow(ins_r)
                lbl_it = QTableWidgetItem(f"{'مجموع' if ar else 'Total'} {g_name}")
                lbl_it.setFont(QFont("Tahoma", 10, QFont.Weight.Bold))
                lbl_it.setBackground(QColor("#ECFDF5"))
                lbl_it.setForeground(QColor("#064E3B"))
                t.setItem(ins_r, grp_col, lbl_it)

                formula = f"={fn_id}({val_col_l}{r1 + 1 + offset}:{val_col_l}{r2 + 1 + offset})"
                f_it = QTableWidgetItem(formula)
                f_it.setData(ROLE_FORMULA, formula)
                f_it.setFont(QFont("Tahoma", 10, QFont.Weight.Bold))
                f_it.setBackground(QColor("#ECFDF5"))
                f_it.setForeground(QColor("#064E3B"))
                f_it.setData(ROLE_BORDER, {"edges": ["top", "bottom"], "color": "#107C41", "width": 1.5, "style": "solid"})
                t.setItem(ins_r, val_col, f_it)
                offset += 1
        finally:
            self.editor._updating = False

        t.recalculate_all()
        self.editor._push_undo_snapshot(t, before)
        self.editor.is_modified = True
        self.editor._refresh_contextual_states()
        self.accept()


# ==============================================================================
# 6. مقسم العرض (Slicer) والمخطط الزمني (Timeline)
# ==============================================================================

class SlicerFloatingWidget(QFrame):
    """لوحة تصفية تفاعلية عائمة فوق الجدول بنقرة واحدة (Slicer)."""

    def __init__(self, editor, table, col: int, title: str):
        super().__init__(table.viewport())
        self.editor = editor
        self.table = table
        self.col = col
        self._dragging = False
        self._drag_off = QPoint()

        if not hasattr(table, "_active_slicers"):
            table._active_slicers = []
        shift = (len(table._active_slicers) % 4) * 24
        table._active_slicers.append(self)

        self.setFrameShape(QFrame.Shape.StyledPanel)
        is_dark = (editor.theme != "pearl_day")
        bg = "#141E1C" if is_dark else "#FFFFFF"
        fg = "#F8FAFC" if is_dark else "#0F172A"
        self.setStyleSheet(
            f"QFrame {{ background-color: {bg}; border: 1.5px solid #107C41; border-radius: 8px; color: {fg}; }}"
            "QPushButton { background-color: #107C41; color: white; border-radius: 4px; padding: 3px 6px; font-weight: bold; font-size: 11px; }"
            "QPushButton:hover { background-color: #059669; }"
            "QPushButton:checked { background-color: #064E3B; border: 1.5px solid #F3D26B; }"
        )

        v = QVBoxLayout(self)
        v.setContentsMargins(8, 6, 8, 8)
        v.setSpacing(5)

        hdr = QHBoxLayout()
        lbl = QLabel(f"🎛️ {title}", self)
        lbl.setStyleSheet("font-weight: bold; font-size: 11px; border: none;")
        b_clr = QPushButton("↺", self)
        b_clr.setFixedSize(22, 22)
        b_clr.setToolTip("مسح التصفية" if editor.lang == "ar" else "Clear Filter")
        b_clr.clicked.connect(self._clear_filter)
        b_close = QPushButton("✕", self)
        b_close.setFixedSize(22, 22)
        b_close.setStyleSheet("background-color: #DC2626; color: white; border-radius: 4px; font-weight: bold;")
        b_close.clicked.connect(self._close_widget)
        hdr.addWidget(lbl, 1)
        hdr.addWidget(b_clr)
        hdr.addWidget(b_close)
        v.addLayout(hdr)

        scroll = QScrollArea(self)
        scroll.setWidgetResizable(True)
        scroll.setStyleSheet("border: none; background: transparent;")
        inner = QWidget(scroll)
        iv = QVBoxLayout(inner)
        iv.setContentsMargins(0, 0, 0, 0)
        iv.setSpacing(4)

        seen: list[str] = []
        for r in range(1, min(table.rowCount(), 2000)):
            it = table.item(r, col)
            txt = it.text().strip() if it else ""
            if txt and txt not in seen:
                seen.append(txt)
                if len(seen) >= 100:
                    break

        self.val_btns: list[QPushButton] = []
        for val in seen:
            b = QPushButton(val, inner)
            b.setCheckable(True)
            b.clicked.connect(lambda: _recompute_table_row_visibility(self.table))
            iv.addWidget(b)
            self.val_btns.append(b)
        iv.addStretch()
        scroll.setWidget(inner)
        v.addWidget(scroll, 1)

        self.resize(180, min(260, 75 + len(self.val_btns) * 28))
        self.move(max(20, table.viewport().width() - 205 - shift), 20 + shift)
        self.show()
        self.raise_()

    def get_hidden_rows(self) -> set[int]:
        selected = {b.text() for b in self.val_btns if b.isChecked()}
        if not selected:
            return set()
        hidden: set[int] = set()
        c_lim = min(self.table.columnCount(), 50)
        for r in range(1, self.table.rowCount()):
            it = self.table.item(r, self.col)
            txt = it.text().strip() if it else ""
            row_empty = not any(self.table.item(r, c) and self.table.item(r, c).text().strip() for c in range(c_lim))
            if not row_empty and txt not in selected:
                hidden.add(r)
        return hidden

    def _clear_filter(self) -> None:
        for b in self.val_btns:
            b.setChecked(False)
        _recompute_table_row_visibility(self.table)

    def _close_widget(self) -> None:
        if hasattr(self.table, "_active_slicers") and self in self.table._active_slicers:
            self.table._active_slicers.remove(self)
        for b in self.val_btns:
            b.setChecked(False)
        _recompute_table_row_visibility(self.table)
        self.deleteLater()

    def mousePressEvent(self, event) -> None:
        if event.button() == Qt.MouseButton.LeftButton:
            self._dragging = True
            self._drag_off = event.position().toPoint()
            self.raise_()

    def mouseMoveEvent(self, event) -> None:
        if self._dragging:
            p = self.parentWidget()
            pw, ph = (p.width(), p.height()) if p else (1000, 600)
            nx = max(0, min(self.x() + event.position().toPoint().x() - self._drag_off.x(), max(0, pw - self.width())))
            ny = max(0, min(self.y() + event.position().toPoint().y() - self._drag_off.y(), max(0, ph - self.height())))
            self.move(nx, ny)

    def mouseReleaseEvent(self, event) -> None:
        self._dragging = False


class TimelineFloatingWidget(QFrame):
    """المخطط الزمني العائم لتصفية التواريخ حسب الشهر/السنة."""

    def __init__(self, editor, table, col: int, title: str):
        super().__init__(table.viewport())
        self.editor = editor
        self.table = table
        self.col = col
        self._dragging = False
        self._drag_off = QPoint()

        if not hasattr(table, "_active_slicers"):
            table._active_slicers = []
        shift = (len(table._active_slicers) % 4) * 20
        table._active_slicers.append(self)

        self.setFrameShape(QFrame.Shape.StyledPanel)
        is_dark = (editor.theme != "pearl_day")
        bg = "#141E1C" if is_dark else "#FFFFFF"
        fg = "#F8FAFC" if is_dark else "#0F172A"
        self.setStyleSheet(
            f"QFrame {{ background-color: {bg}; border: 1.5px solid #2563EB; border-radius: 8px; color: {fg}; }}"
            "QPushButton { background-color: #2563EB; color: white; border-radius: 4px; padding: 4px 8px; font-weight: bold; font-size: 11px; }"
            "QPushButton:checked { background-color: #1E3A8A; border: 1.5px solid #F3D26B; }"
        )

        v = QVBoxLayout(self)
        v.setContentsMargins(8, 6, 8, 8)
        hdr = QHBoxLayout()
        lbl = QLabel(f"📅 {title}", self)
        lbl.setStyleSheet("font-weight: bold; font-size: 11px; border: none;")
        b_clr = QPushButton("↺", self)
        b_clr.setFixedSize(22, 22)
        b_clr.clicked.connect(self._clear_filter)
        b_close = QPushButton("✕", self)
        b_close.setFixedSize(22, 22)
        b_close.setStyleSheet("background-color: #DC2626; color: white;")
        b_close.clicked.connect(self._close_widget)
        hdr.addWidget(lbl, 1)
        hdr.addWidget(b_clr)
        hdr.addWidget(b_close)
        v.addLayout(hdr)

        months: list[str] = []
        for r in range(1, min(table.rowCount(), 2000)):
            it = table.item(r, col)
            ym = self._extract_ym(it.text().strip() if it else "")
            if ym and ym not in months:
                months.append(ym)
        months.sort()

        scroll = QScrollArea(self)
        scroll.setWidgetResizable(True)
        scroll.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        scroll.setStyleSheet("border: none; background: transparent;")
        inner = QWidget(scroll)
        row_m = QHBoxLayout(inner)
        row_m.setContentsMargins(0, 0, 0, 0)
        row_m.setSpacing(4)

        self.m_btns: list[QPushButton] = []
        for ym in months:
            b = QPushButton(ym, inner)
            b.setCheckable(True)
            b.clicked.connect(lambda: _recompute_table_row_visibility(self.table))
            row_m.addWidget(b)
            self.m_btns.append(b)
        if not self.m_btns:
            row_m.addWidget(QLabel("لا توجد تواريخ صالحة (YYYY-MM-DD)" if editor.lang == "ar" else "No dates found", inner))
        row_m.addStretch()
        scroll.setWidget(inner)
        v.addWidget(scroll)

        self.resize(max(280, min(520, 75 + len(self.m_btns) * 76)), 92)
        self.move(30 + shift, 30 + shift)
        self.show()
        self.raise_()

    def _extract_ym(self, text: str) -> str:
        s = str(text or "").strip()
        if not s:
            return ""
        head = s.split(" ")[0].split("T")[0]
        m_ym = re.fullmatch(r"(\d{4})[-/](\d{1,2})", head)
        if m_ym:
            return f"{m_ym.group(1)}-{int(m_ym.group(2)):02d}"
        for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%d-%m-%Y", "%d/%m/%Y"):
            try:
                dt = datetime.datetime.strptime(head, fmt)
                return dt.strftime("%Y-%m")
            except ValueError:
                pass
        return ""

    def get_hidden_rows(self) -> set[int]:
        selected = {b.text() for b in self.m_btns if b.isChecked()}
        if not selected:
            return set()
        hidden: set[int] = set()
        c_lim = min(self.table.columnCount(), 50)
        for r in range(1, self.table.rowCount()):
            it = self.table.item(r, self.col)
            ym = self._extract_ym(it.text().strip() if it else "")
            row_empty = not any(self.table.item(r, c) and self.table.item(r, c).text().strip() for c in range(c_lim))
            if not row_empty and ym not in selected:
                hidden.add(r)
        return hidden

    def _clear_filter(self) -> None:
        for b in self.m_btns:
            b.setChecked(False)
        _recompute_table_row_visibility(self.table)

    def _close_widget(self) -> None:
        if hasattr(self.table, "_active_slicers") and self in self.table._active_slicers:
            self.table._active_slicers.remove(self)
        for b in self.m_btns:
            b.setChecked(False)
        _recompute_table_row_visibility(self.table)
        self.deleteLater()

    def mousePressEvent(self, event) -> None:
        if event.button() == Qt.MouseButton.LeftButton:
            self._dragging = True
            self._drag_off = event.position().toPoint()
            self.raise_()

    def mouseMoveEvent(self, event) -> None:
        if self._dragging:
            p = self.parentWidget()
            pw, ph = (p.width(), p.height()) if p else (1000, 600)
            nx = max(0, min(self.x() + event.position().toPoint().x() - self._drag_off.x(), max(0, pw - self.width())))
            ny = max(0, min(self.y() + event.position().toPoint().y() - self._drag_off.y(), max(0, ph - self.height())))
            self.move(nx, ny)

    def mouseReleaseEvent(self, event) -> None:
        self._dragging = False


def _insert_slicer_for_col(editor) -> None:
    t = editor.current_table()
    if not t:
        return
    c = max(0, t.currentColumn())
    hdr_it = t.item(0, c)
    title = hdr_it.text().strip() if (hdr_it and hdr_it.text().strip()) else f"{'العمود' if editor.lang == 'ar' else 'Col'} {col_index_to_letter(c)}"
    SlicerFloatingWidget(editor, t, c, title)


def _insert_timeline_for_col(editor) -> None:
    t = editor.current_table()
    if not t:
        return
    c = max(0, t.currentColumn())
    for cand_c in [c] + list(range(min(t.columnCount(), 25))):
        for r in range(1, min(t.rowCount(), 25)):
            it = t.item(r, cand_c)
            if it and re.search(r"\d{4}[-/]\d{1,2}(?:[-/]\d{1,2})?|\d{1,2}[-/]\d{1,2}[-/]\d{4}", it.text()):
                c = cand_c
                break
        else:
            continue
        break
    hdr_it = t.item(0, c)
    title = hdr_it.text().strip() if (hdr_it and hdr_it.text().strip()) else f"{'التاريخ' if editor.lang == 'ar' else 'Date'} ({col_index_to_letter(c)})"
    TimelineFloatingWidget(editor, t, c, title)


# ==============================================================================
# 7. الربط بتبويبي إدراج (1) وبيانات (3) في ExcelWorkbookWindow
# ==============================================================================

def _open_whatif_menu(editor, anchor_btn: QPushButton) -> None:
    ar = (editor.lang == "ar")
    menu = QMenu(editor)
    a_gs = menu.addAction("🎯 الاستهداف (Goal Seek)" if ar else "🎯 Goal Seek")
    a_sc = menu.addAction("🎭 مدير السيناريوهات" if ar else "🎭 Scenario Manager")
    a_dt = menu.addAction("📊 جدول البيانات (Data Table)" if ar else "📊 Data Table")
    chosen = menu.exec(anchor_btn.mapToGlobal(QPoint(0, anchor_btn.height() + 4)))
    if chosen == a_gs:
        GoalSeekDialog(editor, editor).exec()
    elif chosen == a_sc:
        ScenarioManagerDialog(editor, editor).exec()
    elif chosen == a_dt:
        DataTableWhatIfDialog(editor, editor).exec()


def _init_table_state(table) -> None:
    if not hasattr(table, "_validation_rules"):
        table._validation_rules = {}
    if not hasattr(table, "_adv_filter_hidden"):
        table._adv_filter_hidden = set()
    if not hasattr(table, "_active_slicers"):
        table._active_slicers = []


def _attach_ui(editor) -> None:
    ar = (editor.lang == "ar")
    t0 = editor.current_table()
    if t0:
        _init_table_state(t0)

    b_msort = editor._make_raw_btn("فرز مخصص" if ar else "Custom Sort", "sort_asc", lambda: MultiSortDialog(editor, editor).exec())
    b_aflt = editor._make_raw_btn("تصفية متقدمة" if ar else "Adv Filter", "filter", lambda: AdvancedFilterDialog(editor, editor).exec())

    b_ff = editor._make_raw_btn("⚡ تعبئة سريعة" if ar else "⚡ Flash Fill", "flash_fill", lambda: run_flash_fill(editor))
    b_dv = editor._make_raw_btn("التحقق من البيانات" if ar else "Data Validation", "dropdown", lambda: DataValidationDialog(editor, editor).exec())
    b_cons = editor._make_raw_btn("دمج البيانات" if ar else "Consolidate", "consolidate", lambda: ConsolidateDialog(editor, editor).exec())
    b_rel = editor._make_raw_btn("علاقات" if ar else "Relationships", "relations", lambda: RelationshipsDialog(editor, editor).exec())

    b_wi = editor._make_raw_btn("تحليل ماذا-لو" if ar else "What-If Analysis", "goal_seek", lambda: _open_whatif_menu(editor, b_wi))
    b_fc = editor._make_raw_btn("ورقة التنبؤ" if ar else "Forecast Sheet", "forecast", lambda: ForecastSheetDialog(editor, editor).exec())

    b_grp = editor._make_raw_btn("تجميع" if ar else "Group", "group_rows", lambda: _group_selected_rows(editor))
    b_tog = editor._make_raw_btn("طي/فتح" if ar else "Fold/Unfold", "chevron_down", lambda: _toggle_row_groups(editor))
    b_ung = editor._make_raw_btn("فك التجميع" if ar else "Ungroup", "ungroup_rows", lambda: _ungroup_rows(editor))
    b_sub = editor._make_raw_btn("إجمالي فرعي" if ar else "Subtotal", "subtotal", lambda: SubtotalDialog(editor, editor).exec())

    b_slc = editor._make_raw_btn("مقسم العرض" if ar else "Slicer", "slicer", lambda: _insert_slicer_for_col(editor))
    b_tml = editor._make_raw_btn("مخطط زمني" if ar else "Timeline", "timeline", lambda: _insert_timeline_for_col(editor))

    editor._data_whatif_btns = (b_msort, b_aflt, b_ff, b_dv, b_cons, b_rel, b_wi, b_fc, b_grp, b_tog, b_ung, b_sub, b_slc, b_tml)
    editor._data_whatif_groups = []

    try:
        ins_r1 = editor.ribbon_pages[1].layout().itemAt(0).layout()
        grp_flt = editor._wrap_group([b_slc, b_tml], "عوامل تصفية" if ar else "Filters")
        ins_r1.insertWidget(max(0, ins_r1.count() - 1), grp_flt)

        data_r1 = editor.ribbon_pages[3].layout().itemAt(0).layout()
        grp_sort = editor._wrap_group([b_msort, b_aflt], "فرز وتصفية متقدمة" if ar else "Advanced Sort/Filter")
        grp_tools = editor._wrap_group([b_ff, b_dv], "أدوات البيانات" if ar else "Data Tools", [b_cons, b_rel])
        grp_fc = editor._wrap_group([b_wi, b_fc], "تنبؤ" if ar else "Forecast")
        grp_out = editor._wrap_group([b_grp, b_tog, b_ung], "تخطيط تفصيلي" if ar else "Outline", [b_sub])

        for g in (grp_sort, grp_tools, grp_fc, grp_out):
            data_r1.insertWidget(max(0, data_r1.count() - 1), g)

        editor._data_whatif_groups = [
            (grp_flt, "عوامل تصفية", "Filters"),
            (grp_sort, "فرز وتصفية متقدمة", "Advanced Sort/Filter"),
            (grp_tools, "أدوات البيانات", "Data Tools"),
            (grp_fc, "تنبؤ", "Forecast"),
            (grp_out, "تخطيط تفصيلي", "Outline"),
        ]
    except Exception:
        pass

    if hasattr(editor, "_command_registry"):
        editor._command_registry.extend([
            ("فرز مخصص custom sort", b_msort.click),
            ("تصفية متقدمة advanced filter", b_aflt.click),
            ("تعبئة سريعة flash fill", b_ff.click),
            ("التحقق من البيانات data validation", b_dv.click),
            ("دمج البيانات consolidate", b_cons.click),
            ("علاقات relationships", b_rel.click),
            ("استهداف goal seek", lambda: GoalSeekDialog(editor, editor).exec()),
            ("سيناريو scenario manager", lambda: ScenarioManagerDialog(editor, editor).exec()),
            ("جدول البيانات data table", lambda: DataTableWhatIfDialog(editor, editor).exec()),
            ("ورقة التنبؤ forecast sheet", b_fc.click),
            ("مجموع فرعي subtotal", b_sub.click),
            ("مقسم العرض slicer", b_slc.click),
            ("مخطط زمني timeline", b_tml.click),
        ])


def enable_data_whatif(editor_cls) -> None:
    """تفعيل أدوات البيانات والتصفية والتنبؤ وتحليل ماذا-لو."""
    if getattr(editor_cls, "_data_whatif_attached", False):
        return
    editor_cls._data_whatif_attached = True

    orig_init = editor_cls.__init__
    orig_add_sheet = editor_cls.add_new_sheet
    orig_item_changed = editor_cls._on_item_changed
    orig_settings = editor_cls._on_settings_updated

    def wrapped_init(self, *args, **kwargs):
        orig_init(self, *args, **kwargs)
        _attach_ui(self)

    def wrapped_add_sheet(self, name: str | None = None):
        t = orig_add_sheet(self, name)
        _init_table_state(t)
        return t

    def wrapped_item_changed(self, table, item):
        if not _validate_item_edit(self, table, item):
            return
        orig_item_changed(self, table, item)

    def wrapped_settings(self, new_settings: dict):
        orig_settings(self, new_settings)
        if hasattr(self, "_data_whatif_btns"):
            ar = (self.lang == "ar")
            b_msort, b_aflt, b_ff, b_dv, b_cons, b_rel, b_wi, b_fc, b_grp, b_tog, b_ung, b_sub, b_slc, b_tml = self._data_whatif_btns
            b_msort.setText("فرز مخصص" if ar else "Custom Sort")
            b_aflt.setText("تصفية متقدمة" if ar else "Adv Filter")
            b_ff.setText("⚡ تعبئة سريعة" if ar else "⚡ Flash Fill")
            b_dv.setText("التحقق من البيانات" if ar else "Data Validation")
            b_cons.setText("دمج البيانات" if ar else "Consolidate")
            b_rel.setText("علاقات" if ar else "Relationships")
            b_wi.setText("تحليل ماذا-لو" if ar else "What-If Analysis")
            b_fc.setText("ورقة التنبؤ" if ar else "Forecast Sheet")
            b_grp.setText("تجميع" if ar else "Group")
            b_tog.setText("طي/فتح" if ar else "Fold/Unfold")
            b_ung.setText("فك التجميع" if ar else "Ungroup")
            b_sub.setText("إجمالي فرعي" if ar else "Subtotal")
            b_slc.setText("مقسم العرض" if ar else "Slicer")
            b_tml.setText("مخطط زمني" if ar else "Timeline")
        for grp, ar_t, en_t in getattr(self, "_data_whatif_groups", []):
            try:
                for lbl in grp.findChildren(QLabel):
                    if lbl.text() in (ar_t, en_t):
                        lbl.setText(ar_t if self.lang == "ar" else en_t)
            except Exception:
                pass

    editor_cls.__init__ = wrapped_init
    editor_cls.add_new_sheet = wrapped_add_sheet
    editor_cls._on_item_changed = wrapped_item_changed
    editor_cls._on_settings_updated = wrapped_settings