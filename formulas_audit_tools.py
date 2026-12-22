"""
formulas_audit_tools.py
أدوات تدقيق الصيغ في تبويب الصيغ (ribbon_pages[4]):
1) تتبع السابقات (Trace Precedents) ورسم الأسهم الزرقاء/الحمراء نحو الخلية النشطة.
2) تتبع التوابع (Trace Dependents) ورسم الأسهم نحو الخلايا المعتمدة على الخلية النشطة.
3) إزالة الأسهم (Remove Arrows) مع تعطيل الزر تلقائياً وتنظيف الأسهم الخارجة عن الحدود.
4) نافذة تقييم الصيغة خطوة بخطوة (Evaluate Formula) مع تشخيص الأخطاء بأمان.
5) نافذة المراقبة الحية (Watch Window) المحدّثة لحظياً مع كل طرق التعديل وتغيير أسماء الأوراق.
"""

from __future__ import annotations

import re

from PySide6.QtCore import Qt
from PySide6.QtGui import QColor
from PySide6.QtWidgets import (
    QAbstractItemView,
    QDialog,
    QHBoxLayout,
    QHeaderView,
    QInputDialog,
    QLabel,
    QMessageBox,
    QPushButton,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from excel_features import ROLE_FORMULA
from formulas_engine import col_index_to_letter, letter_to_col_index
from i18n import is_rtl
from theme_icons import get_dialog_stylesheet


_EXCEL_ERROR_TOKENS = (
    "#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A",
    "#NUM!", "#NULL!", "#ERROR!", "#CALC!", "#SPILL!",
)


def _is_cell_formula_error(table, r: int, c: int) -> bool:
    try:
        if table.formula_engine.get_cell_error_info(r, c):
            return True
    except Exception:
        pass
    it = table.item(r, c)
    if it is None:
        return False
    return it.text().strip().upper().startswith(_EXCEL_ERROR_TOKENS)


# ==============================================================================
# 1. تتبع السابقات والتوابع وإزالة الأسهم
# ==============================================================================

def _clamp_box(box: tuple[int, int, int, int], table) -> tuple[int, int, int, int] | None:
    r1, c1, r2, c2 = box
    max_r = max(0, table.rowCount() - 1)
    max_c = max(0, table.columnCount() - 1)
    if r1 > max_r or c1 > max_c or r2 < 0 or c2 < 0:
        return None
    return max(0, r1), max(0, c1), min(max_r, r2), min(max_c, c2)


def _add_or_update_arrow(table, from_box: tuple[int, int, int, int], to_rc: tuple[int, int], color: str) -> bool:
    for arr in table.audit_arrows:
        if arr.get("from") == from_box and arr.get("to") == to_rc:
            if arr.get("color") != color:
                arr["color"] = color
                return True
            return False
    table.audit_arrows.append({"from": from_box, "to": to_rc, "color": color})
    return True


def _prune_orphaned_arrows(table) -> None:
    arrows = getattr(table, "audit_arrows", None)
    if not arrows:
        return
    rcnt, ccnt = table.rowCount(), table.columnCount()
    kept = []
    for arr in arrows:
        fr1, fc1, fr2, fc2 = arr.get("from", (-1, -1, -1, -1))
        tr_i, tc_i = arr.get("to", (-1, -1))
        if 0 <= fr1 <= fr2 < rcnt and 0 <= fc1 <= fc2 < ccnt and 0 <= tr_i < rcnt and 0 <= tc_i < ccnt:
            kept.append(arr)
    if len(kept) != len(arrows):
        table.audit_arrows = kept


def trace_precedents(editor) -> None:
    """رسم أسهم من الخلايا والنطاقات السابقة نحو الخلية النشطة."""
    t = editor.current_table()
    if not t:
        return
    ar = (editor.lang == "ar")
    r, c = max(0, t.currentRow()), max(0, t.currentColumn())
    raw = str(t.get_raw_cell_text(r, c) or "").strip()
    if not raw.startswith("="):
        QMessageBox.information(
            editor,
            "تتبع السابقات" if ar else "Trace Precedents",
            "الخلية المحددة لا تحتوي على صيغة تبدأ بـ (=)." if ar else "Selected cell does not contain a formula.",
        )
        return

    try:
        boxes = t.formula_engine.get_precedent_ranges(r, c)
    except Exception:
        boxes = []

    if not boxes:
        QMessageBox.information(
            editor,
            "تتبع السابقات" if ar else "Trace Precedents",
            "لا توجد خلايا سابقة محلية مرتبطة بهذه الصيغة." if ar else "No local precedent cells found for this formula.",
        )
        return

    has_err = _is_cell_formula_error(t, r, c)

    changed = False
    for box in boxes:
        clamped = _clamp_box(box, t)
        if not clamped:
            continue
        br1, bc1, br2, bc2 = clamped
        box_err = has_err
        if not box_err:
            for rr in range(br1, br2 + 1):
                for cc in range(bc1, bc2 + 1):
                    if _is_cell_formula_error(t, rr, cc):
                        box_err = True
                        break
                if box_err:
                    break
        color = "#DC2626" if box_err else "#2563EB"
        if _add_or_update_arrow(t, clamped, (r, c), color):
            changed = True

    if changed:
        t.viewport().update()
        editor._refresh_contextual_states()


def _find_all_dependents(table, target_r: int, target_c: int) -> list[tuple[int, int]]:
    """إيجاد الخلايا التابعة عبر شجرة الاعتماديات مع مسح احتياطي للمعادلات غير المحسوبة."""
    deps = set(table.formula_engine.get_dependents(target_r, target_c))
    for r in range(table.rowCount()):
        for c in range(table.columnCount()):
            if (r, c) == (target_r, target_c) or (r, c) in deps:
                continue
            it = table.item(r, c)
            if not it:
                continue
            raw_f = it.data(ROLE_FORMULA)
            if isinstance(raw_f, str) and raw_f.strip().startswith("="):
                try:
                    for pr1, pc1, pr2, pc2 in table.formula_engine.get_precedent_ranges(r, c):
                        if pr1 <= target_r <= pr2 and pc1 <= target_c <= pc2:
                            deps.add((r, c))
                            break
                except Exception:
                    pass
    return sorted(deps)


def trace_dependents(editor) -> None:
    """رسم أسهم من الخلية النشطة نحو كل خلية تعتمد عليها."""
    t = editor.current_table()
    if not t:
        return
    ar = (editor.lang == "ar")
    r, c = max(0, t.currentRow()), max(0, t.currentColumn())
    deps = _find_all_dependents(t, r, c)
    if not deps:
        QMessageBox.information(
            editor,
            "تتبع التوابع" if ar else "Trace Dependents",
            "لا توجد خلايا أخرى تعتمد على هذه الخلية." if ar else "No dependent cells found for this cell.",
        )
        return

    changed = False
    for dr, dc in deps:
        color = "#DC2626" if _is_cell_formula_error(t, dr, dc) else "#0D9488"
        if _add_or_update_arrow(t, (r, c, r, c), (dr, dc), color):
            changed = True

    if changed:
        t.viewport().update()
        editor._refresh_contextual_states()


def remove_audit_arrows(editor) -> None:
    """مسح أسهم التدقيق وتعطيل الزر مباشرة."""
    t = editor.current_table()
    if not t:
        return
    if t.audit_arrows:
        t.audit_arrows.clear()
        t.viewport().update()
    editor._refresh_contextual_states()


# ==============================================================================
# 2. نافذة تقييم الصيغة خطوة بخطوة (Evaluate Formula)
# ==============================================================================

class EvaluateFormulaDialog(QDialog):
    """نافذة تفاعلية لاستعراض خطوات تقييم صيغة الخلية وتشخيص أي خطأ."""

    def __init__(self, editor, parent: QWidget | None = None):
        super().__init__(parent or editor)
        self.editor = editor
        self.theme = editor.theme
        self.lang = editor.lang
        ar = (self.lang == "ar")

        self.setWindowTitle("🔍 تقييم الصيغة (Evaluate Formula)" if ar else "🔍 Evaluate Formula")
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft if is_rtl(self.lang) else Qt.LayoutDirection.LeftToRight)
        self.resize(480, 310)
        self.setStyleSheet(get_dialog_stylesheet(self.theme))

        t = editor.current_table()
        r = max(0, t.currentRow()) if t else 0
        c = max(0, t.currentColumn()) if t else 0
        self.cell_ref = f"{col_index_to_letter(c)}{r + 1}"

        self.steps = []
        self.err_info = None
        if t is not None:
            try:
                self.steps = t.formula_engine.explain_evaluation(r, c) or []
            except Exception as e:
                self.steps = [{
                    "stage": "تعذر تحليل الصيغة" if ar else "Parse Error",
                    "expr": t.get_raw_cell_text(r, c),
                    "value": str(e),
                }]
            try:
                self.err_info = t.formula_engine.get_cell_error_info(r, c)
            except Exception:
                self.err_info = None

            if not self.steps:
                raw_txt = t.get_raw_cell_text(r, c)
                it = t.item(r, c)
                shown_txt = it.text() if it else ""
                if raw_txt or shown_txt:
                    self.steps = [{
                        "stage": "قيمة ثابتة" if ar else "Constant Value",
                        "expr": raw_txt or shown_txt,
                        "value": shown_txt or raw_txt,
                    }]

        self.step_idx = 0
        self._build_ui()
        self._render_step()

    def _build_ui(self) -> None:
        ar = (self.lang == "ar")
        v = QVBoxLayout(self)
        v.setSpacing(10)
        v.setContentsMargins(16, 16, 16, 16)

        self.lbl_ref = QLabel(
            f"المرجع: {self.cell_ref}" if ar else f"Reference: {self.cell_ref}",
            self,
        )
        self.lbl_ref.setStyleSheet("font-weight: bold; font-size: 13px;")
        v.addWidget(self.lbl_ref)

        self.lbl_stage = QLabel("", self)
        self.lbl_stage.setStyleSheet("font-weight: bold;")
        v.addWidget(self.lbl_stage)

        self.box_expr = QLabel("", self)
        self.box_expr.setWordWrap(True)
        self.box_expr.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        bg = "#F8FAFC" if self.theme == "pearl_day" else "#0B1412"
        fg = "#0F172A" if self.theme == "pearl_day" else "#F8FAFC"
        brd = "#107C41" if self.theme == "pearl_day" else "#22C55E"
        self.box_expr.setStyleSheet(
            f"background-color: {bg}; color: {fg}; border: 1px solid {brd}; "
            f"border-radius: 6px; padding: 10px; font-family: Consolas, Tahoma; font-size: 13px;"
        )
        self.box_expr.setMinimumHeight(64)
        v.addWidget(self.box_expr)

        self.lbl_result = QLabel("", self)
        self.lbl_result.setWordWrap(True)
        self.lbl_result.setStyleSheet("font-weight: bold; font-size: 13px;")
        v.addWidget(self.lbl_result)

        self.lbl_hint = QLabel("", self)
        self.lbl_hint.setWordWrap(True)
        self.lbl_hint.hide()
        v.addWidget(self.lbl_hint)

        v.addStretch()

        btns = QHBoxLayout()
        self.btn_eval = QPushButton("▶ تقييم الخطوة التالية" if ar else "▶ Evaluate", self)
        self.btn_eval.clicked.connect(self._next_step)

        self.btn_restart = QPushButton("↺ إعادة" if ar else "↺ Restart", self)
        self.btn_restart.clicked.connect(self._restart)

        b_close = QPushButton("إغلاق" if ar else "Close", self)
        b_close.clicked.connect(self.accept)

        btns.addWidget(self.btn_eval)
        btns.addWidget(self.btn_restart)
        btns.addStretch()
        btns.addWidget(b_close)
        v.addLayout(btns)

    def _render_step(self) -> None:
        ar = (self.lang == "ar")
        if not self.steps:
            self.lbl_stage.setText("الخلية فارغة" if ar else "Cell is empty")
            self.box_expr.setText("")
            self.lbl_result.setText("")
            self.btn_eval.setEnabled(False)
            self.btn_restart.setEnabled(False)
            return

        cur = self.steps[self.step_idx]
        self.lbl_stage.setText(f"[{self.step_idx + 1}/{len(self.steps)}] {cur.get('stage', '')}")
        self.box_expr.setText(cur.get("expr", ""))

        val = cur.get("value", "")
        if val != "":
            self.lbl_result.setText(f"{'النتيجة:' if ar else 'Result:'}  {val}")
        else:
            self.lbl_result.setText("")

        at_end = (self.step_idx >= len(self.steps) - 1)
        self.btn_eval.setEnabled(not at_end)
        self.btn_restart.setEnabled(self.step_idx > 0)

        if at_end and self.err_info:
            self.lbl_hint.setText(f"💡 {self.err_info.get('hint', '')}")
            self.lbl_hint.setStyleSheet("color: #EF4444; font-weight: bold;")
            self.lbl_hint.show()
        else:
            self.lbl_hint.hide()

    def _next_step(self) -> None:
        if self.step_idx < len(self.steps) - 1:
            self.step_idx += 1
            self._render_step()

    def _restart(self) -> None:
        self.step_idx = 0
        self._render_step()


# ==============================================================================
# 3. نافذة المراقبة الحية (Watch Window)
# ==============================================================================

class WatchWindowDialog(QDialog):
    """نافذة مراقبة غير حاجبة لمتابعة قيم ومعادلات خلايا مختارة لحظياً."""

    def __init__(self, editor, parent: QWidget | None = None):
        super().__init__(parent or editor)
        self.editor = editor
        self.setWindowFlag(Qt.WindowType.Window, True)
        self._build_ui()
        self.apply_theme_and_lang(editor.theme, editor.lang)
        self.refresh_watches()

    def _build_ui(self) -> None:
        v = QVBoxLayout(self)
        v.setSpacing(8)
        v.setContentsMargins(12, 12, 12, 12)

        top = QHBoxLayout()
        self.btn_add = QPushButton(self)
        self.btn_add.clicked.connect(self._add_watch_from_selection)
        self.btn_add_ref = QPushButton(self)
        self.btn_add_ref.clicked.connect(self._add_watch_by_prompt)
        self.btn_del = QPushButton(self)
        self.btn_del.setProperty("class", "DangerBtn")
        self.btn_del.clicked.connect(self._delete_selected_watch)
        top.addWidget(self.btn_add)
        top.addWidget(self.btn_add_ref)
        top.addWidget(self.btn_del)
        top.addStretch()
        v.addLayout(top)

        self.table = QTableWidget(0, 4, self)
        self.table.verticalHeader().setVisible(False)
        self.table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.table.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        self.table.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeMode.ResizeToContents)
        self.table.horizontalHeader().setSectionResizeMode(2, QHeaderView.ResizeMode.Stretch)
        self.table.horizontalHeader().setSectionResizeMode(3, QHeaderView.ResizeMode.Stretch)
        self.table.itemDoubleClicked.connect(lambda _it: self._jump_to_selected())
        v.addWidget(self.table, 1)

        self.resize(560, 280)

    def apply_theme_and_lang(self, theme: str, lang: str) -> None:
        ar = (lang == "ar")
        self.setWindowTitle("👁️ نافذة المراقبة (Watch Window)" if ar else "👁️ Watch Window")
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft if is_rtl(lang) else Qt.LayoutDirection.LeftToRight)
        self.setStyleSheet(get_dialog_stylesheet(theme))
        self.btn_add.setText("➕ مراقبة الخلية الحالية" if ar else "➕ Add Current Cell")
        self.btn_add_ref.setText("🔍 إضافة بمرجع..." if ar else "🔍 Add by Ref...")
        self.btn_del.setText("🗑️ حذف المراقبة" if ar else "🗑️ Delete Watch")
        self.table.setHorizontalHeaderLabels(
            ["الورقة", "الخلية", "القيمة", "الصيغة"] if ar else ["Sheet", "Cell", "Value", "Formula"]
        )
        if theme == "pearl_day":
            self.table.setStyleSheet(
                "QTableWidget { background-color: #FFFFFF; color: #0F172A; gridline-color: #CBD5E1; border: 1px solid #107C41; border-radius: 6px; }"
                "QHeaderView::section { background-color: #F1F5F9; color: #107C41; font-weight: bold; padding: 5px; }"
            )
        else:
            self.table.setStyleSheet(
                "QTableWidget { background-color: #141E1C; color: #F8FAFC; gridline-color: #2A3B36; border: 1px solid #22C55E; border-radius: 6px; }"
                "QHeaderView::section { background-color: #0B1412; color: #4ADE80; font-weight: bold; padding: 5px; }"
            )

    def _ensure_store(self) -> list[dict]:
        if not hasattr(self.editor, "_watch_entries"):
            self.editor._watch_entries = []
        return self.editor._watch_entries

    def _add_watch_entry(self, sheet_name: str, r: int, c: int, table_widget=None) -> None:
        entries = self._ensure_store()
        for e in entries:
            same_tbl = (table_widget is not None and e.get("table") is table_widget) or (e["sheet"] == sheet_name)
            if same_tbl and e["r"] == r and e["c"] == c:
                return
        entries.append({"sheet": sheet_name, "table": table_widget, "r": r, "c": c})
        self.refresh_watches()

    def _add_watch_from_selection(self) -> None:
        t = self.editor.current_table()
        if not t:
            return
        sheet_name = self.editor.sheets_tabs.tabText(self.editor.sheets_tabs.currentIndex())
        ranges = t.selectedRanges()
        if ranges and (ranges[0].rowCount() * ranges[0].columnCount() <= 20):
            rng = ranges[0]
            for r in range(rng.topRow(), rng.bottomRow() + 1):
                for c in range(rng.leftColumn(), rng.rightColumn() + 1):
                    self._add_watch_entry(sheet_name, r, c, t)
        else:
            self._add_watch_entry(sheet_name, max(0, t.currentRow()), max(0, t.currentColumn()), t)

    def _add_watch_by_prompt(self) -> None:
        ar = (self.editor.lang == "ar")
        txt, ok = QInputDialog.getText(
            self,
            "👁️ إضافة مراقبة" if ar else "👁️ Add Watch",
            "أدخل مرجع الخلية (مثال: C5 أو ورقة 1!C5):" if ar else "Enter cell ref (e.g. C5 or Sheet1!C5):",
        )
        if not ok or not txt.strip():
            return
        s = txt.strip()
        sheet_name = self.editor.sheets_tabs.tabText(self.editor.sheets_tabs.currentIndex())
        if "!" in s:
            sp, ref = s.split("!", 1)
            sheet_name = sp.strip().strip("'\"")
            s = ref.strip()
        m = re.fullmatch(r"\$?([A-Za-z]+)\$?(\d+)", s)
        if not m:
            QMessageBox.warning(self, "تنبيه" if ar else "Warning", "مرجع الخلية غير صالح." if ar else "Invalid cell reference.")
            return

        idx, t = self._find_sheet_widget(sheet_name)
        if t is None or idx < 0:
            QMessageBox.warning(
                self,
                "تنبيه" if ar else "Warning",
                f"الورقة '{sheet_name}' غير موجودة." if ar else f"Sheet '{sheet_name}' does not exist.",
            )
            return

        c = letter_to_col_index(m.group(1))
        r = max(0, int(m.group(2)) - 1)
        if r >= t.rowCount() or c >= t.columnCount():
            QMessageBox.warning(
                self,
                "تنبيه" if ar else "Warning",
                "الخلية المحددة خارج حدود الجدول." if ar else "Cell reference is out of sheet bounds.",
            )
            return

        self._add_watch_entry(self.editor.sheets_tabs.tabText(idx), r, c, t)

    def _delete_selected_watch(self) -> None:
        row = self.table.currentRow()
        entries = self._ensure_store()
        if 0 <= row < len(entries):
            entries.pop(row)
            self.refresh_watches()

    def _find_sheet_widget(self, sheet_name: str, table_widget=None):
        if table_widget is not None:
            idx = self.editor.sheets_tabs.indexOf(table_widget)
            if idx >= 0:
                return idx, table_widget
        for i in range(self.editor.sheets_tabs.count()):
            if self.editor.sheets_tabs.tabText(i).strip().lower() == sheet_name.strip().lower():
                return i, self.editor.sheets_tabs.widget(i)
        return -1, None

    def _jump_to_selected(self) -> None:
        row = self.table.currentRow()
        entries = self._ensure_store()
        if not (0 <= row < len(entries)):
            return
        e = entries[row]
        idx, t = self._find_sheet_widget(e["sheet"], e.get("table"))
        if t is not None and idx >= 0:
            self.editor.sheets_tabs.setCurrentIndex(idx)
            if e["r"] < t.rowCount() and e["c"] < t.columnCount():
                t.setCurrentCell(e["r"], e["c"])
                it = t.item(e["r"], e["c"])
                if it:
                    t.scrollToItem(it)
            self.editor.raise_()
            self.editor.activateWindow()

    def refresh_watches(self) -> None:
        entries = self._ensure_store()
        self.table.setRowCount(len(entries))
        for row_idx, e in enumerate(entries):
            sheet_name, r, c = e["sheet"], e["r"], e["c"]
            ref = f"{col_index_to_letter(c)}{r + 1}"
            idx, t = self._find_sheet_widget(sheet_name, e.get("table"))
            if idx >= 0:
                sheet_name = self.editor.sheets_tabs.tabText(idx)
                e["sheet"] = sheet_name
                e["table"] = t
            val_txt = ""
            raw_txt = ""
            is_err = False
            if t is not None and r < t.rowCount() and c < t.columnCount():
                it = t.item(r, c)
                val_txt = it.text() if it else ""
                raw_txt = t.get_raw_cell_text(r, c) if it else ""
                if not raw_txt.strip().startswith("="):
                    raw_txt = ""
                is_err = _is_cell_formula_error(t, r, c)

            self.table.setItem(row_idx, 0, QTableWidgetItem(sheet_name))
            self.table.setItem(row_idx, 1, QTableWidgetItem(ref))
            it_val = QTableWidgetItem(val_txt)
            if is_err:
                it_val.setForeground(QColor("#DC2626"))
            self.table.setItem(row_idx, 2, it_val)
            self.table.setItem(row_idx, 3, QTableWidgetItem(raw_txt))


def open_watch_window(editor) -> None:
    dlg = getattr(editor, "_watch_window_dlg", None)
    if dlg is None:
        dlg = WatchWindowDialog(editor, editor)
        editor._watch_window_dlg = dlg
    dlg.apply_theme_and_lang(editor.theme, editor.lang)
    dlg.refresh_watches()
    dlg.show()
    dlg.raise_()
    dlg.activateWindow()


# ==============================================================================
# 4. الربط بتبويب الصيغ (ribbon_pages[4]) في ExcelWorkbookWindow
# ==============================================================================

def _attach_ui(editor) -> None:
    ar = (editor.lang == "ar")
    editor._watch_entries = []

    b_prec = editor._make_raw_btn("تتبع السابقات" if ar else "Trace Precedents", "trace_prec", lambda: trace_precedents(editor))
    b_dep = editor._make_raw_btn("تتبع التوابع" if ar else "Trace Dependents", "trace_dep", lambda: trace_dependents(editor))
    b_rem = editor._make_raw_btn("إزالة الأسهم" if ar else "Remove Arrows", "remove_arrows", lambda: remove_audit_arrows(editor))
    b_eval = editor._make_raw_btn("تقييم الصيغة" if ar else "Evaluate Formula", "eval_fx", lambda: EvaluateFormulaDialog(editor, editor).exec())
    b_watch = editor._make_raw_btn("نافذة المراقبة" if ar else "Watch Window", "watch_win", lambda: open_watch_window(editor))

    b_rem.setEnabled(False)
    editor._audit_btns = (b_prec, b_dep, b_rem, b_eval, b_watch)
    editor._btn_remove_audit_arrows = b_rem
    editor._audit_groups = []

    try:
        fx_r1 = editor.ribbon_pages[4].layout().itemAt(0).layout()
        grp_audit = editor._wrap_group([b_prec, b_dep, b_rem], "تدقيق الصيغ" if ar else "Formula Auditing", [b_eval, b_watch])
        fx_r1.insertWidget(max(0, fx_r1.count() - 1), grp_audit)
        editor._audit_groups = [(grp_audit, "تدقيق الصيغ", "Formula Auditing")]
    except Exception:
        pass

    if hasattr(editor, "_command_registry"):
        editor._command_registry.extend([
            ("تتبع السابقات trace precedents", b_prec.click),
            ("تتبع التوابع trace dependents", b_dep.click),
            ("ازالة الاسهم remove arrows", b_rem.click),
            ("تقييم الصيغة evaluate formula", b_eval.click),
            ("نافذة المراقبة watch window", b_watch.click),
        ])


def _refresh_watch_if_open(editor) -> None:
    dlg = getattr(editor, "_watch_window_dlg", None)
    if dlg is not None and dlg.isVisible():
        dlg.refresh_watches()


def enable_formulas_audit(editor_cls) -> None:
    """تفعيل أدوات تدقيق الصيغ بسطرين في آخر excel_editor.py."""
    if getattr(editor_cls, "_formulas_audit_attached", False):
        return
    editor_cls._formulas_audit_attached = True

    orig_init = editor_cls.__init__
    orig_ctx = editor_cls._refresh_contextual_states
    orig_item_ch = editor_cls._on_item_changed
    orig_set_val = editor_cls._set_cell_value
    orig_restore = editor_cls._restore_table_state
    orig_recalc_cur = editor_cls._recalculate_current_sheet
    orig_recalc_all = editor_cls._recalculate_all_sheets
    orig_sheet_ch = editor_cls._on_sheet_changed
    orig_settings = editor_cls._on_settings_updated

    def wrapped_init(self, *args, **kwargs):
        orig_init(self, *args, **kwargs)
        _attach_ui(self)
        self._refresh_contextual_states()

    def wrapped_ctx(self):
        orig_ctx(self)
        btn = getattr(self, "_btn_remove_audit_arrows", None)
        if btn is not None and hasattr(self, "sheets_tabs"):
            t = self.current_table()
            if t is not None:
                _prune_orphaned_arrows(t)
            btn.setEnabled(bool(t and getattr(t, "audit_arrows", None)))

    def wrapped_item_ch(self, table, item):
        orig_item_ch(self, table, item)
        _refresh_watch_if_open(self)

    def wrapped_set_val(self, table, row: int, col: int, text: str, record_undo: bool = True, recalc: bool = True):
        orig_set_val(self, table, row, col, text, record_undo=record_undo, recalc=recalc)
        if not getattr(self, "_batch_ai_edit", False):
            _refresh_watch_if_open(self)

    def wrapped_restore(self, t, state: dict):
        orig_restore(self, t, state)
        _refresh_watch_if_open(self)

    def wrapped_recalc_cur(self):
        orig_recalc_cur(self)
        _refresh_watch_if_open(self)

    def wrapped_recalc_all(self):
        orig_recalc_all(self)
        _refresh_watch_if_open(self)

    def wrapped_sheet_ch(self):
        orig_sheet_ch(self)
        _refresh_watch_if_open(self)

    def wrapped_settings(self, new_settings: dict):
        orig_settings(self, new_settings)
        if hasattr(self, "_audit_btns"):
            ar = (self.lang == "ar")
            b_prec, b_dep, b_rem, b_eval, b_watch = self._audit_btns
            b_prec.setText("تتبع السابقات" if ar else "Trace Precedents")
            b_dep.setText("تتبع التوابع" if ar else "Trace Dependents")
            b_rem.setText("إزالة الأسهم" if ar else "Remove Arrows")
            b_eval.setText("تقييم الصيغة" if ar else "Evaluate Formula")
            b_watch.setText("نافذة المراقبة" if ar else "Watch Window")
        for grp, ar_t, en_t in getattr(self, "_audit_groups", []):
            try:
                for lbl in grp.findChildren(QLabel):
                    if lbl.text() in (ar_t, en_t):
                        lbl.setText(ar_t if self.lang == "ar" else en_t)
            except Exception:
                pass
        dlg = getattr(self, "_watch_window_dlg", None)
        if dlg is not None:
            dlg.apply_theme_and_lang(self.theme, self.lang)
            dlg.refresh_watches()

    editor_cls.__init__ = wrapped_init
    editor_cls._refresh_contextual_states = wrapped_ctx
    editor_cls._on_item_changed = wrapped_item_ch
    editor_cls._set_cell_value = wrapped_set_val
    editor_cls._restore_table_state = wrapped_restore
    editor_cls._recalculate_current_sheet = wrapped_recalc_cur
    editor_cls._recalculate_all_sheets = wrapped_recalc_all
    editor_cls._on_sheet_changed = wrapped_sheet_ch
    editor_cls._on_settings_updated = wrapped_settings