"""
review_view_macros.py
تبويا مراجعة (ribbon_pages[6]) وعرض (ribbon_pages[7]) + مسجل ومشغّل الماكرو:
1) التنقل بين التعليقات (السابق / التالي / إظهار الكل / حذف مع احترام القفل والتراجع).
2) التدقيق الإملائي، قاموس المرادفات، التحقق من إمكانية الوصول، البحث الذكي (خلفية)، والترجمة.
3) إدارة النطاقات المسموح بتحريرها + حماية بنية المصنف بالكامل بكلمة مرور.
4) طرق عرض المصنفات، المسطرة، تكبير للتحديد، النوافذ المتعددة، وتقسيم النافذة المتزامن (Split).
5) مسجل ومشغّل الماكرو (Macro Recorder & Player) للتنسيقات وتعديلات الخلايا وحفظها في saved_macros.json.
"""

from __future__ import annotations

import datetime
import hashlib
import json
import os
import re

from PySide6.QtCore import Qt, QThread, Signal, QObject, Slot
from PySide6.QtWidgets import (
    QApplication,
    QButtonGroup,
    QCheckBox,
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
    QMessageBox,
    QPushButton,
    QTableView,
    QTextEdit,
    QVBoxLayout,
)

from excel_features import ROLE_COMMENT, CellDelegate
from formulas_engine import col_index_to_letter, letter_to_col_index
from i18n import is_rtl
from theme_icons import get_dialog_stylesheet, get_excel_table_stylesheet, resolve_user_file


MACROS_FILE = resolve_user_file("saved_macros.json")
_ACTIVE_LOOKUP_THREADS: set[QThread] = set()

_MACRO_ACTION_METHODS = (
    "toggle_bold",
    "toggle_italic",
    "toggle_underline",
    "toggle_strike",
    "format_currency",
    "format_percent",
    "format_thousands",
    "autofill_selection",
    "toggle_merge_cells",
)


def _load_macros() -> list[dict]:
    if not os.path.exists(MACROS_FILE):
        return []
    try:
        with open(MACROS_FILE, "r", encoding="utf-8") as f:
            data = json.load(f)
        return data if isinstance(data, list) else []
    except (OSError, ValueError, TypeError):
        return []


def _save_macros(macros: list[dict]) -> None:
    tmp = MACROS_FILE + ".tmp"
    try:
        os.makedirs(os.path.dirname(MACROS_FILE), exist_ok=True)
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(macros[:200], f, ensure_ascii=False, indent=2)
        os.replace(tmp, MACROS_FILE)
    except OSError:
        if os.path.exists(tmp):
            try:
                os.remove(tmp)
            except OSError:
                pass


# ==============================================================================
# 1. التعليقات، نطاقات التحرير، وحماية المصنف (Review)
# ==============================================================================

def _navigate_comment(editor, step: int) -> None:
    t = editor.current_table()
    if not t:
        return
    ar = (editor.lang == "ar")
    coords: list[tuple[int, int]] = []
    for r in range(t.rowCount()):
        for c in range(t.columnCount()):
            it = t.item(r, c)
            if it and it.data(ROLE_COMMENT):
                coords.append((r, c))
    if not coords:
        QMessageBox.information(
            editor,
            "التعليقات" if ar else "Comments",
            "لا توجد تعليقات في هذه الورقة." if ar else "No comments in this sheet.",
        )
        return

    cur = (max(0, t.currentRow()), max(0, t.currentColumn()))
    if step > 0:
        nxt = next((rc for rc in coords if rc > cur), coords[0])
    else:
        nxt = next((rc for rc in reversed(coords) if rc < cur), coords[-1])
    t.setCurrentCell(nxt[0], nxt[1])
    it = t.item(nxt[0], nxt[1])
    if it:
        t.scrollToItem(it)


def _delete_current_comment(editor) -> None:
    t = editor.current_table()
    if not t or not editor._check_not_locked():
        return
    r, c = max(0, t.currentRow()), max(0, t.currentColumn())
    it = t.item(r, c)
    if it and it.data(ROLE_COMMENT):
        before = editor._capture_table_state(t)
        it.setData(ROLE_COMMENT, None)
        it.setToolTip("")
        t.viewport().update()
        editor._push_undo_snapshot(t, before)
        editor.is_modified = True


def _toggle_show_all_comments(editor) -> None:
    t = editor.current_table()
    if not t:
        return
    ar = (editor.lang == "ar")
    notes = []
    for r in range(t.rowCount()):
        for c in range(t.columnCount()):
            it = t.item(r, c)
            if it and it.data(ROLE_COMMENT):
                notes.append(f"• {col_index_to_letter(c)}{r + 1}: {it.data(ROLE_COMMENT)}")
    if not notes:
        QMessageBox.information(
            editor,
            "التعليقات" if ar else "Comments",
            "لا توجد تعليقات لعرضها." if ar else "No comments.",
        )
        return

    dlg = QDialog(editor)
    dlg.setWindowTitle("💬 كافة التعليقات" if ar else "💬 All Comments")
    dlg.setLayoutDirection(Qt.LayoutDirection.RightToLeft if is_rtl(editor.lang) else Qt.LayoutDirection.LeftToRight)
    dlg.resize(460, 320)
    dlg.setStyleSheet(get_dialog_stylesheet(editor.theme))
    v = QVBoxLayout(dlg)
    txt = QTextEdit(dlg)
    txt.setReadOnly(True)
    txt.setPlainText("\n\n".join(notes))
    v.addWidget(txt, 1)
    b_ok = QPushButton("إغلاق" if ar else "Close", dlg)
    b_ok.setAutoDefault(False)
    b_ok.clicked.connect(dlg.accept)
    v.addWidget(b_ok)
    dlg.exec()


class EditableRangesDialog(QDialog):
    """إدارة النطاقات المسموح بتحريرها أثناء حماية الورقة."""

    def __init__(self, editor, table, parent=None):
        super().__init__(parent or editor)
        self.editor = editor
        self.table = table
        ar = (editor.lang == "ar")
        self.setWindowTitle("🔓 السماح بتحرير النطاقات" if ar else "🔓 Allow Edit Ranges")
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft if is_rtl(editor.lang) else Qt.LayoutDirection.LeftToRight)
        self.resize(440, 320)
        self.setMinimumSize(380, 270)
        self.setStyleSheet(get_dialog_stylesheet(editor.theme))
        self._build_ui()

    def _build_ui(self) -> None:
        ar = (self.editor.lang == "ar")
        v = QVBoxLayout(self)

        ranges = self.table.selectedRanges()
        default_ref = (
            f"{col_index_to_letter(ranges[0].leftColumn())}{ranges[0].topRow() + 1}:"
            f"{col_index_to_letter(ranges[0].rightColumn())}{ranges[0].bottomRow() + 1}"
            if ranges else "A1:D10"
        )

        row = QHBoxLayout()
        self.txt_range = QLineEdit(default_ref, self)
        self.txt_range.setPlaceholderText("مثال: A1:D10" if ar else "e.g. A1:D10")
        self.txt_range.returnPressed.connect(self._add_range)

        b_add = QPushButton("➕ إضافة" if ar else "➕ Add", self)
        b_add.setAutoDefault(False)
        b_add.clicked.connect(self._add_range)
        row.addWidget(self.txt_range, 1)
        row.addWidget(b_add)
        v.addLayout(row)

        self.list_w = QListWidget(self)
        v.addWidget(self.list_w, 1)

        btns = QHBoxLayout()
        b_del = QPushButton("🗑️ حذف المحدد" if ar else "🗑️ Remove", self)
        b_del.setAutoDefault(False)
        b_del.setProperty("class", "DangerBtn")
        b_del.clicked.connect(self._remove_selected)

        b_clr = QPushButton("مسح الكل" if ar else "Clear All", self)
        b_clr.setAutoDefault(False)
        b_clr.clicked.connect(self._clear_all)

        b_close = QPushButton("إغلاق" if ar else "Close", self)
        b_close.setAutoDefault(False)
        b_close.clicked.connect(self.accept)

        btns.addWidget(b_del)
        btns.addWidget(b_clr)
        btns.addStretch()
        btns.addWidget(b_close)
        v.addLayout(btns)
        self._reload()

    def _format_rng(self, rng: tuple[int, int, int, int]) -> str:
        r1, c1, r2, c2 = rng
        left = f"{col_index_to_letter(c1)}{r1 + 1}"
        right = f"{col_index_to_letter(c2)}{r2 + 1}"
        return left if (r1 == r2 and c1 == c2) else f"{left}:{right}"

    def _reload(self) -> None:
        self.list_w.clear()
        for idx, rng in enumerate(getattr(self.table, "editable_ranges", [])):
            it = QListWidgetItem(f"🔓 {self._format_rng(rng)}")
            it.setData(Qt.ItemDataRole.UserRole, idx)
            self.list_w.addItem(it)

    def _add_range(self) -> None:
        ar = (self.editor.lang == "ar")
        s = self.txt_range.text().strip().upper()
        parts = s.split(":")
        if len(parts) > 2 or not parts[0].strip():
            QMessageBox.warning(
                self,
                "تنبيه" if ar else "Warning",
                "صيغة النطاق غير صالحة (مثال: A1:D10)." if ar else "Invalid range format (e.g. A1:D10).",
            )
            return

        m1 = re.fullmatch(r"\$?([A-Z]{1,3})\$?(\d+)", parts[0].strip())
        if not m1:
            QMessageBox.warning(
                self,
                "تنبيه" if ar else "Warning",
                "صيغة بداية النطاق غير صالحة." if ar else "Invalid start cell reference.",
            )
            return
        c1, r1 = letter_to_col_index(m1.group(1)), max(0, int(m1.group(2)) - 1)
        r2, c2 = r1, c1
        if len(parts) == 2:
            m2 = re.fullmatch(r"\$?([A-Z]{1,3})\$?(\d+)", parts[1].strip())
            if not m2:
                QMessageBox.warning(
                    self,
                    "تنبيه" if ar else "Warning",
                    "صيغة نهاية النطاق غير صالحة." if ar else "Invalid end cell reference.",
                )
                return
            c2, r2 = letter_to_col_index(m2.group(1)), max(0, int(m2.group(2)) - 1)

        norm = (min(r1, r2), min(c1, c2), max(r1, r2), max(c1, c2))
        if norm not in self.table.editable_ranges:
            self.table.editable_ranges.append(norm)
            self.editor.is_modified = True
        self._reload()

    def _remove_selected(self) -> None:
        it = self.list_w.currentItem()
        if not it:
            return
        idx = it.data(Qt.ItemDataRole.UserRole)
        if 0 <= idx < len(self.table.editable_ranges):
            self.table.editable_ranges.pop(idx)
            self.editor.is_modified = True
            self._reload()

    def _clear_all(self) -> None:
        if self.table.editable_ranges:
            self.table.editable_ranges.clear()
            self.editor.is_modified = True
            self._reload()


def _manage_editable_ranges(editor) -> None:
    t = editor.current_table()
    if not t:
        return
    if not hasattr(t, "editable_ranges"):
        t.editable_ranges = []
    EditableRangesDialog(editor, t, editor).exec()


def _set_workbook_tabs_locked_ui(editor, locked: bool) -> None:
    if hasattr(editor, "btn_add_sheet"):
        editor.btn_add_sheet.setEnabled(not locked)
    tabs = getattr(editor, "sheets_tabs", None)
    if tabs is not None:
        if locked:
            if not hasattr(editor, "_prev_tabs_closable"):
                editor._prev_tabs_closable = tabs.tabsClosable()
            tabs.setTabsClosable(False)
        else:
            prev = getattr(editor, "_prev_tabs_closable", None)
            if prev is not None:
                tabs.setTabsClosable(bool(prev))


def _toggle_protect_workbook(editor, btn: QPushButton | None = None) -> None:
    ar = (editor.lang == "ar")
    locked = getattr(editor, "_workbook_locked", False)
    if not locked:
        pwd, ok = QInputDialog.getText(
            editor,
            "🔒 حماية بنية المصنف" if ar else "🔒 Protect Workbook",
            "أدخل كلمة مرور لقفل إضافة/حذف/إعادة تسمية الأوراق:" if ar else "Enter password to lock workbook structure:",
            QLineEdit.EchoMode.Password,
        )
        if ok and pwd:
            editor._workbook_lock_hash = hashlib.sha256(pwd.encode("utf-8")).hexdigest()
            editor._workbook_locked = True
            _set_workbook_tabs_locked_ui(editor, True)
            if btn is not None:
                btn.setChecked(True)
            QMessageBox.information(
                editor,
                "تم" if ar else "Done",
                "🔒 تم قفل بنية المصنف بنجاح." if ar else "🔒 Workbook structure protected.",
            )
        else:
            if ok and not pwd:
                QMessageBox.warning(
                    editor,
                    "تنبيه" if ar else "Warning",
                    "كلمة المرور لا يمكن أن تكون فارغة." if ar else "Password cannot be empty.",
                )
            if btn is not None:
                btn.setChecked(False)
    else:
        pwd, ok = QInputDialog.getText(
            editor,
            "🔓 إلغاء حماية المصنف" if ar else "🔓 Unprotect Workbook",
            "أدخل كلمة المرور:" if ar else "Enter password:",
            QLineEdit.EchoMode.Password,
        )
        if ok and hashlib.sha256(pwd.encode("utf-8")).hexdigest() == getattr(editor, "_workbook_lock_hash", ""):
            editor._workbook_locked = False
            _set_workbook_tabs_locked_ui(editor, False)
            if btn is not None:
                btn.setChecked(False)
            QMessageBox.information(
                editor,
                "تم" if ar else "Done",
                "🔓 تم فك حماية المصنف." if ar else "🔓 Workbook structure unprotected.",
            )
        else:
            if ok:
                QMessageBox.warning(
                    editor,
                    "خطأ" if ar else "Error",
                    "كلمة المرور غير صحيحة." if ar else "Incorrect password.",
                )
            if btn is not None:
                btn.setChecked(True)


# ==============================================================================
# 2. التدقيق الإملائي، قاموس المرادفات، إمكانية الوصول، البحث الذكي، والترجمة
# ==============================================================================

_COMMON_SPELLING_FIXES = {
    "الأجمالي": "الإجمالي", "الاجمالى": "الإجمالي", "الاجمالي": "الإجمالي",
    "المببع": "المبيعات", "الرواتت": "الرواتب", "المدفع": "المدفوع",
    "التارخ": "التاريخ", "الملاحظه": "الملاحظة", "الشركه": "الشركة",
    "الفاتوره": "الفاتورة", "القيمه": "القيمة", "النسبه": "النسبة",
    "Totall": "Total", "Ammount": "Amount", "Salry": "Salary",
    "Invoce": "Invoice", "Datte": "Date",
}

_BILINGUAL_GLOSSARY = {
    "الإجمالي": "Total", "الاجمالي": "Total", "المجموع": "Sum",
    "المتوسط": "Average", "الاسم": "Name", "التاريخ": "Date",
    "الراتب": "Salary", "الراتب الأساسي": "Basic Salary", "المكافأة": "Bonus",
    "القسم": "Department", "المبيعات": "Sales", "المحاسبة": "Accounting",
    "المصروفات": "Expenses", "الإيرادات": "Revenue", "الربح": "Profit",
    "الكمية": "Quantity", "السعر": "Price", "سعر الوحدة": "Unit Price",
    "الضريبة": "Tax", "الحالة": "Status", "مدفوع": "Paid",
    "غير مدفوع": "Unpaid", "ملاحظات": "Notes", "العميل": "Customer",
    "الموظف": "Employee", "رقم": "No.", "الصنف": "Item",
}
_BILINGUAL_GLOSSARY_REV = {v.lower(): k for k, v in _BILINGUAL_GLOSSARY.items()}

_THESAURUS_GROUPS = [
    ["الإجمالي", "المجموع", "الحصيلة", "الكلي", "الصافي"],
    ["الربح", "العائد", "المكسب", "الفائدة", "الهامش"],
    ["المصروفات", "التكاليف", "النفقات", "المستحقات"],
    ["الإيرادات", "المبيعات", "الدخل", "المتحصلات"],
    ["العميل", "الزبون", "المشتري", "المستفيد"],
    ["الموظف", "العامل", "الكادر", "المستخدم"],
    ["مدفوع", "مسدد", "مكتمل", "تم التحصيل"],
    ["معلق", "قيد الانتظار", "تحت المراجعة", "مؤجل"],
    ["ملاحظات", "تعليقات", "تنبيهات", "بيان"],
    ["total", "sum", "grand total", "aggregate"],
    ["profit", "gain", "net income", "return", "margin"],
    ["expense", "cost", "outflow", "expenditure"],
    ["revenue", "income", "sales", "turnover"],
    ["customer", "client", "buyer", "account"],
]


def _replace_whole_word(text: str, wrong: str, right: str) -> str:
    if wrong.isascii():
        return re.sub(rf"\b{re.escape(wrong)}\b", right, text)
    return re.sub(rf"(?<![\u0600-\u06ff]){re.escape(wrong)}(?![\u0600-\u06ff])", right, text)


class SpellCheckDialog(QDialog):
    def __init__(self, editor, parent=None):
        super().__init__(parent or editor)
        self.editor = editor
        ar = (editor.lang == "ar")
        self.setWindowTitle("🔤 التدقيق الإملائي السريع" if ar else "🔤 Spell Check")
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft if is_rtl(editor.lang) else Qt.LayoutDirection.LeftToRight)
        self.resize(450, 300)
        self.setStyleSheet(get_dialog_stylesheet(editor.theme))

        self._findings_table = editor.current_table()
        self.findings: list[tuple[int, int, str, str]] = []
        self._scan()
        self._build_ui()

    def _scan(self) -> None:
        t = self.editor.current_table()
        self._findings_table = t
        if not t:
            return
        for r in range(t.rowCount()):
            for c in range(t.columnCount()):
                it = t.item(r, c)
                txt = t.get_raw_cell_text(r, c) if it else ""
                if not txt or txt.startswith("="):
                    continue
                new_txt = txt
                for wrong, right in _COMMON_SPELLING_FIXES.items():
                    if wrong in new_txt:
                        new_txt = _replace_whole_word(new_txt, wrong, right)
                if "  " in new_txt:
                    new_txt = " ".join(new_txt.split())
                if new_txt != txt:
                    self.findings.append((r, c, txt, new_txt))

    def _build_ui(self) -> None:
        ar = (self.editor.lang == "ar")
        v = QVBoxLayout(self)
        self.list_w = QListWidget(self)
        for r, c, old_s, new_s in self.findings:
            ref = f"{col_index_to_letter(c)}{r + 1}"
            self.list_w.addItem(f"[{ref}]  {old_s}   ➜   {new_s}")
        if not self.findings:
            self.list_w.addItem("✅ لم يتم العثور على أخطاء إملائية شائعة أو مسافات مكررة." if ar else "✅ No common spelling issues found.")
        v.addWidget(self.list_w, 1)

        btns = QHBoxLayout()
        b_fix = QPushButton("✓ تصحيح الكل تلقائياً" if ar else "✓ Fix All Automatically", self)
        b_fix.setAutoDefault(False)
        b_fix.setEnabled(bool(self.findings))
        b_fix.clicked.connect(self._fix_all)

        b_close = QPushButton("إغلاق" if ar else "Close", self)
        b_close.setAutoDefault(False)
        b_close.clicked.connect(self.reject)

        btns.addWidget(b_fix)
        btns.addWidget(b_close)
        v.addLayout(btns)
        b_online=QPushButton("تدقيق التحديد عبر الإنترنت / Online Proofreading",self)
        b_online.clicked.connect(lambda: _remote_spell_dialog(self));v.addWidget(b_online)

    def _fix_all(self) -> None:
        t = self.editor.current_table()
        if not t or not self.editor._check_not_locked() or not self.findings:
            return
        if t is not self._findings_table or any(
            not (0 <= r < t.rowCount() and 0 <= c < t.columnCount())
            or t.get_raw_cell_text(r, c) != old_s
            for r, c, old_s, new_s in self.findings
        ):
            QMessageBox.warning(self, 'Spell Check',
                                'تغيرت الورقة أو الخلايا؛ أعد التدقيق / Sheet or cells changed; scan again')
            return
        changes = []
        try:
            for r, c, old_s, new_s in self.findings:
                changes.append((r, c, old_s, new_s))
                self.editor._set_cell_value(t, r, c, new_s, record_undo=False, recalc=False)
            t.recalculate_all()
        except Exception:
            for r, c, old_s, new_s in reversed(changes):
                self.editor._set_cell_value(t, r, c, old_s, record_undo=False, recalc=False)
            t.recalculate_all()
            raise
        self.editor._push_delta_undo(t, changes)
        self.accept()


class ThesaurusDialog(QDialog):
    """قاموس المرادفات للمصطلحات المحاسبية والإدارية."""

    def __init__(self, editor, parent=None):
        super().__init__(parent or editor)
        self.editor = editor
        ar = (editor.lang == "ar")
        self.setWindowTitle("📖 قاموس المرادفات (Thesaurus)" if ar else "📖 Thesaurus")
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft if is_rtl(editor.lang) else Qt.LayoutDirection.LeftToRight)
        self.resize(390, 300)
        self.setStyleSheet(get_dialog_stylesheet(editor.theme))

        t = editor.current_table()
        cur_txt = t.item(max(0, t.currentRow()), max(0, t.currentColumn())).text().strip() if (t and t.currentItem()) else ""

        v = QVBoxLayout(self)
        row = QHBoxLayout()
        self.txt_q = QLineEdit(cur_txt, self)
        self.txt_q.setPlaceholderText("ابحث عن كلمة..." if ar else "Lookup word...")
        self.txt_q.textChanged.connect(self._search)
        row.addWidget(self.txt_q, 1)
        v.addLayout(row)

        self.list_w = QListWidget(self)
        self.list_w.itemDoubleClicked.connect(lambda _i: self._replace())
        v.addWidget(self.list_w, 1)

        btns = QHBoxLayout()
        b_rep = QPushButton("استبدال في الخلية الحالية ✓" if ar else "Replace Cell ✓", self)
        b_rep.setAutoDefault(False)
        b_rep.clicked.connect(self._replace)
        b_close = QPushButton("إغلاق" if ar else "Close", self)
        b_close.setAutoDefault(False)
        b_close.clicked.connect(self.reject)
        btns.addWidget(b_rep)
        btns.addWidget(b_close)
        v.addLayout(btns)
        self._search(cur_txt)
        b_online=QPushButton('مرادفات إنجليزية عبر الإنترنت / Online English Synonyms', self)
        b_online.clicked.connect(lambda: _remote_synonyms_dialog(self)); v.addWidget(b_online)

    def _search(self, q: str) -> None:
        self.list_w.clear()
        s = q.strip().lower()
        found: list[str] = []
        for grp in _THESAURUS_GROUPS:
            if not s or any(s in w.lower() or w.lower() in s for w in grp):
                for w in grp:
                    if w.lower() != s and w not in found:
                        found.append(w)
        if not found:
            it = QListWidgetItem("لا توجد مرادفات مطابقة في القاموس المحلي." if self.editor.lang == "ar" else "No matching synonyms.")
            it.setData(Qt.ItemDataRole.UserRole, False)
            self.list_w.addItem(it)
        else:
            for w in found:
                it = QListWidgetItem(w)
                it.setData(Qt.ItemDataRole.UserRole, True)
                self.list_w.addItem(it)

    def _replace(self) -> None:
        it = self.list_w.currentItem()
        t = self.editor.current_table()
        if not it or not t or not self.editor._check_not_locked():
            return
        if not it.data(Qt.ItemDataRole.UserRole):
            return
        val = it.text().strip()
        if val:
            self.editor._set_cell_value(t, max(0, t.currentRow()), max(0, t.currentColumn()), val)
            self.accept()


class AccessibilityCheckDialog(QDialog):
    """التحقق من إمكانية الوصول وسهولة القراءة في المصنف."""

    def __init__(self, editor, parent=None):
        super().__init__(parent or editor)
        self.editor = editor
        ar = (editor.lang == "ar")
        self.setWindowTitle("♿ التحقق من إمكانية الوصول" if ar else "♿ Accessibility Checker")
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft if is_rtl(editor.lang) else Qt.LayoutDirection.LeftToRight)
        self.resize(460, 310)
        self.setStyleSheet(get_dialog_stylesheet(editor.theme))

        v = QVBoxLayout(self)
        self.txt = QTextEdit(self)
        self.txt.setReadOnly(True)
        v.addWidget(self.txt, 1)

        btns = QHBoxLayout()
        b_scan = QPushButton("🔄 إعادة الفحص" if ar else "🔄 Re-check", self)
        b_scan.setAutoDefault(False)
        b_scan.clicked.connect(self._run_scan)
        b_close = QPushButton("إغلاق" if ar else "Close", self)
        b_close.setAutoDefault(False)
        b_close.clicked.connect(self.accept)
        btns.addWidget(b_scan)
        btns.addWidget(b_close)
        v.addLayout(btns)
        self._run_scan()

    def _run_scan(self) -> None:
        ar = (self.editor.lang == "ar")
        issues: list[str] = []
        for idx in range(self.editor.sheets_tabs.count()):
            sname = self.editor.sheets_tabs.tabText(idx)
            t = self.editor.sheets_tabs.widget(idx)
            if not t:
                continue
            small_fonts = 0
            low_contrast = 0
            merges = 0
            for r in range(min(t.rowCount(), 400)):
                for c in range(min(t.columnCount(), 30)):
                    if t.rowSpan(r, c) > 1 or t.columnSpan(r, c) > 1:
                        merges += 1
                    it = t.item(r, c)
                    if not it or not it.text().strip():
                        continue
                    f_sz = it.font().pointSize()
                    if 0 < f_sz < 9:
                        small_fonts += 1
                    if it.data(Qt.ItemDataRole.BackgroundRole) is not None and it.data(Qt.ItemDataRole.ForegroundRole) is not None:
                        bg = it.background().color()
                        fg = it.foreground().color()
                        if bg.isValid() and fg.isValid() and bg.alpha() > 0 and fg.alpha() > 0:
                            if abs(bg.lightness() - fg.lightness()) < 45:
                                low_contrast += 1
            if small_fonts:
                issues.append(f"• [{sname}]: {small_fonts} خلية بخط صغير جداً (< 9pt)." if ar else f"• [{sname}]: {small_fonts} cells with tiny font.")
            if low_contrast:
                issues.append(f"• [{sname}]: {low_contrast} خلية بتباين ألوان ضعيف بين النص والخلفية." if ar else f"• [{sname}]: {low_contrast} low-contrast cells.")
            if merges > 3:
                issues.append(f"• [{sname}]: {merges} خلايا مدمجة قد تصعّب التنقل بقارئات الشاشة." if ar else f"• [{sname}]: {merges} merged cells.")

        if not issues:
            self.txt.setPlainText("✅ ممتاز! المصنف خالٍ من مشاكل إمكانية الوصول والتباين." if ar else "✅ No accessibility issues found!")
        else:
            self.txt.setPlainText("\n".join(issues))


class _LookupWorker(QThread):
    finished_res = Signal(int, str)
    failed_res = Signal(int, str)

    def __init__(self, req_id: int, query: str):
        super().__init__(None)
        from runtime_safety import retain_worker
        retain_worker(self)
        self.req_id = req_id
        self.query = query

    def run(self) -> None:
        try:
            from ai_worker import _fetch_web_snippets
            res = _fetch_web_snippets(self.query, max_results=5)
            self.finished_res.emit(self.req_id, res or "")
        except Exception as exc:
            self.failed_res.emit(self.req_id, str(exc))


class SmartLookupDialog(QDialog):
    """بحث ذكي غير حاجز عن محتوى الخلية المحددة عبر ويكيبيديا/الويب."""

    def __init__(self, editor, parent=None):
        super().__init__(parent or editor)
        self.editor = editor
        self._req_id = 0
        self._closed = False
        ar = (editor.lang == "ar")
        self.setWindowTitle("🔎 بحث ذكي (Smart Lookup)" if ar else "🔎 Smart Lookup")
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft if is_rtl(editor.lang) else Qt.LayoutDirection.LeftToRight)
        self.resize(470, 300)
        self.setStyleSheet(get_dialog_stylesheet(editor.theme))

        t = editor.current_table()
        cur_txt = t.item(max(0, t.currentRow()), max(0, t.currentColumn())).text().strip() if (t and t.currentItem()) else ""

        v = QVBoxLayout(self)
        row = QHBoxLayout()
        self.txt_q = QLineEdit(cur_txt, self)
        self.txt_q.returnPressed.connect(self._lookup)
        self.b_go = QPushButton("بحث" if ar else "Search", self)
        self.b_go.setAutoDefault(False)
        self.b_go.clicked.connect(self._lookup)
        row.addWidget(self.txt_q, 1)
        row.addWidget(self.b_go)
        v.addLayout(row)

        self.txt_res = QTextEdit(self)
        self.txt_res.setReadOnly(True)
        v.addWidget(self.txt_res, 1)

        if cur_txt:
            self._lookup()

    def closeEvent(self, event) -> None:
        self._closed = True
        super().closeEvent(event)

    def reject(self) -> None:
        self._closed = True
        super().reject()

    def _lookup(self) -> None:
        ar = (self.editor.lang == "ar")
        q = self.txt_q.text().strip()
        if not q:
            return
        self._req_id += 1
        req_id = self._req_id
        self.b_go.setEnabled(False)
        self.txt_res.setPlainText("⏳ جاري البحث..." if ar else "⏳ Searching...")

        wk = _LookupWorker(req_id, q)
        _ACTIVE_LOOKUP_THREADS.add(wk)
        wk.finished_res.connect(self._on_finished)
        wk.failed_res.connect(self._on_failed)
        wk.finished.connect(lambda w=wk: (_ACTIVE_LOOKUP_THREADS.discard(w), w.deleteLater()))
        wk.start()

    def _on_finished(self, req_id: int, res: str) -> None:
        if self._closed or req_id != self._req_id:
            return
        self.b_go.setEnabled(True)
        ar = (self.editor.lang == "ar")
        self.txt_res.setPlainText(res or ("لم يتم العثور على نتائج." if ar else "No results found."))

    def _on_failed(self, req_id: int, err: str) -> None:
        if self._closed or req_id != self._req_id:
            return
        self.b_go.setEnabled(True)
        ar = (self.editor.lang == "ar")
        self.txt_res.setPlainText(f"تعذر البحث:\n{err}" if ar else f"Lookup failed:\n{err}")


class QuickTranslateDialog(QDialog):
    def __init__(self, editor, parent=None):
        super().__init__(parent or editor)
        self.editor = editor
        ar = (editor.lang == "ar")
        self.setWindowTitle("🌐 ترجمة النصوص والمصطلحات" if ar else "🌐 Translate Selection")
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft if is_rtl(editor.lang) else Qt.LayoutDirection.LeftToRight)
        self.setMinimumSize(420, 230)
        self.resize(440, 240)
        self.setStyleSheet(get_dialog_stylesheet(editor.theme))

        t = editor.current_table()
        src_txt = t.item(max(0, t.currentRow()), max(0, t.currentColumn())).text().strip() if (t and t.currentItem()) else ""
        self._source_table = t
        self._source_cell = (max(0,t.currentRow()), max(0,t.currentColumn())) if t is not None else (0,0)
        self._source_raw = t.get_raw_cell_text(*self._source_cell) if t is not None else ''

        v = QVBoxLayout(self)
        form = QFormLayout()
        self.txt_src = QLineEdit(src_txt, self)
        self.txt_dst = QLineEdit(self._lookup(src_txt), self)
        self.txt_src.textChanged.connect(lambda txt: self.txt_dst.setText(self._lookup(txt)))
        form.addRow("النص الأصلي:" if ar else "Source Text:", self.txt_src)
        form.addRow("الترجمة:" if ar else "Translation:", self.txt_dst)
        self.source_lang=QComboBox(self);self.target_lang=QComboBox(self)
        for box in (self.source_lang,self.target_lang):
            for code in ('ar','en','fr','de','es','it','pt','ja','ko','zh','ru'):box.addItem(code,code)
        self.target_lang.setCurrentIndex(1)
        form.addRow('من / From',self.source_lang);form.addRow('إلى / To',self.target_lang)
        v.addLayout(form)

        row = QHBoxLayout()
        b_apply = QPushButton("تطبيق على الخلية" if ar else "Apply to Cell", self)
        b_apply.setAutoDefault(False)
        b_apply.clicked.connect(self._apply_one)

        b_batch = QPushButton("ترجمة النطاق المحدد" if ar else "Translate Selection", self)
        b_batch.setAutoDefault(False)
        b_batch.clicked.connect(self._translate_selection)

        b_close = QPushButton("إلغاء" if ar else "Cancel", self)
        b_close.setAutoDefault(False)
        b_close.clicked.connect(self.reject)

        row.addWidget(b_apply)
        row.addWidget(b_batch)
        row.addWidget(b_close)
        v.addLayout(row)
        for caption,selection in [('ترجمة النص عبر الإنترنت / Online Text',False),('ترجمة التحديد عبر الإنترنت / Online Selection',True)]:
            button=QPushButton(caption,self);button.clicked.connect(lambda checked=False,selection=selection: _remote_translate_dialog(self,selection));v.addWidget(button)

    def _lookup(self, txt: str) -> str:
        s = txt.strip()
        if s in _BILINGUAL_GLOSSARY:
            return _BILINGUAL_GLOSSARY[s]
        if s.lower() in _BILINGUAL_GLOSSARY_REV:
            return _BILINGUAL_GLOSSARY_REV[s.lower()]
        return s

    def _apply_one(self) -> None:
        t = self.editor.current_table()
        val = self.txt_dst.text().strip()
        if t and val and self.editor._check_not_locked():
            if t is not self._source_table or t.get_raw_cell_text(*self._source_cell) != self._source_raw:
                QMessageBox.warning(self,'Translation','تغيرت الورقة أو الخلية؛ أعد فتح الترجمة / Sheet or cell changed')
                return
            self.editor._set_cell_value(t, *self._source_cell, val)
            self.accept()

    def _translate_selection(self) -> None:
        t = self.editor.current_table()
        if not t or not self.editor._check_not_locked():
            return
        changes = []
        for it in t.selectedItems():
            old_v = t.get_raw_cell_text(it.row(), it.column())
            if old_v.startswith("="):
                continue
            new_v = self._lookup(old_v)
            if new_v != old_v:
                changes.append((it.row(), it.column(), old_v, new_v))
                self.editor._set_cell_value(t, it.row(), it.column(), new_v, record_undo=False, recalc=False)
        if changes:
            t.recalculate_all()
            self.editor._push_delta_undo(t, changes)
        self.accept()


# ==============================================================================
# 3. تقسيم النافذة + المسطرة + تكبير للتحديد + إدارة النوافذ (View)
# ==============================================================================

class _MirrorTableView(QTableView):
    """عرض متزامن لجزء علوي من نفس الورقة يشارك نفس Model والبيانات لحظياً."""

    def __init__(self, src_table, parent=None):
        super().__init__(parent)
        self.src_table = src_table
        self._bound_table = None
        self.zoom_factor = 1.0
        self.base_font_size = src_table.base_font_size
        self.cond_rules = src_table.cond_rules
        self.duplicate_cache = src_table.duplicate_cache
        self.show_formulas_mode = getattr(src_table, "show_formulas_mode", False)
        self._col_unit_specs = src_table._col_unit_specs
        self.visual_precision = getattr(src_table, "visual_precision", None)
        self._twin_radar_matches = set()
        self.focus_tunnel_enabled = getattr(src_table, "focus_tunnel_enabled", False)
        self._hover_rc = None
        self.formula_layer_frozen = getattr(src_table, "formula_layer_frozen", False)

        self.setItemDelegate(CellDelegate(self, is_dark=(src_table.theme_name != "pearl_day")))
        self.setStyleSheet(get_excel_table_stylesheet(src_table.theme_name))
        self.sync_from_table(src_table)

    def selectedRanges(self):
        return []

    def currentRow(self) -> int:
        idx = self.currentIndex()
        return idx.row() if idx.isValid() else -1

    def currentColumn(self) -> int:
        idx = self.currentIndex()
        return idx.column() if idx.isValid() else -1

    def _on_src_col_resized(self, col: int, _old: int, new: int) -> None:
        if 0 <= col < (self.model().columnCount() if self.model() else 0):
            self.setColumnWidth(col, new)

    def _on_src_row_resized(self, row: int, _old: int, new: int) -> None:
        if 0 <= row < (self.model().rowCount() if self.model() else 0):
            self.setRowHeight(row, new)

    def _unbind_headers(self) -> None:
        old = self._bound_table
        if old is not None:
            try:
                old.horizontalHeader().sectionResized.disconnect(self._on_src_col_resized)
            except Exception:
                pass
            try:
                old.verticalHeader().sectionResized.disconnect(self._on_src_row_resized)
            except Exception:
                pass
        self._bound_table = None

    def sync_from_table(self, src_table) -> None:
        if src_table is None:
            return
        if self._bound_table is not src_table:
            self._unbind_headers()
            self._bound_table = src_table
            src_table.horizontalHeader().sectionResized.connect(self._on_src_col_resized)
            src_table.verticalHeader().sectionResized.connect(self._on_src_row_resized)

        self.src_table = src_table
        self.setModel(src_table.model())
        self.setLayoutDirection(src_table.layoutDirection())
        self.setShowGrid(src_table.showGrid())
        self.cond_rules = src_table.cond_rules
        self.duplicate_cache = src_table.duplicate_cache
        self._col_unit_specs = src_table._col_unit_specs
        self.show_formulas_mode = getattr(src_table, "show_formulas_mode", False)
        self.visual_precision = getattr(src_table, "visual_precision", None)
        self.focus_tunnel_enabled = getattr(src_table, "focus_tunnel_enabled", False)
        self.formula_layer_frozen = getattr(src_table, "formula_layer_frozen", False)
        self.base_font_size = src_table.base_font_size
        self.setStyleSheet(get_excel_table_stylesheet(src_table.theme_name))
        if self.itemDelegate() is not None:
            self.itemDelegate().is_dark = (src_table.theme_name != "pearl_day")

        for c in range(src_table.columnCount()):
            self.setColumnWidth(c, src_table.columnWidth(c))
            self.setColumnHidden(c, src_table.isColumnHidden(c))

        max_sync_r = src_table.rowCount()
        for r in range(max_sync_r):
            self.setRowHeight(r, src_table.rowHeight(r))
            self.setRowHidden(r, src_table.isRowHidden(r))

        self.clearSpans()
        for r in range(max_sync_r):
            for c in range(src_table.columnCount()):
                rs = src_table.rowSpan(r, c)
                cs = src_table.columnSpan(r, c)
                if rs > 1 or cs > 1:
                    self.setSpan(r, c, rs, cs)


def _toggle_split_window(editor, checked: bool) -> None:
    t = editor.current_table()
    if not t:
        return
    pane = getattr(editor, "_split_top_pane", None)
    if checked:
        if pane is None:
            pane = QFrame(editor.sheet_card)
            pane.setFixedHeight(220)
            pv = QVBoxLayout(pane)
            pv.setContentsMargins(0, 0, 0, 0)
            pv.setSpacing(0)
            view = _MirrorTableView(t, pane)
            sep = QFrame(pane)
            sep.setFixedHeight(4)
            sep.setStyleSheet("background-color: #107C41;")
            pv.addWidget(view, 1)
            pv.addWidget(sep)
            pane._mirror_view = view
            editor._split_top_pane = pane
            editor.sheet_card.layout().insertWidget(0, pane)
        else:
            pane._mirror_view.sync_from_table(t)
        pane.show()
    else:
        if pane is not None:
            pane.hide()


def _zoom_to_selection(editor) -> None:
    t = editor.current_table()
    if not t or not hasattr(editor, "zoom_slider"):
        return
    ranges = t.selectedRanges()
    if not ranges:
        editor.zoom_slider.setValue(130)
        return
    rng = ranges[0]
    sel_w = sum(t.columnWidth(c) for c in range(rng.leftColumn(), rng.rightColumn() + 1)) / max(0.5, t.zoom_factor)
    sel_h = sum(t.rowHeight(r) for r in range(rng.topRow(), rng.bottomRow() + 1)) / max(0.5, t.zoom_factor)
    vp_w = max(200, t.viewport().width() - 20)
    vp_h = max(150, t.viewport().height() - 20)
    factor = min(vp_w / max(40, sel_w), vp_h / max(24, sel_h))
    pct = max(50, min(200, int(round(factor * 100))))
    editor.zoom_slider.setValue(pct)
    it = t.item(rng.topRow(), rng.leftColumn())
    if it:
        t.scrollToItem(it)


def _open_new_workbook_window(editor) -> None:
    win_cls = editor.__class__
    new_win = win_cls(open_on_start=False, home_window=editor.home_window)
    new_win.setAttribute(Qt.WidgetAttribute.WA_DeleteOnClose, True)
    if not hasattr(editor, "_child_windows"):
        editor._child_windows = []
    editor._child_windows = [w for w in editor._child_windows if w is not None]
    editor._child_windows.append(new_win)
    new_win.destroyed.connect(
        lambda _obj=None, target=new_win: (
            editor._child_windows.remove(target) if target in getattr(editor, "_child_windows", []) else None
        )
    )
    new_win.show()


def _arrange_open_windows(side_by_side: bool = False, editor=None) -> None:
    if editor is not None:
        wins = [w for w in QApplication.topLevelWidgets() if w.isVisible() and isinstance(w, editor.__class__)]
    else:
        wins = [w for w in QApplication.topLevelWidgets() if w.isVisible() and hasattr(w, "sheets_tabs")]
    if not wins:
        return
    screen = (editor.screen() if editor is not None else None) or QApplication.primaryScreen()
    if not screen:
        return
    avail = screen.availableGeometry()
    if side_by_side or len(wins) == 2:
        cnt = len(wins)
        w_each = avail.width() // cnt
        for idx, win in enumerate(wins):
            win.showNormal()
            win.setGeometry(avail.x() + idx * w_each, avail.y(), w_each, avail.height())
    else:
        cols = 2 if len(wins) > 1 else 1
        rows = (len(wins) + cols - 1) // cols
        w_each = avail.width() // cols
        h_each = avail.height() // rows
        for idx, win in enumerate(wins):
            r, c = divmod(idx, cols)
            win.showNormal()
            win.setGeometry(avail.x() + c * w_each, avail.y() + r * h_each, w_each, h_each)


def _toggle_hide_unhide_window(editor) -> None:
    wins = [w for w in QApplication.topLevelWidgets() if isinstance(w, editor.__class__)]
    hidden = [w for w in wins if not w.isVisible()]
    if hidden:
        for w in hidden:
            w.showNormal()
            w.raise_()
    elif len(wins) > 1:
        editor.hide()
    else:
        editor.showMinimized()


# ==============================================================================
# 4. مسجل ومشغّل الماكرو (Macro Recorder & Player)
# ==============================================================================

class MacroRecorderController:
    """يسجل خطوات المستخدم (تعديل خلايا + تنسيقات) تلقائياً ويحفظها للتشغيل لاحقاً."""

    def __init__(self, editor):
        self.editor = editor
        self.is_recording = False
        self.is_replaying = False
        self.steps: list[dict] = []

    def start(self) -> None:
        self.steps.clear()
        self.is_recording = True

    def record_step(self, kind: str, data: dict) -> None:
        if not self.is_recording or self.is_replaying:
            return
        payload = dict(data)
        if kind in _MACRO_ACTION_METHODS:
            table = self.editor.current_table()
            origin_r, origin_c = getattr(self.editor, "_macro_origin_rc", (0, 0))
            ranges = table.selectedRanges() if table else []
            if ranges:
                payload["ranges"] = [[rng.topRow() - origin_r, rng.leftColumn() - origin_c,
                                      rng.bottomRow() - origin_r, rng.rightColumn() - origin_c] for rng in ranges]
            elif table:
                row, col = max(0, table.currentRow()), max(0, table.currentColumn())
                payload["ranges"] = [[row-origin_r, col-origin_c, row-origin_r, col-origin_c]]
        self.steps.append({"kind": kind, "data": payload})

    def stop_and_save(self) -> str | None:
        self.is_recording = False
        if not self.steps:
            return None
        ar = (self.editor.lang == "ar")
        name, ok = QInputDialog.getText(
            self.editor,
            "💾 حفظ الماكرو" if ar else "💾 Save Macro",
            f"تم تسجيل {len(self.steps)} خطوة. أدخل اسم الماكرو:" if ar else f"Recorded {len(self.steps)} steps. Macro name:",
        )
        if not ok or not name.strip():
            return None
        macros = _load_macros()
        macros.insert(0, {
            "name": name.strip(),
            "created_at": datetime.datetime.now().strftime("%Y-%m-%d %H:%M"),
            "steps": list(self.steps),
        })
        _save_macros(macros)
        return name.strip()

    def run_macro(self, macro: dict) -> None:
        from PySide6.QtWidgets import QTableWidgetSelectionRange
        t = self.editor.current_table()
        if t is None or not self.editor._check_not_locked():
            return
        steps = macro.get("steps", []) if isinstance(macro, dict) else []
        if not isinstance(steps, list) or len(steps) > 5000:
            raise ValueError("قائمة خطوات الماكرو غير صالحة أو كبيرة جداً.")
        base_r, base_c = max(0, t.currentRow()), max(0, t.currentColumn())
        plan = []
        max_r, max_c = t.rowCount()-1, t.columnCount()-1
        for step in steps:
            if not isinstance(step, dict) or not isinstance(step.get("data", {}), dict):
                raise ValueError("خطوة ماكرو غير صالحة.")
            kind, data = step.get("kind"), step.get("data", {})
            if kind != "cell_edit" and kind not in _MACRO_ACTION_METHODS:
                raise ValueError(f"خطوة ماكرو غير مدعومة: {kind}")
            targets = []
            if kind == "cell_edit":
                row, col = base_r + int(data.get("dr", 0)), base_c + int(data.get("dc", 0))
                targets = [(row, col, row, col)]
            else:
                for coords in data.get("ranges", [[0, 0, 0, 0]]):
                    if len(coords) != 4:
                        raise ValueError("نطاق ماكرو غير صالح.")
                    r1, c1, r2, c2 = [int(value) for value in coords]
                    targets.append((base_r+r1, base_c+c1, base_r+r2, base_c+c2))
            for r1, c1, r2, c2 in targets:
                if min(r1, c1, r2, c2) < 0 or r2 < r1 or c2 < c1:
                    raise ValueError("الماكرو يمتد قبل بداية الورقة أو يحتوي على نطاق غير صالح.")
                max_r, max_c = max(max_r, r2), max(max_c, c2)
            plan.append((kind, data, targets))
        if max_r >= 10000 or max_c >= 512 or (max_r+1)*(max_c+1) > 250000:
            raise ValueError("نطاق الماكرو كبير جداً؛ لم تُغيّر البيانات.")
        before = self.editor._capture_table_state(t)
        original_undo = list(t.undo_stack)
        original_redo = list(t.redo_stack)
        self.is_replaying = True
        try:
            t.setRowCount(max(t.rowCount(), max_r+1))
            t.setColumnCount(max(t.columnCount(), max_c+1))
            t.refresh_headers()
            for kind, data, targets in plan:
                if kind == "cell_edit":
                    row, col, _, _ = targets[0]
                    self.editor._set_cell_value(t, row, col, str(data.get("value", "")), record_undo=False, recalc=False)
                else:
                    t.clearSelection()
                    if targets:
                        t.setCurrentCell(targets[0][0], targets[0][1])
                    for target in targets:
                        t.setRangeSelected(QTableWidgetSelectionRange(*target), True)
                    fn = getattr(self.editor, kind, None)
                    if not callable(fn):
                        raise ValueError(f"أداة ماكرو غير متاحة: {kind}")
                    fn()
            t.recalculate_all()
            t.undo_stack[:] = original_undo
            t.redo_stack[:] = original_redo
            self.editor._push_undo_snapshot(t, before)
            self.editor.is_modified = True
        except Exception:
            self.editor._restore_table_state(t, before)
            t.undo_stack[:] = original_undo
            t.redo_stack[:] = original_redo
            raise
        finally:
            self.is_replaying = False


class MacrosDialog(QDialog):
    def __init__(self, editor, recorder: MacroRecorderController, parent=None):
        super().__init__(parent or editor)
        self.editor = editor
        self.recorder = recorder
        ar = (editor.lang == "ar")
        self.setWindowTitle("⚙️ وحدات الماكرو المسجلة" if ar else "⚙️ Saved Macros")
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft if is_rtl(editor.lang) else Qt.LayoutDirection.LeftToRight)
        self.resize(430, 310)
        self.setStyleSheet(get_dialog_stylesheet(editor.theme))

        v = QVBoxLayout(self)
        self.list_w = QListWidget(self)
        self.list_w.itemDoubleClicked.connect(lambda _it: self._run_selected())
        v.addWidget(self.list_w, 1)

        row = QHBoxLayout()
        b_run = QPushButton("▶ تشغيل الماكرو" if ar else "▶ Run Macro", self)
        b_run.setAutoDefault(False)
        b_run.clicked.connect(self._run_selected)
        b_del = QPushButton("🗑️ حذف" if ar else "🗑️ Delete", self)
        b_del.setAutoDefault(False)
        b_del.setProperty("class", "DangerBtn")
        b_del.clicked.connect(self._delete_selected)
        b_close = QPushButton("إغلاق" if ar else "Close", self)
        b_close.setAutoDefault(False)
        b_close.clicked.connect(self.reject)
        row.addWidget(b_run)
        row.addWidget(b_del)
        row.addStretch()
        row.addWidget(b_close)
        v.addLayout(row)
        self._reload()

    def _reload(self) -> None:
        ar = (self.editor.lang == "ar")
        self.list_w.clear()
        for idx, m in enumerate(_load_macros()):
            steps_cnt = len(m.get("steps", []))
            step_word = "خطوة" if ar else "steps"
            it = QListWidgetItem(f"⚡ {m['name']}  ({steps_cnt} {step_word})  —  {m.get('created_at', '')}")
            it.setData(Qt.ItemDataRole.UserRole, idx)
            self.list_w.addItem(it)

    def _run_selected(self) -> None:
        it = self.list_w.currentItem()
        if not it:
            return
        macros = _load_macros()
        idx = it.data(Qt.ItemDataRole.UserRole)
        if 0 <= idx < len(macros):
            try:
                self.recorder.run_macro(macros[idx])
            except (ValueError, TypeError, RuntimeError) as exc:
                QMessageBox.warning(self, "تعذر تشغيل الماكرو", str(exc))
                return
            self.accept()

    def _delete_selected(self) -> None:
        it = self.list_w.currentItem()
        if not it:
            return
        macros = _load_macros()
        idx = it.data(Qt.ItemDataRole.UserRole)
        if 0 <= idx < len(macros):
            macros.pop(idx)
            _save_macros(macros)
            self._reload()


# ==============================================================================
# 5. الربط بتبويبي مراجعة (6) وعرض (7)
# ==============================================================================

def _insert_into_ribbon(editor, page_index: int, widget, at_start: bool = False) -> bool:
    pages = getattr(editor, "ribbon_pages", None)
    if not pages or not (0 <= page_index < len(pages)):
        return False
    page = pages[page_index]
    page_layout = page.layout() if page is not None else None
    if page_layout is None or page_layout.count() == 0:
        return False
    row_item = page_layout.itemAt(0)
    row_layout = row_item.layout() if row_item is not None else None
    if row_layout is None:
        return False
    idx = 0 if at_start else max(0, row_layout.count() - 1)
    row_layout.insertWidget(idx, widget)
    return True


def _attach_ui(editor) -> None:
    ar = (editor.lang == "ar")
    rec = MacroRecorderController(editor)
    editor._macro_recorder = rec
    editor._macro_origin_rc = (0, 0)
    editor._workbook_locked = False
    editor._workbook_lock_hash = ""

    # تبويب مراجعة (6)
    b_prev_c = editor._make_raw_btn("السابق" if ar else "Previous", "trace_dep", lambda: _navigate_comment(editor, -1))
    b_next_c = editor._make_raw_btn("التالي" if ar else "Next", "trace_prec", lambda: _navigate_comment(editor, 1))
    b_show_c = editor._make_raw_btn("كل التعليقات" if ar else "Show Comments", "comment", lambda: _toggle_show_all_comments(editor))
    b_del_c = editor._make_raw_btn("حذف تعليق" if ar else "Delete Note", "clear", lambda: _delete_current_comment(editor))

    b_spell = editor._make_raw_btn("تدقيق إملائي" if ar else "Spelling", "spell_check", lambda: SpellCheckDialog(editor, editor).exec())
    b_thes = editor._make_raw_btn("مرادفات" if ar else "Thesaurus", "thesaurus", lambda: ThesaurusDialog(editor, editor).exec())
    b_acc = editor._make_raw_btn("إمكانية الوصول" if ar else "Accessibility", "accessibility", lambda: AccessibilityCheckDialog(editor, editor).exec())
    b_slook = editor._make_raw_btn("بحث ذكي" if ar else "Smart Lookup", "search", lambda: SmartLookupDialog(editor, editor).exec())
    b_trans = editor._make_raw_btn("ترجمة" if ar else "Translate", "translate", lambda: QuickTranslateDialog(editor, editor).exec())
    b_allow = editor._make_raw_btn("نطاقات التحرير" if ar else "Allow Edit Ranges", "lock", lambda: _manage_editable_ranges(editor))
    b_pbook = editor._make_raw_btn("حماية المصنف" if ar else "Protect Workbook", "protect_book", lambda: _toggle_protect_workbook(editor, b_pbook), checkable=True)

    # تبويب عرض (7)
    b_v_norm = editor._make_raw_btn("عادي" if ar else "Normal", "view_normal", lambda: editor._set_sheet_view_mode("normal"), checkable=True)
    b_v_norm.setChecked(True)
    b_v_lay = editor._make_raw_btn("تخطيط الصفحة" if ar else "Page Layout", "view_page", lambda: editor._set_sheet_view_mode("page_layout"), checkable=True)
    b_v_brk = editor._make_raw_btn("فواصل الصفحات" if ar else "Page Break", "view_break", lambda: editor._set_sheet_view_mode("page_break"), checkable=True)
    v_grp = QButtonGroup(editor)
    for bv in (b_v_norm, b_v_lay, b_v_brk):
        v_grp.addButton(bv)

    chk_ruler = QCheckBox("المسطرة" if ar else "Ruler", editor)
    chk_ruler.toggled.connect(lambda v: _toggle_ruler(editor, v))
    editor.chk_view_ruler = chk_ruler

    b_zsel = editor._make_raw_btn("تكبير للتحديد" if ar else "Zoom Selection", "zoom_selection", lambda: _zoom_to_selection(editor))
    b_neww = editor._make_raw_btn("نافذة جديدة" if ar else "New Window", "new_window", lambda: _open_new_workbook_window(editor))
    b_arrw = editor._make_raw_btn("ترتيب الكل" if ar else "Arrange All", "arrange_win", lambda: _arrange_open_windows(False, editor))
    b_sbs = editor._make_raw_btn("جنباً إلى جنب" if ar else "Side by Side", "side_by_side", lambda: _arrange_open_windows(True, editor))
    b_hw = editor._make_raw_btn("إخفاء/إظهار" if ar else "Hide/Unhide", "hide_rc", lambda: _toggle_hide_unhide_window(editor))

    b_split = editor._make_raw_btn("تقسيم النافذة" if ar else "Split", "split_win", lambda chk: _toggle_split_window(editor, chk), checkable=True)
    b_freeze_cur = editor._make_raw_btn("تجميد الأجزاء" if ar else "Freeze Panes", "freeze", editor.toggle_freeze_panes_at_cursor)

    b_mrec = editor._make_raw_btn("تسجيل ماكرو" if ar else "Record Macro", "macro_rec", lambda chk: _toggle_macro_record(editor, rec, b_mrec, chk), checkable=True)
    b_mrun = editor._make_raw_btn("وحدات الماكرو" if ar else "View Macros", "macro_view", lambda: MacrosDialog(editor, rec, editor).exec())

    editor._rev_view_btns = (
        b_prev_c, b_next_c, b_show_c, b_del_c,
        b_spell, b_thes, b_acc, b_slook, b_trans, b_allow, b_pbook,
        b_v_norm, b_v_lay, b_v_brk, chk_ruler, b_zsel,
        b_neww, b_arrw, b_sbs, b_hw, b_split, b_freeze_cur, b_mrec, b_mrun,
    )

    _insert_into_ribbon(editor, 6, editor._wrap_group([b_prev_c, b_next_c], "التعليقات" if ar else "Comments", [b_show_c, b_del_c]))
    _insert_into_ribbon(editor, 6, editor._wrap_group([b_spell, b_thes, b_acc], "تدقيق ومعرفة" if ar else "Proofing & Insights", [b_slook, b_trans]))
    _insert_into_ribbon(editor, 6, editor._wrap_group([b_allow, b_pbook], "حماية متقدمة" if ar else "Workbook Protect"))

    _insert_into_ribbon(editor, 7, editor._wrap_group([b_v_norm, b_v_lay, b_v_brk], "طرق عرض المصنف" if ar else "Workbook Views"), at_start=True)
    _insert_into_ribbon(editor, 7, editor._wrap_group([chk_ruler, b_zsel], "مسطرة وتكبير" if ar else "Ruler & Zoom"))
    _insert_into_ribbon(editor, 7, editor._wrap_group([b_neww, b_arrw, b_split], "نافذة (Window)" if ar else "Window", [b_freeze_cur, b_sbs, b_hw]))
    _insert_into_ribbon(editor, 7, editor._wrap_group([b_mrec, b_mrun], "وحدات الماكرو" if ar else "Macros"))

    if hasattr(editor, "_command_registry"):
        editor._command_registry.extend([
            ("التدقيق الاملائي spelling", b_spell.click),
            ("قاموس المرادفات thesaurus", b_thes.click),
            ("امكانية الوصول accessibility", b_acc.click),
            ("بحث ذكي smart lookup", b_slook.click),
            ("ترجمة translate", b_trans.click),
            ("حماية المصنف protect workbook", b_pbook.click),
            ("المسطرة ruler", chk_ruler.click),
            ("تكبير للتحديد zoom selection", b_zsel.click),
            ("نافذة جديدة new window", b_neww.click),
            ("تقسيم النافذة split", b_split.click),
            ("تسجيل ماكرو record macro", b_mrec.click),
            ("وحدات الماكرو view macros", b_mrun.click),
        ])


def _toggle_ruler(editor, checked: bool) -> None:
    t = editor.current_table()
    if t:
        t.show_ruler = checked
        t.viewport().update()


def _toggle_macro_record(editor, rec: MacroRecorderController, btn: QPushButton, checked: bool) -> None:
    ar = (editor.lang == "ar")
    t = editor.current_table()
    if checked:
        editor._macro_origin_rc = (max(0, t.currentRow()), max(0, t.currentColumn())) if t else (0, 0)
        rec.start()
        btn.setText("⏹ إيقاف التسجيل" if ar else "⏹ Stop Recording")
    else:
        btn.setText("تسجيل ماكرو" if ar else "Record Macro")
        rec.stop_and_save()


def enable_review_view_macros(editor_cls) -> None:
    """تفعيل أدوات المراجعة والعرض والماكرو في excel_editor.py."""
    if getattr(editor_cls, "_review_view_macros_attached", False):
        return
    editor_cls._review_view_macros_attached = True

    orig_init = editor_cls.__init__
    orig_item_ch = editor_cls._on_item_changed
    orig_set_val = editor_cls._set_cell_value
    orig_sheet_ch = editor_cls._on_sheet_changed
    orig_add_sheet = editor_cls.add_new_sheet
    orig_settings = editor_cls._on_settings_updated

    def _warn_workbook_locked(self) -> None:
        ar = (getattr(self, "lang", "ar") == "ar")
        QMessageBox.warning(
            self,
            "حماية المصنف" if ar else "Protect Workbook",
            "🔒 المصنف محمي ولا يمكن تعديل بنية الأوراق قبل فك الحماية."
            if ar else "🔒 Workbook structure is protected.",
        )

    def wrapped_init(self, *args, **kwargs):
        orig_init(self, *args, **kwargs)
        _attach_ui(self)

    def wrapped_add_sheet(self, name: str | None = None):
        if getattr(self, "_workbook_locked", False) and not getattr(self, "_updating", False):
            _warn_workbook_locked(self)
            return None
        return orig_add_sheet(self, name)

    # حماية دوال حذف/إعادة تسمية/تكرار الأوراق إن وجدت
    for m_name in (
        "delete_sheet", "remove_sheet", "close_sheet_tab", "_close_sheet_tab",
        "rename_sheet", "_rename_sheet", "duplicate_sheet", "_duplicate_sheet",
        "delete_current_sheet", "rename_current_sheet", "duplicate_current_sheet",
    ):
        orig_m = getattr(editor_cls, m_name, None)
        if callable(orig_m):
            def _make_locked_guard(fn):
                def _guarded(self, *args, **kwargs):
                    if getattr(self, "_workbook_locked", False) and not getattr(self, "_updating", False):
                        _warn_workbook_locked(self)
                        return None
                    return fn(self, *args, **kwargs)
                return _guarded
            setattr(editor_cls, m_name, _make_locked_guard(orig_m))

    # تغليف أوامر التنسيق لتسجيلها داخل الماكرو
    for act_name in _MACRO_ACTION_METHODS:
        orig_act = getattr(editor_cls, act_name, None)
        if callable(orig_act):
            def _make_macro_hook(fn, action_key: str):
                def _wrapped_act(self, *args, **kwargs):
                    res = fn(self, *args, **kwargs)
                    rec = getattr(self, "_macro_recorder", None)
                    if rec and rec.is_recording and not rec.is_replaying:
                        rec.record_step(action_key, {})
                    return res
                return _wrapped_act
            setattr(editor_cls, act_name, _make_macro_hook(orig_act, act_name))

    def wrapped_item_ch(self, table, item):
        orig_item_ch(self, table, item)
        rec = getattr(self, "_macro_recorder", None)
        if (
            rec
            and rec.is_recording
            and not rec.is_replaying
            and not getattr(self, "_updating", False)
            and not getattr(self, "_in_macro_set_val", False)
            and item is not None
        ):
            r0, c0 = getattr(self, "_macro_origin_rc", (0, 0))
            rec.record_step(
                "cell_edit",
                {"dr": item.row() - r0, "dc": item.column() - c0, "value": table.get_raw_cell_text(item.row(), item.column())},
            )

    def wrapped_set_val(self, table, row: int, col: int, text: str, record_undo: bool = True, recalc: bool = True):
        self._in_macro_set_val = True
        try:
            orig_set_val(self, table, row, col, text, record_undo=record_undo, recalc=recalc)
        finally:
            self._in_macro_set_val = False
        rec = getattr(self, "_macro_recorder", None)
        if rec and rec.is_recording and not rec.is_replaying:
            r0, c0 = getattr(self, "_macro_origin_rc", (0, 0))
            rec.record_step("cell_edit", {"dr": row - r0, "dc": col - c0, "value": text})

    def wrapped_sheet_ch(self):
        orig_sheet_ch(self)
        pane = getattr(self, "_split_top_pane", None)
        t = self.current_table()
        if pane is not None and pane.isVisible() and t is not None:
            pane._mirror_view.sync_from_table(t)
        if t is not None and hasattr(self, "chk_view_ruler"):
            self.chk_view_ruler.blockSignals(True)
            self.chk_view_ruler.setChecked(bool(getattr(t, "show_ruler", False)))
            self.chk_view_ruler.blockSignals(False)

    def wrapped_settings(self, new_settings: dict):
        orig_settings(self, new_settings)
        t = self.current_table()
        pane = getattr(self, "_split_top_pane", None)
        if pane is not None and t is not None:
            pane._mirror_view.sync_from_table(t)
        if hasattr(self, "_rev_view_btns"):
            ar = (self.lang == "ar")
            (b_prev_c, b_next_c, b_show_c, b_del_c,
             b_spell, b_thes, b_acc, b_slook, b_trans, b_allow, b_pbook,
             b_v_norm, b_v_lay, b_v_brk, chk_ruler, b_zsel,
             b_neww, b_arrw, b_sbs, b_hw, b_split, b_freeze_cur, b_mrec, b_mrun) = self._rev_view_btns
            b_prev_c.setText("السابق" if ar else "Previous")
            b_next_c.setText("التالي" if ar else "Next")
            b_show_c.setText("كل التعليقات" if ar else "Show Comments")
            b_del_c.setText("حذف تعليق" if ar else "Delete Note")
            b_spell.setText("تدقيق إملائي" if ar else "Spelling")
            b_thes.setText("مرادفات" if ar else "Thesaurus")
            b_acc.setText("إمكانية الوصول" if ar else "Accessibility")
            b_slook.setText("بحث ذكي" if ar else "Smart Lookup")
            b_trans.setText("ترجمة" if ar else "Translate")
            b_allow.setText("نطاقات التحرير" if ar else "Allow Edit Ranges")
            b_pbook.setText("حماية المصنف" if ar else "Protect Workbook")
            b_v_norm.setText("عادي" if ar else "Normal")
            b_v_lay.setText("تخطيط الصفحة" if ar else "Page Layout")
            b_v_brk.setText("فواصل الصفحات" if ar else "Page Break")
            chk_ruler.setText("المسطرة" if ar else "Ruler")
            b_zsel.setText("تكبير للتحديد" if ar else "Zoom Selection")
            b_neww.setText("نافذة جديدة" if ar else "New Window")
            b_arrw.setText("ترتيب الكل" if ar else "Arrange All")
            b_sbs.setText("جنباً إلى جنب" if ar else "Side by Side")
            b_hw.setText("إخفاء/إظهار" if ar else "Hide/Unhide")
            b_split.setText("تقسيم النافذة" if ar else "Split")
            b_freeze_cur.setText("تجميد الأجزاء" if ar else "Freeze Panes")
            rec = getattr(self, "_macro_recorder", None)
            if rec and rec.is_recording:
                b_mrec.setText("⏹ إيقاف التسجيل" if ar else "⏹ Stop Recording")
            else:
                b_mrec.setText("تسجيل ماكرو" if ar else "Record Macro")
            b_mrun.setText("وحدات الماكرو" if ar else "View Macros")

    editor_cls.__init__ = wrapped_init
    editor_cls.add_new_sheet = wrapped_add_sheet
    editor_cls._on_item_changed = wrapped_item_ch
    editor_cls._set_cell_value = wrapped_set_val
    editor_cls._on_sheet_changed = wrapped_sheet_ch
    editor_cls._on_settings_updated = wrapped_settings



class _LanguageServiceWorker(QThread):
    completed = Signal(object)
    failed = Signal(str)
    def __init__(self, job):
        super().__init__(); self.job=job
    def run(self):
        try:
            if self.isInterruptionRequested():return
            result=self.job()
            if not self.isInterruptionRequested():self.completed.emit(result)
        except Exception as error:
            if not self.isInterruptionRequested():self.failed.emit(str(error))


class _LanguageResultReceiver(QObject):
    """Deliver worker results through a GUI-thread QObject, never worker lambdas."""
    def __init__(self,dialog,worker,done):
        super().__init__(dialog);self.dialog=dialog;self.worker=worker;self.done=done;self.cancelled=False
    def current(self):
        import shiboken6
        return (not self.cancelled and shiboken6.isValid(self.dialog)
                and shiboken6.isValid(self.dialog.editor)
                and getattr(self.dialog,'_language_worker',None) is self.worker)
    @Slot()
    def cancel(self):
        import shiboken6
        self.cancelled=True
        if shiboken6.isValid(self.worker):self.worker.requestInterruption()
    @Slot(object)
    def completed(self,data):
        if not self.current():return
        try:self.done(data)
        except Exception as error:self.failed(str(error))
    @Slot(str)
    def failed(self,message):
        if self.current():QMessageBox.warning(self.dialog,'خدمة اللغة / Language Service',message)


def _start_language_job(dialog, job, done):
    from runtime_safety import retain_worker
    worker=_LanguageServiceWorker(job);retain_worker(worker)
    dialog._language_worker=worker
    receiver=_LanguageResultReceiver(dialog,worker,done)
    dialog._language_receiver=receiver
    dialog.finished.connect(receiver.cancel)
    worker.completed.connect(receiver.completed,Qt.ConnectionType.QueuedConnection)
    worker.failed.connect(receiver.failed,Qt.ConnectionType.QueuedConnection)
    worker.start()


def translate_text_remote(text,source,target):
    import requests
    import html
    if not text.strip():return text
    if source==target:return text
    parts=re.findall(r'.{1,450}(?:\s+|$)|.{1,450}',text,flags=re.S)
    output=[]
    for part in parts:
        response=requests.get('https://api.mymemory.translated.net/get',params={'q':part,'langpair':source+'|'+target},timeout=18)
        response.raise_for_status();data=response.json()
        if int(data.get('responseStatus',0))!=200:raise RuntimeError(str(data.get('responseDetails','Translation service refused request')))
        translated=data.get('responseData',{}).get('translatedText')
        if not isinstance(translated,str):raise ValueError('Invalid translation response')
        output.append(html.unescape(translated))
    return ''.join(output)


def _remote_translate_dialog(dialog, selection=False):
    if getattr(dialog,'_language_worker',None) is not None and dialog._language_worker.isRunning():return
    editor=dialog.editor;table=editor.current_table()
    if table is None or not editor._check_not_locked():return
    if QMessageBox.question(dialog,'خصوصية / Privacy','سيُرسل النص المحدد إلى MyMemory عبر الإنترنت. هل توافق؟ / Send selected text to MyMemory?')!=QMessageBox.StandardButton.Yes:return
    source=dialog.source_lang.currentData();target=dialog.target_lang.currentData()
    entries=[(item.row(),item.column(),table.get_raw_cell_text(item.row(),item.column())) for item in table.selectedItems()] if selection else [(max(0,table.currentRow()),max(0,table.currentColumn()),dialog.txt_src.text())]
    entries=[entry for entry in entries if entry[2].strip() and not entry[2].startswith('=')]
    if not entries:return
    def job():return [(r,c,old,translate_text_remote(old,source,target)) for r,c,old in entries]
    def done(results):
        if not selection:
            if results:dialog.txt_dst.setText(results[0][3])
            return
        if table is not editor.current_table() or not editor._check_not_locked():
            QMessageBox.warning(dialog,'Translation','تغيرت الورقة؛ لم تُطبق الترجمة / Sheet changed; no edits applied');return
        if any(table.get_raw_cell_text(r,c)!=old for r,c,old,new in results):
            QMessageBox.warning(dialog,'Translation','تغيرت الخلايا؛ أعد المحاولة / Cells changed; try again');return
        changes=[]
        before = editor._capture_table_state(table)
        was_modified = editor.is_modified
        try:
            for r,c,old,new in results:
                if new!=old:
                    editor._set_cell_value(table,r,c,new,record_undo=False,recalc=False)
                    changes.append((r,c,old,new))
            if changes:table.recalculate_all()
        except Exception:
            editor._restore_table_state(table,before)
            editor.is_modified = was_modified
            raise
        if changes:editor._push_delta_undo(table,changes)
        dialog.accept()
    _start_language_job(dialog,job,done)


def check_spelling_remote(text,language='auto'):
    import requests
    response=requests.post('https://api.languagetool.org/v2/check',data={'text':text,'language':language},timeout=18)
    response.raise_for_status();data=response.json()
    if not isinstance(data, dict) or not isinstance(data.get('matches'), list):
        raise ValueError('Invalid proofreading response')
    # LanguageTool offsets are UTF-16 code units, not Python code points.
    boundaries = {0: 0};units = 0
    for index, char in enumerate(text):
        units += 2 if ord(char) > 0xffff else 1
        boundaries[units] = index + 1
    edits = []
    for match in data['matches']:
        if not isinstance(match, dict):raise ValueError('Invalid proofreading match')
        offset = match.get('offset');length = match.get('length')
        if type(offset) is not int or type(length) is not int or offset < 0 or length < 0:
            raise ValueError('Invalid proofreading offset')
        if offset not in boundaries or offset+length not in boundaries:
            raise ValueError('Proofreading offset outside text')
        replacements=match.get('replacements',[])
        if not isinstance(replacements,list):raise ValueError('Invalid replacements')
        if replacements:
            replacement=replacements[0]
            if not isinstance(replacement,dict) or not isinstance(replacement.get('value'),str):
                raise ValueError('Invalid replacement text')
            edits.append((boundaries[offset],boundaries[offset+length],replacement['value']))
    edits.sort()
    if any(left[1] > right[0] for left,right in zip(edits,edits[1:])):
        raise ValueError('Overlapping proofreading replacements')
    fixed=text
    for start,end,replacement in reversed(edits):fixed=fixed[:start]+replacement+fixed[end:]
    return fixed


def _remote_spell_dialog(dialog):
    if getattr(dialog,'_language_worker',None) is not None and dialog._language_worker.isRunning():return
    if QMessageBox.question(dialog,'خصوصية / Privacy','سيُرسل نص التحديد إلى LanguageTool للتدقيق؛ دعم اللغات يعتمد على الخدمة. هل توافق؟ / Send selected text to LanguageTool?')!=QMessageBox.StandardButton.Yes:return
    table=dialog.editor.current_table()
    entries=[(it.row(),it.column(),table.get_raw_cell_text(it.row(),it.column())) for it in table.selectedItems() if not table.get_raw_cell_text(it.row(),it.column()).startswith('=')]
    if not entries:return
    def job():return [(r,c,old,check_spelling_remote(old)) for r,c,old in entries]
    def done(results):
        if table is not dialog.editor.current_table():return
        dialog._findings_table = table
        dialog.findings=[(r,c,old,new) for r,c,old,new in results if old!=new and table.get_raw_cell_text(r,c)==old]
        dialog.list_w.clear()
        for r,c,old,new in dialog.findings:dialog.list_w.addItem(f'[{col_index_to_letter(c)}{r+1}] {old} ➜ {new}')
        if not dialog.findings:dialog.list_w.addItem('لا توجد اقتراحات من الخدمة / No suggestions')
        for button in dialog.findChildren(QPushButton):
            if 'تصحيح الكل' in button.text() or 'Fix All' in button.text():button.setEnabled(bool(dialog.findings))
    _start_language_job(dialog,job,done)


def _remote_synonyms_dialog(dialog):
    if getattr(dialog,'_language_worker',None) is not None and dialog._language_worker.isRunning():return
    query=dialog.txt_q.text().strip()
    if not query:return
    if QMessageBox.question(dialog,'خصوصية / Privacy','إرسال الكلمة إلى Datamuse لجلب مرادفات إنجليزية؟ / Send word to Datamuse for English synonyms?')!=QMessageBox.StandardButton.Yes:return
    def job():
        import requests
        response=requests.get('https://api.datamuse.com/words',params={'rel_syn':query,'max':80},timeout=18);response.raise_for_status()
        return [entry['word'] for entry in response.json() if isinstance(entry,dict) and isinstance(entry.get('word'),str)]
    def done(words):
        dialog.list_w.clear()
        for word in words:
            item=QListWidgetItem(word);item.setData(Qt.ItemDataRole.UserRole,True);dialog.list_w.addItem(item)
        if not words:dialog.list_w.addItem('لا نتائج من الخدمة / No results')
    _start_language_job(dialog,job,done)
