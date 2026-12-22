"""
formulas_dialogs.py
نوافذ إدارة وتخصيص مكتبة الدوال:
1) CustomFunctionsDialog (Ctrl+528): عرض الدوال وتعديل أسمائها وحفظها في custom_functions.json أو استيرادها من الجدول.
2) FormulaPickerDialog: استعراض الدوال مع مساعد إدخال وسائط الدالة (Function Arguments) ومعاينة الصيغة.
"""

import re

from PySide6.QtCore import Qt, Signal
from PySide6.QtGui import QColor
from PySide6.QtWidgets import (
    QAbstractItemView,
    QComboBox,
    QDialog,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from formulas_engine import (
    FUNCTION_SPECS,
    load_custom_functions,
    save_custom_functions,
)
from i18n import is_rtl
from theme_icons import get_dialog_stylesheet, load_app_settings

_FORBIDDEN_NAME_CHARS = frozenset("()=+-*/,:;^%<>&!\"'\\{}[]$@#`~|?.")
_CELL_REF_RE = re.compile(r"^(?:[A-Za-z]{1,3}\d+|[Rr]\d+[Cc]\d+)$")


class CustomFunctionsDialog(QDialog):
    """نافذة تخصيص أسماء الدوال وحفظها في custom_functions.json."""

    functions_updated = Signal(dict)

    def __init__(self, editor=None, parent: QWidget | None = None):
        super().__init__(parent or editor)
        self.editor = editor
        cfg = load_app_settings() or {}
        self.theme = cfg.get("theme", "pearl_day")
        self.lang = cfg.get("language", "ar")
        ar = (self.lang == "ar")
        cnt = len(FUNCTION_SPECS)

        self.setWindowTitle(
            f"⚙️ تخصيص أسماء الدوال الـ {cnt} (Ctrl+528)"
            if ar else
            f"⚙️ Customize {cnt} Functions (Ctrl+528)"
        )
        self.setLayoutDirection(
            Qt.LayoutDirection.RightToLeft if is_rtl(self.lang) else Qt.LayoutDirection.LeftToRight
        )
        self.resize(760, 560)
        self.setStyleSheet(get_dialog_stylesheet(self.theme))

        raw_custom = load_custom_functions()
        self._custom_map: dict[str, str] = dict(raw_custom) if isinstance(raw_custom, dict) else {}
        self._build_ui()
        self._populate_table()

    def _build_ui(self) -> None:
        ar = (self.lang == "ar")
        cnt = len(FUNCTION_SPECS)
        layout = QVBoxLayout(self)
        layout.setSpacing(10)
        layout.setContentsMargins(16, 16, 16, 16)

        hdr = QLabel(
            "خصّص أسماء الدوال كما تحب (مثال: اكتب «مجموع» بدل «جمع»)، أو حدد خلايا في الجدول واضغط «استيراد من الجدول»."
            if ar else
            "Customize any function name below, or select cells in your sheet and click 'Import from Sheet'.",
            self,
        )
        hdr.setWordWrap(True)
        hdr.setStyleSheet("font-weight: bold; font-size: 12px;")
        layout.addWidget(hdr)

        filter_row = QHBoxLayout()
        self.txt_search = QLineEdit(self)
        self.txt_search.setPlaceholderText(
            "🔍 ابحث عن دالة (مثال: جمع، SUM، XLOOKUP)..." if ar else "🔍 Search function..."
        )
        self.txt_search.textChanged.connect(self._apply_filter)

        self.combo_cat = QComboBox(self)
        self.combo_cat.addItem(f"كل التصنيفات ({cnt})" if ar else f"All Categories ({cnt})", "ALL")
        seen_cats: list[tuple[str, str]] = []
        for sp in FUNCTION_SPECS:
            pair = (sp["cat_ar"], sp["cat_en"])
            if pair not in seen_cats:
                seen_cats.append(pair)
                self.combo_cat.addItem(sp["cat_ar"] if ar else sp["cat_en"], sp["cat_en"])
        self.combo_cat.currentIndexChanged.connect(self._apply_filter)

        filter_row.addWidget(self.txt_search, 2)
        filter_row.addWidget(self.combo_cat, 1)
        layout.addLayout(filter_row)

        self.table = QTableWidget(cnt, 4, self)
        self.table.setHorizontalHeaderLabels(
            ["التصنيف", "الاسم الإنجليزي", "الاسم العربي الافتراضي", "الاسم المخصص (اكتب هنا)"]
            if ar else
            ["Category", "English Name", "Default Arabic", "Custom Name (Editable)"]
        )
        self.table.verticalHeader().setVisible(False)
        self.table.verticalHeader().setDefaultSectionSize(30)
        self.table.setSortingEnabled(False)
        self.table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.table.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        self.table.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeMode.ResizeToContents)
        self.table.horizontalHeader().setSectionResizeMode(2, QHeaderView.ResizeMode.Stretch)
        self.table.horizontalHeader().setSectionResizeMode(3, QHeaderView.ResizeMode.Stretch)

        if self.theme == "pearl_day":
            self.table.setStyleSheet(
                "QTableWidget { background-color: #FFFFFF; color: #0F172A; gridline-color: #CBD5E1; border: 1px solid #107C41; border-radius: 8px; }"
                "QHeaderView::section { background-color: #F1F5F9; color: #107C41; font-weight: bold; padding: 6px; border: 1px solid #CBD5E1; }"
            )
        else:
            self.table.setStyleSheet(
                "QTableWidget { background-color: #141E1C; color: #F8FAFC; gridline-color: #2A3B36; border: 1px solid #22C55E; border-radius: 8px; }"
                "QHeaderView::section { background-color: #0B1412; color: #4ADE80; font-weight: bold; padding: 6px; border: 1px solid #2A3B36; }"
            )
        layout.addWidget(self.table, 1)

        btns = QHBoxLayout()
        btn_import = QPushButton("📥 استيراد من الجدول المحدد" if ar else "📥 Import from Sheet Selection", self)
        btn_import.setAutoDefault(False)
        btn_import.clicked.connect(self._import_from_sheet)

        btn_reset = QPushButton("🔄 استعادة الافتراضي" if ar else "🔄 Reset Defaults", self)
        btn_reset.setAutoDefault(False)
        btn_reset.setProperty("class", "DangerBtn")
        btn_reset.clicked.connect(self._reset_defaults)

        btn_cancel = QPushButton("إلغاء" if ar else "Cancel", self)
        btn_cancel.setAutoDefault(False)
        btn_cancel.clicked.connect(self.reject)

        btn_save = QPushButton("حفظ وتطبيق ✓" if ar else "Save & Apply ✓", self)
        btn_save.setAutoDefault(False)
        btn_save.clicked.connect(self._save_and_apply)

        btns.addWidget(btn_import)
        btns.addWidget(btn_reset)
        btns.addStretch()
        btns.addWidget(btn_cancel)
        btns.addWidget(btn_save)
        layout.addLayout(btns)

    def _populate_table(self) -> None:
        ar = (self.lang == "ar")
        ro_flags = Qt.ItemFlag.ItemIsEnabled | Qt.ItemFlag.ItemIsSelectable
        ed_flags = ro_flags | Qt.ItemFlag.ItemIsEditable
        accent = QColor("#107C41") if self.theme == "pearl_day" else QColor("#4ADE80")

        for row, sp in enumerate(FUNCTION_SPECS):
            fid = sp["id"]
            c_cat = QTableWidgetItem(sp["cat_ar"] if ar else sp["cat_en"])
            c_cat.setFlags(ro_flags)
            c_cat.setData(Qt.ItemDataRole.UserRole, sp["cat_en"])

            c_en = QTableWidgetItem(fid)
            c_en.setFlags(ro_flags)
            c_en.setForeground(accent)

            c_ar = QTableWidgetItem(sp["ar"])
            c_ar.setFlags(ro_flags)

            custom_val = str(self._custom_map.get(fid, "") or "").strip()
            c_cust = QTableWidgetItem(custom_val)
            c_cust.setFlags(ed_flags)

            self.table.setItem(row, 0, c_cat)
            self.table.setItem(row, 1, c_en)
            self.table.setItem(row, 2, c_ar)
            self.table.setItem(row, 3, c_cust)

    def _commit_active_editor(self) -> None:
        fw = self.focusWidget()
        if fw is not None and self.table.isAncestorOf(fw) and fw is not self.table:
            fw.clearFocus()

    def _apply_filter(self) -> None:
        q = self.txt_search.text().strip().lower()
        cat = self.combo_cat.currentData()
        for row in range(self.table.rowCount()):
            it0 = self.table.item(row, 0)
            it1 = self.table.item(row, 1)
            it2 = self.table.item(row, 2)
            it3 = self.table.item(row, 3)
            if not (it0 and it1 and it2 and it3):
                continue
            cat_en = it0.data(Qt.ItemDataRole.UserRole)
            en_txt = it1.text().lower()
            ar_txt = it2.text().lower()
            cu_txt = it3.text().lower()
            cat_ok = (cat == "ALL") or (cat_en == cat)
            txt_ok = (
                (not q)
                or (q in en_txt)
                or (q in ar_txt)
                or (q in cu_txt)
                or (q in it0.text().lower())
            )
            self.table.setRowHidden(row, not (cat_ok and txt_ok))

    def _import_from_sheet(self) -> None:
        ar = (self.lang == "ar")
        self._commit_active_editor()

        if not self.editor or not hasattr(self.editor, "current_table"):
            return
        sheet = self.editor.current_table()
        if sheet is None or not hasattr(sheet, "selectedRanges"):
            QMessageBox.information(
                self,
                "استيراد" if ar else "Import",
                "لا يوجد جدول نشط حالياً للاستيراد منه." if ar else "No active sheet available.",
            )
            return

        ranges = sheet.selectedRanges()
        if not ranges:
            QMessageBox.information(
                self,
                "استيراد" if ar else "Import",
                "حدّد أولاً خلايا في الجدول تحتوي على الأسماء الجديدة." if ar else "Select cells first.",
            )
            return

        lookup: dict[str, int] = {}
        # أولوية المطابقة: الاسم الإنجليزي > الاسم العربي الافتراضي > الاسم المخصص الحالي
        for r in range(self.table.rowCount()):
            it_en = self.table.item(r, 1)
            if it_en:
                en_key = it_en.text().strip().lower()
                if en_key:
                    lookup[en_key] = r
        for r in range(self.table.rowCount()):
            it_ar = self.table.item(r, 2)
            if it_ar:
                ar_key = it_ar.text().strip().lower()
                if ar_key:
                    lookup.setdefault(ar_key, r)
        for r in range(self.table.rowCount()):
            it_cu = self.table.item(r, 3)
            if it_cu:
                cu_key = it_cu.text().strip().lower()
                if cu_key:
                    lookup.setdefault(cu_key, r)

        updated = 0
        visible_rows = [r for r in range(self.table.rowCount()) if not self.table.isRowHidden(r)]
        vis_idx = 0

        for rng in ranges:
            if rng.columnCount() >= 2:
                c1, c2 = rng.leftColumn(), rng.leftColumn() + 1
                for r in range(rng.topRow(), rng.bottomRow() + 1):
                    k_item = sheet.item(r, c1)
                    v_item = sheet.item(r, c2)
                    k_txt = k_item.text().strip() if k_item else ""
                    v_txt = v_item.text().strip() if v_item else ""
                    if not k_txt or not v_txt:
                        continue
                    target_row = lookup.get(k_txt.lower())
                    if target_row is not None:
                        target_item = self.table.item(target_row, 3)
                        if target_item:
                            target_item.setText(v_txt)
                            updated += 1
            else:
                c = rng.leftColumn()
                for r in range(rng.topRow(), rng.bottomRow() + 1):
                    if vis_idx >= len(visible_rows):
                        break
                    v_item = sheet.item(r, c)
                    v_txt = v_item.text().strip() if v_item else ""
                    if v_txt:
                        target_item = self.table.item(visible_rows[vis_idx], 3)
                        if target_item:
                            target_item.setText(v_txt)
                            updated += 1
                    vis_idx += 1

        QMessageBox.information(
            self,
            "استيراد" if ar else "Import",
            f"تم تطبيق {updated} اسماً من الجدول. اضغط «حفظ وتطبيق» لاعتمادها."
            if ar else f"Imported {updated} names. Click Save & Apply.",
        )

    def _reset_defaults(self) -> None:
        self._commit_active_editor()
        for row in range(self.table.rowCount()):
            it = self.table.item(row, 3)
            if it:
                it.setText("")

    def _save_and_apply(self) -> None:
        ar = (self.lang == "ar")
        self._commit_active_editor()

        default_en_owner: dict[str, str] = {}
        default_ar_owner: dict[str, str] = {}
        for row in range(self.table.rowCount()):
            it_en = self.table.item(row, 1)
            it_ar = self.table.item(row, 2)
            if not it_en or not it_ar:
                continue
            fid_val = it_en.text().strip()
            ar_val = it_ar.text().strip()
            if fid_val:
                default_en_owner[fid_val.lower()] = fid_val
            if ar_val:
                default_ar_owner[ar_val.lower()] = fid_val

        new_map: dict[str, str] = {}
        seen_names: dict[str, str] = {}

        for row in range(self.table.rowCount()):
            it_en = self.table.item(row, 1)
            it_cu = self.table.item(row, 3)
            if not it_en or not it_cu:
                continue
            fid = it_en.text().strip()
            custom = it_cu.text().strip()
            if not custom:
                continue

            if any(ch.isspace() or ch in _FORBIDDEN_NAME_CHARS for ch in custom):
                QMessageBox.warning(
                    self,
                    "تنبيه" if ar else "Warning",
                    f"الاسم المخصص «{custom}» للدالة {fid} يجب أن يكون كلمة واحدة بدون مسافات أو رموز رياضية."
                    if ar else
                    f"Custom name '{custom}' for {fid} must be a single word without spaces or operators.",
                )
                return

            if custom[0].isdigit() or _CELL_REF_RE.fullmatch(custom):
                QMessageBox.warning(
                    self,
                    "تنبيه" if ar else "Warning",
                    f"الاسم المخصص «{custom}» للدالة {fid} لا يمكن أن يبدأ برقم أو يطابق اسم خلية (مثل A1)."
                    if ar else
                    f"Custom name '{custom}' for {fid} cannot start with a digit or match a cell reference (e.g., A1).",
                )
                return

            low = custom.lower()
            if low in seen_names:
                QMessageBox.warning(
                    self,
                    "تكرار" if ar else "Duplicate",
                    f"الاسم «{custom}» مكرر بين {seen_names[low]} و {fid}."
                    if ar else
                    f"Duplicate '{custom}' between {seen_names[low]} and {fid}.",
                )
                return

            conflict_en = default_en_owner.get(low)
            if conflict_en and conflict_en != fid:
                QMessageBox.warning(
                    self,
                    "تعارض" if ar else "Conflict",
                    f"الاسم «{custom}» للدالة {fid} يتعارض مع الاسم الافتراضي للدالة {conflict_en}."
                    if ar else
                    f"Custom name '{custom}' for {fid} conflicts with default function {conflict_en}.",
                )
                return

            conflict_ar = default_ar_owner.get(low)
            if conflict_ar and conflict_ar != fid:
                QMessageBox.warning(
                    self,
                    "تعارض" if ar else "Conflict",
                    f"الاسم «{custom}» للدالة {fid} يتعارض مع الاسم العربي الافتراضي للدالة {conflict_ar}."
                    if ar else
                    f"Custom name '{custom}' for {fid} conflicts with default Arabic name of {conflict_ar}.",
                )
                return

            seen_names[low] = fid
            new_map[fid] = custom

        try:
            save_custom_functions(new_map)
        except Exception as exc:
            QMessageBox.critical(
                self,
                "خطأ في الحفظ" if ar else "Save Error",
                f"تعذر حفظ التخصيصات:\n{exc}" if ar else f"Failed to save custom functions:\n{exc}",
            )
            return

        self._custom_map = new_map
        self.functions_updated.emit(new_map)
        self.accept()


class FormulaPickerDialog(QDialog):
    """نافذة استعراض وإدراج دالة مع مساعد إدخال الوسائط (Function Arguments)."""

    formula_selected = Signal(str)

    def __init__(self, parent: QWidget | None = None):
        super().__init__(parent)
        cfg = load_app_settings() or {}
        self.theme = cfg.get("theme", "pearl_day")
        self.lang = cfg.get("language", "ar")
        ar = (self.lang == "ar")
        cnt = len(FUNCTION_SPECS)

        self.setWindowTitle(f"ƒx مكتبة الدوال ({cnt} دالة)" if ar else f"ƒx Functions Library ({cnt})")
        self.setLayoutDirection(
            Qt.LayoutDirection.RightToLeft if is_rtl(self.lang) else Qt.LayoutDirection.LeftToRight
        )
        self.resize(710, 520)
        self.setStyleSheet(get_dialog_stylesheet(self.theme))

        raw_custom = load_custom_functions()
        self._custom_map: dict[str, str] = dict(raw_custom) if isinstance(raw_custom, dict) else {}
        self._build_ui()

    def _build_ui(self) -> None:
        ar = (self.lang == "ar")
        layout = QVBoxLayout(self)
        layout.setSpacing(8)
        layout.setContentsMargins(14, 14, 14, 14)

        self.txt_search = QLineEdit(self)
        self.txt_search.setPlaceholderText("🔍 ابحث باسم الدالة أو التصنيف..." if ar else "🔍 Search function...")
        self.txt_search.textChanged.connect(self._filter_rows)
        layout.addWidget(self.txt_search)

        self.table = QTableWidget(len(FUNCTION_SPECS), 4, self)
        self.table.setHorizontalHeaderLabels(
            ["الدالة", "التصنيف", "الصيغة", "الوصف"] if ar else ["Function", "Category", "Syntax", "Description"]
        )
        self.table.verticalHeader().setVisible(False)
        self.table.setSortingEnabled(False)
        self.table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.table.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        self.table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.table.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        self.table.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeMode.ResizeToContents)
        self.table.horizontalHeader().setSectionResizeMode(2, QHeaderView.ResizeMode.ResizeToContents)
        self.table.horizontalHeader().setSectionResizeMode(3, QHeaderView.ResizeMode.Stretch)
        self.table.currentCellChanged.connect(lambda *_: self._sync_args_helper())
        self.table.itemDoubleClicked.connect(lambda _it: self._insert_selected())

        if self.theme == "pearl_day":
            self.table.setStyleSheet(
                "QTableWidget { background-color: #FFFFFF; color: #0F172A; gridline-color: #CBD5E1; border: 1px solid #107C41; border-radius: 8px; }"
                "QHeaderView::section { background-color: #F1F5F9; color: #107C41; font-weight: bold; padding: 5px; border: 1px solid #CBD5E1; }"
            )
        else:
            self.table.setStyleSheet(
                "QTableWidget { background-color: #141E1C; color: #F8FAFC; gridline-color: #2A3B36; border: 1px solid #22C55E; border-radius: 8px; }"
                "QHeaderView::section { background-color: #0B1412; color: #4ADE80; font-weight: bold; padding: 5px; border: 1px solid #2A3B36; }"
            )

        for r, sp in enumerate(FUNCTION_SPECS):
            fid = sp["id"]
            custom_name = str(self._custom_map.get(fid, "") or "").strip()
            active_name = custom_name or (sp["ar"] if ar else fid)
            display_name = fid if active_name.lower() == fid.lower() else f"{active_name} ({fid})"

            cat_txt = sp["cat_ar"] if ar else sp["cat_en"]
            desc_txt = sp["desc_ar"] if ar else sp["desc_en"]
            search_blob = " ".join((
                active_name,
                fid,
                sp["ar"],
                cat_txt,
                sp["args"],
                desc_txt,
            )).lower()

            c0 = QTableWidgetItem(display_name)
            c0.setData(Qt.ItemDataRole.UserRole, active_name)
            c0.setData(Qt.ItemDataRole.UserRole + 1, sp["args"])
            c0.setData(Qt.ItemDataRole.UserRole + 2, search_blob)
            c1 = QTableWidgetItem(cat_txt)
            c2 = QTableWidgetItem(f"={active_name}({sp['args']})")
            c3 = QTableWidgetItem(desc_txt)
            self.table.setItem(r, 0, c0)
            self.table.setItem(r, 1, c1)
            self.table.setItem(r, 2, c2)
            self.table.setItem(r, 3, c3)

        layout.addWidget(self.table, 1)

        # مساعد إدخال الوسائط (Function Arguments) باتجاه يسار-إلى-يمين لضمان صحة عرض الصيغ والأقواس
        args_widget = QWidget(self)
        args_widget.setLayoutDirection(Qt.LayoutDirection.LeftToRight)
        args_row = QHBoxLayout(args_widget)
        args_row.setContentsMargins(0, 0, 0, 0)
        args_row.setSpacing(4)

        self.lbl_fn_prefix = QLabel("=", args_widget)
        self.lbl_fn_prefix.setStyleSheet("font-weight: bold;")
        self.txt_args = QLineEdit(args_widget)
        self._default_args_placeholder = (
            "أدخل وسائط الدالة هنا (اختياري)..." if ar else "Enter function arguments (optional)..."
        )
        self.txt_args.setPlaceholderText(self._default_args_placeholder)
        self.txt_args.textChanged.connect(self._update_preview_lbl)
        self.txt_args.returnPressed.connect(self._insert_selected)
        self.lbl_fn_suffix = QLabel(")", args_widget)
        self.lbl_fn_suffix.setStyleSheet("font-weight: bold;")

        args_row.addWidget(self.lbl_fn_prefix)
        args_row.addWidget(self.txt_args, 1)
        args_row.addWidget(self.lbl_fn_suffix)
        layout.addWidget(args_widget)

        self.lbl_preview = QLabel("", self)
        self.lbl_preview.setLayoutDirection(Qt.LayoutDirection.LeftToRight)
        self.lbl_preview.setAlignment(
            (Qt.AlignmentFlag.AlignRight if is_rtl(self.lang) else Qt.AlignmentFlag.AlignLeft)
            | Qt.AlignmentFlag.AlignVCenter
        )
        self.lbl_preview.setStyleSheet("font-size: 11px; color: #64748B;")
        layout.addWidget(self.lbl_preview)

        btns = QHBoxLayout()
        btns.addStretch()
        b_cancel = QPushButton("إلغاء" if ar else "Cancel", self)
        b_cancel.setAutoDefault(False)
        b_cancel.clicked.connect(self.reject)

        b_ins = QPushButton("➕ إدراج الدالة في الخلية" if ar else "➕ Insert Formula", self)
        b_ins.setAutoDefault(False)
        b_ins.clicked.connect(self._insert_selected)

        btns.addWidget(b_cancel)
        btns.addWidget(b_ins)
        layout.addLayout(btns)

        if self.table.rowCount() > 0:
            self.table.selectRow(0)

    def _sync_args_helper(self) -> None:
        row = self.table.currentRow()
        if row < 0 or self.table.isRowHidden(row):
            self.lbl_fn_prefix.setText("=")
            self.txt_args.setPlaceholderText(self._default_args_placeholder)
            self.lbl_preview.setText("")
            return
        it0 = self.table.item(row, 0)
        if not it0:
            return
        name = it0.data(Qt.ItemDataRole.UserRole)
        sample_args = it0.data(Qt.ItemDataRole.UserRole + 1) or ""
        self.lbl_fn_prefix.setText(f"={name}(")
        self.txt_args.setPlaceholderText(sample_args or self._default_args_placeholder)
        self._update_preview_lbl()

    def _update_preview_lbl(self) -> None:
        row = self.table.currentRow()
        if row < 0 or self.table.isRowHidden(row):
            self.lbl_preview.setText("")
            return
        it0 = self.table.item(row, 0)
        if not it0:
            return
        name = it0.data(Qt.ItemDataRole.UserRole)
        args = self.txt_args.text().strip()
        self.lbl_preview.setText(f"={name}({args})")

    def _filter_rows(self) -> None:
        q = self.txt_search.text().strip().lower()
        first_visible: int | None = None

        for r in range(self.table.rowCount()):
            it0 = self.table.item(r, 0)
            blob = it0.data(Qt.ItemDataRole.UserRole + 2) if it0 else ""
            if not blob:
                blob = " ".join(
                    self.table.item(r, c).text().lower()
                    for c in range(4)
                    if self.table.item(r, c)
                )
            hidden = bool(q) and (q not in blob)
            self.table.setRowHidden(r, hidden)
            if not hidden and first_visible is None:
                first_visible = r

        cur = self.table.currentRow()
        if cur < 0 or self.table.isRowHidden(cur):
            if first_visible is not None:
                self.table.selectRow(first_visible)
            else:
                self.table.clearSelection()
                self.table.setCurrentCell(-1, -1)
                self._sync_args_helper()

    def _insert_selected(self) -> None:
        ar = (self.lang == "ar")
        row = self.table.currentRow()
        if row < 0 or self.table.isRowHidden(row):
            QMessageBox.information(
                self,
                "مكتبة الدوال" if ar else "Functions Library",
                "يرجى اختيار دالة من القائمة أولاً." if ar else "Please select a function from the list first.",
            )
            return
        it0 = self.table.item(row, 0)
        if not it0:
            return
        name = it0.data(Qt.ItemDataRole.UserRole)
        args = self.txt_args.text().strip()
        self.formula_selected.emit(f"={name}({args})")
        self.accept()