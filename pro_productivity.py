"""
pro_productivity.py
ميزات الإنتاجية الاحترافية المربوطة بالواجهة الجديدة:
1) الحفظ التلقائي واستعادة الأعطال (مع حفظ التنسيقات ومسار الملف الأصلي) عبر resolve_user_file("autosave_recovery.json").
2) الإكمال التلقائي للدوال في شريط الصيغ (Formula Autocomplete) بدعم كامل للوحة المفاتيح وحدود الشاشة.
3) إدارة النطاقات المسماة (Named Ranges) مع التحقق الصارم وربطها مباشرة بـ FormulaEngine في كل الأوراق.
4) شريط بطاقات المؤشرات الحية (KPI Summary Bar) المتحدث تلقائياً.
5) مكتبة قوالب الأعمال الجاهزة (رواتب، ديون، فاتورة، ميزانية) بالعربية والإنجليزية.
"""

from __future__ import annotations

import json
import logging
import weakref
from concurrent.futures import ThreadPoolExecutor
import os
import re
import uuid

from PySide6.QtCore import QEvent, QEventLoop, QPoint, QTimer, Qt
from PySide6.QtGui import QColor, QFont
from PySide6.QtWidgets import (
    QApplication,
    QDialog,
    QFrame,
    QGridLayout,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMessageBox,
    QPushButton,
    QTableWidgetItem,
    QVBoxLayout,
)

from excel_features import ROLE_BORDER, ROLE_DROPDOWN, ROLE_FORMULA, ROLE_NUMBER_FORMAT
from formulas_engine import FUNCTION_SPECS, col_index_to_letter, get_active_function_names
from i18n import is_rtl
from theme_icons import get_dialog_stylesheet, resolve_user_file


_AUTOSAVE_POOL = ThreadPoolExecutor(max_workers=1, thread_name_prefix="sheet-autosave")


def _write_recovery_data(path, payload):
    """Only plain data crosses the thread boundary, never Qt widgets."""
    temporary = path + ".tmp"
    try:
        os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
        with open(temporary, "w", encoding="utf-8") as stream:
            json.dump(payload, stream, ensure_ascii=False)
            stream.flush()
            os.fsync(stream.fileno())
        os.replace(temporary, path)
    finally:
        if os.path.exists(temporary):
            os.remove(temporary)


AUTOSAVE_FILE = resolve_user_file("autosave_recovery.json")

_FORBIDDEN_NR_CHARS = frozenset("()=+-*/,:;^%<>&!\"'\\{}[]$@#`~|?.")
_CELL_REF_RE = re.compile(r"^(?:[A-Za-z]{1,3}\d+|[Rr]\d+[Cc]\d+)$")
_RANGE_REF_RE = re.compile(r"^\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?$")


# ==============================================================================
# 1. الحفظ التلقائي واستعادة الأعطال (Auto-Save & Crash Recovery)
# ==============================================================================

def _serialize_cell_meta(it: QTableWidgetItem) -> dict | None:
    meta: dict = {}
    if it.data(Qt.ItemDataRole.BackgroundRole) is not None:
        bg = it.background().color()
        if bg.isValid():
            meta["bg"] = bg.name()
    if it.data(Qt.ItemDataRole.ForegroundRole) is not None:
        fg = it.foreground().color()
        if fg.isValid():
            meta["fg"] = fg.name()
    if it.data(Qt.ItemDataRole.FontRole) is not None:
        f = it.font()
        meta["font"] = {
            "family": f.family(),
            "size": f.pointSize(),
            "bold": f.bold(),
            "italic": f.italic(),
        }
    if it.data(Qt.ItemDataRole.TextAlignmentRole) is not None:
        meta["align"] = int(it.textAlignment())

    brd = it.data(ROLE_BORDER)
    if isinstance(brd, dict):
        meta["border"] = brd
    dd = it.data(ROLE_DROPDOWN)
    if isinstance(dd, list):
        meta["dropdown"] = dd

    return meta or None


def _write_autosave_snapshot(editor) -> None:
    if not getattr(editor, "is_modified", False):
        return
    pending = getattr(editor, "_autosave_future", None)
    if pending is not None and not pending.done():
        return
    if getattr(editor, "_batch_ai_edit", False):
        return
    if hasattr(editor, "_autosave_label"):
        editor._autosave_label.setText("جار تجهيز نسخة الاسترداد…")
    sheets_data = []
    for i in range(editor.sheets_tabs.count()):
        t = editor.sheets_tabs.widget(i)
        if t is None:
            continue
        max_r = t.rowCount()
        max_c = t.columnCount()
        cells = []
        spans = []

        for r in range(max_r):
            for c in range(max_c):
                rs = t.rowSpan(r, c)
                cs = t.columnSpan(r, c)
                if rs > 1 or cs > 1:
                    spans.append([r, c, rs, cs])

                it = t.item(r, c)
                if not it:
                    continue
                raw = t.get_raw_cell_text(r, c)
                meta = _serialize_cell_meta(it)
                if not raw and not meta:
                    continue
                if meta:
                    cells.append([r, c, raw, meta])
                else:
                    cells.append([r, c, raw])

        sheets_data.append({
            "name": editor.sheets_tabs.tabText(i),
            "cells": cells,
            "spans": spans,
        })

    from project_persistence import _collect_sheet_meta, _json_safe, _META_VERSION
    advanced = _json_safe({
        "custom_views": dict(getattr(editor, "_custom_views", {})),
        "version": _META_VERSION,
        "named_ranges": dict(getattr(editor, "_named_ranges", {})),
        "workbook_locked": bool(getattr(editor, "_workbook_locked", False)),
        "workbook_lock_hash": str(getattr(editor, "_workbook_lock_hash", "")),
        "external_connections": list(getattr(editor, "_external_connections", [])),
        "model_relationships": list(getattr(editor, "_model_relationships", [])),
        "sheets": [meta for i in range(editor.sheets_tabs.count())
                   if (meta := _collect_sheet_meta(editor, i, editor.sheets_tabs.widget(i), None)) is not None],
    })
    if not any(s["cells"] or s["spans"] for s in sheets_data) and not advanced["sheets"]:
        return
    recovery_path = getattr(editor, "_autosave_path", AUTOSAVE_FILE)
    payload = {"owner_pid": os.getpid(), "advanced": advanced,
               "file_path": getattr(editor, "current_file_path", None),
               "named_ranges": dict(getattr(editor, "_named_ranges", {})), "sheets": sheets_data}
    future = _AUTOSAVE_POOL.submit(_write_recovery_data, recovery_path, payload)
    editor._autosave_future = future
    if hasattr(editor, "_autosave_label"):
        editor._autosave_label.setText("جار حفظ نسخة الاسترداد…")
    owner = weakref.ref(editor)
    def poll():
        current = owner()
        import shiboken6
        if current is None or not shiboken6.isValid(current):
            return
        if not future.done():
            QTimer.singleShot(100, current, poll)
            return
        try:
            future.result()
            current._autosave_last_error = None
            if hasattr(current, "_autosave_label"):
                current._autosave_label.setText("تم حفظ نسخة الاسترداد ✓")
                current._autosave_label.setToolTip("نسخة استرداد، وليست حفظاً للملف الأصلي. احفظ المصنف بالطريقة المعتادة أيضاً.")
        except Exception as error:
            current._autosave_last_error = str(error)
            if hasattr(current, "_autosave_label"):
                current._autosave_label.setText("تعذر الحفظ التلقائي؛ احفظ يدوياً")
            logging.getLogger(__name__).exception("Autosave failed")
    QTimer.singleShot(100, editor, poll)


def _safe_autosave(editor):
    try:
        _write_autosave_snapshot(editor)
    except Exception as error:
        editor._autosave_last_error = str(error)
        if hasattr(editor, "_autosave_label"):
            editor._autosave_label.setText("تعذر تجهيز نسخة الاسترداد؛ احفظ يدوياً")
        logging.getLogger(__name__).exception("Autosave snapshot failed")


def _clear_autosave_file(path=None) -> None:
    path = path or AUTOSAVE_FILE
    if os.path.exists(path):
        try:
            os.remove(path)
        except OSError:
            pass


def _sync_named_ranges_to_all_sheets(editor) -> None:
    nr = getattr(editor, "_named_ranges", {})
    for i in range(editor.sheets_tabs.count()):
        t = editor.sheets_tabs.widget(i)
        if t is not None and hasattr(t, "formula_engine"):
            t.formula_engine.set_named_ranges(nr)


def _check_and_offer_recovery(editor) -> None:
    from pathlib import Path
    candidates = sorted(Path(AUTOSAVE_FILE).parent.glob("autosave_recovery*.json"), key=lambda p: p.stat().st_mtime, reverse=True)
    if not candidates:
        return
    # Never offer a backup belonging to another still-running application.
    pending = []
    for candidate in candidates:
        try:
            with candidate.open("r", encoding="utf-8") as stream:
                owner = json.load(stream).get("owner_pid")
            if isinstance(owner, int) and owner > 0:
                try:
                    os.kill(owner, 0)
                except ProcessLookupError:
                    pass
                except PermissionError:
                    continue
                else:
                    continue
            pending.append(candidate)
        except (OSError, ValueError, AttributeError):
            pending.append(candidate)
    if not pending:
        return
    recovery_path = str(pending[0])
    if not os.path.exists(recovery_path):
        return
    try:
        with open(recovery_path, "r", encoding="utf-8") as f:
            data = json.load(f)
        sheets = data.get("sheets", [])
        if not isinstance(sheets, list) or not (any(s.get("cells") or s.get("spans") for s in sheets) or data.get("advanced", {}).get("sheets")):
            _clear_autosave_file(recovery_path)
            return
    except Exception:
        _clear_autosave_file(recovery_path)
        return

    ar = (editor.lang == "ar")
    ans = QMessageBox.question(
        editor,
        "استعادة تلقائية" if ar else "Auto-Recovery",
        "تم العثور على نسخة احتياطية غير محفوظة من جلسة سابقة.\nهل تريد استعادتها الآن؟"
        if ar else "An unsaved auto-recovery backup was found.\nDo you want to restore it?",
    )
    if ans != QMessageBox.StandardButton.Yes:
        _clear_autosave_file(recovery_path)
        return

    editor._updating = True
    try:
        while editor.sheets_tabs.count() > 0:
            editor.sheets_tabs.removeTab(0)

        if isinstance(data.get("named_ranges"), dict):
            editor._named_ranges = dict(data["named_ranges"])

        restored_path = data.get("file_path")
        if restored_path and hasattr(editor, "current_file_path"):
            editor.current_file_path = restored_path

        for s_info in sheets:
            t = editor.add_new_sheet(s_info.get("name") or None)
            t.formula_engine.set_named_ranges(editor._named_ranges)

            for entry in s_info.get("cells", []):
                if not isinstance(entry, list) or len(entry) < 3:
                    continue
                r, c, raw = entry[0], entry[1], entry[2]
                meta = entry[3] if len(entry) >= 4 and isinstance(entry[3], dict) else None
                if r >= t.rowCount():
                    t.setRowCount(r + 10)
                if c >= t.columnCount():
                    t.setColumnCount(c + 4)
                    t.refresh_headers()

                raw_str = "" if raw is None else str(raw)
                it = QTableWidgetItem(raw_str)
                if raw_str.startswith("="):
                    it.setData(ROLE_FORMULA, raw_str)

                if meta:
                    if "bg" in meta:
                        it.setBackground(QColor(meta["bg"]))
                    if "fg" in meta:
                        it.setForeground(QColor(meta["fg"]))
                    if isinstance(meta.get("font"), dict):
                        f_info = meta["font"]
                        f = QFont(f_info.get("family") or "Tahoma", max(6, int(f_info.get("size") or 10)))
                        f.setBold(bool(f_info.get("bold", False)))
                        f.setItalic(bool(f_info.get("italic", False)))
                        it.setFont(f)
                    if "align" in meta:
                        it.setTextAlignment(int(meta["align"]))
                    if isinstance(meta.get("border"), dict):
                        it.setData(ROLE_BORDER, meta["border"])
                    if isinstance(meta.get("dropdown"), list):
                        it.setData(ROLE_DROPDOWN, meta["dropdown"])

                t.setItem(r, c, it)

            for sp in s_info.get("spans", []):
                if isinstance(sp, list) and len(sp) == 4:
                    sr, sc, srs, scs = sp
                    if sr + srs > t.rowCount():
                        t.setRowCount(sr + srs + 5)
                    if sc + scs > t.columnCount():
                        t.setColumnCount(sc + scs + 2)
                        t.refresh_headers()
                    t.setSpan(sr, sc, srs, scs)

            t.recalculate_all()

        if editor.sheets_tabs.count() == 0:
            editor.add_new_sheet()
        advanced = data.get("advanced")
        if isinstance(advanced, dict):
            from project_persistence import _meta_path, load_workbook_meta
            scratch = recovery_path + ".advanced"
            companion = _meta_path(scratch)
            try:
                with open(companion, "w", encoding="utf-8") as stream:
                    json.dump(advanced, stream, ensure_ascii=False)
                load_workbook_meta(editor, scratch)
            finally:
                if os.path.exists(companion):
                    os.remove(companion)
        editor.is_modified = True
    finally:
        editor._updating = False

    for method_name in ("_update_window_title", "update_window_title"):
        fn = getattr(editor, method_name, None)
        if callable(fn):
            try:
                fn()
            except Exception:
                pass
            break

    _clear_autosave_file(recovery_path)
    QTimer.singleShot(4000, editor, lambda: _safe_autosave(editor))


# ==============================================================================
# 2. الإكمال التلقائي للدوال (Formula Autocomplete Popup)
# ==============================================================================

class FormulaAutocompletePopup(QListWidget):
    """قائمة منبثقة ذكية لإكمال أسماء الدوال أثناء الكتابة في شريط الصيغ."""

    def __init__(self, editor):
        super().__init__(editor)
        self.setWindowFlags(Qt.WindowType.ToolTip | Qt.WindowType.FramelessWindowHint)
        self.setAttribute(Qt.WidgetAttribute.WA_ShowWithoutActivating, True)
        self.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        self.editor = editor
        self._token_start = 0
        self.setMaximumHeight(195)
        self.setMinimumWidth(310)
        self.itemClicked.connect(self._insert_item)
        self.apply_theme(editor.theme)

    def apply_theme(self, theme: str) -> None:
        if theme == "pearl_day":
            self.setStyleSheet(
                "QListWidget { background:#FFFFFF; color:#0F172A; border:1.5px solid #107C41; border-radius:8px; padding:3px; }"
                "QListWidget::item { padding:5px 8px; border-radius:4px; }"
                "QListWidget::item:selected { background:#D1FAE5; color:#107C41; font-weight:bold; }"
            )
        else:
            self.setStyleSheet(
                "QListWidget { background:#111B18; color:#F8FAFC; border:1.5px solid #22C55E; border-radius:8px; padding:3px; }"
                "QListWidget::item { padding:5px 8px; border-radius:4px; }"
                "QListWidget::item:selected { background:#107C41; color:#FFFFFF; font-weight:bold; }"
            )

    def eventFilter(self, obj, event) -> bool:
        if obj is getattr(getattr(self, "editor", None), "formula_input", None) and self.isVisible():
            if event.type() == QEvent.Type.KeyPress:
                key = event.key()
                cnt = self.count()
                if key == Qt.Key.Key_Down and cnt > 0:
                    self.setCurrentRow((self.currentRow() + 1) % cnt)
                    return True
                if key == Qt.Key.Key_Up and cnt > 0:
                    cur = self.currentRow()
                    self.setCurrentRow((cur - 1) % cnt if cur >= 0 else cnt - 1)
                    return True
                if key in (Qt.Key.Key_Tab, Qt.Key.Key_Return, Qt.Key.Key_Enter):
                    it = self.currentItem()
                    if it is not None:
                        self._insert_item(it)
                        return True
                if key == Qt.Key.Key_Escape:
                    self.hide()
                    return True
        return super().eventFilter(obj, event)

    def _position_near_bar(self) -> None:
        bar = self.editor.formula_input
        self.adjustSize()
        pop_w = max(self.minimumWidth(), min(480, self.sizeHintForColumn(0) + 28))
        pop_h = min(self.maximumHeight(), max(44, self.count() * 28 + 10))
        self.resize(pop_w, pop_h)

        pos = bar.mapToGlobal(QPoint(0, bar.height() + 3))
        if is_rtl(self.editor.lang):
            right_edge = bar.mapToGlobal(QPoint(bar.width(), bar.height() + 3))
            pos = QPoint(right_edge.x() - pop_w, right_edge.y())

        screen = self.editor.screen() or QApplication.primaryScreen()
        if screen is not None:
            avail = screen.availableGeometry()
            x = max(avail.left() + 4, min(pos.x(), avail.right() - pop_w - 4))
            y = pos.y()
            if y + pop_h > avail.bottom() - 4:
                above = bar.mapToGlobal(QPoint(0, -pop_h - 3))
                y = max(avail.top() + 4, above.y())
            pos = QPoint(x, y)

        self.move(pos)

    def check_input(self, text: str) -> None:
        if not text.startswith("="):
            self.hide()
            return
        cursor = self.editor.formula_input.cursorPosition()
        before = text[:cursor]
        m = re.search(r"([^\s=+\-*/^&<>(),;\"]+)$", before)
        if not m:
            self.hide()
            return
        prefix = m.group(1)
        if len(prefix) < 1 or re.fullmatch(r"\$?[A-Za-z]+\$?\d+", prefix):
            self.hide()
            return

        self._token_start = m.start(1)
        p_low = prefix.lower()
        has_ar = any("\u0600" <= ch <= "\u06ff" for ch in prefix)
        active_map = {item["id"]: item for item in get_active_function_names(self.editor.lang)}

        matches = []
        for sp in FUNCTION_SPECS:
            fid = sp["id"]
            info = active_map.get(fid, {})
            pref = info.get("preferred", fid)
            ar_n = sp["ar"]
            cust_n = info.get("custom", "")
            cands = [c for c in (cust_n, pref, fid, ar_n) if c]
            if any(c.lower().startswith(p_low) for c in cands):
                if cust_n and cust_n.lower().startswith(p_low):
                    chosen = cust_n
                elif has_ar and ar_n.lower().startswith(p_low):
                    chosen = ar_n
                elif prefix.isascii() and fid.lower().startswith(p_low):
                    chosen = fid
                else:
                    chosen = cust_n or (ar_n if has_ar else pref)
                desc = sp["desc_ar"] if self.editor.lang == "ar" else sp["desc_en"]
                matches.append((chosen, f"{chosen}({sp['args']})  —  {desc}"))

        if not matches:
            self.hide()
            return

        self.clear()
        for fname, label in matches[:10]:
            it = QListWidgetItem(f"ƒx  {label}")
            it.setData(Qt.ItemDataRole.UserRole, fname)
            self.addItem(it)
        self.setCurrentRow(0)
        self._position_near_bar()
        self.show()

    def _insert_item(self, item: QListWidgetItem) -> None:
        fname = str(item.data(Qt.ItemDataRole.UserRole) or "")
        if not fname:
            return
        bar = self.editor.formula_input
        txt = bar.text()
        cursor = bar.cursorPosition()
        new_txt = txt[:self._token_start] + f"{fname}(" + txt[cursor:]
        bar.setText(new_txt)
        bar.setCursorPosition(self._token_start + len(fname) + 1)
        bar.setFocus()
        self.hide()


# ==============================================================================
# 3. تسمية النطاقات (Named Ranges)
# ==============================================================================

def _validate_named_range(name: str, ref: str, lang: str = "ar") -> tuple[bool, str]:
    ar = (lang == "ar")
    clean_name = (name or "").strip()
    clean_ref = (ref or "").strip().upper()
    if not clean_name or not clean_ref:
        return False, ("يرجى إدخال الاسم ونطاق الخلايا." if ar else "Please enter both a name and cell range.")

    if any(ch.isspace() or ch in _FORBIDDEN_NR_CHARS for ch in clean_name):
        return False, (
            "الاسم يجب أن يكون كلمة واحدة بدون مسافات أو رموز رياضية."
            if ar else
            "Name must be a single word without spaces or formula operators."
        )

    if clean_name[0].isdigit() or _CELL_REF_RE.fullmatch(clean_name):
        return False, (
            "لا يمكن أن يبدأ اسم النطاق برقم أو يطابق عنوان خلية (مثل A1)."
            if ar else
            "Range name cannot start with a digit or match a cell reference (e.g., A1)."
        )

    low = clean_name.lower()
    reserved_fns = set()
    for sp in FUNCTION_SPECS:
        reserved_fns.add(sp["id"].lower())
        reserved_fns.add(sp["ar"].strip().lower())
    for item in get_active_function_names(lang):
        if item.get("custom"):
            reserved_fns.add(str(item["custom"]).strip().lower())
    if low in reserved_fns:
        return False, (
            f"الاسم «{clean_name}» محجوز لدالة مدمجة."
            if ar else
            f"Name '{clean_name}' conflicts with a built-in function."
        )

    if not _RANGE_REF_RE.fullmatch(clean_ref):
        return False, (
            "مرجع الخلايا غير صالح (مثال صحيح: A1 أو C2:C20)."
            if ar else
            "Invalid cell range (valid example: A1 or C2:C20)."
        )

    return True, ""


class NamedRangesDialog(QDialog):
    def __init__(self, editor, parent=None):
        super().__init__(parent or editor)
        self.editor = editor
        ar = (editor.lang == "ar")
        self.setWindowTitle("🏷️ النطاقات المسماة (Named Ranges)" if ar else "🏷️ Named Ranges")
        self.setLayoutDirection(
            Qt.LayoutDirection.RightToLeft if is_rtl(editor.lang) else Qt.LayoutDirection.LeftToRight
        )
        self.resize(440, 350)
        self.setMinimumSize(380, 300)
        self.setStyleSheet(get_dialog_stylesheet(editor.theme))
        self._build_ui()

    def _build_ui(self) -> None:
        ar = (self.editor.lang == "ar")
        v = QVBoxLayout(self)

        row = QHBoxLayout()
        self.txt_name = QLineEdit(self)
        self.txt_name.setPlaceholderText("الاسم (مثال: الرواتب)" if ar else "Name (e.g. Salaries)")
        self.txt_name.returnPressed.connect(self._add_range)

        self.txt_ref = QLineEdit(self)
        self.txt_ref.setText(self._current_sel_ref())
        self.txt_ref.returnPressed.connect(self._add_range)

        b_add = QPushButton("➕ حفظ" if ar else "➕ Save", self)
        b_add.setAutoDefault(False)
        b_add.clicked.connect(self._add_range)
        row.addWidget(self.txt_name, 1)
        row.addWidget(self.txt_ref, 1)
        row.addWidget(b_add)
        v.addLayout(row)

        self.list_w = QListWidget(self)
        v.addWidget(self.list_w, 1)

        btns = QHBoxLayout()
        b_del = QPushButton("🗑️ حذف المحدد" if ar else "🗑️ Delete Selected", self)
        b_del.setAutoDefault(False)
        b_del.setProperty("class", "DangerBtn")
        b_del.clicked.connect(self._del_selected)

        b_close = QPushButton("إغلاق" if ar else "Close", self)
        b_close.setAutoDefault(False)
        b_close.clicked.connect(self.accept)

        btns.addWidget(b_del)
        btns.addStretch()
        btns.addWidget(b_close)
        v.addLayout(btns)
        self._reload()

    def _current_sel_ref(self) -> str:
        t = self.editor.current_table()
        if not t:
            return "A1"
        ranges = t.selectedRanges()
        if ranges:
            rng = ranges[0]
            return (
                f"{col_index_to_letter(rng.leftColumn())}{rng.topRow() + 1}:"
                f"{col_index_to_letter(rng.rightColumn())}{rng.bottomRow() + 1}"
            )
        return f"{col_index_to_letter(max(0, t.currentColumn()))}{max(0, t.currentRow()) + 1}"

    def _reload(self) -> None:
        self.list_w.clear()
        for k, val in getattr(self.editor, "_named_ranges", {}).items():
            it = QListWidgetItem(f"🏷️ {k}   =   {val}")
            it.setData(Qt.ItemDataRole.UserRole, k)
            self.list_w.addItem(it)

    def _add_range(self) -> None:
        ar = (self.editor.lang == "ar")
        name = self.txt_name.text().strip()
        ref = self.txt_ref.text().strip().upper()
        ok, err = _validate_named_range(name, ref, self.editor.lang)
        if not ok:
            QMessageBox.warning(self, "تنبيه" if ar else "Warning", err)
            return
        self.editor._named_ranges[name] = ref
        self.editor.is_modified = True
        _sync_named_ranges_to_all_sheets(self.editor)
        self.editor._recalculate_all_sheets()
        self.txt_name.clear()
        self._reload()

    def _del_selected(self) -> None:
        it = self.list_w.currentItem()
        if not it:
            return
        key = it.data(Qt.ItemDataRole.UserRole)
        self.editor._named_ranges.pop(key, None)
        self.editor.is_modified = True
        _sync_named_ranges_to_all_sheets(self.editor)
        self.editor._recalculate_all_sheets()
        self._reload()


# ==============================================================================
# 4. شريط بطاقات المؤشرات الحية (KPI Summary Bar)
# ==============================================================================

class KPISummaryBar(QFrame):
    """شريط بطاقات ذكي يعرض إحصائيات الأرقام في الورقة ويتحدث تلقائياً."""

    def __init__(self, editor, parent=None):
        super().__init__(parent)
        self.editor = editor
        self.setObjectName("KPISummaryBar")
        self._timer = QTimer(self)
        self._timer.setSingleShot(True)
        self._timer.timeout.connect(self.refresh_kpis)

        h = QHBoxLayout(self)
        h.setContentsMargins(8, 4, 8, 4)
        h.setSpacing(10)

        self.cards: list[QLabel] = []
        for _ in range(5):
            lbl = QLabel("", self)
            lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
            self.cards.append(lbl)
            h.addWidget(lbl, 1)

        self.apply_theme(editor.theme)
        self.hide()

    def apply_theme(self, theme: str) -> None:
        if theme == "pearl_day":
            self.setStyleSheet(
                "QFrame#KPISummaryBar { background: #F8FAFC; border-bottom: 1px solid #D1D5DB; }"
                "QLabel { background: #FFFFFF; color: #107C41; border: 1px solid #A7F3D0; border-radius: 6px; padding: 4px 8px; font-weight: bold; font-size: 11px; }"
            )
        else:
            self.setStyleSheet(
                "QFrame#KPISummaryBar { background: #14181B; border-bottom: 1px solid #2B333A; }"
                "QLabel { background: #141E1C; color: #4ADE80; border: 1px solid #22C55E; border-radius: 6px; padding: 4px 8px; font-weight: bold; font-size: 11px; }"
            )

    def schedule_refresh(self) -> None:
        if self.isVisible():
            self._timer.start(220)

    def refresh_kpis(self) -> None:
        t = self.editor.current_table()
        ar = (self.editor.lang == "ar")
        if not t:
            return
        nums: list[float] = []
        filled = 0
        for r in range(min(t.rowCount(), 500)):
            for c in range(min(t.columnCount(), 30)):
                it = t.item(r, c)
                if not it:
                    continue
                txt = it.text().strip()
                if not txt:
                    continue
                filled += 1
                raw_txt = txt
                for sym in (",", "ر.س", "ريال", "د.إ", "ج.م", "$", "€", "£", "¥"):
                    raw_txt = raw_txt.replace(sym, "")
                raw_txt = raw_txt.strip()
                try:
                    nums.append(float(raw_txt))
                except ValueError:
                    pass

        if nums:
            tot = sum(nums)
            avg = tot / len(nums)
            mx, mn = max(nums), min(nums)
            vals = [
                f"📝 {'الخلايا:' if ar else 'Filled:'} {filled}",
                f"∑ {'المجموع:' if ar else 'Sum:'} {tot:,.2f}",
                f"📊 {'المتوسط:' if ar else 'Avg:'} {avg:,.2f}",
                f"⬆️ {'الأعلى:' if ar else 'Max:'} {mx:,.2f}",
                f"⬇️ {'الأقل:' if ar else 'Min:'} {mn:,.2f}",
            ]
        else:
            vals = [
                f"📝 {'الخلايا:' if ar else 'Filled:'} {filled}",
                f"∑ {'المجموع:' if ar else 'Sum:'} 0",
                f"📊 {'المتوسط:' if ar else 'Avg:'} 0",
                f"⬆️ {'الأعلى:' if ar else 'Max:'} 0",
                f"⬇️ {'الأقل:' if ar else 'Min:'} 0",
            ]
        for lbl, txt in zip(self.cards, vals):
            lbl.setText(txt)


# ==============================================================================
# 5. مكتبة قوالب الأعمال الجاهزة (1-Click Business Templates)
# ==============================================================================

def _resolve_template_fn(fn_id: str, lang: str) -> str:
    for item in get_active_function_names(lang):
        if item.get("id") == fn_id:
            return str(item.get("custom") or (item["ar"] if lang == "ar" else fn_id))
    return fn_id


def apply_business_template(editor, kind: str) -> None:
    ar = (editor.lang == "ar")
    cur_t = editor.current_table()
    if not cur_t or getattr(cur_t, "is_locked", False):
        return

    fn_sum = _resolve_template_fn("SUM", editor.lang)
    fn_if = _resolve_template_fn("IF", editor.lang)
    fn_round = _resolve_template_fn("ROUND", editor.lang)

    sheet_title = {
        "payroll": "كشف الرواتب" if ar else "Payroll",
        "debts": "سجل الديون" if ar else "Debt Ledger",
        "invoice": "فاتورة مبيعات" if ar else "Sales Invoice",
        "budget": "الميزانية الشهرية" if ar else "Monthly Budget",
    }.get(kind, "قالب" if ar else "Template")

    t = editor.add_new_sheet(sheet_title)
    before = editor._capture_table_state(t)

    if kind == "payroll":
        title = "كشف رواتب الموظفين والمكافآت" if ar else "Employee Payroll & Bonuses"
        hdrs = (
            ["الرقم", "اسم الموظف", "القسم", "الراتب الأساسي", "سنوات الخبرة", "المكافأة", "الراتب النهائي"]
            if ar else
            ["ID", "Employee Name", "Department", "Base Salary", "Years Exp.", "Bonus", "Net Salary"]
        )
        rows = (
            [
                ["101", "أحمد محمد", "المبيعات", "500", "2", f"={fn_if}(E3>=5, 50, 0)", "=D3+F3"],
                ["102", "سارة قاسم", "المحاسبة", "800", "6", f"={fn_if}(E4>=5, 50, 0)", "=D4+F4"],
                ["103", "عمر صالح", "تقنية المعلومات", "650", "4", f"={fn_if}(E5>=5, 50, 0)", "=D5+F5"],
                ["104", "منى خالد", "الإدارة", "1000", "7", f"={fn_if}(E6>=5, 50, 0)", "=D6+F6"],
                ["105", "نورة سعيد", "الإدارة العليا", "1200", "10", f"={fn_if}(E7>=5, 50, 0)", "=D7+F7"],
                ["الإجمالي", "", "", f"={fn_sum}(D3:D7)", "", f"={fn_sum}(F3:F7)", f"={fn_sum}(G3:G7)"],
            ]
            if ar else
            [
                ["101", "Ahmed Ali", "Sales", "500", "2", f"={fn_if}(E3>=5, 50, 0)", "=D3+F3"],
                ["102", "Sara Qasim", "Accounting", "800", "6", f"={fn_if}(E4>=5, 50, 0)", "=D4+F4"],
                ["103", "Omar Saleh", "IT", "650", "4", f"={fn_if}(E5>=5, 50, 0)", "=D5+F5"],
                ["104", "Mona Khalid", "Admin", "1000", "7", f"={fn_if}(E6>=5, 50, 0)", "=D6+F6"],
                ["105", "Noura Saeed", "Executive", "1200", "10", f"={fn_if}(E7>=5, 50, 0)", "=D7+F7"],
                ["Total", "", "", f"={fn_sum}(D3:D7)", "", f"={fn_sum}(F3:F7)", f"={fn_sum}(G3:G7)"],
            ]
        )
        hdr_bg, odd_bg, brd = "#1E3A8A", "#EFF6FF", "#3B82F6"
    elif kind == "debts":
        title = "سجل حساب الديون والتحصيل" if ar else "Debt & Collections Ledger"
        hdrs = (
            ["م", "اسم العميل", "التاريخ", "المبلغ المستحق", "المدفوع", "المتبقي", "الحالة"]
            if ar else
            ["#", "Client Name", "Date", "Amount Due", "Paid", "Remaining", "Status"]
        )
        rows = (
            [
                ["1", "شركة الأمل", "2026-11-01", "2500", "1500", "=D3-E3", "جزئي"],
                ["2", "مؤسسة النور", "2026-11-10", "4000", "4000", "=D4-E4", "مدفوع"],
                ["3", "متجر الخليج", "2026-11-18", "1800", "0", "=D5-E5", "غير مدفوع"],
                ["الإجمالي", "", "", f"={fn_sum}(D3:D5)", f"={fn_sum}(E3:E5)", f"={fn_sum}(F3:F5)", ""],
            ]
            if ar else
            [
                ["1", "Al-Amal Co.", "2026-11-01", "2500", "1500", "=D3-E3", "Partial"],
                ["2", "Al-Noor Est.", "2026-11-10", "4000", "4000", "=D4-E4", "Paid"],
                ["3", "Gulf Store", "2026-11-18", "1800", "0", "=D5-E5", "Unpaid"],
                ["Total", "", "", f"={fn_sum}(D3:D5)", f"={fn_sum}(E3:E5)", f"={fn_sum}(F3:F5)", ""],
            ]
        )
        hdr_bg, odd_bg, brd = "#7F1D1D", "#FEF2F2", "#DC2626"
    elif kind == "invoice":
        title = "فاتورة مبيعات ضريبية" if ar else "Tax Sales Invoice"
        hdrs = (
            ["م", "الصنف / الخدمة", "الكمية", "سعر الوحدة", "الإجمالي"]
            if ar else
            ["#", "Item / Service", "Qty", "Unit Price", "Total"]
        )
        rows = (
            [
                ["1", "جهاز حاسوب محمول", "2", "1200", "=C3*D3"],
                ["2", "طابعة ليزرية", "1", "350", "=C4*D4"],
                ["3", "شاشة عرض 27 بوصة", "3", "280", "=C5*D5"],
                ["المجموع الفرعي", "", "", "", f"={fn_sum}(E3:E5)"],
                ["الضريبة (15%)", "", "", "", "=E6*0.15"],
                ["الإجمالي النهائي", "", "", "", "=E6+E7"],
            ]
            if ar else
            [
                ["1", "Laptop Computer", "2", "1200", "=C3*D3"],
                ["2", "Laser Printer", "1", "350", "=C4*D4"],
                ["3", "27-inch Monitor", "3", "280", "=C5*D5"],
                ["Subtotal", "", "", "", f"={fn_sum}(E3:E5)"],
                ["Tax (15%)", "", "", "", "=E6*0.15"],
                ["Grand Total", "", "", "", "=E6+E7"],
            ]
        )
        hdr_bg, odd_bg, brd = "#0F766E", "#F0FDFA", "#14B8A6"
    else:
        title = "الميزانية والمصروفات الشهرية" if ar else "Monthly Budget & Expenses"
        hdrs = (
            ["البند", "الميزانية المخططة", "المصروف الفعلي", "الفرق", "نسبة الصرف"]
            if ar else
            ["Category", "Planned Budget", "Actual Spent", "Variance", "Spent %"]
        )
        rows = (
            [
                ["الرواتب والأجور", "5000", "4850", "=B3-C3", f"={fn_round}(C3/B3*100, 1)"],
                ["الإيجار والخدمات", "1500", "1500", "=B4-C4", f"={fn_round}(C4/B4*100, 1)"],
                ["التسويق والإعلان", "800", "920", "=B5-C5", f"={fn_round}(C5/B5*100, 1)"],
                ["الإجمالي", f"={fn_sum}(B3:B5)", f"={fn_sum}(C3:C5)", f"={fn_sum}(D3:D5)", ""],
            ]
            if ar else
            [
                ["Payroll & Salaries", "5000", "4850", "=B3-C3", f"={fn_round}(C3/B3*100, 1)"],
                ["Rent & Utilities", "1500", "1500", "=B4-C4", f"={fn_round}(C4/B4*100, 1)"],
                ["Marketing & Ads", "800", "920", "=B5-C5", f"={fn_round}(C5/B5*100, 1)"],
                ["Total", f"={fn_sum}(B3:B5)", f"={fn_sum}(C3:C5)", f"={fn_sum}(D3:D5)", ""],
            ]
        )
        hdr_bg, odd_bg, brd = "#78350F", "#FFFBEB", "#D97706"

    cols_cnt = len(hdrs)
    needed_rows = 2 + len(rows)
    if t.rowCount() < needed_rows:
        t.setRowCount(needed_rows + 5)
    if t.columnCount() < cols_cnt:
        t.setColumnCount(cols_cnt)
        t.refresh_headers()

    debt_statuses = ["مدفوع", "جزئي", "غير مدفوع"] if ar else ["Paid", "Partial", "Unpaid"]

    editor._updating = True
    try:
        t.setSpan(0, 0, 1, cols_cnt)
        t_it = QTableWidgetItem(title)
        t_it.setBackground(QColor("#0F172A"))
        t_it.setForeground(QColor("#F3D26B"))
        t_it.setFont(QFont("Tahoma", 13, QFont.Weight.Bold))
        t_it.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
        t.setItem(0, 0, t_it)
        t.setRowHeight(0, 38)

        for c, h in enumerate(hdrs):
            it = QTableWidgetItem(h)
            it.setBackground(QColor(hdr_bg))
            it.setForeground(QColor("#FFFFFF"))
            it.setFont(QFont("Tahoma", 11, QFont.Weight.Bold))
            it.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
            it.setData(ROLE_BORDER, {"edges": ["top", "bottom", "left", "right"], "color": brd, "width": 1.4, "style": "solid"})
            t.setItem(1, c, it)

        for r_off, row_vals in enumerate(rows):
            r = 2 + r_off
            is_total = (r_off >= len(rows) - (3 if kind == "invoice" else 1))
            bg = QColor("#E2E8F0") if is_total else (QColor(odd_bg) if r_off % 2 == 0 else QColor("#FFFFFF"))
            for c, val in enumerate(row_vals):
                it = QTableWidgetItem(val)
                if val.startswith("="):
                    it.setData(ROLE_FORMULA, val)
                it.setBackground(bg)
                it.setForeground(QColor("#0F172A"))
                if val.startswith("=") or (val.replace(".", "", 1).replace("-", "", 1).isdigit() and c > 0):
                    it.setData(ROLE_NUMBER_FORMAT, {"kind": "thousands", "decimals": 2})
                if is_total:
                    f = it.font()
                    f.setBold(True)
                    it.setFont(f)
                it.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                it.setData(ROLE_BORDER, {"edges": ["top", "bottom", "left", "right"], "color": "#CBD5E1", "width": 1.0, "style": "solid"})
                if kind == "debts" and c == 6 and not is_total:
                    it.setData(ROLE_DROPDOWN, debt_statuses)
                t.setItem(r, c, it)

        t.recalculate_all()
        t.resizeColumnsToContents()
        for c in range(cols_cnt):
            t.setColumnWidth(c, max(115, t.columnWidth(c) + 22))
    finally:
        editor._updating = False

    editor._push_undo_snapshot(t, before)
    editor.is_modified = True


class TemplatesDialog(QDialog):
    def __init__(self, editor, parent=None):
        super().__init__(parent or editor)
        self.editor = editor
        ar = (editor.lang == "ar")
        self.setWindowTitle("📋 قوالب الأعمال الجاهزة" if ar else "📋 Ready Business Templates")
        self.setLayoutDirection(
            Qt.LayoutDirection.RightToLeft if is_rtl(editor.lang) else Qt.LayoutDirection.LeftToRight
        )
        self.setMinimumSize(430, 240)
        self.resize(450, 250)
        self.setStyleSheet(get_dialog_stylesheet(editor.theme))

        grid = QGridLayout(self)
        grid.setSpacing(10)
        items = [
            ("👥 كشف الرواتب والمكافآت" if ar else "👥 Payroll Sheet", "payroll"),
            ("📒 سجل حساب الديون" if ar else "📒 Debt Ledger", "debts"),
            ("🧾 فاتورة مبيعات ضريبية" if ar else "🧾 Sales Invoice", "invoice"),
            ("💰 الميزانية الشهرية" if ar else "💰 Monthly Budget", "budget"),
        ]
        for idx, (label, kind) in enumerate(items):
            b = QPushButton(label, self)
            b.setAutoDefault(False)
            b.setMinimumHeight(70)
            b.clicked.connect(lambda _c=False, k=kind: (apply_business_template(self.editor, k), self.accept()))
            grid.addWidget(b, idx // 2, idx % 2)


# ==============================================================================
# 6. الربط بالواجهة الجديدة ومحرك المعادلات والذكاء الاصطناعي
# ==============================================================================

def _insert_into_ribbon_page(editor, page_index: int, widget) -> bool:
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
    row_layout.insertWidget(max(0, row_layout.count() - 1), widget)
    return True


def _attach_to_instance(editor) -> None:
    editor._named_ranges = {}
    ar = (editor.lang == "ar")

    _sync_named_ranges_to_all_sheets(editor)

    # 1) الإكمال التلقائي للدوال مع دعم لوحة المفاتيح
    ac_popup = FormulaAutocompletePopup(editor)
    editor._formula_ac_popup = ac_popup
    editor.formula_input.installEventFilter(ac_popup)
    editor.formula_input.textEdited.connect(ac_popup.check_input)
    editor.formula_input.returnPressed.connect(ac_popup.hide)
    editor.formula_input.editingFinished.connect(
        lambda: QTimer.singleShot(150, lambda: ac_popup.hide() if not ac_popup.underMouse() else None)
    )

    # 2) شريط المؤشرات الحية (KPI) فوق مساحة الجدول في الواجهة الجديدة
    kpi_bar = KPISummaryBar(editor, editor)
    editor.kpi_bar = kpi_bar
    try:
        main_panel = editor.main_splitter.widget(0)
        if main_panel is not None and main_panel.layout() is not None:
            main_panel.layout().insertWidget(max(0, main_panel.layout().count() - 1), kpi_bar)
    except Exception:
        pass

    # 3) أزرار الشريط المحدّث (إدراج + الصيغ + البحث الشامل)
    b_tpl = editor._make_raw_btn(
        "📋 قوالب جاهزة" if ar else "📋 Templates",
        "table_style",
        lambda: TemplatesDialog(editor, editor).exec(),
    )
    b_nr = editor._make_raw_btn(
        "🏷️ نطاق مسمى" if ar else "🏷️ Named Range",
        "link",
        lambda: NamedRangesDialog(editor, editor).exec(),
    )
    b_kpi = editor._make_raw_btn(
        "📈 شريط المؤشرات" if ar else "📈 KPI Bar",
        "stats",
        lambda chk: (kpi_bar.setVisible(chk), kpi_bar.refresh_kpis() if chk else None),
        checkable=True,
    )

    editor._prod_btns = (b_tpl, b_nr, b_kpi)

    _insert_into_ribbon_page(editor, 1, editor._wrap_group([b_tpl], "قوالب" if ar else "Templates"))
    _insert_into_ribbon_page(editor, 4, editor._wrap_group([b_nr, b_kpi], "الأسماء والمؤشرات" if ar else "Names & KPI"))

    if hasattr(editor, "_command_registry"):
        editor._command_registry.extend([
            ("قوالب جاهزة templates", b_tpl.click),
            ("نطاق مسمى named range", b_nr.click),
            ("شريط المؤشرات kpi bar", b_kpi.click),
        ])

    # 4) مؤقت الحفظ التلقائي كل 45 ثانية + فحص الاستعادة عند البدء
    autosave_timer = QTimer(editor)
    editor._autosave_label = QLabel("نسخة الاسترداد: انتظار التعديلات", editor)
    if hasattr(editor, "statusBar"):
        editor.statusBar().addPermanentWidget(editor._autosave_label)
    autosave_timer.timeout.connect(lambda: _safe_autosave(editor))
    autosave_timer.start(15000)
    editor._autosave_timer = autosave_timer
    QTimer.singleShot(450, editor, lambda: _check_and_offer_recovery(editor))


def _ai_define_named_range(ed, act: dict) -> None:
    name = str(act.get("name", "")).strip()
    ref = str(act.get("range", "")).strip().upper()
    ok, _err = _validate_named_range(name, ref, getattr(ed, "lang", "ar"))
    if not ok:
        return
    if not hasattr(ed, "_named_ranges"):
        ed._named_ranges = {}
    ed._named_ranges[name] = ref
    ed.is_modified = True
    _sync_named_ranges_to_all_sheets(ed)
    ed._recalculate_all_sheets()


def enable_pro_productivity(editor_cls) -> None:
    """تفعيل جميع ميزات الإنتاجية بسطرين فقط في آخر excel_editor.py."""
    if getattr(editor_cls, "_pro_prod_attached", False):
        return
    editor_cls._pro_prod_attached = True

    try:
        from ai_bridge import register_ai_tool
        register_ai_tool(
            "create_template",
            "إنشاء قالب جدول أعمال احترافي جاهز بالمعادلات والتنسيق",
            {"name": "payroll | debts | invoice | budget"},
            lambda ed, act: apply_business_template(ed, str(act.get("name", "payroll")).strip().lower()),
        )
        register_ai_tool(
            "define_named_range",
            "تعريف نطاق مسمى لاستخدامه في المعادلات",
            {"name": "اسم النطاق", "range": "C2:C20"},
            _ai_define_named_range,
        )
    except ImportError:
        pass

    orig_init = editor_cls.__init__
    orig_add_sheet = editor_cls.add_new_sheet
    orig_item_ch = editor_cls._on_item_changed
    orig_set_val = editor_cls._set_cell_value
    orig_restore = editor_cls._restore_table_state
    orig_sheet_ch = editor_cls._on_sheet_changed
    orig_settings = editor_cls._on_settings_updated
    orig_close = editor_cls.closeEvent

    def wrapped_init(self, *args, **kwargs):
        self._autosave_path = AUTOSAVE_FILE.replace(".json", "-" + uuid.uuid4().hex + ".json")
        orig_init(self, *args, **kwargs)
        _attach_to_instance(self)

    def wrapped_add_sheet(self, name: str | None = None):
        t = orig_add_sheet(self, name)
        if hasattr(self, "_named_ranges") and hasattr(t, "formula_engine"):
            t.formula_engine.set_named_ranges(self._named_ranges)
        return t

    def wrapped_item_ch(self, table, item):
        orig_item_ch(self, table, item)
        if hasattr(self, "kpi_bar"):
            self.kpi_bar.schedule_refresh()

    def wrapped_set_val(self, table, row: int, col: int, text: str, record_undo: bool = True, recalc: bool = True):
        orig_set_val(self, table, row, col, text, record_undo=record_undo, recalc=recalc)
        if hasattr(self, "kpi_bar"):
            self.kpi_bar.schedule_refresh()

    def wrapped_restore(self, t, state: dict):
        orig_restore(self, t, state)
        if hasattr(self, "kpi_bar"):
            self.kpi_bar.schedule_refresh()

    def wrapped_sheet_ch(self):
        orig_sheet_ch(self)
        if hasattr(self, "kpi_bar"):
            self.kpi_bar.schedule_refresh()

    def wrapped_settings(self, new_settings: dict):
        orig_settings(self, new_settings)
        if hasattr(self, "_formula_ac_popup"):
            self._formula_ac_popup.apply_theme(self.theme)
        if hasattr(self, "kpi_bar"):
            self.kpi_bar.apply_theme(self.theme)
            self.kpi_bar.refresh_kpis()
        if hasattr(self, "_prod_btns"):
            ar = (self.lang == "ar")
            b_tpl, b_nr, b_kpi = self._prod_btns
            b_tpl.setText("📋 قوالب جاهزة" if ar else "📋 Templates")
            b_nr.setText("🏷️ نطاق مسمى" if ar else "🏷️ Named Range")
            b_kpi.setText("📈 شريط المؤشرات" if ar else "📈 KPI Bar")

    def wrapped_close(self, event):
        orig_close(self, event)
        if event.isAccepted():
            if hasattr(self, "_autosave_timer"):
                self._autosave_timer.stop()
            path = getattr(self, "_autosave_path", AUTOSAVE_FILE)
            future = getattr(self, "_autosave_future", None)
            if future is not None and not future.done():
                def cleanup(_future):
                    _clear_autosave_file(path)
                future.add_done_callback(cleanup)
            else:
                _clear_autosave_file(path)

    editor_cls.__init__ = wrapped_init
    editor_cls.add_new_sheet = wrapped_add_sheet
    editor_cls._on_item_changed = wrapped_item_ch
    editor_cls._set_cell_value = wrapped_set_val
    editor_cls._restore_table_state = wrapped_restore
    editor_cls._on_sheet_changed = wrapped_sheet_ch
    editor_cls._on_settings_updated = wrapped_settings
    editor_cls.closeEvent = wrapped_close