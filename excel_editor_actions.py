"""
excel_editor_actions.py
أوامر التحرير والتنسيق لـ ExcelWorkbookWindow (ExcelActionsMixin):
- التراجع السريع الجزئي (Delta Undo) + اللقطات الهيكلية (شاملة عرض الأعمدة وارتفاع الصفوف).
- التعبئة التلقائية ومقبض السحب (Fill Handle) مع إزاحة مراجع المعادلات نسبياً بأمان.
- الجمع التلقائي (Alt+=)، الخطوط، الألوان، التدرج، الحدود، وأنماط الجداول، وقوالب النسق (Themes).
- تجميد الصف/العمود/الأجزاء، الهوامش، الفواصل، طباعة العناوين، الملاءمة، لقطة الشاشة، والوظائف الإضافية.
- الفرز الذكي، الحماية، الحفظ/الفتح، والطباعة بالهوامش الحقيقية.
"""

import datetime
import copy
import hashlib
import math
import os
import re

from PySide6.QtCore import QDateTime, QEvent, QMarginsF, QPoint, QRect, QTimer, Qt
from PySide6.QtGui import (
    QBrush,
    QColor,
    QFont,
    QGradient,
    QKeySequence,
    QLinearGradient,
    QPageLayout,
    QPageSize,
    QShortcut,
)
from PySide6.QtWidgets import (
    QAbstractItemView,
    QApplication,
    QDialog,
    QHBoxLayout,
    QFileDialog,
    QInputDialog,
    QLabel,
    QLineEdit,
    QListWidget,
    QMenu,
    QMessageBox,
    QPushButton,
    QTableWidgetItem,
    QTableWidgetSelectionRange,
    QVBoxLayout,
    QWidget,
)

from excel_features import (
    ROLE_BORDER,
    ROLE_COMMENT,
    ROLE_DROPDOWN,
    ROLE_FORMULA,
    ROLE_NUMBER_FORMAT,
    ROLE_HYPERLINK,
    BackgroundEditorOverlay,
    BordersDialog,
    ConditionalFormatDialog,
    ExcelColorPopup,
    FindReplaceDialog,
    FloatingImageWidget,
    GradientFillDialog,
    TableStylesGalleryDialog,
    open_movable_color_dialog,
)
from excel_sheet_widget import (
    HAS_OPENPYXL,
    build_sheet_html_doc,
    get_table_margins_mm,
    open_workbook_from_path,
    save_workbook_to_path,
)
from formulas_engine import col_index_to_letter, letter_to_col_index
from i18n import is_rtl, tr
from theme_icons import (
    OFFICE_COLOR_THEMES,
    get_base_dir,
    get_dialog_stylesheet,
    save_app_settings,
)

try:
    from PySide6.QtPrintSupport import QPrintDialog, QPrintPreviewDialog, QPrinter
    HAS_PRINTER = True
except ImportError:
    HAS_PRINTER = False


_SHIFT_REF_RE = re.compile(r"(?<![A-Za-z0-9_])(\$?)([A-Za-z]{1,3})(\$?)(\d+)(?![A-Za-z0-9_(!])")


def _shift_formula_refs(formula: str, d_row: int, d_col: int) -> str:
    """إزاحة مراجع الخلايا نسبياً عند السحب بمقبض التعبئة مع احترام علامة $ وأسماء الأوراق."""
    if not formula.startswith("=") or (d_row == 0 and d_col == 0):
        return formula
    parts = re.split(r'("[^"]*"|\'[^\']*\')', formula)
    for idx in range(0, len(parts), 2):
        def _repl(m: re.Match) -> str:
            c_lock, col_str, r_lock, row_str = m.group(1), m.group(2), m.group(3), m.group(4)
            c_idx = letter_to_col_index(col_str)
            r_idx = int(row_str) - 1
            if not c_lock:
                c_idx += d_col
            if not r_lock:
                r_idx += d_row
            if c_idx < 0 or r_idx < 0 or c_idx >= 16384 or r_idx >= 1048576:
                return "#REF!"
            return f"{c_lock}{col_index_to_letter(c_idx)}{r_lock}{r_idx + 1}"
        parts[idx] = _SHIFT_REF_RE.sub(_repl, parts[idx])
    return "".join(parts)


def _parse_clean_float(text: str) -> float | None:
    raw = str(text or "").strip()
    is_percent = raw.endswith("%")
    s = raw
    for tok in (",", "ر.س", "SAR", "USD", "$", "%", "€", "£"):
        s = s.replace(tok, "")
    s = s.strip()
    if not s:
        return None
    try:
        v = float(s)
        if not math.isfinite(v):
            return None
        return v / 100.0 if is_percent else v
    except ValueError:
        return None


def _shift_structural_reference(ref, owner_name, target_name, axis, position, deleting):
    """Rewrite one A1 operand after insertion/deletion, including absolute refs."""
    sheet, separator, address = ref.rpartition('!')
    if separator:
        decoded = sheet[1:-1].replace("''", "'") if sheet.startswith("'") and sheet.endswith("'") else sheet
        if decoded.casefold() != target_name.casefold():return ref
        prefix = sheet + '!'
    else:
        if owner_name.casefold() != target_name.casefold():return ref
        address = ref;prefix = ''
    parts = address.split(':')
    if len(parts) not in (1, 2):return ref
    parsed = [re.fullmatch(r'(\$?)([A-Za-z]{1,3})(\$?)([1-9][0-9]*)', part) for part in parts]
    if any(match is None for match in parsed):return ref
    values = [int(match.group(4))-1 if axis == 'row' else letter_to_col_index(match.group(2)) for match in parsed]
    if len(values) == 1:
        value = values[0]
        if deleting and value == position:return '#REF!'
        values = [value-1 if deleting and value > position else value+1 if not deleting and value >= position else value]
    else:
        forward = values[0] <= values[1];lo, hi = sorted(values)
        if deleting:
            if lo == hi == position:return '#REF!'
            lo -= int(lo > position);hi -= int(hi >= position)
        else:
            lo += int(lo >= position);hi += int(hi >= position)
        values = [lo, hi] if forward else [hi, lo]
    rebuilt = []
    for match, value in zip(parsed, values):
        if value < 0 or value >= (1048576 if axis == 'row' else 16384):return '#REF!'
        col = match.group(2) if axis == 'row' else col_index_to_letter(value)
        row = str(value+1) if axis == 'row' else match.group(4)
        rebuilt.append(match.group(1)+col+match.group(3)+row)
    return prefix + ':'.join(rebuilt)


def _rewrite_structural_formula(formula, owner_name, target_name, axis, position, deleting):
    from openpyxl.formula import Tokenizer
    if not formula.startswith('='):return formula
    tokens = Tokenizer(formula).items
    for token in tokens:
        if token.type == 'OPERAND' and token.subtype == 'RANGE':
            token.value = _shift_structural_reference(token.value,owner_name,target_name,axis,position,deleting)
    return '=' + ''.join(token.value for token in tokens)


def _clone_trash_entries(entries):
    result = []
    for entry in entries:
        copied = dict(entry)
        if entry.get('item') is not None:
            copied['item'] = entry['item'].clone()
        if 'items' in entry:
            copied['items'] = [item.clone() if item is not None else None for item in entry['items']]
        if 'spans' in entry:
            copied['spans'] = list(entry['spans'])
        result.append(copied)
    return result


class ExcelActionsMixin:
    """مجموعة دوال التنسيق والاختصارات والعمليات لـ ExcelWorkbookWindow."""

    def _notify_state_changed(self) -> None:
        if hasattr(self, "_refresh_contextual_states"):
            self._refresh_contextual_states()

    def _record_macro_action(self, method_name: str, **kwargs) -> None:
        rec = getattr(self, "_macro_recorder", None)
        if rec and getattr(rec, "is_recording", False):
            rec.record_step(method_name, kwargs)

    # ==========================================================================
    # لقطات التراجع (Delta Undo السريع + Snapshot للعمليات الهيكلية)
    # ==========================================================================

    def _capture_table_state(self, t) -> dict:
        cells = []
        for r in range(t.rowCount()):
            for c in range(t.columnCount()):
                it = t.item(r, c)
                rsp, csp = t.rowSpan(r, c), t.columnSpan(r, c)
                if it is not None or rsp > 1 or csp > 1:
                    cells.append((r, c, it.clone() if it is not None else None, rsp, csp))
        return {
            "background": {"path": t.bg_path, "rect": QRect(t.bg_rect) if t.bg_rect is not None else None,
                           "angle": t.bg_angle, "opacity": t.bg_opacity,
                           "fit": getattr(t, "bg_fit", "contain"), "crop": getattr(t, "bg_crop", None)},
            "floating_images": [{"path": w.image_path, "geometry": QRect(w.geometry()),
                                 "opacity": w.opacity_val, "angle": getattr(w, "angle", 0),
                                 "pixmap": w.orig_pixmap.copy()} for w in t.viewport().findChildren(FloatingImageWidget)],
            "word_wrap": t.wordWrap(),
            "number_column_formats": copy.deepcopy(getattr(t, "_number_column_formats", {})),
            "tool_state": {name: copy.deepcopy(getattr(t, name, default)) for name, default in (("_validation_rules", {}), ("_adv_filter_hidden", set()), ("_row_groups", []), ("_scenarios", []))},
            "cell_trash": _clone_trash_entries(getattr(t, "_cell_trash", [])),
            "hidden_rows": [t.isRowHidden(r) for r in range(t.rowCount())],
            "hidden_cols": [t.isColumnHidden(c) for c in range(t.columnCount())],
            "rows": t.rowCount(),
            "cols": t.columnCount(),
            "cells": cells,
            "cond_rules": [dict(rule) for rule in getattr(t, "cond_rules", [])],
            "col_widths": [t.columnWidth(c) for c in range(t.columnCount())],
            "row_heights": [t.rowHeight(r) for r in range(t.rowCount())],
            "base_col_widths": dict(getattr(t, "_base_col_widths", {})),
            "base_row_heights": dict(getattr(t, "_base_row_heights", {})),
        }

    def _restore_table_state(self, t, state: dict) -> None:
        previous_updating = self._updating
        self._updating = True
        signals = t.blockSignals(True)
        updates = t.updatesEnabled()
        t.setUpdatesEnabled(False)
        try:
            t.clearContents()
            t.clearSpans()
            if t.rowCount() != state["rows"]:
                t.setRowCount(state["rows"])
            if t.columnCount() != state["cols"]:
                t.setColumnCount(state["cols"])
                t.refresh_headers()
            t.cond_rules = [dict(rule) for rule in state.get("cond_rules", [])]
            span_cells = set()
            for r, c, it, rsp, csp in state["cells"]:
                if it is not None:
                    t.setItem(r, c, it.clone())
                if (rsp > 1 or csp > 1) and (r, c) not in span_cells:
                    t.setSpan(r, c, rsp, csp)
                    span_cells.update((rr, cc) for rr in range(r, r+rsp) for cc in range(c, c+csp))
            if "base_col_widths" in state:
                t._base_col_widths = dict(state["base_col_widths"])
            if "base_row_heights" in state:
                t._base_row_heights = dict(state["base_row_heights"])
            for c, w in enumerate(state.get("col_widths", [])[:t.columnCount()]):
                t.setColumnWidth(c, w)
            for r, h in enumerate(state.get("row_heights", [])[:t.rowCount()]):
                t.setRowHeight(r, h)
            for r,hidden in enumerate(state.get("hidden_rows",[])[:t.rowCount()]):t.setRowHidden(r,hidden)
            for c,hidden in enumerate(state.get("hidden_cols",[])[:t.columnCount()]):t.setColumnHidden(c,hidden)
            for name, value in state.get("tool_state", {}).items():
                setattr(t, name, copy.deepcopy(value))
            if "cell_trash" in state:
                t._cell_trash = _clone_trash_entries(state["cell_trash"])
            t.setWordWrap(state.get("word_wrap", t.wordWrap()))
            t._number_column_formats = copy.deepcopy(state.get("number_column_formats", {}))
            bg = state.get("background")
            if bg is not None:
                t.set_background_commit(bg["path"], bg["rect"], bg["angle"], bg["opacity"])
                t.bg_fit, t.bg_crop = bg.get("fit", "contain"), bg.get("crop")
            if "floating_images" in state:
                for widget in t.viewport().findChildren(FloatingImageWidget):
                    widget.hide()
                    widget.setParent(None)
                    widget.deleteLater()
                for image in state["floating_images"]:
                    widget = FloatingImageWidget(image["path"], t.viewport())
                    widget.orig_pixmap = image["pixmap"].copy()
                    widget.setGeometry(image["geometry"])
                    widget.opacity_val = image["opacity"]
                    widget.angle = image["angle"]
                    widget.show()
        finally:
            t.blockSignals(signals)
            t.setUpdatesEnabled(updates)
            self._updating = previous_updating
        t.recalculate_all()
        t.refresh_duplicates_cache()
        t.viewport().update()
        self.is_modified = True
        self._notify_state_changed()

    def _push_undo_snapshot(self, t, before_state: dict) -> None:
        after_state = self._capture_table_state(t)
        t.undo_stack.append({"type": "snapshot", "before": before_state, "after": after_state})
        if len(t.undo_stack) > 80:
            t.undo_stack.pop(0)
        t.redo_stack.clear()
        self._notify_state_changed()

    def _push_delta_undo(self, t, changes: list[tuple[int, int, str, str]]) -> None:
        if not changes:
            return
        t.undo_stack.append({"type": "delta", "changes": changes})
        if len(t.undo_stack) > 80:
            t.undo_stack.pop(0)
        t.redo_stack.clear()
        self._notify_state_changed()

    # ==========================================================================
    # تحريك الجدول (F8) + اختصار Ctrl+528 + التعديل المباشر للخلفية
    # ==========================================================================

    def _set_table_move_mode(self, enabled: bool) -> None:
        self._table_move_mode = enabled
        self._moving_table = False
        self._resizing_table = False
        if enabled:
            self.move_bar.show()
            self.move_bar.raise_()
            self.sheet_card.setStyleSheet("QFrame#SheetCard { border: 2.5px dashed #00E5FF; border-radius: 10px; }")
            self.sheet_card.setCursor(Qt.CursorShape.OpenHandCursor)
        else:
            self.move_bar.hide()
            self.sheet_card.setStyleSheet("")
            self.sheet_card.unsetCursor()
            self._apply_theme(self.theme)

    def _toggle_table_move_mode(self) -> None:
        self._set_table_move_mode(not self._table_move_mode)

    def eventFilter(self, obj, event) -> bool:
        if event.type() == QEvent.Type.MouseButtonPress and getattr(self, "_formula_edit_target", None) is not None:
            t = self.current_table() if hasattr(self, "sheets_tabs") else None
            views = [t] if t is not None else []
            if t is not None:
                views += [getattr(t, name, None) for name in ("_frozen_overlay", "_frozen_col_overlay", "_frozen_corner_overlay")]
            for view in views:
                if view is not None and obj is view.viewport():
                    pos = event.position().toPoint()
                    row, col = view.rowAt(pos.y()), view.columnAt(pos.x())
                    if row >= 0 and col >= 0 and self._insert_formula_reference(t, row, col):
                        return True
        if obj is getattr(self, "sheet_workspace", None) and event.type() == QEvent.Type.Resize:
            if not self._table_custom_pos:
                self.sheet_card.setGeometry(0, 0, self.sheet_workspace.width(), self.sheet_workspace.height())
            return False

        if event.type() == QEvent.Type.KeyPress and self.isActiveWindow():
            k = event.key()
            mods = QApplication.keyboardModifiers()

            if mods & Qt.KeyboardModifier.ControlModifier:
                txt = event.text()
                if txt in ("5", "2", "8"):
                    self._ctrl_seq_buf = (self._ctrl_seq_buf + txt)[-3:]
                    if self._ctrl_seq_buf == "528":
                        self._ctrl_seq_buf = ""
                        QTimer.singleShot(0, self.open_custom_functions_dialog)
                        return True
                elif k not in (Qt.Key.Key_Control, Qt.Key.Key_Shift):
                    self._ctrl_seq_buf = ""
            else:
                self._ctrl_seq_buf = ""

            if k in (Qt.Key.Key_Return, Qt.Key.Key_Enter):
                if self._table_move_mode:
                    self._set_table_move_mode(False)
                    return True
                if self._bg_overlay is not None:
                    self._commit_bg_overlay()
                    return True

        elif event.type() == QEvent.Type.KeyRelease and event.key() == Qt.Key.Key_Control:
            self._ctrl_seq_buf = ""

        t = self.current_table() if hasattr(self, "sheets_tabs") else None
        if self._table_move_mode and t is not None and obj in (self.sheet_card, t.viewport()):
            if event.type() == QEvent.Type.MouseButtonPress and event.button() == Qt.MouseButton.LeftButton:
                gpos = event.globalPosition().toPoint()
                local_card = self.sheet_card.mapFromGlobal(gpos)
                self._move_start_global = gpos
                self._move_start_geo = self.sheet_card.geometry()
                near_br = (abs(local_card.x() - self.sheet_card.width()) <= 18 or local_card.x() <= 18) and abs(local_card.y() - self.sheet_card.height()) <= 18
                self._resizing_table = near_br
                self._moving_table = not near_br
                self.sheet_card.setCursor(Qt.CursorShape.SizeFDiagCursor if near_br else Qt.CursorShape.ClosedHandCursor)
                return True

            if event.type() == QEvent.Type.MouseMove and (self._moving_table or self._resizing_table):
                delta = event.globalPosition().toPoint() - self._move_start_global
                if self._resizing_table:
                    nw = max(320, self._move_start_geo.width() + delta.x())
                    nh = max(240, self._move_start_geo.height() + delta.y())
                    self.sheet_card.resize(nw, nh)
                else:
                    nx = max(-200, min(self._move_start_geo.x() + delta.x(), max(0, self.sheet_workspace.width() - 200)))
                    ny = max(-100, min(self._move_start_geo.y() + delta.y(), max(0, self.sheet_workspace.height() - 160)))
                    self.sheet_card.move(nx, ny)
                self._table_custom_pos = True
                return True

            if event.type() == QEvent.Type.MouseButtonRelease and (self._moving_table or self._resizing_table):
                self._moving_table = False
                self._resizing_table = False
                self.sheet_card.setCursor(Qt.CursorShape.OpenHandCursor)
                return True

        return super().eventFilter(obj, event)

    def reset_table_card_position(self) -> None:
        self._table_custom_pos = False
        self._set_table_move_mode(False)
        self.sheet_card.setGeometry(0, 0, self.sheet_workspace.width(), self.sheet_workspace.height())

    def start_background_edit_mode(self) -> None:
        t = self.current_table()
        if not t:
            return
        path = t.bg_path
        if not path or not os.path.exists(path):
            path, _ = QFileDialog.getOpenFileName(self, tr("sheet_bg", self.lang), "", "Images (*.png *.jpg *.jpeg *.bmp *.webp)")
            if not path:
                return

        if self._bg_overlay:
            self._bg_overlay.deleteLater()

        t.bg_pixmap = None
        t.viewport().update()

        self._bg_overlay = BackgroundEditorOverlay(path, t.viewport(), opacity=t.bg_opacity, angle=t.bg_angle, lang=self.lang)
        if t.bg_rect:
            self._bg_overlay.setGeometry(
                t.bg_rect.x() - 12, t.bg_rect.y() - 28,
                t.bg_rect.width() + 24, t.bg_rect.height() + 40
            )
        else:
            vp = t.viewport()
            self._bg_overlay.setGeometry(max(30, vp.width() // 4), max(30, vp.height() // 4), 340, 260)

        self.sl_bg_op.setValue(int(round(t.bg_opacity * 100)))
        self._bg_bar.show()
        self._bg_bar.raise_()

    def _on_bg_slider_changed(self, val: int) -> None:
        if self._bg_overlay:
            self._bg_overlay.opacity_val = val / 100.0
            self._bg_overlay.update()

    def _commit_bg_overlay(self) -> None:
        if not self._bg_overlay:
            return
        t = self.current_table()
        if t:
            t.set_background_commit(
                self._bg_overlay.image_path,
                self._bg_overlay.get_viewport_img_rect(),
                self._bg_overlay.angle,
                self._bg_overlay.opacity_val,
            )
            self.is_modified = True
            self._notify_state_changed()
        self._bg_overlay.deleteLater()
        self._bg_overlay = None
        self._bg_bar.hide()

    def _remove_bg_overlay(self) -> None:
        if self._bg_overlay:
            self._bg_overlay.deleteLater()
            self._bg_overlay = None
        t = self.current_table()
        if t:
            t.set_background_commit(None, None, 0.0, 0.25)
            self.is_modified = True
            self._notify_state_changed()
        self._bg_bar.hide()

    # ==========================================================================
    # النسق (Themes)، لقطة الشاشة، والوظائف الإضافية (Add-ins)
    # ==========================================================================

    def open_themes_menu(self) -> None:
        ar = (self.lang == "ar")
        menu = QMenu(self)
        cur_k = self.settings.get("office_theme", "excel_emerald")
        act_map = {}
        for key, spec in OFFICE_COLOR_THEMES.items():
            title = spec["name_ar"] if ar else spec["name_en"]
            prefix = "✓ " if key == cur_k else "   "
            act_map[menu.addAction(f"{prefix}{title}")] = key

        chosen = menu.exec(self.cursor().pos())
        if chosen in act_map:
            t_key = act_map[chosen]
            self.settings["office_theme"] = t_key
            save_app_settings(self.settings)
            self._apply_theme(self.theme)
            spec = OFFICE_COLOR_THEMES[t_key]
            t = self.current_table()
            if t:
                t.setFont(QFont(spec["font"], t.base_font_size))
                t.viewport().update()

    def insert_screen_capture(self) -> None:
        t = self.current_table()
        if not t:
            return
        out_dir = os.path.join(get_base_dir(), "generated_images")
        os.makedirs(out_dir, exist_ok=True)
        out_path = os.path.join(out_dir, f"screen_{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}.png")

        was_maximized = self.isMaximized()
        self.showMinimized()

        def _grab():
            screen = QApplication.primaryScreen()
            if screen is not None:
                screen.grabWindow(0).save(out_path, "PNG")
            if was_maximized:
                self.showMaximized()
            else:
                self.showNormal()
            self.raise_()
            self.activateWindow()
            if os.path.exists(out_path):
                w = FloatingImageWidget(out_path, t.viewport())
                w.move(max(20, (t.viewport().width() - w.width()) // 2), max(20, (t.viewport().height() - w.height()) // 2))
                self.is_modified = True
                self._notify_state_changed()

        QTimer.singleShot(280, _grab)

    def open_addins_manager(self):
        AddinsManagerDialog(self).exec()

    # ==========================================================================
    # الهوامش، الفواصل، طباعة العناوين، والملاءمة (Scale to Fit)
    # ==========================================================================

    def open_margins_menu(self) -> None:
        t = self.current_table()
        if not t:
            return
        ar = (self.lang == "ar")
        cur = getattr(t, "print_margins_preset", "normal")
        menu = QMenu(self)
        opts = [
            ("normal", "عادية (Normal - 16mm)" if ar else "Normal (16mm)"),
            ("wide", "عريضة (Wide - 25mm)" if ar else "Wide (25mm)"),
            ("narrow", "ضيقة (Narrow - 8mm)" if ar else "Narrow (8mm)"),
        ]
        act_map = {}
        for k, lbl in opts:
            act_map[menu.addAction(f"{'✓ ' if cur == k else '   '}{lbl}")] = k
        chosen = menu.exec(self.cursor().pos())
        if chosen in act_map:
            t.print_margins_preset = act_map[chosen]
            self.is_modified = True
            self._notify_state_changed()

    def open_breaks_menu(self) -> None:
        t = self.current_table()
        if not t:
            return
        ar = (self.lang == "ar")
        r, c = max(0, t.currentRow()), max(0, t.currentColumn())
        menu = QMenu(self)
        a_ins_r = menu.addAction("➕ إدراج فاصل صفحة أفقي هنا" if ar else "➕ Insert Horizontal Break")
        a_ins_c = menu.addAction("➕ إدراج فاصل صفحة عمودي هنا" if ar else "➕ Insert Vertical Break")
        a_rem = menu.addAction("➖ إزالة الفاصل عند الخلية الحالية" if ar else "➖ Remove Break Here")
        menu.addSeparator()
        a_rst = menu.addAction("↺ إعادة تعيين كل الفواصل" if ar else "↺ Reset All Page Breaks")
        chosen = menu.exec(self.cursor().pos())
        if chosen == a_ins_r and r > 0:
            t.manual_row_breaks.add(r)
        elif chosen == a_ins_c and c > 0:
            t.manual_col_breaks.add(c)
        elif chosen == a_rem:
            t.manual_row_breaks.discard(r)
            t.manual_col_breaks.discard(c)
        elif chosen == a_rst:
            t.manual_row_breaks.clear()
            t.manual_col_breaks.clear()
        else:
            return
        t.viewport().update()
        self.is_modified = True
        self._notify_state_changed()

    def configure_print_titles(self) -> None:
        t = self.current_table()
        if not t:
            return
        ar = (self.lang == "ar")
        val, ok = QInputDialog.getInt(
            self,
            "📑 طباعة العناوين المتكررة" if ar else "📑 Print Titles",
            "عدد صفوف العناوين العلوية المراد تكرارها في كل صفحة مطبوعة (0 للإلغاء):"
            if ar else "Number of top header rows to repeat on each printed page (0 to disable):",
            value=int(getattr(t, "print_titles_rows", 0)),
            min=0,
            max=10,
        )
        if ok:
            t.print_titles_rows = val
            self.is_modified = True
            self._notify_state_changed()

    def open_scale_to_fit_menu(self) -> None:
        t = self.current_table()
        if not t:
            return
        ar = (self.lang == "ar")
        menu = QMenu(self)
        fw = int(getattr(t, "print_fit_width", 0))
        sp = int(getattr(t, "print_scale_percent", 100))

        a_w_auto = menu.addAction(f"{'✓ ' if fw == 0 else '   '}" + ("العرض: تلقائي" if ar else "Width: Automatic"))
        a_w_1 = menu.addAction(f"{'✓ ' if fw == 1 else '   '}" + ("العرض: احتواء في 1 صفحة" if ar else "Width: Fit to 1 Page"))
        menu.addSeparator()
        pct_map = {}
        for p_val in (100, 85, 75, 60):
            pct_map[menu.addAction(f"{'✓ ' if sp == p_val else '   '}" + (f"حجم الطباعة: {p_val}%" if ar else f"Scale: {p_val}%"))] = p_val

        chosen = menu.exec(self.cursor().pos())
        if chosen == a_w_auto:
            t.print_fit_width = 0
        elif chosen == a_w_1:
            t.print_fit_width = 1
        elif chosen in pct_map:
            t.print_scale_percent = pct_map[chosen]
        else:
            return
        self.is_modified = True
        self._notify_state_changed()

    # ==========================================================================
    # الاختصارات، الجمع التلقائي، الخطوط، الألوان، الحدود، وأنماط الجداول
    # ==========================================================================

    def _focus_global_search(self) -> None:
        if hasattr(self, "global_search_box"):
            self.global_search_box.setFocus()
            self.global_search_box.selectAll()

    def _setup_shortcuts(self) -> None:
        shortcuts = [
            ("Ctrl+N", self.new_workbook),
            ("Ctrl+O", self.open_file),
            ("Ctrl+S", self.save_file),
            ("Ctrl+Shift+S", lambda: self.save_file(force_dialog=True)),
            ("Ctrl+P", self.print_or_pdf),
            ("Ctrl+Z", self.undo),
            ("Ctrl+Y", self.redo),
            ("Ctrl+X", self.cut_selection),
            ("Ctrl+C", self.copy_selection),
            ("Ctrl+V", self.paste_selection),
            ("Delete", self.clear_selection),
            ("Ctrl+B", self.toggle_bold),
            ("Ctrl+I", self.toggle_italic),
            ("Ctrl+U", self.toggle_underline),
            ("Ctrl+T", self.open_table_styles_gallery),
            ("Ctrl+M", self.toggle_merge_cells),
            ("Ctrl+D", self.autofill_selection),
            ("Ctrl+;", self.insert_today_date),
            ("Ctrl+F", self.open_find_replace),
            ("Ctrl+=", self.add_row),
            ("Ctrl+-", self.delete_selected_row),
            ("Alt+=", self.auto_sum_selection),
            ("Alt+Q", self._focus_global_search),
            ("F8", self._toggle_table_move_mode),
            ("F11", self.toggle_fullscreen),
        ]
        for seq, fn in shortcuts:
            QShortcut(QKeySequence(seq), self).activated.connect(fn)

    def auto_sum_selection(self) -> None:
        if not self._check_not_locked():
            return
        t = self.current_table()
        r, c = max(0, t.currentRow()), max(0, t.currentColumn())
        sum_fn = "جمع" if self.lang == "ar" else "SUM"

        top_r = r - 1
        while top_r >= 0:
            it = t.item(top_r, c)
            if it and _parse_clean_float(it.text()) is not None:
                top_r -= 1
            else:
                break
        if top_r < r - 1:
            col_l = col_index_to_letter(c)
            self._set_cell_value(t, r, c, f"={sum_fn}({col_l}{top_r + 2}:{col_l}{r})")
            return

        left_c = c - 1
        while left_c >= 0:
            it = t.item(r, left_c)
            if it and _parse_clean_float(it.text()) is not None:
                left_c -= 1
            else:
                break
        if left_c < c - 1:
            c1_l = col_index_to_letter(left_c + 1)
            c2_l = col_index_to_letter(c - 1)
            self._set_cell_value(t, r, c, f"={sum_fn}({c1_l}{r + 1}:{c2_l}{r + 1})")
            return

        self.formula_input.setText(f"={sum_fn}()")
        self._formula_text_edited(self.formula_input.text())
        self.formula_input.setFocus()
        self.formula_input.setCursorPosition(len(self.formula_input.text()) - 1)

    def _iter_selected_items_ensure(self) -> list[QTableWidgetItem]:
        t = self.current_table()
        if not t:
            return []
        ranges = t.selectedRanges()
        if not ranges and t.currentRow() >= 0 and t.currentColumn() >= 0:
            ranges = [QTableWidgetSelectionRange(t.currentRow(), t.currentColumn(), t.currentRow(), t.currentColumn())]
        items = []
        self._updating = True
        try:
            for rng in ranges:
                for r in range(rng.topRow(), rng.bottomRow() + 1):
                    for c in range(rng.leftColumn(), rng.rightColumn() + 1):
                        it = t.item(r, c)
                        if not it:
                            it = QTableWidgetItem("")
                            t.setItem(r, c, it)
                        items.append(it)
        finally:
            self._updating = False
        return items

    def _iter_existing_selected_items(self) -> list[QTableWidgetItem]:
        t = self.current_table()
        if not t:
            return []
        ranges = t.selectedRanges()
        if not ranges and t.currentRow() >= 0 and t.currentColumn() >= 0:
            ranges = [QTableWidgetSelectionRange(t.currentRow(), t.currentColumn(), t.currentRow(), t.currentColumn())]
        items = []
        for rng in ranges:
            for r in range(rng.topRow(), rng.bottomRow() + 1):
                for c in range(rng.leftColumn(), rng.rightColumn() + 1):
                    it = t.item(r, c)
                    if it is not None:
                        items.append(it)
        return items

    def _snapshot_fonts_for_preview(self) -> None:
        t = self.current_table()
        self._font_undo_before = self._capture_table_state(t) if t else None
        self._font_preview_snap = [(it, QFont(it.font())) for it in self._iter_selected_items_ensure()]

    def _apply_font_preview(self, family: str | None = None, size: int | None = None) -> None:
        if not self._font_preview_snap:
            return
        self._updating = True
        try:
            for it, orig_f in self._font_preview_snap:
                f = QFont(orig_f)
                if family:
                    f.setFamily(family)
                if size:
                    f.setPointSize(size)
                it.setFont(f)
        finally:
            self._updating = False

    def _revert_font_preview(self) -> None:
        if not self._font_preview_snap:
            self._font_undo_before = None
            return
        self._updating = True
        try:
            for it, orig_f in self._font_preview_snap:
                it.setFont(orig_f)
        finally:
            self._updating = False
        self._font_preview_snap = None
        self._font_undo_before = None

    def _commit_font_change(self, family: str | None = None, size: int | None = None) -> None:
        if not self._check_not_locked():
            self._revert_font_preview()
            return
        t = self.current_table()
        before = getattr(self, "_font_undo_before", None) or self._capture_table_state(t)
        self._updating = True
        try:
            items = [it for it, _ in self._font_preview_snap] if self._font_preview_snap else self._iter_selected_items_ensure()
            for it in items:
                f = QFont(it.font())
                if family:
                    f.setFamily(family)
                if size:
                    f.setPointSize(size)
                    if size >= 15:
                        t.setRowHeight(it.row(), max(t.rowHeight(it.row()), int((size * 1.9 + 10) * t.zoom_factor)))
                it.setFont(f)
        finally:
            self._updating = False
        self._font_preview_snap = None
        self._font_undo_before = None
        self._push_undo_snapshot(t, before)
        self.is_modified = True
        self._notify_state_changed()

    def step_font_size(self, delta: int) -> None:
        if not self._check_not_locked():
            return
        t = self.current_table()
        before = self._capture_table_state(t)
        self._updating = True
        try:
            for it in self._iter_selected_items_ensure():
                f = it.font()
                new_sz = max(7, min(72, (f.pointSize() if f.pointSize() > 0 else 11) + delta))
                f.setPointSize(new_sz)
                it.setFont(f)
                if new_sz >= 15:
                    t.setRowHeight(it.row(), max(t.rowHeight(it.row()), int((new_sz * 1.9 + 10) * t.zoom_factor)))
        finally:
            self._updating = False
        self._push_undo_snapshot(t, before)
        self.is_modified = True

    def toggle_bold(self) -> None:
        if not self._check_not_locked():
            return
        t = self.current_table()
        before = self._capture_table_state(t)
        items = self._iter_selected_items_ensure()
        if items:
            target = not items[0].font().bold()
            self._updating = True
            try:
                for it in items:
                    f = it.font()
                    f.setBold(target)
                    it.setFont(f)
            finally:
                self._updating = False
            if hasattr(self, "btn_bold"):
                self.btn_bold.setChecked(target)
            self._push_undo_snapshot(t, before)
            self.is_modified = True
            self._record_macro_action("toggle_bold")

    def toggle_italic(self) -> None:
        if not self._check_not_locked():
            return
        t = self.current_table()
        before = self._capture_table_state(t)
        items = self._iter_selected_items_ensure()
        if items:
            target = not items[0].font().italic()
            self._updating = True
            try:
                for it in items:
                    f = it.font()
                    f.setItalic(target)
                    it.setFont(f)
            finally:
                self._updating = False
            if hasattr(self, "btn_italic"):
                self.btn_italic.setChecked(target)
            self._push_undo_snapshot(t, before)
            self.is_modified = True
            self._record_macro_action("toggle_italic")

    def toggle_underline(self) -> None:
        if not self._check_not_locked():
            return
        t = self.current_table()
        before = self._capture_table_state(t)
        items = self._iter_selected_items_ensure()
        if items:
            target = not items[0].font().underline()
            self._updating = True
            try:
                for it in items:
                    f = it.font()
                    f.setUnderline(target)
                    it.setFont(f)
            finally:
                self._updating = False
            if hasattr(self, "btn_underline"):
                self.btn_underline.setChecked(target)
            self._push_undo_snapshot(t, before)
            self.is_modified = True

    def toggle_strike(self) -> None:
        if not self._check_not_locked():
            return
        t = self.current_table()
        before = self._capture_table_state(t)
        items = self._iter_selected_items_ensure()
        if items:
            target = not items[0].font().strikeOut()
            self._updating = True
            try:
                for it in items:
                    f = it.font()
                    f.setStrikeOut(target)
                    it.setFont(f)
            finally:
                self._updating = False
            if hasattr(self, "btn_strike"):
                self.btn_strike.setChecked(target)
            self._push_undo_snapshot(t, before)
            self.is_modified = True

    def _snapshot_colors_for_preview(self) -> None:
        t = self.current_table()
        self._color_undo_before = self._capture_table_state(t) if t else None
        self._color_preview_snap = [(it, QBrush(it.background()), QBrush(it.foreground())) for it in self._iter_selected_items_ensure()]

    def _apply_color_preview(self, color: QColor, is_bg: bool) -> None:
        if not self._color_preview_snap:
            return
        self._updating = True
        try:
            for it, _, _ in self._color_preview_snap:
                if is_bg:
                    it.setBackground(QColor(color))
                else:
                    it.setForeground(QColor(color))
        finally:
            self._updating = False

    def _revert_color_preview(self) -> None:
        if not self._color_preview_snap:
            self._color_undo_before = None
            return
        self._updating = True
        try:
            for it, obg, ofg in self._color_preview_snap:
                it.setBackground(obg)
                it.setForeground(ofg)
        finally:
            self._updating = False
        self._color_preview_snap = None
        self._color_undo_before = None

    def _commit_color_change(self, color: QColor | None, is_bg: bool) -> None:
        if not self._check_not_locked():
            self._revert_color_preview()
            return
        t = self.current_table()
        before = getattr(self, "_color_undo_before", None) or self._capture_table_state(t)
        self._updating = True
        try:
            items = [it for it, _, _ in self._color_preview_snap] if self._color_preview_snap else self._iter_selected_items_ensure()
            brush = QBrush(QColor(color)) if (color is not None and color.isValid()) else QBrush()
            for it in items:
                if is_bg:
                    it.setBackground(brush)
                else:
                    it.setForeground(brush)
        finally:
            self._updating = False
        self._color_preview_snap = None
        self._color_undo_before = None
        self._push_undo_snapshot(t, before)
        t.viewport().update()
        self.is_modified = True
        self._notify_state_changed()

    def _position_popup_near_button(self, popup: QWidget, anchor_btn: QPushButton) -> None:
        popup.adjustSize()
        pos = anchor_btn.mapToGlobal(QPoint(0, anchor_btn.height() + 4))
        screen = QApplication.primaryScreen()
        if screen:
            avail = screen.availableGeometry()
            pos = QPoint(max(avail.left() + 8, min(pos.x(), avail.right() - popup.width() - 8)), max(avail.top() + 8, min(pos.y(), avail.bottom() - popup.height() - 8)))
        popup.move(pos)

    def open_fill_color_popup(self) -> None:
        self._snapshot_colors_for_preview()
        popup = ExcelColorPopup(self, allow_clear=True, theme=self.theme, lang=self.lang)
        self._active_color_popup = popup
        popup.preview_color.connect(lambda c: self._apply_color_preview(c, True))
        popup.color_selected.connect(lambda c: self._commit_color_change(c, True))
        popup.clear_requested.connect(lambda: self._commit_color_change(None, True))
        popup.cancelled.connect(self._revert_color_preview)
        popup.more_requested.connect(lambda: self._open_more_colors(True))
        self._position_popup_near_button(popup, self.btn_fill)
        popup.show()

    def open_text_color_popup(self) -> None:
        self._snapshot_colors_for_preview()
        popup = ExcelColorPopup(self, allow_clear=True, theme=self.theme, lang=self.lang)
        self._active_color_popup = popup
        popup.preview_color.connect(lambda c: self._apply_color_preview(c, False))
        popup.color_selected.connect(lambda c: self._commit_color_change(c, False))
        popup.clear_requested.connect(lambda: self._commit_color_change(None, False))
        popup.cancelled.connect(self._revert_color_preview)
        popup.more_requested.connect(lambda: self._open_more_colors(False))
        self._position_popup_near_button(popup, self.btn_text_color)
        popup.show()

    def _open_more_colors(self, is_bg: bool) -> None:
        chosen = open_movable_color_dialog(
            QColor("#107C41" if is_bg else "#F3D26B"), self, tr("fill" if is_bg else "text_color", self.lang),
            self.theme, on_live_preview=lambda c: self._apply_color_preview(c, is_bg)
        )
        if chosen:
            self._commit_color_change(chosen, is_bg)
        else:
            self._revert_color_preview()

    def open_gradient_dialog(self) -> None:
        if self._check_not_locked():
            GradientFillDialog(self, self).exec()

    def apply_gradient_fill(self, c1: str, c2: str, dir_idx: int) -> None:
        t = self.current_table()
        if not t:
            return
        before = self._capture_table_state(t)
        grad = QLinearGradient(0, 0, 1, 0) if dir_idx == 0 else (QLinearGradient(0, 0, 0, 1) if dir_idx == 1 else QLinearGradient(0, 0, 1, 1))
        grad.setCoordinateMode(QGradient.CoordinateMode.ObjectBoundingMode)
        grad.setColorAt(0.0, QColor(c1))
        grad.setColorAt(1.0, QColor(c2))
        brush = QBrush(grad)
        self._updating = True
        try:
            for it in self._iter_selected_items_ensure():
                it.setBackground(brush)
        finally:
            self._updating = False
        self._push_undo_snapshot(t, before)
        t.viewport().update()
        self.is_modified = True
        self._notify_state_changed()

    def handle_fill_handle_drag(self, r1: int, c1: int, r2: int, c2: int, dst_r2: int, dst_c2: int) -> None:
        if not self._check_not_locked():
            return
        t = self.current_table()
        if not t:
            return

        ar_days = ["السبت", "الأحد", "الاثنين", "الثلاثاء", "الأربعاء", "الخميس", "الجمعة"]
        changes: list[tuple[int, int, str, str]] = []
        changed_cells: list[tuple[int, int]] = []

        if dst_r2 > r2:
            src_h = r2 - r1 + 1
            for c in range(c1, c2 + 1):
                src_raws = [t.get_raw_cell_text(r, c) for r in range(r1, r2 + 1)]
                num_step = None
                n_first = _parse_clean_float(src_raws[0]) if not src_raws[0].startswith("=") else None
                if src_h >= 2 and n_first is not None and not src_raws[1].startswith("="):
                    n_second = _parse_clean_float(src_raws[1])
                    if n_second is not None:
                        num_step = n_second - n_first
                elif src_h == 1 and n_first is not None:
                    num_step = 1.0

                for rr in range(r2 + 1, dst_r2 + 1):
                    off = rr - r1
                    src_idx = off % src_h
                    base_raw = src_raws[src_idx]
                    old_raw = t.get_raw_cell_text(rr, c)

                    if base_raw.startswith("="):
                        new_val = _shift_formula_refs(base_raw, rr - (r1 + src_idx), 0)
                    elif src_raws[0] in ar_days:
                        start_i = ar_days.index(src_raws[0])
                        new_val = ar_days[(start_i + off) % 7]
                    elif num_step is not None and n_first is not None:
                        v = n_first + off * num_step
                        new_val = str(int(v) if v.is_integer() else round(v, 4))
                    else:
                        new_val = base_raw

                    if new_val != old_raw:
                        changes.append((rr, c, old_raw, new_val))
                        changed_cells.append((rr, c))
                        self._set_cell_value(t, rr, c, new_val, record_undo=False, recalc=False)

        elif dst_c2 > c2:
            src_w = c2 - c1 + 1
            for r in range(r1, r2 + 1):
                src_raws = [t.get_raw_cell_text(r, c) for c in range(c1, c2 + 1)]
                c_step = None
                n_first = _parse_clean_float(src_raws[0]) if not src_raws[0].startswith("=") else None
                if src_w >= 2 and n_first is not None and not src_raws[1].startswith("="):
                    n_second = _parse_clean_float(src_raws[1])
                    if n_second is not None:
                        c_step = n_second - n_first
                elif src_w == 1 and n_first is not None:
                    c_step = 1.0

                for cc in range(c2 + 1, dst_c2 + 1):
                    off = cc - c1
                    src_idx = off % src_w
                    base_raw = src_raws[src_idx]
                    old_raw = t.get_raw_cell_text(r, cc)
                    if base_raw.startswith("="):
                        new_val = _shift_formula_refs(base_raw, 0, cc - (c1 + src_idx))
                    elif src_raws[0] in ar_days:
                        start_i = ar_days.index(src_raws[0])
                        new_val = ar_days[(start_i + off) % 7]
                    elif c_step is not None and n_first is not None:
                        v = n_first + off * c_step
                        new_val = str(int(v) if v.is_integer() else round(v, 4))
                    else:
                        new_val = base_raw
                    if new_val != old_raw:
                        changes.append((r, cc, old_raw, new_val))
                        changed_cells.append((r, cc))
                        self._set_cell_value(t, r, cc, new_val, record_undo=False, recalc=False)

        if changes:
            t.setRangeSelected(QTableWidgetSelectionRange(r1, c1, max(r2, dst_r2), max(c2, dst_c2)), True)
            if t.formula_engine.auto_calc:
                t.recalculate_dependents(changed_cells)
            self._push_delta_undo(t, changes)
            self.is_modified = True
            self._notify_state_changed()

    def autofill_selection(self) -> None:
        if not self._check_not_locked():
            return
        t = self.current_table()
        ranges = t.selectedRanges()
        if not ranges:
            return
        rng = ranges[0]
        if rng.rowCount() < 2:
            QMessageBox.information(
                self,
                tr("autofill", self.lang),
                "حدد عموداً من صفّين فأكثر لتكملة السلسلة تلقائياً." if self.lang == "ar" else "Select 2 or more rows in a column to autofill.",
            )
            return

        changes: list[tuple[int, int, str, str]] = []
        changed_cells: list[tuple[int, int]] = []
        ar_days = ["السبت", "الأحد", "الاثنين", "الثلاثاء", "الأربعاء", "الخميس", "الجمعة"]
        for c in range(rng.leftColumn(), rng.rightColumn() + 1):
            r0, r1 = rng.topRow(), rng.topRow() + 1
            v0 = t.get_raw_cell_text(r0, c).strip()
            v1 = t.get_raw_cell_text(r1, c).strip()
            if v0.startswith("="):
                for off in range(1, rng.rowCount()):
                    rr = r0 + off
                    old_v = t.get_raw_cell_text(rr, c)
                    nv = _shift_formula_refs(v0, off, 0)
                    if nv != old_v:
                        changes.append((rr, c, old_v, nv))
                        changed_cells.append((rr, c))
                        self._set_cell_value(t, rr, c, nv, record_undo=False, recalc=False)
                continue
            if v0 in ar_days:
                start_i = ar_days.index(v0)
                for off in range(rng.rowCount()):
                    rr = r0 + off
                    old_v = t.get_raw_cell_text(rr, c)
                    nv = ar_days[(start_i + off) % 7]
                    if nv != old_v:
                        changes.append((rr, c, old_v, nv))
                        changed_cells.append((rr, c))
                        self._set_cell_value(t, rr, c, nv, record_undo=False, recalc=False)
                continue
            n0 = _parse_clean_float(v0)
            n1 = _parse_clean_float(v1) if v1 != "" else None
            if n0 is not None and (v1 == "" or n1 is not None):
                step = (n1 - n0) if n1 is not None else 1.0
                for off in range(rng.rowCount()):
                    rr = r0 + off
                    old_v = t.get_raw_cell_text(rr, c)
                    val = n0 + off * step
                    nv = str(int(val) if val.is_integer() else round(val, 4))
                    if nv != old_v:
                        changes.append((rr, c, old_v, nv))
                        changed_cells.append((rr, c))
                        self._set_cell_value(t, rr, c, nv, record_undo=False, recalc=False)
            elif v0:
                for off in range(1, rng.rowCount()):
                    rr = r0 + off
                    old_v = t.get_raw_cell_text(rr, c)
                    if old_v == "" and v0 != old_v:
                        changes.append((rr, c, old_v, v0))
                        changed_cells.append((rr, c))
                        self._set_cell_value(t, rr, c, v0, record_undo=False, recalc=False)
        if changes:
            if t.formula_engine.auto_calc:
                t.recalculate_dependents(changed_cells)
            self._push_delta_undo(t, changes)
            self.is_modified = True
            self._notify_state_changed()

    def open_borders_dialog(self) -> None:
        if self._check_not_locked():
            BordersDialog(self, self).exec()

    def apply_advanced_borders(self, mode: str, color: str, width: float, line_style: str) -> None:
        t = self.current_table()
        if not t:
            return
        before = self._capture_table_state(t)
        ranges = t.selectedRanges() or [QTableWidgetSelectionRange(max(0, t.currentRow()), max(0, t.currentColumn()), max(0, t.currentRow()), max(0, t.currentColumn()))]
        is_rtl_dir = (t.layoutDirection() == Qt.LayoutDirection.RightToLeft)
        self._updating = True
        try:
            for rng in ranges:
                tr_i, br_i, lc_i, rc_i = rng.topRow(), rng.bottomRow(), rng.leftColumn(), rng.rightColumn()
                for r in range(tr_i, br_i + 1):
                    for c in range(lc_i, rc_i + 1):
                        it = t.item(r, c) or QTableWidgetItem("")
                        if t.item(r, c) is None:
                            t.setItem(r, c, it)
                        if mode == "none":
                            it.setData(ROLE_BORDER, None)
                            continue
                        edges, dbl = set(), False
                        if mode == "all":
                            edges = {"top", "bottom", "left", "right"}
                        elif mode in ("bottom", "top", "right", "left"):
                            edges = {mode}
                        elif mode == "double_bottom":
                            dbl = True
                        elif mode == "outer":
                            if r == tr_i: edges.add("top")
                            if r == br_i: edges.add("bottom")
                            if c == lc_i: edges.add("right" if is_rtl_dir else "left")
                            if c == rc_i: edges.add("left" if is_rtl_dir else "right")
                        elif mode == "inner":
                            if r > tr_i: edges.add("top")
                            if r < br_i: edges.add("bottom")
                            if c > lc_i: edges.add("right" if is_rtl_dir else "left")
                            if c < rc_i: edges.add("left" if is_rtl_dir else "right")
                        it.setData(ROLE_BORDER, {"edges": list(edges), "color": color, "width": width, "style": line_style, "double_bottom": dbl})
        finally:
            self._updating = False
        self._push_undo_snapshot(t, before)
        t.viewport().update()
        self.is_modified = True
        self._notify_state_changed()

    def open_table_styles_gallery(self) -> None:
        if self._check_not_locked():
            TableStylesGalleryDialog(self, self).exec()

    def apply_table_style_smart(self, st: dict) -> None:
        t = self.current_table()
        if not t:
            return
        before = self._capture_table_state(t)
        ranges = t.selectedRanges()
        if ranges and (ranges[0].rowCount() > 1 or ranges[0].columnCount() > 1):
            tr_i, br_i, lc_i, rc_i = ranges[0].topRow(), ranges[0].bottomRow(), ranges[0].leftColumn(), ranges[0].rightColumn()
            has_text = True
        else:
            cr, cc = max(0, t.currentRow()), max(0, t.currentColumn())
            non_empty = [(r, c) for r in range(t.rowCount()) for c in range(t.columnCount()) if t.item(r, c) and t.item(r, c).text().strip()]
            if non_empty and any(abs(r - cr) <= 2 and abs(c - cc) <= 2 for r, c in non_empty):
                tr_i = min(r for r, _ in non_empty)
                br_i = max(r for r, _ in non_empty)
                lc_i = min(c for _, c in non_empty)
                rc_i = max(c for _, c in non_empty)
                has_text = True
            else:
                tr_i, lc_i = cr, cc
                br_i, rc_i = min(t.rowCount() - 1, cr + 5), min(t.columnCount() - 1, cc + 4)
                has_text = False

        self._updating = True
        try:
            for r in range(tr_i, br_i + 1):
                for c in range(lc_i, rc_i + 1):
                    it = t.item(r, c) or QTableWidgetItem("")
                    if t.item(r, c) is None:
                        t.setItem(r, c, it)
                    if r == tr_i:
                        if not has_text and not it.text().strip():
                            it.setText(f"{'عمود' if self.lang == 'ar' else 'Col'} {c - lc_i + 1}")
                        it.setBackground(QColor(st["hdr_bg"]))
                        it.setForeground(QColor(st["hdr_fg"]))
                        f = it.font()
                        f.setBold(True)
                        it.setFont(f)
                    elif (r - tr_i) % 2 == 1:
                        it.setBackground(QColor(st["r1_bg"]))
                        it.setForeground(QColor(st["r1_fg"]))
                    else:
                        it.setBackground(QColor(st["r2_bg"]))
                        it.setForeground(QColor(st["r2_fg"]))
                    it.setData(ROLE_BORDER, {"edges": ["top", "bottom", "left", "right"], "color": st["border"], "width": 1.2, "style": "solid"})
        finally:
            self._updating = False

        if has_text:
            for c in range(lc_i, rc_i + 1):
                t.resizeColumnToContents(c)
                t.setColumnWidth(c, max(85, t.columnWidth(c) + 18))
        self._push_undo_snapshot(t, before)
        t.viewport().update()
        self.is_modified = True
        self._notify_state_changed()

    # ==========================================================================
    # التعديل، التراجع الجزئي، المسح، المحاذاة، الصفوف والأعمدة، والبيانات
    # ==========================================================================

    def undo(self) -> None:
        if not self._check_not_locked():
            return
        t = self.current_table()
        if not t.undo_stack:
            return
        entry = t.undo_stack.pop()
        if isinstance(entry, dict):
            kind = entry.get("type")
            if kind == 'workbook_structure':
                try:self._restore_structure_workbook(entry['before'])
                except Exception:t.undo_stack.append(entry);raise
                t.redo_stack.append(entry);return
            if kind == "snapshot":
                try:
                    self._restore_table_state(t, entry["before"])
                except Exception:
                    t.undo_stack.append(entry)
                    raise
                t.redo_stack.append(entry)
                return
            if kind == "delta":
                t.redo_stack.append(entry)
                touched = []
                for r, c, old_v, _new_v in reversed(entry["changes"]):
                    self._set_cell_value(t, r, c, old_v, record_undo=False, recalc=False)
                    touched.append((r, c))
                if t.formula_engine.auto_calc:
                    t.recalculate_dependents(touched)
                self._notify_state_changed()
                return
        r, c, old_v, new_v = entry
        t.redo_stack.append((r, c, old_v, new_v))
        self._set_cell_value(t, r, c, old_v, record_undo=False)
        self._notify_state_changed()

    def redo(self) -> None:
        if not self._check_not_locked():
            return
        t = self.current_table()
        if not t.redo_stack:
            return
        entry = t.redo_stack.pop()
        if isinstance(entry, dict):
            kind = entry.get("type")
            if kind == 'workbook_structure':
                try:self._restore_structure_workbook(entry['after'])
                except Exception:t.redo_stack.append(entry);raise
                t.undo_stack.append(entry);return
            if kind == "snapshot":
                try:
                    self._restore_table_state(t, entry["after"])
                except Exception:
                    t.redo_stack.append(entry)
                    raise
                t.undo_stack.append(entry)
                return
            if kind == "delta":
                t.undo_stack.append(entry)
                touched = []
                for r, c, _old_v, new_v in entry["changes"]:
                    self._set_cell_value(t, r, c, new_v, record_undo=False, recalc=False)
                    touched.append((r, c))
                if t.formula_engine.auto_calc:
                    t.recalculate_dependents(touched)
                self._notify_state_changed()
                return
        r, c, old_v, new_v = entry
        t.undo_stack.append((r, c, old_v, new_v))
        self._set_cell_value(t, r, c, new_v, record_undo=False)
        self._notify_state_changed()

    def copy_selection(self) -> None:
        t = self.current_table()
        if not t:
            return
        ranges = t.selectedRanges()
        if not ranges:
            r, c = t.currentRow(), t.currentColumn()
            if r < 0 or c < 0:
                return
            ranges = [QTableWidgetSelectionRange(r, c, r, c)]
        rng = ranges[0]
        rows_text = ["\t".join(t.get_raw_cell_text(r, c) for c in range(rng.leftColumn(), rng.rightColumn() + 1)) for r in range(rng.topRow(), rng.bottomRow() + 1)]
        QApplication.clipboard().setText("\n".join(rows_text))

    def cut_selection(self) -> None:
        if self._check_not_locked():
            self.copy_selection()
            self.clear_selection()

    def paste_selection(self) -> None:
        if not self._check_not_locked():
            return
        text = QApplication.clipboard().text()
        if not text:
            return
        t = self.current_table()
        sr, sc = max(0, t.currentRow()), max(0, t.currentColumn())
        lines = text.splitlines()
        max_c = max((len(ln.split("\t")) for ln in lines), default=1)
        if sr + len(lines) >= t.rowCount():
            t.setRowCount(sr + len(lines) + 10)
        if sc + max_c >= t.columnCount():
            t.setColumnCount(sc + max_c + 4)
            t.refresh_headers()

        changes: list[tuple[int, int, str, str]] = []
        touched: list[tuple[int, int]] = []
        for r_off, line in enumerate(lines):
            for c_off, val in enumerate(line.split("\t")):
                rr, cc = sr + r_off, sc + c_off
                old_v = t.get_raw_cell_text(rr, cc)
                if old_v != val:
                    changes.append((rr, cc, old_v, val))
                    touched.append((rr, cc))
                    self._set_cell_value(t, rr, cc, val, record_undo=False, recalc=False)
        if changes:
            if t.formula_engine.auto_calc:
                t.recalculate_dependents(touched)
            self._push_delta_undo(t, changes)
            self.is_modified = True
            self._notify_state_changed()

    def clear_selection(self) -> None:
        if not self._check_not_locked():
            return
        t = self.current_table()
        items = self._iter_existing_selected_items()
        if not items:
            return
        changes: list[tuple[int, int, str, str]] = []
        touched: list[tuple[int, int]] = []
        for it in items:
            rr, cc = it.row(), it.column()
            old_v = t.get_raw_cell_text(rr, cc)
            if old_v != "":
                changes.append((rr, cc, old_v, ""))
                touched.append((rr, cc))
                self._set_cell_value(t, rr, cc, "", record_undo=False, recalc=False)
        if changes:
            if t.formula_engine.auto_calc:
                t.recalculate_dependents(touched)
            self._push_delta_undo(t, changes)
            self.is_modified = True
            self._notify_state_changed()

    def copy_cell_format(self) -> None:
        t = self.current_table()
        if not t:
            return
        if self.copied_format is None:
            it = t.currentItem()
            if not it:
                if hasattr(self, "btn_painter"):
                    self.btn_painter.setChecked(False)
                return
            self.copied_format = {"font": QFont(it.font()), "bg": QBrush(it.background()), "fg": QBrush(it.foreground()), "align": it.textAlignment(), "border": it.data(ROLE_BORDER)}
            if hasattr(self, "btn_painter"):
                self.btn_painter.setChecked(True)
        else:
            if not self._check_not_locked():
                return
            before = self._capture_table_state(t)
            self._updating = True
            try:
                for it in self._iter_selected_items_ensure():
                    it.setFont(QFont(self.copied_format["font"]))
                    it.setBackground(self.copied_format["bg"])
                    it.setForeground(self.copied_format["fg"])
                    it.setTextAlignment(self.copied_format["align"])
                    it.setData(ROLE_BORDER, self.copied_format["border"])
            finally:
                self._updating = False
            self.copied_format = None
            if hasattr(self, "btn_painter"):
                self.btn_painter.setChecked(False)
            self._push_undo_snapshot(t, before)
            t.viewport().update()
            self.is_modified = True
            self._notify_state_changed()

    def set_h_align(self, align: Qt.AlignmentFlag) -> None:
        if not self._check_not_locked():
            return
        t = self.current_table()
        before = self._capture_table_state(t)
        self._updating = True
        try:
            for it in self._iter_selected_items_ensure():
                cur = Qt.AlignmentFlag(it.textAlignment())
                v = cur & Qt.AlignmentFlag.AlignVertical_Mask
                it.setTextAlignment(align | (v if v != Qt.AlignmentFlag(0) else Qt.AlignmentFlag.AlignVCenter))
        finally:
            self._updating = False
        self._push_undo_snapshot(t, before)
        self.is_modified = True

    def set_v_align(self, align: Qt.AlignmentFlag) -> None:
        if not self._check_not_locked():
            return
        t = self.current_table()
        before = self._capture_table_state(t)
        default_h = Qt.AlignmentFlag.AlignRight if is_rtl(self.lang) else Qt.AlignmentFlag.AlignLeft
        self._updating = True
        try:
            for it in self._iter_selected_items_ensure():
                cur = Qt.AlignmentFlag(it.textAlignment())
                h = cur & Qt.AlignmentFlag.AlignHorizontal_Mask
                it.setTextAlignment((h if h != Qt.AlignmentFlag(0) else default_h) | align)
        finally:
            self._updating = False
        self._push_undo_snapshot(t, before)
        self.is_modified = True

    def toggle_merge_cells(self) -> None:
        if not self._check_not_locked():
            return
        t = self.current_table()
        ranges = t.selectedRanges()
        if not ranges:
            return
        rng = ranges[0]
        r, c = rng.topRow(), rng.leftColumn()
        before = self._capture_table_state(t)
        if t.rowSpan(r, c) > 1 or t.columnSpan(r, c) > 1:
            t.setSpan(r, c, 1, 1)
        elif rng.rowCount() > 1 or rng.columnCount() > 1:
            t.setSpan(r, c, rng.rowCount(), rng.columnCount())
        else:
            return
        self._push_undo_snapshot(t, before)
        t.viewport().update()
        self.is_modified = True

    def toggle_wrap_text(self) -> None:
        t = self.current_table()
        if not t:
            return
        before = self._capture_table_state(t)
        t.setWordWrap(not t.wordWrap())
        if hasattr(self, "btn_wrap"):
            self.btn_wrap.setChecked(t.wordWrap())
        t.resizeRowsToContents()
        self._push_undo_snapshot(t, before)
        self.is_modified = True

    def open_clear_menu(self) -> None:
        if not self._check_not_locked():
            return
        menu = QMenu(self)
        a_all = menu.addAction(tr("clear_all", self.lang))
        a_fmt = menu.addAction(tr("clear_fmt", self.lang))
        a_cnt = menu.addAction(tr("clear_cnt", self.lang))
        menu.addSeparator()
        a_sheet = menu.addAction("مسح الورقة بالكامل (المحتوى + التنسيق)" if self.lang == "ar" else "Clear Entire Sheet (All)")
        chosen = menu.exec(self.cursor().pos())
        if chosen == a_fmt: self.clear_formatting()
        elif chosen == a_cnt: self.clear_selection()
        elif chosen == a_all: self.clear_all_selection()
        elif chosen == a_sheet: self.clear_entire_sheet()

    def clear_formatting(self) -> None:
        if not self._check_not_locked():
            return
        t = self.current_table()
        before = self._capture_table_state(t)
        ranges = t.selectedRanges()
        if not ranges and t.currentRow() >= 0 and t.currentColumn() >= 0:
            ranges = [QTableWidgetSelectionRange(t.currentRow(), t.currentColumn(), t.currentRow(), t.currentColumn())]
        default_font = QFont("Tahoma", int(self.settings.get("default_font_size", 11)))
        default_align = (Qt.AlignmentFlag.AlignRight if is_rtl(self.lang) else Qt.AlignmentFlag.AlignLeft) | Qt.AlignmentFlag.AlignVCenter
        self._updating = True
        try:
            for rng in ranges:
                for r in range(rng.topRow(), rng.bottomRow() + 1):
                    for c in range(rng.leftColumn(), rng.rightColumn() + 1):
                        if t.rowSpan(r, c) > 1 or t.columnSpan(r, c) > 1:
                            t.setSpan(r, c, 1, 1)
                        it = t.item(r, c)
                        if it:
                            it.setFont(QFont(default_font))
                            it.setBackground(QBrush())
                            it.setForeground(QBrush())
                            it.setTextAlignment(default_align)
                            it.setData(ROLE_BORDER, None)
        finally:
            self._updating = False
        self._push_undo_snapshot(t, before)
        t.viewport().update()
        self.is_modified = True

    def clear_all_selection(self) -> None:
        if not self._check_not_locked():
            return
        t = self.current_table()
        before = self._capture_table_state(t)
        ranges = t.selectedRanges()
        if not ranges and t.currentRow() >= 0 and t.currentColumn() >= 0:
            ranges = [QTableWidgetSelectionRange(t.currentRow(), t.currentColumn(), t.currentRow(), t.currentColumn())]
        self._updating = True
        try:
            for rng in ranges:
                for r in range(rng.topRow(), rng.bottomRow() + 1):
                    for c in range(rng.leftColumn(), rng.rightColumn() + 1):
                        if t.rowSpan(r, c) > 1 or t.columnSpan(r, c) > 1:
                            t.setSpan(r, c, 1, 1)
                        t.takeItem(r, c)
        finally:
            self._updating = False
        t.recalculate_all()
        t.refresh_duplicates_cache()
        self._push_undo_snapshot(t, before)
        t.viewport().update()
        self.formula_input.clear()
        self.is_modified = True
        self._notify_state_changed()

    def clear_entire_sheet(self) -> None:
        if not self._check_not_locked():
            return
        t = self.current_table()
        before = self._capture_table_state(t)
        self._updating = True
        try:
            t.clearContents()
            t._base_col_widths.clear()
            t._base_row_heights.clear()
            for r in range(t.rowCount()):
                if t.isRowHidden(r):
                    t.setRowHidden(r, False)
                t.setRowHeight(r, int(round(t.DEFAULT_ROW_H * t.zoom_factor)))
                for c in range(t.columnCount()):
                    if t.rowSpan(r, c) > 1 or t.columnSpan(r, c) > 1:
                        t.setSpan(r, c, 1, 1)
            for c in range(t.columnCount()):
                t.setColumnHidden(c, False)
                t.setColumnWidth(c, int(round(t.DEFAULT_COL_W * t.zoom_factor)))
            t.cond_rules.clear()
            t.duplicate_cache.clear()
            t.audit_arrows.clear()
            t.set_freeze_panes(0, 0, 0)
            if hasattr(self, "btn_freeze"):
                self.btn_freeze.setChecked(False)
        finally:
            self._updating = False
        self._push_undo_snapshot(t, before)
        t.viewport().update()
        self.formula_input.clear()
        self.is_modified = True
        self._notify_state_changed()

    def _apply_number_transform(self, formatter_fn) -> None:
        if not self._check_not_locked():
            return
        t = self.current_table()
        changes = []
        for it in self._iter_existing_selected_items():
            raw = t.get_raw_cell_text(it.row(), it.column())
            if not raw or it.data(ROLE_FORMULA) or raw.strip().startswith("="):
                continue
            num = _parse_clean_float(it.text())
            if num is None:
                continue
            nv = formatter_fn(num, it.text())
            if nv != raw:
                changes.append((it.row(), it.column(), raw, nv))
                self._set_cell_value(t, it.row(), it.column(), nv, record_undo=False, recalc=False)
        if changes:
            if t.formula_engine.auto_calc:
                t.recalculate_dependents([(r, c) for r, c, _, _ in changes])
            self._push_delta_undo(t, changes)
            self.is_modified = True
            self._notify_state_changed()

    def _set_number_display(self, kind, decimals=None):
        if not self._check_not_locked():
            return
        t = self.current_table()
        if t is None:
            return
        before = self._capture_table_state(t)
        count = 0
        for it in self._iter_existing_selected_items():
            if _parse_clean_float(it.text()) is None:
                continue
            current = it.data(ROLE_NUMBER_FORMAT)
            current = current if isinstance(current, dict) else {}
            try:
                digits = max(0, min(15, int(current.get("decimals", 2))))
            except (TypeError, ValueError, OverflowError):
                digits = 2
            if isinstance(decimals, tuple):
                digits = max(0, min(15, int(digits) + decimals[0]))
            elif decimals is not None:
                digits = decimals
            spec = {"kind": kind or current.get("kind", "number"), "decimals": digits}
            it.setData(ROLE_NUMBER_FORMAT, spec)
            if not hasattr(t, "_number_column_formats"):
                t._number_column_formats = {}
            t._number_column_formats[it.column()] = dict(spec)
            count += 1
        if count:
            self._push_undo_snapshot(t, before)
            if t.is_autofit:
                t.schedule_autofit()
            t.viewport().update()
            self.is_modified = True
            self._notify_state_changed()

    def format_currency(self) -> None:
        self._set_number_display("currency", 2)

    def format_percent(self) -> None:
        self._set_number_display("percent", 2)

    def format_thousands(self) -> None:
        self._set_number_display("thousands", 2)

    def change_decimals(self, delta: int) -> None:
        self._set_number_display(None, (delta,))

    def _capture_structure_workbook(self):
        from copy import deepcopy
        return {'tables': [(self.sheets_tabs.widget(i),self._capture_table_state(self.sheets_tabs.widget(i)))
                           for i in range(self.sheets_tabs.count())],
                'named_ranges': deepcopy(getattr(self,'_named_ranges',{}))}

    def _restore_structure_workbook(self, snapshot):
        from copy import deepcopy
        if any(self.sheets_tabs.indexOf(table) < 0 for table, state in snapshot['tables']):
            raise ValueError('A worksheet needed for undo no longer exists')
        for table,state in snapshot['tables']:self._restore_table_state(table,state)
        self._named_ranges = deepcopy(snapshot['named_ranges'])
        from pro_productivity import _sync_named_ranges_to_all_sheets
        _sync_named_ranges_to_all_sheets(self)
        for table,state in snapshot['tables']:table.recalculate_all()

    def _rewrite_structure_workbook(self, target, axis, position, deleting):
        target_name = self.sheets_tabs.tabText(self.sheets_tabs.indexOf(target))
        for i in range(self.sheets_tabs.count()):
            table=self.sheets_tabs.widget(i);owner=self.sheets_tabs.tabText(i)
            for row in range(table.rowCount()):
                for col in range(table.columnCount()):
                    item=table.item(row,col)
                    if item is None:continue
                    raw=table.get_raw_cell_text(row,col)
                    if not raw.startswith('='):continue
                    changed=_rewrite_structural_formula(raw,owner,target_name,axis,position,deleting)
                    if changed != raw:item.setData(ROLE_FORMULA,changed);item.setText(changed)
        self._named_ranges = {name:_shift_structural_reference(ref,target_name,target_name,axis,position,deleting)
                              for name,ref in getattr(self,'_named_ranges',{}).items()}
        from pro_productivity import _sync_named_ranges_to_all_sheets
        _sync_named_ranges_to_all_sheets(self)

    def _change_structure(self, table, axis, positions, deleting=False):
        if not positions:return
        before=self._capture_structure_workbook();was_modified=self.is_modified
        previous=self._updating;self._updating=True
        try:
            for position in positions:
                if deleting and axis == 'row':
                    from smart_grid_tools import _push_row_to_trash
                    _push_row_to_trash(table,position);table.removeRow(position)
                elif deleting:table.removeColumn(position)
                elif axis == 'row':table.insertRow(position)
                else:table.insertColumn(position)
                self._rewrite_structure_workbook(table,axis,position,deleting)
            for i in range(self.sheets_tabs.count()):
                sheet=self.sheets_tabs.widget(i);sheet.refresh_headers();sheet.recalculate_all()
            after=self._capture_structure_workbook()
        except Exception:
            self._restore_structure_workbook(before);self.is_modified=was_modified
            raise
        finally:self._updating=previous
        table.undo_stack.append({'type':'workbook_structure','before':before,'after':after})
        if len(table.undo_stack)>80:table.undo_stack.pop(0)
        table.redo_stack.clear();self.is_modified=True;self._notify_state_changed()

    def add_row(self) -> None:
        if not self._check_not_locked():return
        table=self.current_table()
        if table is None:return
        row=max(0,table.currentRow());col=max(0,table.currentColumn())
        self._change_structure(table,'row',[row]);table.setCurrentCell(row,col)

    def delete_selected_row(self):
        table=self.current_table()
        if table is None or not self._check_not_locked():return
        from smart_grid_tools import _is_cell_formula_protected
        rows=sorted({r for rng in table.selectedRanges() for r in range(rng.topRow(),rng.bottomRow()+1)},reverse=True)
        if not rows and table.currentRow()>=0:rows=[table.currentRow()]
        if len(rows)>=table.rowCount():rows=rows[:-1]
        if any(_is_cell_formula_protected(table,r,c) for r in rows for c in range(table.columnCount())):
            QMessageBox.warning(self,'Formula Protection','لا يمكن حذف صيغ محمية / Cannot delete protected formulas');return
        self._change_structure(table,'row',rows,True)

    def add_column(self) -> None:
        if not self._check_not_locked():return
        table=self.current_table()
        if table is None:return
        col=max(0,table.currentColumn());row=max(0,table.currentRow())
        self._change_structure(table,'col',[col]);table.setCurrentCell(row,col)

    def delete_selected_column(self) -> None:
        table=self.current_table()
        if table is None or not self._check_not_locked() or table.currentColumn()<0 or table.columnCount()<=1:return
        from smart_grid_tools import _is_cell_formula_protected
        col=table.currentColumn()
        if any(_is_cell_formula_protected(table,r,col) for r in range(table.rowCount())):
            QMessageBox.warning(self,'Formula Protection','لا يمكن حذف صيغ محمية / Cannot delete protected formulas');return
        self._change_structure(table,'col',[col],True)

    def insert_floating_image(self) -> None:
        t = self.current_table()
        if not t:
            return
        path, _ = QFileDialog.getOpenFileName(self, tr("float_img", self.lang), "", "Images (*.png *.jpg *.jpeg *.bmp *.webp)")
        if not path:
            return
        img_w = FloatingImageWidget(path, t.viewport())
        img_w.move(max(20, (t.viewport().width() - img_w.width()) // 2), max(20, (t.viewport().height() - img_w.height()) // 2))
        self.is_modified = True
        self._notify_state_changed()

    def add_cell_comment(self) -> None:
        if not self._check_not_locked():
            return
        t = self.current_table()
        r, c = max(0, t.currentRow()), max(0, t.currentColumn())
        it = t.item(r, c) or QTableWidgetItem("")
        txt, ok = QInputDialog.getMultiLineText(self, tr("comment", self.lang), ":", text=str(it.data(ROLE_COMMENT) or ""))
        if ok:
            self._updating = True
            try:
                it.setData(ROLE_COMMENT, txt.strip() if txt.strip() else None)
                it.setToolTip(txt.strip())
                t.setItem(r, c, it)
            finally:
                self._updating = False
            t.viewport().update()
            self.is_modified = True
            self._notify_state_changed()

    def insert_hyperlink(self) -> None:
        if not self._check_not_locked():
            return
        t = self.current_table()
        r, c = max(0, t.currentRow()), max(0, t.currentColumn())
        url, ok = QInputDialog.getText(self, tr("link", self.lang), "URL:")
        if ok and url.strip():
            self._updating = True
            try:
                it = t.item(r, c) or QTableWidgetItem(url.strip())
                if not it.text():
                    it.setText(url.strip())
                it.setData(ROLE_HYPERLINK, url.strip())
                f = it.font()
                f.setUnderline(True)
                it.setFont(f)
                it.setForeground(QColor("#2563EB"))
                t.setItem(r, c, it)
            finally:
                self._updating = False
            self.is_modified = True
            self._notify_state_changed()

    def setup_cell_dropdown(self) -> None:
        if not self._check_not_locked():
            return
        opts_str, ok = QInputDialog.getText(
            self,
            tr("dropdown", self.lang),
            "مثال: مدفوع, غير مدفوع:" if self.lang == "ar" else "e.g. Paid, Unpaid:",
        )
        if ok:
            opts = [x.strip() for x in opts_str.replace("،", ",").split(",") if x.strip()]
            self._updating = True
            try:
                for it in self._iter_selected_items_ensure():
                    it.setData(ROLE_DROPDOWN, opts if opts else None)
            finally:
                self._updating = False
            self.current_table().viewport().update()
            self.is_modified = True
            self._notify_state_changed()

    def insert_today_date(self) -> None:
        if self._check_not_locked():
            t = self.current_table()
            self._set_cell_value(t, max(0, t.currentRow()), max(0, t.currentColumn()), QDateTime.currentDateTime().toString("yyyy-MM-dd"))

    def toggle_rtl_direction(self) -> None:
        t = self.current_table()
        if t:
            t.setLayoutDirection(Qt.LayoutDirection.LeftToRight if t.layoutDirection() == Qt.LayoutDirection.RightToLeft else Qt.LayoutDirection.RightToLeft)
            t.sync_frozen_overlays()

    def toggle_freeze_top_row(self) -> None:
        t = self.current_table()
        if not t:
            return
        if t.frozen_rows == 0:
            smart_r = 0
            if t.rowCount() > 1 and t.columnSpan(0, 0) > 1:
                if any(t.item(1, c) and t.item(1, c).text().strip() for c in range(min(t.columnCount(), 12))):
                    smart_r = 1
            t.set_freeze_panes(1, t.frozen_cols, smart_r)
        else:
            t.set_freeze_panes(0, t.frozen_cols, 0)
        if hasattr(self, "btn_freeze"):
            self.btn_freeze.setChecked(t.is_top_frozen)

    def toggle_freeze_first_col(self) -> None:
        t = self.current_table()
        if not t:
            return
        t.set_freeze_panes(t.frozen_rows, 0 if t.frozen_cols > 0 else 1, t._frozen_row_idx)

    def toggle_freeze_panes_at_cursor(self):
        table = self.current_table()
        if table is None: return
        if table.frozen_rows or table.frozen_cols: table.set_freeze_panes(0, 0)
        else: table.set_freeze_panes(max(0, table.currentRow()), max(0, table.currentColumn()))
        if hasattr(self, 'btn_freeze'): self.btn_freeze.setChecked(table.is_top_frozen)
        self.is_modified = True

    def toggle_autofit_columns_rows(self) -> None:
        t = self.current_table()
        if not t:
            return
        if not t.is_autofit:
            t._saved_col_widths = [t.columnWidth(c) for c in range(t.columnCount())]
            t._saved_row_heights = [t.rowHeight(r) for r in range(t.rowCount())]
            t.fit_columns()
            t.resizeRowsToContents()
            t.is_autofit = True
        else:
            for c, w in enumerate(t._saved_col_widths[:t.columnCount()]):
                t.setColumnWidth(c, w)
            for r, h in enumerate(t._saved_row_heights[:t.rowCount()]):
                t.setRowHeight(r, h)
            t.is_autofit = False
        if hasattr(self, "btn_autofit"):
            self.btn_autofit.setChecked(t.is_autofit)

    def set_exact_col_width(self) -> None:
        t = self.current_table()
        if not t:
            return
        col = max(0, t.currentColumn())
        val, ok = QInputDialog.getInt(self, tr("col_width", self.lang), "px:", value=t.columnWidth(col), min=25, max=600)
        if ok:
            t._base_col_widths[col] = max(25, int(round(val / max(0.5, t.zoom_factor))))
            t.setColumnWidth(col, val)

    def set_exact_row_height(self) -> None:
        t = self.current_table()
        if not t:
            return
        row = max(0, t.currentRow())
        val, ok = QInputDialog.getInt(self, tr("row_height", self.lang), "px:", value=t.rowHeight(row), min=18, max=300)
        if ok:
            t._base_row_heights[row] = max(18, int(round(val / max(0.5, t.zoom_factor))))
            t.setRowHeight(row, val)

    def open_hide_unhide_menu(self) -> None:
        t = self.current_table()
        if not t:
            return
        menu = QMenu(self)
        a_hr = menu.addAction("إخفاء الصف" if self.lang == "ar" else "Hide Row")
        a_hc = menu.addAction("إخفاء العمود" if self.lang == "ar" else "Hide Column")
        a_all = menu.addAction("إظهار الكل" if self.lang == "ar" else "Unhide All")
        chosen = menu.exec(self.cursor().pos())
        if chosen == a_hr and t.currentRow() >= 0:
            t.setRowHidden(t.currentRow(), True)
        elif chosen == a_hc and t.currentColumn() >= 0:
            t.setColumnHidden(t.currentColumn(), True)
        elif chosen == a_all:
            self.clear_all_filters()
            for c in range(t.columnCount()):
                t.setColumnHidden(c, False)

    def toggle_gridlines(self) -> None:
        t = self.current_table()
        if t:
            if hasattr(self, "_set_grid_vis"):
                self._set_grid_vis(not t.showGrid())
            else:
                t.setShowGrid(not t.showGrid())

    def toggle_headers_visibility(self) -> None:
        t = self.current_table()
        if t:
            vis = not t.horizontalHeader().isVisible()
            if hasattr(self, "_set_headers_vis"):
                self._set_headers_vis(vis)
            else:
                t.horizontalHeader().setVisible(vis)
                t.verticalHeader().setVisible(vis)

    def set_sheet_tab_color(self) -> None:
        c = open_movable_color_dialog(QColor("#107C41"), self, tr("tab_color", self.lang), self.theme)
        if c:
            self.sheets_tabs.tabBar().setTabTextColor(self.sheets_tabs.currentIndex(), c)
            self.is_modified = True
            self._notify_state_changed()

    def set_print_area_from_selection(self) -> None:
        t = self.current_table()
        if not t:
            return
        ranges = t.selectedRanges()
        if ranges:
            rng = ranges[0]
            t.custom_print_area = (rng.topRow(), rng.leftColumn(), rng.bottomRow(), rng.rightColumn())
            self._notify_state_changed()
            QMessageBox.information(
                self, "منطقة الطباعة" if self.lang == "ar" else "Print Area",
                f"{col_index_to_letter(rng.leftColumn())}{rng.topRow()+1}:{col_index_to_letter(rng.rightColumn())}{rng.bottomRow()+1}",
            )

    def clear_print_area(self) -> None:
        t = self.current_table()
        if t:
            t.custom_print_area = None
            self._notify_state_changed()

    def configure_print_page(self) -> None:
        menu = QMenu(self)
        ar = (self.lang == "ar")
        a_port = menu.addAction("عمودي (Portrait)" if ar else "Portrait")
        a_land = menu.addAction("أفقي (Landscape)" if ar else "Landscape")
        menu.addSeparator()
        a_a4 = menu.addAction("A4")
        a_let = menu.addAction("Letter")
        menu.addSeparator()
        a_pa = menu.addAction("تعيين التحديد كمنطقة طباعة" if ar else "Set Print Area")
        a_pac = menu.addAction("مسح منطقة الطباعة" if ar else "Clear Print Area")
        chosen = menu.exec(self.cursor().pos())
        if chosen == a_port: self.print_landscape = False
        elif chosen == a_land: self.print_landscape = True
        elif chosen == a_a4: self.print_paper_a4 = True
        elif chosen == a_let: self.print_paper_a4 = False
        elif chosen == a_pa: self.set_print_area_from_selection()
        elif chosen == a_pac: self.clear_print_area()

    def toggle_fullscreen(self) -> None:
        self.showNormal() if self.isFullScreen() else self.showFullScreen()

    def open_conditional_formatting(self) -> None:
        if not self._check_not_locked():
            return
        t = self.current_table()
        if t:
            ConditionalFormatDialog(t, self, self).exec()

    def sort_column(self, ascending: bool = True) -> None:
        if not self._check_not_locked():
            return
        t = self.current_table()
        if not t:
            return
        col = max(0, t.currentColumn())

        # اكتشاف آخر صف غير فارغ فقط لتجنب رفع الصفوف الفارغة لأعلى الجدول
        max_r = -1
        c_lim = min(t.columnCount(), 60)
        for r in range(t.rowCount()):
            if any(t.item(r, c) and t.item(r, c).text().strip() for c in range(c_lim)):
                max_r = r
        if max_r < 1:
            return

        # الحفاظ على الصف 0 كصف عناوين عند وجود بيانات تحته
        start_r = 1 if max_r >= 1 else 0
        rows_items: list[list[QTableWidgetItem | None]] = []
        for r in range(start_r, max_r + 1):
            row_cells = [t.item(r, c).clone() if t.item(r, c) else None for c in range(t.columnCount())]
            if any(it and it.text().strip() for it in row_cells):
                rows_items.append((r, row_cells))
        if len(rows_items) < 2:
            return

        def _num_aware_key(row_entry):
            _source_row, row_cells = row_entry
            it = row_cells[col]
            txt = it.text().strip() if it else ""
            if not txt:
                return (2, 0.0, "")
            nv = _parse_clean_float(txt)
            if nv is not None:
                return (0, nv, "")
            return (1, 0.0, txt.lower())

        before = self._capture_table_state(t)
        rows_items.sort(key=_num_aware_key, reverse=not ascending)

        self._updating = True
        try:
            for idx, (source_row, row_cells) in enumerate(rows_items, start=start_r):
                for c, it in enumerate(row_cells):
                    if it is not None:
                        raw = it.data(ROLE_FORMULA) or it.text()
                        if isinstance(raw, str) and raw.startswith('='):
                            shifted = _shift_formula_refs(raw, idx-source_row, 0)
                            it.setData(ROLE_FORMULA, shifted)
                            it.setText(shifted)
                    t.setItem(idx, c, it)
            for r_clr in range(start_r + len(rows_items), max_r + 1):
                for c in range(t.columnCount()):
                    if t.item(r_clr, c) is not None:
                        t.setItem(r_clr, c, None)
        finally:
            self._updating = False
        t.recalculate_all()
        t.refresh_duplicates_cache()
        self._push_undo_snapshot(t, before)
        self.is_modified = True
        self._notify_state_changed()

    def quick_filter_column(self) -> None:
        t = self.current_table()
        if not t:
            return
        col = max(0, t.currentColumn())
        query, ok = QInputDialog.getText(self, tr("filter", self.lang), f"{col_index_to_letter(col)}:")
        if not ok:
            return
        q = query.strip().lower()
        header_r = t._frozen_row_idx if t.frozen_rows > 0 else 0
        for r in range(t.rowCount()):
            if r == header_r:
                continue
            it = t.item(r, col)
            t.setRowHidden(r, bool(q) and (q not in (it.text().lower() if it else "")))

    def clear_all_filters(self) -> None:
        t = self.current_table()
        if not t:
            return
        t._adv_filter_hidden = set()
        for w in list(getattr(t, "_active_slicers", [])):
            try:
                for b in getattr(w, "val_btns", []):
                    b.setChecked(False)
                for b in getattr(w, "m_btns", []):
                    b.setChecked(False)
            except RuntimeError:
                pass
        for r in range(t.rowCount()):
            t.setRowHidden(r, False)
        for g in getattr(t, "_row_groups", []):
            if g.get("collapsed"):
                for r in range(g["r1"], g["r2"]):
                    t.setRowHidden(r, True)

    def remove_duplicates_in_col(self) -> None:
        if not self._check_not_locked():
            return
        t = self.current_table()
        col = max(0, t.currentColumn())
        seen, changes, removed = set(), [], 0
        for r in range(t.rowCount()):
            it = t.item(r, col)
            val = it.text().strip() if it else ""
            if val:
                if val in seen:
                    changes.append((r, col, t.get_raw_cell_text(r, col), ""))
                    self._set_cell_value(t, r, col, "", record_undo=False, recalc=False)
                    removed += 1
                else:
                    seen.add(val)
        if changes:
            if t.formula_engine.auto_calc:
                t.recalculate_dependents([(r, c) for r, c, _, _ in changes])
            self._push_delta_undo(t, changes)
            self.is_modified = True
            self._notify_state_changed()
        ar = (self.lang == "ar")
        QMessageBox.information(self, tr("dedup", self.lang), f"تم حذف المكرر: {removed}" if ar else f"Removed duplicates: {removed}")

    def text_to_columns(self) -> None:
        if not self._check_not_locked():
            return
        t = self.current_table()
        items = self._iter_existing_selected_items()
        if not items:
            return
        sep, ok = QInputDialog.getText(self, tr("split_col", self.lang), ":", text=" ")
        if not ok or sep == "":
            return
        max_needed_cols = max((it.column() + len(it.text().split(sep)) for it in items), default=t.columnCount())
        if max_needed_cols > t.columnCount():
            t.setColumnCount(max_needed_cols + 2)
            t.refresh_headers()

        before = self._capture_table_state(t)
        for it in items:
            for idx, part in enumerate(it.text().split(sep)):
                self._set_cell_value(t, it.row(), it.column() + idx, part.strip(), record_undo=False, recalc=False)
        t.recalculate_all()
        self._push_undo_snapshot(t, before)
        self.is_modified = True
        self._notify_state_changed()

    def open_find_replace(self) -> None:
        FindReplaceDialog(self).exec()

    def show_sheet_stats(self) -> None:
        t = self.current_table()
        if not t:
            return
        filled, nums, formulas_cnt = 0, [], 0
        for r in range(t.rowCount()):
            for c in range(t.columnCount()):
                it = t.item(r, c)
                if it and it.text().strip():
                    filled += 1
                    if it.data(ROLE_FORMULA):
                        formulas_cnt += 1
                    nv = _parse_clean_float(it.text())
                    if nv is not None:
                        nums.append(nv)
        ar = (self.lang == "ar")
        msg = (
            f"عدد الأوراق: {self.sheets_tabs.count()}\nالخلايا الممتلئة: {filled}\nالصيغ والمعادلات: {formulas_cnt}\nالأرقام: {len(nums)}"
            if ar else
            f"Sheets: {self.sheets_tabs.count()}\nFilled Cells: {filled}\nFormulas: {formulas_cnt}\nNumbers: {len(nums)}"
        )
        if nums:
            msg += f"\nMax: {max(nums)} | Min: {min(nums)}"
        QMessageBox.information(self, tr("stats", self.lang), msg)

    def toggle_protect_sheet(self) -> None:
        t = self.current_table()
        if not t:
            return
        ar = (self.lang == "ar")
        if not t.is_locked:
            pwd, ok = QInputDialog.getText(
                self,
                tr("protect_sheet", self.lang),
                "كلمة المرور:" if ar else "Password:",
                QLineEdit.EchoMode.Password,
            )
            if ok and pwd:
                t.lock_hash = hashlib.sha256(pwd.encode("utf-8")).hexdigest()
                t.is_locked = True
                t.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
                if hasattr(self, "btn_lock"):
                    self.btn_lock.setChecked(True)
                self._update_selection_stats()
                self.is_modified = True
                self._notify_state_changed()
            elif hasattr(self, "btn_lock"):
                self.btn_lock.setChecked(False)
        else:
            pwd, ok = QInputDialog.getText(
                self,
                tr("protect_sheet", self.lang),
                "كلمة المرور:" if ar else "Password:",
                QLineEdit.EchoMode.Password,
            )
            if not ok:
                if hasattr(self, "btn_lock"):
                    self.btn_lock.setChecked(True)
                return
            stored_hash = getattr(t, "lock_hash", "")
            if not stored_hash or hashlib.sha256(pwd.encode("utf-8")).hexdigest() == stored_hash:
                t.is_locked = False
                t.setEditTriggers(QAbstractItemView.EditTrigger.DoubleClicked | QAbstractItemView.EditTrigger.EditKeyPressed | QAbstractItemView.EditTrigger.AnyKeyPressed)
                if hasattr(self, "btn_lock"):
                    self.btn_lock.setChecked(False)
                self._update_selection_stats()
                self.is_modified = True
                self._notify_state_changed()
            else:
                if hasattr(self, "btn_lock"):
                    self.btn_lock.setChecked(True)
                QMessageBox.warning(
                    self,
                    tr("protect_sheet", self.lang),
                    "❌ كلمة المرور غير صحيحة." if ar else "❌ Incorrect password.",
                )

    # ==========================================================================
    # الحفظ، الفتح، الطباعة بالهوامش الحقيقية، والإغلاق
    # ==========================================================================

    def new_workbook(self) -> None:
        ar = (self.lang == "ar")
        if self.is_modified:
            ans = QMessageBox.question(
                self,
                tr("file_new", self.lang),
                "هل تريد حفظ التعديلات قبل إنشاء مصنف جديد؟" if ar else "Save changes before creating a new workbook?",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No | QMessageBox.StandardButton.Cancel,
            )
            if ans == QMessageBox.StandardButton.Cancel:
                return
            if ans == QMessageBox.StandardButton.Yes and not self.save_file():
                return

        self._formula_edit_target = None
        self._formula_ref_span = None
        while self.sheets_tabs.count() > 0:
            w = self.sheets_tabs.widget(0)
            self.sheets_tabs.removeTab(0)
            if w is not None:
                w.deleteLater()
        self.add_new_sheet(f"{tr('sheet_prefix', self.lang)} 1")
        self.current_file_path = None
        self.is_modified = False
        if hasattr(self, "file_name_badge"):
            self.file_name_badge.setText(tr("unsaved_book", self.lang))
        self._notify_state_changed()

    def save_file(self, force_dialog: bool = False) -> bool:
        file_filter = "Excel (*.xlsx);;CSV (*.csv)" if HAS_OPENPYXL else "CSV (*.csv)"
        path = self.current_file_path
        if force_dialog or not path:
            path, _ = QFileDialog.getSaveFileName(self, tr("sb_save", self.lang), "workbook.xlsx" if HAS_OPENPYXL else "workbook.csv", file_filter)
            if not path:
                return False
        try:
            saved_path = save_workbook_to_path(self, path)
            self.current_file_path = saved_path
            self.is_modified = False
            if hasattr(self, "file_name_badge"):
                self.file_name_badge.setText(os.path.basename(saved_path))
            self._notify_state_changed()
            return True
        except PermissionError:
            ar = (self.lang == "ar")
            QMessageBox.warning(
                self,
                "تعذر الحفظ" if ar else "Cannot Save",
                "تعذر حفظ الملف لأنه مفتوح في برنامج Excel أو غير قابل للكتابة. أغلق الملف ثم أعد المحاولة."
                if ar else "The file is open in Excel or is read-only. Close it and try again.",
            )
            return False
        except OSError as e:
            ar = (self.lang == "ar")
            QMessageBox.warning(
                self,
                "تعذر الحفظ" if ar else "Cannot Save",
                ("تعذر حفظ الملف: " if ar else "Could not save the file: ") + str(e),
            )
            return False
        except Exception as e:
            QMessageBox.critical(self, "Save Error", str(e))
            return False

    def open_file(self) -> None:
        if self.is_modified:
            answer = QMessageBox.question(self, "فتح ملف" if self.lang == "ar" else "Open Workbook",
                "هل تريد حفظ التعديلات الحالية قبل فتح ملف آخر؟" if self.lang == "ar" else "Save current changes before opening another workbook?",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No | QMessageBox.StandardButton.Cancel)
            if answer == QMessageBox.StandardButton.Cancel:
                return
            if answer == QMessageBox.StandardButton.Yes and not self.save_file():
                return
        file_filter = "Excel & CSV (*.xlsx *.csv);;All (*)" if HAS_OPENPYXL else "CSV (*.csv);;All (*)"
        path, _ = QFileDialog.getOpenFileName(self, tr("sb_open", self.lang), "", file_filter)
        if not path:
            return
        try:
            self._updating = True
            open_workbook_from_path(self, path)
            self.current_file_path = path
            self.is_modified = False
            if hasattr(self, "file_name_badge"):
                self.file_name_badge.setText(os.path.basename(path))
            self._on_sheet_changed()
        except PermissionError:
            ar = (self.lang == "ar")
            QMessageBox.warning(
                self,
                "تعذر الفتح" if ar else "Cannot Open",
                "تعذر فتح الملف لأنه قيد الاستخدام أو لا توجد صلاحية للقراءة."
                if ar else "The file is in use or cannot be read. Close it and try again.",
            )
        except Exception as e:
            QMessageBox.critical(self, "Open Error", str(e))
            if self.sheets_tabs.count() == 0:
                self.add_new_sheet(f"{tr('sheet_prefix', self.lang)} 1")
        finally:
            self._updating = False
            self._notify_state_changed()

    def open_file_fast(self) -> None:
        """فتح سريع لملف xlsx بالقيم المخزنة فقط عبر python-calamine (بدون تنسيقات)."""
        ar = (self.lang == "ar")
        if self.is_modified:
            answer = QMessageBox.question(
                self, "فتح سريع" if ar else "Fast Open",
                "هل تريد حفظ التعديلات الحالية قبل فتح ملف آخر؟" if ar else "Save current changes before opening another workbook?",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No | QMessageBox.StandardButton.Cancel,
            )
            if answer == QMessageBox.StandardButton.Cancel:
                return
            if answer == QMessageBox.StandardButton.Yes and not self.save_file():
                return
        path, _ = QFileDialog.getOpenFileName(
            self, "فتح سريع (قيم فقط)" if ar else "Fast Open (values only)", "", "Excel (*.xlsx)")
        if not path:
            return
        try:
            self._updating = True
            from fast_xlsx import open_xlsx_fast_values
            open_xlsx_fast_values(self, path)
            # الفتح السريع لا يحفظ التنسيقات؛ لا نربطه بالملف الأصلي حتى لا نستبدله بقيم فقط.
            self.current_file_path = None
            self.is_modified = False
            if hasattr(self, "file_name_badge"):
                self.file_name_badge.setText((os.path.basename(path) + (" (قيم فقط)" if ar else " (values only)")))
            self._on_sheet_changed()
        except Exception as e:
            QMessageBox.critical(self, "Fast Open", str(e))
            if self.sheets_tabs.count() == 0:
                self.add_new_sheet(f"{tr('sheet_prefix', self.lang)} 1")
        finally:
            self._updating = False
            self._notify_state_changed()

    def _make_configured_printer(self):
        printer = QPrinter(QPrinter.PrinterMode.HighResolution)
        printer.setPageOrientation(QPageLayout.Orientation.Landscape if self.print_landscape else QPageLayout.Orientation.Portrait)
        printer.setPageSize(QPageSize(QPageSize.PageSizeId.A4 if self.print_paper_a4 else QPageSize.PageSizeId.Letter))
        ml, mt, mr, mb = get_table_margins_mm(self.current_table())
        printer.setPageMargins(QMarginsF(ml, mt, mr, mb), QPageLayout.Unit.Millimeter)
        return printer

    def print_or_pdf(self) -> None:
        ar = (self.lang == "ar")
        if not HAS_PRINTER:
            QMessageBox.warning(self, tr("file_print", self.lang), "وحدة الطباعة (QtPrintSupport) غير متوفرة." if ar else "QtPrintSupport is not available.")
            return
        t = self.current_table()
        if not t:
            return
        printer = self._make_configured_printer()
        dlg = QPrintDialog(printer, self)
        if dlg.exec() == QDialog.DialogCode.Accepted:
            build_sheet_html_doc(t).print_(printer)

    def print_preview(self) -> None:
        ar = (self.lang == "ar")
        if not HAS_PRINTER:
            QMessageBox.warning(self, tr("file_preview", self.lang), "وحدة الطباعة (QtPrintSupport) غير متوفرة." if ar else "QtPrintSupport is not available.")
            return
        t = self.current_table()
        if not t:
            return
        printer = self._make_configured_printer()
        preview = QPrintPreviewDialog(printer, self)
        preview.paintRequested.connect(lambda p: build_sheet_html_doc(t).print_(p))
        preview.exec()

    def closeEvent(self, event) -> None:
        if self.is_modified:
            msg = "هل تريد حفظ التعديلات قبل إغلاق المحرر؟" if self.lang == "ar" else "Save changes before closing?"
            ans = QMessageBox.question(self, tr("file_close", self.lang), msg, QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No | QMessageBox.StandardButton.Cancel)
            if ans == QMessageBox.StandardButton.Cancel:
                event.ignore()
                return
            if ans == QMessageBox.StandardButton.Yes and not self.save_file():
                event.ignore()
                return
        if QApplication.instance():
            QApplication.instance().removeEventFilter(self)
        super().closeEvent(event)


class AddinsManagerDialog(QDialog):
    """Explicitly trusted local Python add-ins, never executed during installation."""
    def __init__(self,editor):
        super().__init__(editor);self.editor=editor
        self.setWindowTitle('إدارة الإضافات / Add-ins Manager');self.resize(620,400)
        self.folder=os.path.join(get_base_dir(),'user_addins');os.makedirs(self.folder,exist_ok=True)
        self.config_path=os.path.join(self.folder,'enabled.json')
        layout=QVBoxLayout(self)
        note=QLabel('الإضافات Python تنفذ بصلاحيات التطبيق. ثبّت فقط مصادر موثوقة.\nتحتاج register(editor) و unregister(editor) لإلغاء التفعيل.\nPython add-ins run with application permissions; use trusted sources only.',self);note.setWordWrap(True);layout.addWidget(note)
        self.list=QListWidget(self);layout.addWidget(self.list,1)
        row=QHBoxLayout();layout.addLayout(row)
        for caption,callback in [('تثبيت / Install',self.install),('تفعيل / Enable',self.enable),('تعطيل / Disable',self.disable),('حذف / Remove',self.remove)]:
            button=QPushButton(caption,self);button.clicked.connect(callback);row.addWidget(button)
        self.reload()

    def reload(self):
        self.list.clear()
        modules=getattr(self.editor,'_user_addins',{})
        for filename in sorted(os.listdir(self.folder)):
            if filename.endswith('.py'):self.list.addItem(('✓ ' if filename in modules else '○ ')+filename)

    def selected(self):
        item=self.list.currentItem();return item.text()[2:] if item else None

    def persist(self):
        import json
        path=self.config_path+'.tmp'
        with open(path,'w',encoding='utf-8') as stream:json.dump(sorted(getattr(self.editor,'_user_addins',{})),stream)
        os.replace(path,self.config_path)

    def install(self):
        import ast,shutil
        path,_=QFileDialog.getOpenFileName(self,'Python Add-in','','Python (*.py)')
        if not path:return
        try:
            source=open(path,'r',encoding='utf-8-sig').read();tree=ast.parse(source)
            if not any(isinstance(node,ast.FunctionDef) and node.name=='register' for node in tree.body):raise ValueError('Missing register(editor)')
            name=os.path.basename(path)
            if not name.isascii() or not re.fullmatch(r'[A-Za-z_][A-Za-z0-9_]*\.py',name):raise ValueError('Use an ASCII Python module name')
            dest=os.path.join(self.folder,name)
            if os.path.abspath(path)==os.path.abspath(dest):return
            if os.path.exists(dest) and QMessageBox.question(self,'Replace','استبدال الإضافة الموجودة؟ / Replace installed add-in?')!=QMessageBox.StandardButton.Yes:return
            if name in getattr(self.editor,'_user_addins',{}):raise ValueError('Disable the add-in before replacing it')
            shutil.copyfile(path,dest);self.reload()
        except (OSError,ValueError,SyntaxError) as error:QMessageBox.warning(self,'Add-in',str(error))

    def enable(self):
        filename=self.selected()
        if not filename:return
        if QMessageBox.question(self,'Trust','ستنفذ هذه الإضافة كود Python على جهازك. هل تثق بالمصدر؟ / Run this trusted Python add-in?')!=QMessageBox.StandardButton.Yes:return
        try:_load_user_addin(self.editor,self.folder,filename);self.persist();self.reload()
        except Exception as error:QMessageBox.warning(self,'Add-in',str(error))

    def disable(self):
        filename=self.selected();module=getattr(self.editor,'_user_addins',{}).get(filename)
        if module is None:return
        if not callable(getattr(module,'unregister',None)):
            QMessageBox.warning(self,'Add-in','لا تدعم الإضافة إلغاء التفعيل الآمن؛ أعد التشغيل بعد حذفها من enabled.json / No unregister hook; restart after removing from enabled configuration.');return
        try:module.unregister(self.editor);self.editor._user_addins.pop(filename,None);self.persist();self.reload()
        except Exception as error:QMessageBox.warning(self,'Add-in',str(error))

    def remove(self):
        filename=self.selected()
        if not filename:return
        if filename in getattr(self.editor,'_user_addins',{}):self.disable()
        if filename in getattr(self.editor,'_user_addins',{}):return
        if QMessageBox.question(self,'Remove','حذف الإضافة؟ / Remove add-in?')!=QMessageBox.StandardButton.Yes:return
        try:os.remove(os.path.join(self.folder,filename));self.reload()
        except OSError as error:QMessageBox.warning(self,'Add-in',str(error))


def _load_user_addin(editor,folder,filename):
    import importlib.util,sys
    if not re.fullmatch(r'[A-Za-z_][A-Za-z0-9_]*\.py',filename):raise ValueError('Invalid add-in name')
    if not hasattr(editor,'_user_addins'):editor._user_addins={}
    if filename in editor._user_addins:return
    path=os.path.join(folder,filename)
    spec=importlib.util.spec_from_file_location('smartexcel_user_'+filename[:-3]+'_'+str(id(editor)),path)
    if spec is None or spec.loader is None:raise ValueError('Invalid add-in module')
    module=importlib.util.module_from_spec(spec)
    sys.modules[spec.name]=module
    try:spec.loader.exec_module(module)
    except Exception:
        sys.modules.pop(spec.name,None)
        raise
    if not callable(getattr(module,'register',None)):raise ValueError('Missing register(editor)')
    if not callable(getattr(module,'unregister',None)):raise ValueError('Missing unregister(editor); required for safe lifecycle')
    try:module.register(editor)
    except Exception:
        try:module.unregister(editor)
        except Exception:pass
        sys.modules.pop(spec.name,None)
        raise
    editor._user_addins[filename]=module


def restore_trusted_addins(editor):
    import json
    folder=os.path.join(get_base_dir(),'user_addins');path=os.path.join(folder,'enabled.json')
    if not os.path.isfile(path):return
    try:
        with open(path,'r',encoding='utf-8') as stream:names=json.load(stream)
        if not isinstance(names,list):return
        for name in names:
            try:_load_user_addin(editor,folder,name)
            except Exception as error:QMessageBox.warning(editor,'Add-in',str(name)+': '+str(error))
    except (OSError,ValueError) as error:QMessageBox.warning(editor,'Add-in',str(error))
