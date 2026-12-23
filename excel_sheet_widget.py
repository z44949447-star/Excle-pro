import shiboken6 as sip
"""
excel_sheet_widget.py
نواة ورقة العمل (SheetTableWidget):
1) التكبير الحقيقي (مع الحفاظ على خط النسق) + تظليل الرؤوس + مقبض التعبئة السريع (Fill Handle).
2) التنقل السريع مثل Excel + اتجاه الإدخال الحي + تحرير المعادلات بالأسهم دون إغلاق مبكر.
3) التجميد الحقيقي للصفوف والأعمدة (Freeze Panes) بدون إخفاء الصف الأول.
4) الحساب الجزئي عبر شجرة الاعتماديات + أسهم تدقيق الصيغ + طرق العرض + المسطرة + فواصل الصفحات.
5) فتح وحفظ ملفات Excel (.xlsx) و CSV بسرعة وأمان وبناء مستند الطباعة المتكامل.
"""

import csv
import html
import math
import os
import re

from PySide6.QtCore import QEvent, QObject, QPoint, QRect, Qt, Signal, QTimer, QItemSelectionModel, QItemSelection
from PySide6.QtGui import QImageReader, QFontMetrics, QBrush, QColor, QFont, QPainter, QPen, QPixmap, QPolygon, QTextDocument
from PySide6.QtWidgets import (
    QAbstractItemView,
    QComboBox,
    QHeaderView,
    QLineEdit,
    QTableWidget,
    QTableView,
    QTableWidgetItem,
    QWidget,
    QApplication,
    QStyleOptionViewItem,
)

from excel_features import (
    ROLE_BORDER,
    ROLE_COMMENT,
    ROLE_DROPDOWN,
    ROLE_FORMULA,
    ROLE_NUMBER_FORMAT,
    ROLE_EXCEL_SOURCE,
    ROLE_HYPERLINK,
    CellDelegate as _BaseCellDelegate,
    format_number_display,
)
from formulas_engine import FormulaEngine, col_index_to_letter
from i18n import is_rtl
from theme_icons import get_excel_table_stylesheet

class CellDelegate(_BaseCellDelegate):
    """Keep numbers on one line and isolate corrupt conditional rules."""
    def initStyleOption(self, option, index):
        super().initStyleOption(option, index)
        text = str(index.data(Qt.ItemDataRole.DisplayRole) or "").strip()
        cleaned = text.replace(",", "").replace("%", "").replace("$", "").replace("ر.س", "").strip()
        try:
            numeric = bool(cleaned) and math.isfinite(float(cleaned))
        except (TypeError, ValueError):
            numeric = False
        if numeric or index.data(ROLE_NUMBER_FORMAT):
            option.features &= ~QStyleOptionViewItem.ViewItemFeature.WrapText
            option.textElideMode = Qt.TextElideMode.ElideRight

    def _match_conditional_rule(self, raw_text, row, col):
        try:
            return super()._match_conditional_rule(raw_text, row, col)
        except (TypeError, ValueError, KeyError, OverflowError):
            return None


def load_sheet_pixmap(path):
    """Decode an image at a bounded size, avoiding enormous raster allocations."""
    reader = QImageReader(str(path))
    size = reader.size()
    if size.isValid() and (size.width() > 4096 or size.height() > 4096):
        size.scale(4096, 4096, Qt.AspectRatioMode.KeepAspectRatio)
        reader.setScaledSize(size)
    reader.setAutoTransform(True)
    image = reader.read()
    if image.isNull():
        raise ValueError("تعذر قراءة الصورة: " + reader.errorString())
    return QPixmap.fromImage(image)


try:
    import openpyxl
    from openpyxl.comments import Comment
    from openpyxl.styles import Alignment, Border, Font as XLFont, PatternFill, Side
    from openpyxl.utils import column_index_from_string, range_boundaries
    from openpyxl.worksheet.datavalidation import DataValidation
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False


def _extract_hex_rgb(color_obj) -> str | None:
    if not color_obj:
        return None
    rgb = getattr(color_obj, "rgb", None)
    if isinstance(rgb, str) and len(rgb) >= 6 and rgb != "00000000":
        return "#" + rgb[-6:]
    return None


def _to_excel_cell_value(raw: str):
    """تحويل الأرقام الصافية لـ int/float عند الحفظ في .xlsx مع حفظ الأصفار البادئة (مثل أرقام الهواتف) كنص."""
    if not isinstance(raw, str):
        return raw
    s = raw.strip()
    if not s or s.startswith("="):
        return raw
    if not re.fullmatch(r"[-+]?\d+(?:\.\d+)?", s):
        return raw
    unsigned = s.lstrip("+-")
    if len(unsigned.replace(".", "").lstrip("0")) > 15:
        return raw
    if "." not in unsigned and len(unsigned) > 1 and unsigned.startswith("0"):
        return raw
    try:
        if "." in unsigned:
            v = float(s)
            return v if math.isfinite(v) else raw
        return int(s)
    except ValueError:
        return raw


def get_table_margins_mm(table: "SheetTableWidget | None") -> tuple[float, float, float, float]:
    """إرجاع هوامش الصفحة بالمليمتر (يسار، أعلى، يمين، أسفل) حسب إعداد الورقة."""
    preset = getattr(table, "print_margins_preset", "normal") if table else "normal"
    if preset == "wide":
        return 25.0, 25.0, 25.0, 25.0
    if preset == "narrow":
        return 8.0, 10.0, 8.0, 10.0
    return 16.0, 16.0, 16.0, 16.0


def _paint_brush_rect(p: QPainter, rect: QRect, bg: QBrush) -> None:
    if bg.style() == Qt.BrushStyle.NoBrush:
        return
    if bg.gradient() and bg.gradient().stops():
        p.fillRect(rect, bg.gradient().stops()[0][1])
    elif bg.color().isValid():
        p.fillRect(rect, bg.color())


class _FrozenPaneView(QTableView):
    def __init__(self, table, kind):
        super().__init__(table)
        self.table = table
        self.kind = kind
        self._signature = None
        self.setModel(table.model())
        self.setSelectionModel(table.selectionModel())
        self.setItemDelegate(CellDelegate(table, is_dark=table.theme_name != "pearl_day"))
        self.horizontalHeader().hide()
        self.verticalHeader().hide()
        self.setFrameShape(QTableView.Shape.NoFrame)
        self.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.setHorizontalScrollMode(table.horizontalScrollMode())
        self.setVerticalScrollMode(table.verticalScrollMode())
        self.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Fixed)
        self.verticalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Fixed)
        self.hide()

    def sync_content(self):
        t = self.table
        signature = (t.rowCount(), t.columnCount(), t.frozen_rows, t.frozen_cols,
                     t._frozen_row_idx, getattr(t, '_freeze_content_revision', 0),
                     t.theme_name, t.layoutDirection(), t.showGrid())
        if signature != self._signature:
            self.setLayoutDirection(t.layoutDirection())
            self.setStyleSheet(get_excel_table_stylesheet(t.theme_name))
            self.setShowGrid(t.showGrid())
            self.itemDelegate().is_dark = t.theme_name != "pearl_day"
            self.clearSpans()
            first, last = t._frozen_row_idx, t._frozen_row_idx + t.frozen_rows
            for r in range(t.rowCount()):
                self.setRowHidden(r, t.isRowHidden(r) or (self.kind in ('row', 'corner') and not first <= r < last))
                if not self.isRowHidden(r): self.setRowHeight(r, t.rowHeight(r))
            for c in range(t.columnCount()):
                self.setColumnHidden(c, t.isColumnHidden(c) or (self.kind in ('col', 'corner') and c >= t.frozen_cols))
                if not self.isColumnHidden(c): self.setColumnWidth(c, t.columnWidth(c))
            rows = range(t.rowCount()) if self.kind == 'col' else range(first, min(last, t.rowCount()))
            cols = range(t.frozen_cols) if self.kind in ('col', 'corner') else range(t.columnCount())
            covered = set()
            for r in rows:
                for c in cols:
                    if (r,c) in covered: continue
                    rs, cs = t.rowSpan(r,c), t.columnSpan(r,c)
                    if rs > 1 or cs > 1:
                        if self.kind in ('row', 'corner'):
                            rs = min(rs, last-r)
                        if self.kind in ('col', 'corner'):
                            cs = min(cs, t.frozen_cols-c)
                        self.setSpan(r,c,max(1,rs),max(1,cs))
                        covered.update((rr,cc) for rr in range(r,r+rs) for cc in range(c,c+cs))
            self._signature = signature
        if self.kind == 'row': self.horizontalScrollBar().setValue(t.horizontalScrollBar().value())
        if self.kind == 'col': self.verticalScrollBar().setValue(t.verticalScrollBar().value())


class _FrozenRowOverlay(_FrozenPaneView):
    def __init__(self, table): super().__init__(table, 'row')


class _FrozenColOverlay(_FrozenPaneView):
    def __init__(self, table): super().__init__(table, 'col')


class _FastSheetNavFilter(QObject):
    """تنقل سريع بالخانات (Enter / Tab / الأسهم) مع احترام اتجاه الإدخال الحي."""

    def __init__(self, table: "SheetTableWidget"):
        super().__init__(table)
        self.table = table
        self._manual_cursor = False

    def _next_visible_row(self, start_r: int, step: int) -> int:
        r = start_r + step
        while 0 <= r < self.table.rowCount() and self.table.isRowHidden(r):
            r += step
        return max(0, min(self.table.rowCount() - 1, r))

    def _next_visible_col(self, start_c: int, step: int) -> int:
        c = start_c + step
        while 0 <= c < self.table.columnCount() and self.table.isColumnHidden(c):
            c += step
        return max(0, min(self.table.columnCount() - 1, c))

    def _enter_delta(self, reverse: bool = False) -> tuple[int, int]:
        d = getattr(self.table, "enter_direction", "down")
        is_rtl_dir = (self.table.layoutDirection() == Qt.LayoutDirection.RightToLeft)
        if d == "left":
            dc = 1 if is_rtl_dir else -1
            return (0, -dc if reverse else dc)
        if d == "right":
            dc = -1 if is_rtl_dir else 1
            return (0, -dc if reverse else dc)
        return (-1 if reverse else 1, 0)

    def _commit_and_move(self, ed: QWidget, dr: int, dc: int) -> None:
        t = self.table
        r = max(0, t.currentRow())
        c = max(0, t.currentColumn())
        delegate = t.itemDelegate()
        if delegate is not None:
            delegate.commitData.emit(ed)
            delegate.closeEditor.emit(ed, QAbstractItemView.EndEditHint.NoHint)

        nr = self._next_visible_row(r, dr) if dr != 0 else r
        nc = self._next_visible_col(c, dc) if dc != 0 else c
        t.setCurrentCell(nr, nc)

    def eventFilter(self, obj, event) -> bool:
        t = getattr(self, "table", None)
        if t is None or (not sip.isValid(t)):
            return False
        et = event.type()

        if obj is t.viewport():
            if et == QEvent.Type.MouseButtonDblClick:
                self._manual_cursor = True
            elif et == QEvent.Type.ChildAdded:
                child = event.child()
                if isinstance(child, (QLineEdit, QComboBox)):
                    child.installEventFilter(self)
            return False

        if obj is t:
            if et == QEvent.Type.KeyPress:
                k = event.key()
                if k == Qt.Key.Key_F2:
                    self._manual_cursor = True
                    return False
                if k in (Qt.Key.Key_Return, Qt.Key.Key_Enter) and t.state() != QAbstractItemView.State.EditingState:
                    dr, dc = self._enter_delta(bool(event.modifiers() & Qt.KeyboardModifier.ShiftModifier))
                    nr = self._next_visible_row(max(0, t.currentRow()), dr) if dr else max(0, t.currentRow())
                    nc = self._next_visible_col(max(0, t.currentColumn()), dc) if dc else max(0, t.currentColumn())
                    t.setCurrentCell(nr, nc)
                    return True
                if event.text() and not (event.modifiers() & (Qt.KeyboardModifier.ControlModifier | Qt.KeyboardModifier.AltModifier)):
                    self._manual_cursor = False
            return False

        if isinstance(obj, (QLineEdit, QComboBox)) and et == QEvent.Type.KeyPress:
            k = event.key()
            mods = event.modifiers()
            is_rtl_dir = (t.layoutDirection() == Qt.LayoutDirection.RightToLeft)

            if k in (Qt.Key.Key_Return, Qt.Key.Key_Enter):
                dr, dc = self._enter_delta(bool(mods & Qt.KeyboardModifier.ShiftModifier))
                self._commit_and_move(obj, dr, dc)
                return True

            if k in (Qt.Key.Key_Tab, Qt.Key.Key_Backtab):
                forward = (k == Qt.Key.Key_Tab) and not (mods & Qt.KeyboardModifier.ShiftModifier)
                self._commit_and_move(obj, 0, 1 if forward else -1)
                return True

            if isinstance(obj, QLineEdit):
                if k == Qt.Key.Key_Up:
                    self._commit_and_move(obj, -1, 0)
                    return True
                if k == Qt.Key.Key_Down:
                    self._commit_and_move(obj, 1, 0)
                    return True
                if k in (Qt.Key.Key_Left, Qt.Key.Key_Right):
                    # السماح بتحريك مؤشر النص بالأسهم أثناء كتابة المعادلات أو بعد F2/النقر المزدوج
                    if self._manual_cursor or obj.text().lstrip().startswith("="):
                        return False
                    dc = (1 if k == Qt.Key.Key_Left else -1) if is_rtl_dir else (-1 if k == Qt.Key.Key_Left else 1)
                    self._commit_and_move(obj, 0, dc)
                    return True

        return False


class SheetTableWidget(QTableWidget):
    """جدول الورقة الواحدة بكل الميزات الاحترافية."""

    zoom_wheel_requested = Signal(int)
    fill_handle_dragged = Signal(int, int, int, int, int, int)
    stepper_clicked = Signal(int, int, int)
    cell_hovered = Signal(int, int)

    DEFAULT_COL_W = 105
    DEFAULT_ROW_H = 28

    def __init__(
        self,
        rows: int = 80,
        cols: int = 24,
        font_size: int = 11,
        show_grid: bool = True,
        theme_name: str = "pearl_day",
        lang: str = "ar",
    ):
        super().__init__(rows, cols)
        self.theme_name = theme_name
        self.base_font_size = font_size
        self.zoom_factor: float = 1.0
        self._base_col_widths: dict[int, int] = {}
        self._base_row_heights: dict[int, int] = {}

        self.undo_stack: list = []
        self.redo_stack: list = []
        self.cond_rules: list[dict] = []
        self.duplicate_cache: set[str] = set()

        self.bg_path: str | None = None
        self.bg_pixmap: QPixmap | None = None
        self.bg_opacity: float = 0.15
        self.bg_fit: str = "contain"
        self.bg_crop = None
        self.bg_angle: float = 0.0
        self.bg_rect: QRect | None = None

        self.is_locked: bool = False
        self.lock_hash: str = ""
        self.editable_ranges: list[tuple[int, int, int, int]] = []

        self.is_top_frozen: bool = False
        self.frozen_rows: int = 0
        self.frozen_cols: int = 0
        self._frozen_row_idx: int = 0
        self._frozen_backup: list[str] = []

        self.is_autofit: bool = True
        self._autofit_pending_cols = set()
        self._autofit_timer = QTimer(self)
        self._autofit_timer.setSingleShot(True)
        self._autofit_timer.timeout.connect(self._apply_pending_autofit)
        self._duplicate_timer = QTimer(self)
        self._duplicate_timer.setSingleShot(True)
        self._duplicate_timer.timeout.connect(self._refresh_duplicates_now)
        self._saved_col_widths: list[int] = []
        self._saved_row_heights: list[int] = []

        self.show_formulas_mode: bool = False
        self.focus_tunnel_enabled: bool = False
        self.formula_layer_frozen: bool = False
        self.visual_precision: int | None = None
        self._col_unit_specs: dict[int, dict] = {}
        self._twin_radar_matches: set[tuple[int, int]] = set()
        self.enter_direction: str = "down"
        self.view_mode: str = "normal"  # normal | page_layout | page_break
        self.show_ruler: bool = False
        self.audit_arrows: list[dict] = []

        self.custom_print_area: tuple[int, int, int, int] | None = None
        self.print_titles_rows: int = 0
        self.print_gridlines: bool = True
        self.print_headers: bool = False
        self.print_margins_preset: str = "normal"  # normal | wide | narrow
        self.print_header_text: str = ""
        self.print_footer_text: str = ""
        self.print_scale_percent: int = 100
        self.print_fit_width: int = 0
        self.print_fit_height: int = 0
        self.manual_row_breaks: set[int] = set()
        self.manual_col_breaks: set[int] = set()

        self._hover_rc: tuple[int, int] | None = None
        self._stepper_rects = None
        self._fill_handle_rect: QRect | None = None
        self._fill_dragging: bool = False
        self._fill_src_range: tuple[int, int, int, int] | None = None
        self._fill_target_range: tuple[int, int, int, int] | None = None

        self.formula_engine = FormulaEngine(self.get_raw_cell_text)

        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft if is_rtl(lang) else Qt.LayoutDirection.LeftToRight)
        self.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
        self.setShowGrid(show_grid)
        self.setWordWrap(False)
        self.setMouseTracking(True)
        self.viewport().setMouseTracking(True)
        self.viewport().setAutoFillBackground(False)
        self.setStyleSheet(get_excel_table_stylesheet(theme_name))
        self.setFont(QFont("Tahoma", font_size))

        self.cell_delegate = CellDelegate(self, is_dark=(theme_name != "pearl_day"))
        self.setItemDelegate(self.cell_delegate)

        self.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Interactive)
        self.horizontalHeader().setHighlightSections(True)
        self.verticalHeader().setHighlightSections(True)
        self.horizontalHeader().setDefaultSectionSize(self.DEFAULT_COL_W)
        self.verticalHeader().setDefaultSectionSize(self.DEFAULT_ROW_H)
        self.refresh_headers()

        self._true_freeze_installed = True
        self._fast_nav_installed = True
        self.verticalHeader().sectionClicked.connect(lambda row: self._select_header_section(row, True))
        self.horizontalHeader().sectionClicked.connect(lambda col: self._select_header_section(col, False))
        self._frozen_overlay = _FrozenRowOverlay(self)
        self._frozen_col_overlay = _FrozenColOverlay(self)
        self._frozen_corner_overlay = _FrozenPaneView(self, "corner")
        self._fast_nav_filter = _FastSheetNavFilter(self)
        self.installEventFilter(self._fast_nav_filter)
        self.viewport().installEventFilter(self._fast_nav_filter)

        self.verticalScrollBar().valueChanged.connect(lambda _v: self.sync_frozen_overlays())
        self.horizontalScrollBar().valueChanged.connect(lambda _v: self.sync_frozen_overlays())
        self.horizontalHeader().sectionResized.connect(lambda *_: self._schedule_freeze_sync())
        self.verticalHeader().sectionResized.connect(lambda *_: self._schedule_freeze_sync())
        self.itemSelectionChanged.connect(lambda: self.viewport().update())
        self.currentCellChanged.connect(lambda *_: self.viewport().update())

    def set_sheet_lookup_fn(self, fn) -> None:
        self.formula_engine.set_sheet_lookup(fn)

    def get_raw_cell_text(self, r: int, c: int) -> str:
        it = self.item(r, c)
        if not it:
            return ""
        raw_f = it.data(ROLE_FORMULA)
        if isinstance(raw_f, str) and raw_f.startswith("="):
            return raw_f
        return it.text()

    def recalculate_dependents(self, changed_cells: list[tuple[int, int]]) -> None:
        """إعادة حساب الخلايا المعتمدة على الخلايا المعدّلة فقط."""
        if not changed_cells:
            return
        for r, c in changed_cells:
            self.formula_engine.invalidate_cell(r, c)
        targets = self.formula_engine.get_transitive_dependents(changed_cells)
        if not targets:
            return
        self.blockSignals(True)
        try:
            for r, c in targets:
                it = self.item(r, c)
                if it is not None:
                    raw_f = it.data(ROLE_FORMULA)
                    if isinstance(raw_f, str) and raw_f.startswith("="):
                        it.setText(self.formula_engine.evaluate_cell(r, c))
        finally:
            self.blockSignals(False)
        self.refresh_duplicates_cache()
        self.viewport().update()

    def recalculate_all(self) -> None:
        """إعادة حساب جميع الخلايا التي تحتوي على معادلات (=)."""
        formula_cells: list[tuple[int, int, QTableWidgetItem]] = []
        for r in range(self.rowCount()):
            for c in range(self.columnCount()):
                it = self.item(r, c)
                if it is not None:
                    raw_f = it.data(ROLE_FORMULA)
                    if isinstance(raw_f, str) and raw_f.startswith("="):
                        formula_cells.append((r, c, it))
        if not formula_cells:
            return

        self.formula_engine._visiting.clear()
        self.formula_engine.clear_cache()

        self.blockSignals(True)
        try:
            for r, c, it in formula_cells:
                it.setText(self.formula_engine.evaluate_cell(r, c))
        finally:
            self.blockSignals(False)
        self.refresh_duplicates_cache()
        self.viewport().update()

    def selectRow(self, row):
        if not 0 <= row < self.rowCount(): return
        index = self.model().index(row, 0)
        self.selectionModel().setCurrentIndex(index, QItemSelectionModel.SelectionFlag.ClearAndSelect | QItemSelectionModel.SelectionFlag.Rows)

    def selectColumn(self, col):
        if not 0 <= col < self.columnCount(): return
        index = self.model().index(0, col)
        self.selectionModel().setCurrentIndex(index, QItemSelectionModel.SelectionFlag.ClearAndSelect | QItemSelectionModel.SelectionFlag.Columns)

    def _select_header_section(self, section, row):
        from PySide6.QtWidgets import QApplication
        modifiers = QApplication.keyboardModifiers()
        model, selection = self.model(), self.selectionModel()
        if row:
            first, last = model.index(section,0), model.index(section,self.columnCount()-1)
            anchor = self.currentRow()
        else:
            first, last = model.index(0,section), model.index(self.rowCount()-1,section)
            anchor = self.currentColumn()
        flags = QItemSelectionModel.SelectionFlag.ClearAndSelect
        if modifiers & Qt.KeyboardModifier.ControlModifier: flags = QItemSelectionModel.SelectionFlag.Toggle
        elif modifiers & Qt.KeyboardModifier.ShiftModifier and anchor >= 0:
            if row: first,last=model.index(min(anchor,section),0),model.index(max(anchor,section),self.columnCount()-1)
            else: first,last=model.index(0,min(anchor,section)),model.index(self.rowCount()-1,max(anchor,section))
        selection.select(QItemSelection(first,last),flags)
        selection.setCurrentIndex(model.index(section,0) if row else model.index(0,section),QItemSelectionModel.SelectionFlag.NoUpdate)

    def _schedule_freeze_sync(self):
        self._freeze_content_revision = getattr(self, '_freeze_content_revision', 0) + 1
        if getattr(self, '_freeze_sync_pending', False): return
        self._freeze_sync_pending = True
        def run():
            self._freeze_sync_pending = False
            self.sync_frozen_overlays()
        QTimer.singleShot(0, self, run)

    def setRowHidden(self, row, hidden):
        super().setRowHidden(row, hidden)
        self._schedule_freeze_sync()

    def setColumnHidden(self, col, hidden):
        super().setColumnHidden(col, hidden)
        self._schedule_freeze_sync()

    def setSpan(self, row, col, rows, cols):
        super().setSpan(row, col, rows, cols)
        self.viewport().update()
        self._schedule_freeze_sync()

    def clearSpans(self):
        super().clearSpans()
        self._schedule_freeze_sync()

    def set_freeze_panes(self, rows=0, cols=0, row_idx=0):
        self._frozen_row_idx = max(0, min(self.rowCount()-1, int(row_idx)))
        self.frozen_rows = max(0, min(self.rowCount()-self._frozen_row_idx, int(rows)))
        self.frozen_cols = max(0, min(self.columnCount(), int(cols)))
        self.is_top_frozen = self.frozen_rows > 0
        self._frozen_backup = []
        self.sync_frozen_overlays()

    def sync_frozen_overlays(self):
        if not hasattr(self, '_frozen_corner_overlay') or getattr(self, '_syncing_freeze', False): return
        self._syncing_freeze = True
        try:
            vp = self.viewport()
            row_h = min(vp.height(), sum(self.rowHeight(r) for r in range(self._frozen_row_idx, min(self.rowCount(), self._frozen_row_idx+self.frozen_rows)) if not self.isRowHidden(r)))
            col_w = min(vp.width(), sum(self.columnWidth(c) for c in range(min(self.columnCount(), self.frozen_cols)) if not self.isColumnHidden(c)))
            x = vp.x()+vp.width()-col_w if self.layoutDirection()==Qt.LayoutDirection.RightToLeft else vp.x()
            for pane, enabled, geometry in [
                (self._frozen_overlay, row_h > 0, QRect(vp.x(), vp.y(), vp.width(), row_h)),
                (self._frozen_col_overlay, col_w > 0, QRect(x, vp.y(), col_w, vp.height())),
                (self._frozen_corner_overlay, row_h > 0 and col_w > 0, QRect(x, vp.y(), col_w, row_h))]:
                if enabled:
                    pane.sync_content();pane.setGeometry(geometry);pane.show();pane.raise_()
                else: pane.hide()
        finally: self._syncing_freeze = False

    def apply_zoom(self, zoom_percent: int) -> None:
        new_factor = max(0.5, min(2.0, zoom_percent / 100.0))
        if abs(self.zoom_factor - new_factor) < 0.005:
            return
        old_factor = self.zoom_factor if self.zoom_factor > 0 else 1.0

        for c in range(self.columnCount()):
            cur_w = self.columnWidth(c)
            if c not in self._base_col_widths:
                self._base_col_widths[c] = max(35, int(round(cur_w / old_factor)))
        for r in range(self.rowCount()):
            cur_h = self.rowHeight(r)
            if r not in self._base_row_heights:
                self._base_row_heights[r] = max(20, int(round(cur_h / old_factor)))

        self.zoom_factor = new_factor
        cur_family = self.font().family() or "Tahoma"
        self.setFont(QFont(cur_family, self.base_font_size))
        self.horizontalHeader().setDefaultSectionSize(max(40, int(round(self.DEFAULT_COL_W * new_factor))))
        self.verticalHeader().setDefaultSectionSize(max(18, int(round(self.DEFAULT_ROW_H * new_factor))))

        for c, bw in self._base_col_widths.items():
            if c < self.columnCount():
                self.setColumnWidth(c, max(35, int(round(bw * new_factor))))
        for r, bh in self._base_row_heights.items():
            if r < self.rowCount():
                self.setRowHeight(r, max(18, int(round(bh * new_factor))))

        self.sync_frozen_overlays()
        self.viewport().update()

    def resizeEvent(self, event) -> None:
        super().resizeEvent(event)
        self.sync_frozen_overlays()

    def wheelEvent(self, event) -> None:
        if event.modifiers() & Qt.KeyboardModifier.ControlModifier:
            delta = event.angleDelta().y()
            if delta != 0:
                self.zoom_wheel_requested.emit(10 if delta > 0 else -10)
            event.accept()
            return
        super().wheelEvent(event)

    def _hit_fill_handle(self, pos: QPoint) -> bool:
        hr = getattr(self, "_fill_handle_rect", None)
        if hr is None or not hr.isValid():
            return False
        return hr.adjusted(-5, -5, 5, 5).contains(pos)

    def mousePressEvent(self, event) -> None:
        pos = event.position().toPoint()
        if event.button() == Qt.MouseButton.LeftButton:
            row, col = self.rowAt(pos.y()), self.columnAt(pos.x())
            editor = self.window()
            if hasattr(editor, "formula_input") and getattr(editor, "_formula_edit_target", None) is None:
                if editor.formula_input.hasFocus() and editor.formula_input.text().lstrip().startswith("="):
                    editor._formula_text_edited(editor.formula_input.text())
            if row >= 0 and col >= 0 and hasattr(editor, "_insert_formula_reference"):
                if editor._insert_formula_reference(self, row, col):
                    event.accept()
                    return
            # Formula edited inside a cell must not lose focus on a reference click.
            focus = QApplication.focusWidget()
            if isinstance(focus, QLineEdit) and self.viewport().isAncestorOf(focus):
                if row >= 0 and col >= 0 and focus.text().lstrip().startswith("="):
                    focus.insert(f"{col_index_to_letter(col)}{row + 1}")
                    focus.setFocus()
                    event.accept()
                    return
        if event.button() == Qt.MouseButton.LeftButton:
            sr = self._stepper_rects
            if sr is not None:
                (rc, minus_r, plus_r) = sr
                if minus_r.contains(pos):
                    self.stepper_clicked.emit(rc[0], rc[1], -1)
                    event.accept()
                    return
                if plus_r.contains(pos):
                    self.stepper_clicked.emit(rc[0], rc[1], 1)
                    event.accept()
                    return

            if self._hit_fill_handle(pos):
                ranges = self.selectedRanges()
                if ranges:
                    rng = ranges[0]
                    src = (rng.topRow(), rng.leftColumn(), rng.bottomRow(), rng.rightColumn())
                else:
                    cr, cc = max(0, self.currentRow()), max(0, self.currentColumn())
                    src = (cr, cc, cr, cc)
                self._fill_dragging = True
                self._fill_src_range = src
                self._fill_target_range = src
                self.viewport().setCursor(Qt.CursorShape.CrossCursor)
                self.viewport().update()
                event.accept()
                return

        super().mousePressEvent(event)

    def mouseMoveEvent(self, event) -> None:
        pos = event.position().toPoint()
        if self._fill_dragging and self._fill_src_range is not None:
            r1, c1, r2, c2 = self._fill_src_range
            idx = self.indexAt(pos)
            if idx.isValid():
                tr, tc = idx.row(), idx.column()
                dr = max(0, tr - r2)
                dc = max(0, tc - c2)
                if dr == 0 and dc == 0:
                    self._fill_target_range = (r1, c1, r2, c2)
                elif dr >= dc:
                    self._fill_target_range = (r1, c1, max(r2, tr), c2)
                else:
                    self._fill_target_range = (r1, c1, r2, max(c2, tc))
                self.viewport().update()
            event.accept()
            return

        if self._hit_fill_handle(pos):
            self.viewport().setCursor(Qt.CursorShape.CrossCursor)
        else:
            self.viewport().unsetCursor()

        idx = self.indexAt(pos)
        new_rc = (idx.row(), idx.column()) if idx.isValid() else None
        if new_rc != self._hover_rc:
            self._hover_rc = new_rc
            if new_rc is not None:
                self.cell_hovered.emit(new_rc[0], new_rc[1])
            self.viewport().update()

        super().mouseMoveEvent(event)

    def mouseReleaseEvent(self, event) -> None:
        if self._fill_dragging and event.button() == Qt.MouseButton.LeftButton:
            self._fill_dragging = False
            src = self._fill_src_range
            dst = self._fill_target_range
            self._fill_src_range = None
            self._fill_target_range = None
            self.viewport().unsetCursor()
            self.viewport().update()
            if src and dst and dst != src:
                self.fill_handle_dragged.emit(src[0], src[1], src[2], src[3], dst[2], dst[3])
            event.accept()
            return
        super().mouseReleaseEvent(event)

    def leaveEvent(self, event) -> None:
        if self._hover_rc is not None:
            self._hover_rc = None
            self._stepper_rects = None
            self.viewport().update()
        super().leaveEvent(event)

    def refresh_headers(self) -> None:
        self.setHorizontalHeaderLabels([col_index_to_letter(c) for c in range(self.columnCount())])

    def set_background_commit(self, path: str | None, rect: QRect | None, angle: float, opacity: float) -> None:
        pixmap = load_sheet_pixmap(path) if path and os.path.isfile(path) else None
        if path and pixmap is None:
            raise ValueError("صورة الخلفية غير موجودة")
        opacity, angle = float(opacity), float(angle)
        if not math.isfinite(opacity) or not math.isfinite(angle):
            raise ValueError("قيم الخلفية يجب أن تكون أرقاماً صالحة")
        self.bg_path = path
        self.bg_pixmap = pixmap
        self.bg_rect = QRect(rect) if rect is not None else None
        self.bg_angle = angle % 360
        self.bg_opacity = max(0.0, min(1.0, opacity))
        self._bg_render_cache = None
        self.viewport().update()

    def refresh_duplicates_cache(self) -> None:
        if not any(isinstance(r, dict) and r.get("op") == "duplicate" for r in self.cond_rules):
            self._duplicate_timer.stop()
            self.duplicate_cache.clear()
            return
        self._duplicate_timer.start(100)

    def _refresh_duplicates_now(self):
        seen, duplicates = set(), set()
        for row in range(self.rowCount()):
            for col in range(self.columnCount()):
                item = self.item(row, col)
                if item and item.text().strip():
                    value = item.text().strip()
                    if value in seen:
                        duplicates.add(value)
                    seen.add(value)
        self.duplicate_cache = duplicates
        self.viewport().update()

    def schedule_autofit(self, columns=None):
        if not self.is_autofit:
            return
        self._autofit_pending_cols.update(range(self.columnCount()) if columns is None else columns)
        self._autofit_timer.start(100)

    def _apply_pending_autofit(self):
        columns, self._autofit_pending_cols = sorted(self._autofit_pending_cols), set()
        self.fit_columns(columns)

    def fit_columns(self, columns=None):
        for col in (range(self.columnCount()) if columns is None else columns):
            if not 0 <= col < self.columnCount():
                continue
            width = 72
            for row in range(self.rowCount()):
                item = self.item(row, col)
                if item is None or self.columnSpan(row, col) > 1:
                    continue
                text = item.text()
                spec = item.data(ROLE_NUMBER_FORMAT)
                if spec:
                    text = format_number_display(text, spec)
                font = item.font()
                if font.pointSizeF() <= 0:
                    font = self.font()
                metrics = QFontMetrics(font)
                width = max(width, max((metrics.horizontalAdvance(line) for line in text.splitlines()), default=0) + 28)
            self.setColumnWidth(col, min(4096, width))
        self.viewport().update()

    def _cell_center_in_vp(self, row: int, col: int) -> QPoint:
        x = self.columnViewportPosition(col) + self.columnWidth(col) // 2
        y = self.rowViewportPosition(row) + self.rowHeight(row) // 2
        return QPoint(x, y)

    def paintEvent(self, event) -> None:
        painter = QPainter(self.viewport())
        painter.setRenderHint(QPainter.RenderHint.SmoothPixmapTransform)
        base_color = QColor("#FFFFFF") if self.theme_name == "pearl_day" else QColor("#202326")
        painter.fillRect(event.rect(), base_color)

        if self.bg_pixmap and not self.bg_pixmap.isNull():
            painter.save()
            painter.setOpacity(self.bg_opacity)
            vp_rect = self.viewport().rect()
            target_rect = self.bg_rect if self.bg_rect else QRect(
                vp_rect.width() // 4, vp_rect.height() // 4, vp_rect.width() // 2, vp_rect.height() // 2
            )
            pixmap = self.bg_pixmap
            if self.bg_crop is not None:
                pixmap = pixmap.copy(QRect(*self.bg_crop).intersected(pixmap.rect()))
            mode = {"contain": Qt.AspectRatioMode.KeepAspectRatio,
                    "cover": Qt.AspectRatioMode.KeepAspectRatioByExpanding,
                    "stretch": Qt.AspectRatioMode.IgnoreAspectRatio}.get(self.bg_fit, Qt.AspectRatioMode.KeepAspectRatio)
            key = (pixmap.cacheKey(), target_rect.width(), target_rect.height(), self.bg_fit, str(self.bg_crop))
            cached = getattr(self, "_bg_render_cache", None)
            if cached is None or cached[0] != key:
                scaled = pixmap.scaled(target_rect.size(), mode, Qt.TransformationMode.SmoothTransformation)
                if self.bg_fit == "cover":
                    scaled = scaled.copy((scaled.width()-target_rect.width())//2,
                                         (scaled.height()-target_rect.height())//2,
                                         target_rect.width(), target_rect.height())
                self._bg_render_cache = (key, scaled)
            else:
                scaled = cached[1]
            painter.setClipRect(target_rect)
            painter.translate(target_rect.center())
            painter.rotate(self.bg_angle)
            painter.drawPixmap(int(-scaled.width() / 2), int(-scaled.height() / 2), scaled)
            painter.restore()
        painter.end()

        super().paintEvent(event)

        need_overlay = bool(
            (self._fill_dragging and self._fill_target_range)
            or self.view_mode != "normal"
            or self.manual_row_breaks
            or self.manual_col_breaks
            or self.show_ruler
            or self.audit_arrows
        )
        if not need_overlay:
            return

        ov = QPainter(self.viewport())
        ov.setRenderHint(QPainter.RenderHint.Antialiasing)

        if self._fill_dragging and self._fill_target_range:
            r1, c1, r2, c2 = self._fill_target_range
            tl = self.visualRect(self.model().index(r1, c1))
            br = self.visualRect(self.model().index(r2, c2))
            box = tl.united(br)
            ov.setPen(QPen(QColor("#107C41"), 2, Qt.PenStyle.DashLine))
            ov.fillRect(box, QColor(16, 124, 65, 28))
            ov.drawRect(box.adjusted(1, 1, -1, -1))

        if self.view_mode in ("page_break", "page_layout"):
            col_pen = QPen(QColor("#2563EB"), 1.5, Qt.PenStyle.DashLine)
            ov.setPen(col_pen)
            for r in range(25, self.rowCount(), 25):
                y = self.rowViewportPosition(r)
                if 0 <= y <= self.viewport().height():
                    ov.drawLine(0, y, self.viewport().width(), y)
            for c in range(8, self.columnCount(), 8):
                x = self.columnViewportPosition(c)
                if 0 <= x <= self.viewport().width():
                    ov.drawLine(x, 0, x, self.viewport().height())

        if self.manual_row_breaks or self.manual_col_breaks:
            ov.setPen(QPen(QColor("#0284C7"), 2, Qt.PenStyle.SolidLine))
            for r in self.manual_row_breaks:
                if 0 <= r < self.rowCount():
                    y = self.rowViewportPosition(r)
                    if 0 <= y <= self.viewport().height():
                        ov.drawLine(0, y, self.viewport().width(), y)
            for c in self.manual_col_breaks:
                if 0 <= c < self.columnCount():
                    x = self.columnViewportPosition(c)
                    if 0 <= x <= self.viewport().width():
                        ov.drawLine(x, 0, x, self.viewport().height())

        if self.show_ruler:
            vp_w = self.viewport().width()
            is_dark = (self.theme_name != "pearl_day")
            ov.fillRect(QRect(0, 0, vp_w, 15), QColor(15, 23, 42, 200) if is_dark else QColor(241, 245, 249, 225))
            ov.setPen(QPen(QColor("#94A3B8"), 1))
            ov.drawLine(0, 15, vp_w, 15)
            ov.setFont(QFont("Tahoma", 7))
            step_px = 40
            for idx, x in enumerate(range(0, vp_w, step_px)):
                ov.drawLine(x, 8, x, 15)
                ov.drawText(x + 2, 11, f"{idx}cm")
                if x + 20 < vp_w:
                    ov.drawLine(x + 20, 11, x + 20, 15)

        if self.audit_arrows:
            rcnt, ccnt = self.rowCount(), self.columnCount()
            for arr in self.audit_arrows:
                fr1, fc1, fr2, fc2 = arr["from"]
                tr_i, tc_i = arr["to"]
                if not (0 <= fr1 <= fr2 < rcnt and 0 <= fc1 <= fc2 < ccnt and 0 <= tr_i < rcnt and 0 <= tc_i < ccnt):
                    continue
                p_from = self._cell_center_in_vp(fr1, fc1)
                p_to = self._cell_center_in_vp(tr_i, tc_i)
                col = QColor(arr.get("color", "#2563EB"))
                if fr2 > fr1 or fc2 > fc1:
                    r_tl = self.visualRect(self.model().index(fr1, fc1))
                    r_br = self.visualRect(self.model().index(fr2, fc2))
                    rng_box = r_tl.united(r_br)
                    ov.setPen(QPen(col, 1.5))
                    ov.drawRect(rng_box.adjusted(1, 1, -1, -1))
                    p_from = rng_box.center()

                ov.setPen(QPen(col, 1.8))
                ov.setBrush(col)
                ov.drawEllipse(p_from, 3, 3)
                ov.drawLine(p_from, p_to)
                dx, dy = p_to.x() - p_from.x(), p_to.y() - p_from.y()
                length = (dx * dx + dy * dy) ** 0.5 or 1.0
                ux, uy = dx / length, dy / length
                px, py = -uy, ux
                tip = p_to
                b1 = QPoint(int(tip.x() - ux * 8 + px * 4), int(tip.y() - uy * 8 + py * 4))
                b2 = QPoint(int(tip.x() - ux * 8 - px * 4), int(tip.y() - uy * 8 - py * 4))
                ov.drawPolygon(QPolygon([tip, b1, b2]))

        ov.end()


def _save_workbook_impl(editor, path: str) -> str:
    if path.lower().endswith(".xlsx") and HAS_OPENPYXL:
        wb = openpyxl.Workbook()
        wb.remove(wb.active)
        for idx in range(editor.sheets_tabs.count()):
            t: SheetTableWidget = editor.sheets_tabs.widget(idx)
            safe_title = re.sub(r"[:\\/?*\[\]]", "_", editor.sheets_tabs.tabText(idx)).strip()[:31] or f"Sheet{idx + 1}"
            ws = wb.create_sheet(title=safe_title)
            ws.views.sheetView[0].rightToLeft = (t.layoutDirection() == Qt.LayoutDirection.RightToLeft)
            ws.views.sheetView[0].showGridLines = t.showGrid()
            ws.print_options.gridLines = bool(getattr(t, "print_gridlines", True))
            ws.print_options.headings = bool(getattr(t, "print_headers", False))
            if getattr(t, "print_titles_rows", 0) > 0:
                try:
                    ws.print_title_rows = f"1:{int(t.print_titles_rows)}"
                except Exception:
                    pass
            if t.frozen_rows > 0 or t.frozen_cols > 0:
                fr_row = (t._frozen_row_idx + 2) if (t.frozen_rows > 0 and t._frozen_row_idx > 0) else (t.frozen_rows + 1)
                ws.freeze_panes = f"{col_index_to_letter(t.frozen_cols)}{fr_row}"

            for c in range(t.columnCount()):
                base_w = t._base_col_widths.get(c, int(round(t.columnWidth(c) / max(0.5, t.zoom_factor))))
                ws.column_dimensions[col_index_to_letter(c)].width = max(8, round(base_w / 7.5, 1))
                ws.column_dimensions[col_index_to_letter(c)].hidden = t.isColumnHidden(c)

            dv_groups: dict[tuple[str, ...], list[str]] = {}
            merged_cells = set()
            for r in range(t.rowCount()):
                ws.row_dimensions[r + 1].hidden = t.isRowHidden(r)
                base_h = t._base_row_heights.get(r, int(round(t.rowHeight(r) / max(0.5, t.zoom_factor))))
                if base_h != t.DEFAULT_ROW_H:
                    ws.row_dimensions[r + 1].height = round(base_h * 0.75, 1)
                for c in range(t.columnCount()):
                    if (r,c) in merged_cells:continue
                    r_sp, c_sp = t.rowSpan(r, c), t.columnSpan(r, c)
                    if r_sp > 1 or c_sp > 1:
                        try:
                            ws.merge_cells(start_row=r + 1, start_column=c + 1, end_row=r + r_sp, end_column=c + c_sp)
                            merged_cells.update((rr,cc) for rr in range(r,r+r_sp) for cc in range(c,c+c_sp) if (rr,cc)!=(r,c))
                        except Exception:
                            raise

                    it = t.item(r, c)
                    if not it:
                        continue
                    raw = t.get_raw_cell_text(r, c)
                    has_bg = it.background().style() != Qt.BrushStyle.NoBrush
                    has_fg = it.foreground().style() != Qt.BrushStyle.NoBrush
                    b_spec = it.data(ROLE_BORDER)
                    cmt = it.data(ROLE_COMMENT)
                    lnk = it.data(ROLE_HYPERLINK)
                    drp = it.data(ROLE_DROPDOWN)
                    has_extra = bool(cmt or lnk or drp or it.data(ROLE_NUMBER_FORMAT) or it.data(ROLE_EXCEL_SOURCE))

                    if raw == "" and not (it.font().bold() or it.font().italic() or it.font().underline() or it.font().strikeOut() or has_bg or has_fg or b_spec or has_extra):
                        continue

                    value = _to_excel_cell_value(raw)
                    source = it.data(ROLE_EXCEL_SOURCE)
                    if isinstance(source,dict) and raw == source.get('raw'):
                        import datetime
                        kind=source.get('kind');payload=source.get('value')
                        if kind=='datetime':value=datetime.datetime.fromisoformat(payload)
                        elif kind=='date':value=datetime.date.fromisoformat(payload)
                        elif kind=='time':value=datetime.time.fromisoformat(payload)
                        elif kind=='bool':value=bool(payload)
                        elif kind=='timedelta':value=datetime.timedelta(seconds=float(payload))
                    cell = ws.cell(row=r + 1, column=c + 1, value=value)
                    number_format = it.data(ROLE_NUMBER_FORMAT)
                    if number_format:
                        from excel_features import excel_number_format
                        cell.number_format = excel_number_format(number_format)
                    if isinstance(source,dict) and number_format == source.get('display_spec'):
                        cell.number_format = source.get('pattern','General')
                    fg_hex = it.foreground().color().name().lstrip("#") if has_fg and it.foreground().color().isValid() else None
                    cell.font = XLFont(
                        name=it.font().family(),
                        size=it.font().pointSize() or t.base_font_size or 11,
                        bold=it.font().bold(),
                        italic=it.font().italic(),
                        underline="single" if it.font().underline() else None,
                        strike=it.font().strikeOut(),
                        color=fg_hex,
                    )
                    if has_bg:
                        if it.background().gradient() and it.background().gradient().stops():
                            cell.fill = PatternFill("solid", fgColor=it.background().gradient().stops()[0][1].name().lstrip("#"))
                        elif it.background().color().isValid():
                            cell.fill = PatternFill("solid", fgColor=it.background().color().name().lstrip("#"))

                    af = Qt.AlignmentFlag(it.textAlignment())
                    h_s = "center" if (af & Qt.AlignmentFlag.AlignHCenter) else ("left" if (af & Qt.AlignmentFlag.AlignLeft) else "right")
                    v_s = "top" if (af & Qt.AlignmentFlag.AlignTop) else ("bottom" if (af & Qt.AlignmentFlag.AlignBottom) else "center")
                    cell.alignment = Alignment(horizontal=h_s, vertical=v_s, wrap_text=t.wordWrap())

                    if isinstance(b_spec, dict):
                        st_map = {"solid": "thin", "dash": "dashed", "dot": "dotted"}
                        s_type = st_map.get(b_spec.get("style", "solid"), "thin")
                        if float(b_spec.get("width", 1.5)) >= 2.5:
                            s_type = "thick"
                        b_col = str(b_spec.get("color", "#000000")).lstrip("#")
                        side = Side(style=s_type, color=b_col)
                        edges = set(b_spec.get("edges", []))
                        if edges or b_spec.get("double_bottom"):
                            cell.border = Border(
                                top=side if "top" in edges else None,
                                bottom=Side(style="double", color=b_col) if b_spec.get("double_bottom") else (side if "bottom" in edges else None),
                                left=side if "left" in edges else None,
                                right=side if "right" in edges else None,
                            )

                    if cmt:
                        cell.comment = Comment(str(cmt), "Workbook")
                    if lnk:
                        cell.hyperlink = str(lnk)
                    if isinstance(drp, list) and drp:
                        key_opts = tuple(str(x).replace('"', "'") for x in drp if str(x).strip())
                        if key_opts:
                            dv_groups.setdefault(key_opts, []).append(cell.coordinate)

            for opts_tuple, coords in dv_groups.items():
                kept_opts: list[str] = []
                cur_len = 0
                for opt in opts_tuple:
                    add_len = len(opt) + (1 if kept_opts else 0)
                    if cur_len + add_len > 250:
                        break
                    kept_opts.append(opt)
                    cur_len += add_len
                if not kept_opts:
                    continue
                dv = DataValidation(type="list", formula1=f'"{",".join(kept_opts)}"', allow_blank=True)
                ws.add_data_validation(dv)
                for coord in coords:
                    dv.add(coord)

        from openpyxl.workbook.defined_name import DefinedName
        from openpyxl.utils.cell import quote_sheetname
        for name, reference in getattr(editor,'_named_ranges',{}).items():
            if not isinstance(reference,str) or not reference:continue
            attr_text = reference if '!' in reference else quote_sheetname(wb.sheetnames[0])+'!'+reference
            wb.defined_names.add(DefinedName(name,attr_text=attr_text))
        wb.save(path)
        wb.close()
        # حساب القيم المخزنة (cached values) عبر Formualizer إن توفرت؛ الفشل لا يمنع الحفظ.
        try:
            from formualizer_bridge import apply_cached_values_to_xlsx
            apply_cached_values_to_xlsx(path)
        except Exception:
            pass
        return path

    if not path.lower().endswith(".csv"):
        path += ".csv"
    t = editor.current_table()
    with open(path, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.writer(f)
        # Read each row once instead of scanning the whole sheet for the last row.
        n_cols = t.columnCount()
        rows_out = []
        last_row = -1
        for r in range(t.rowCount()):
            row_vals = []
            for c in range(n_cols):
                it = t.item(r, c)
                # CSV exports the calculated value shown on screen, not the formula.
                raw = t.get_raw_cell_text(r, c)
                row_vals.append(it.text() if (it is not None and raw.startswith("=")) else raw)
            while row_vals and row_vals[-1] == "":
                row_vals.pop()
            rows_out.append(row_vals)
            if row_vals:
                last_row = r
        writer.writerows(rows_out[:last_row + 1])
    return path


def _open_workbook_impl(editor, path: str) -> None:
    while editor.sheets_tabs.count() > 0:
        w = editor.sheets_tabs.widget(0)
        editor.sheets_tabs.removeTab(0)
        if w is not None:
            w.deleteLater()

    if path.lower().endswith(".xlsx") and HAS_OPENPYXL:
        wb = openpyxl.load_workbook(path, data_only=False)
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            t = editor.add_new_sheet(sheet_name)
            max_r = ws.max_row or 0
            max_c = ws.max_column or 0
            if (max_r + 15) * (max_c + 5) > 1_000_000 or max_r > 50000 or max_c > 1000:
                wb.close()
                raise ValueError("حجم الورقة يتجاوز الحد الآمن للواجهة؛ استخدم عارض البيانات الضخمة.")
            if max_r > t.rowCount():
                t.setRowCount(max_r + 15)
            if max_c > t.columnCount():
                t.setColumnCount(max_c + 5)
                t.refresh_headers()

            sv = ws.views.sheetView[0] if ws.views and ws.views.sheetView else None
            if sv is not None:
                if sv.rightToLeft is not None:
                    t.setLayoutDirection(Qt.LayoutDirection.RightToLeft if sv.rightToLeft else Qt.LayoutDirection.LeftToRight)
                if sv.showGridLines is not None:
                    t.setShowGrid(bool(sv.showGridLines))

            try:
                if ws.print_options.gridLines is not None:
                    t.print_gridlines = bool(ws.print_options.gridLines)
                if ws.print_options.headings is not None:
                    t.print_headers = bool(ws.print_options.headings)
                if getattr(ws, "print_title_rows", None):
                    nums = re.findall(r"\d+", str(ws.print_title_rows))
                    if nums:
                        t.print_titles_rows = max(0, int(nums[-1]))
            except Exception:
                pass

            for col_letter, col_dim in ws.column_dimensions.items():
                if col_dim.width:
                    try:
                        c_idx = column_index_from_string(str(col_letter)) - 1
                        if 0 <= c_idx < t.columnCount():
                            px_w = max(35, int(round(float(col_dim.width) * 7.5)))
                            t._base_col_widths[c_idx] = px_w
                            t.setColumnWidth(c_idx, px_w)
                            t.setColumnHidden(c_idx, bool(col_dim.hidden))
                    except Exception:
                        pass

            for row_num, row_dim in ws.row_dimensions.items():
                if row_dim.height:
                    try:
                        r_idx = int(row_num) - 1
                        if 0 <= r_idx < t.rowCount():
                            px_h = max(20, int(round(float(row_dim.height) / 0.75)))
                            t._base_row_heights[r_idx] = px_h
                            t.setRowHeight(r_idx, px_h)
                            t.setRowHidden(r_idx, bool(row_dim.hidden))
                    except Exception:
                        pass

            # Hidden dimensions may have zero/default size, and grouped columns
            # are encoded as one dimension spanning several column indices.
            for col_letter, col_dim in ws.column_dimensions.items():
                first = int(col_dim.min or column_index_from_string(str(col_letter))) - 1
                last = int(col_dim.max or first + 1)
                for c_idx in range(max(0, first), min(t.columnCount(), last)):
                    t.setColumnHidden(c_idx, bool(col_dim.hidden))
            for row_num, row_dim in ws.row_dimensions.items():
                r_idx = int(row_num) - 1
                if 0 <= r_idx < t.rowCount():
                    t.setRowHidden(r_idx, bool(row_dim.hidden))

            for r in range(1, max_r + 1):
                for c in range(1, max_c + 1):
                    cell = ws.cell(r, c)
                    val = "" if cell.value is None else str(cell.value)
                    has_fill = bool(cell.fill and cell.fill.fill_type == "solid")
                    b_top = bool(cell.border and cell.border.top and cell.border.top.style)
                    b_bot = bool(cell.border and cell.border.bottom and cell.border.bottom.style)
                    b_lft = bool(cell.border and cell.border.left and cell.border.left.style)
                    b_rgt = bool(cell.border and cell.border.right and cell.border.right.style)
                    has_brd = b_top or b_bot or b_lft or b_rgt
                    has_cmt = bool(cell.comment and cell.comment.text)
                    has_lnk = bool(cell.hyperlink and getattr(cell.hyperlink, "target", None))
                    has_align = bool(cell.alignment and (cell.alignment.horizontal or cell.alignment.vertical))

                    if val or has_fill or has_brd or has_cmt or has_lnk or has_align or cell.number_format != 'General':
                        it = QTableWidgetItem(val)
                        if cell.number_format and cell.number_format != "General":
                            from excel_features import parse_excel_number_format
                            number_format = parse_excel_number_format(cell.number_format)
                            if number_format:
                                it.setData(ROLE_NUMBER_FORMAT, number_format)
                        import datetime
                        native=cell.value;kind=None;payload=None
                        if isinstance(native,bool):kind='bool';payload=native
                        elif isinstance(native,datetime.datetime):kind='datetime';payload=native.isoformat()
                        elif isinstance(native,datetime.date):kind='date';payload=native.isoformat()
                        elif isinstance(native,datetime.time):kind='time';payload=native.isoformat()
                        elif isinstance(native,datetime.timedelta):kind='timedelta';payload=native.total_seconds()
                        it.setData(ROLE_EXCEL_SOURCE,{'raw':val,'kind':kind,'value':payload,
                                   'pattern':cell.number_format,'display_spec':it.data(ROLE_NUMBER_FORMAT)})
                        if val.startswith("="):
                            it.setData(ROLE_FORMULA, val)
                        if cell.font:
                            f = QFont(cell.font.name or "Tahoma", int(cell.font.size or t.base_font_size or 11))
                            f.setBold(bool(cell.font.bold))
                            f.setItalic(bool(cell.font.italic))
                            f.setUnderline(bool(cell.font.underline))
                            f.setStrikeOut(bool(cell.font.strike))
                            it.setFont(f)
                            fg_hex = _extract_hex_rgb(cell.font.color)
                            if fg_hex:
                                it.setForeground(QColor(fg_hex))

                        if has_fill:
                            bg_hex = _extract_hex_rgb(cell.fill.fgColor)
                            if bg_hex:
                                it.setBackground(QColor(bg_hex))

                        if has_align:
                            h_map = {"right": Qt.AlignmentFlag.AlignRight, "center": Qt.AlignmentFlag.AlignCenter, "left": Qt.AlignmentFlag.AlignLeft}
                            v_map = {"top": Qt.AlignmentFlag.AlignTop, "center": Qt.AlignmentFlag.AlignVCenter, "bottom": Qt.AlignmentFlag.AlignBottom}
                            h_f = h_map.get(str(cell.alignment.horizontal or "").lower(), Qt.AlignmentFlag.AlignRight if t.layoutDirection() == Qt.LayoutDirection.RightToLeft else Qt.AlignmentFlag.AlignLeft)
                            v_f = v_map.get(str(cell.alignment.vertical or "").lower(), Qt.AlignmentFlag.AlignVCenter)
                            it.setTextAlignment(h_f | v_f)

                        if has_brd:
                            edges = []
                            if b_top: edges.append("top")
                            if b_bot: edges.append("bottom")
                            if b_lft: edges.append("left")
                            if b_rgt: edges.append("right")
                            side_ref = next((s for s in (cell.border.bottom, cell.border.top, cell.border.left, cell.border.right) if s and s.style), None)
                            b_col = _extract_hex_rgb(getattr(side_ref, "color", None)) or ("#E5C158" if t.theme_name != "pearl_day" else "#0F172A")
                            st_val = getattr(side_ref, "style", "thin") or "thin"
                            it.setData(ROLE_BORDER, {
                                "edges": edges, "color": b_col,
                                "width": 2.8 if st_val == "thick" else 1.5,
                                "style": "dash" if "dash" in st_val else ("dot" if "dot" in st_val else "solid"),
                                "double_bottom": (b_bot and cell.border.bottom.style == "double"),
                            })

                        if has_cmt:
                            it.setData(ROLE_COMMENT, cell.comment.text)
                            it.setToolTip(cell.comment.text)
                        if has_lnk:
                            it.setData(ROLE_HYPERLINK, str(cell.hyperlink.target))
                        t.setItem(r - 1, c - 1, it)

            if ws.data_validations:
                for dv in ws.data_validations.dataValidation:
                    if dv.type == "list" and dv.formula1:
                        opts = [x.strip() for x in str(dv.formula1).strip().strip('"').split(",") if x.strip()]
                        if opts and dv.sqref:
                            for rng_str in str(dv.sqref).split():
                                try:
                                    min_c, min_r, max_c, max_r = range_boundaries(rng_str)
                                    for rr in range(max(1, min_r) - 1, min(t.rowCount(), max_r)):
                                        for cc in range(max(1, min_c) - 1, min(t.columnCount(), max_c)):
                                            cell_it = t.item(rr, cc) or QTableWidgetItem("")
                                            if t.item(rr, cc) is None:
                                                t.setItem(rr, cc, cell_it)
                                            cell_it.setData(ROLE_DROPDOWN, opts)
                                except Exception:
                                    pass

            for m_rng in ws.merged_cells.ranges:
                r1_m, c1_m = max(0, m_rng.min_row - 1), max(0, m_rng.min_col - 1)
                rsp = min(t.rowCount() - r1_m, m_rng.max_row - m_rng.min_row + 1)
                csp = min(t.columnCount() - c1_m, m_rng.max_col - m_rng.min_col + 1)
                if rsp > 1 or csp > 1:
                    t.setSpan(r1_m, c1_m, rsp, csp)

            if ws.freeze_panes:
                try:
                    m_col = "".join(ch for ch in str(ws.freeze_panes) if ch.isalpha())
                    m_row = "".join(ch for ch in str(ws.freeze_panes) if ch.isdigit())
                    fr = max(0, int(m_row) - 1) if m_row else 0
                    fc = max(0, column_index_from_string(m_col) - 1) if m_col else 0
                    if fr > 0 or fc > 0:
                        t.set_freeze_panes(fr, fc, 0)
                except Exception:
                    pass

            t.recalculate_all()
            t.refresh_duplicates_cache()
        editor._named_ranges = {name:definition.attr_text for name,definition in wb.defined_names.items()
                                if isinstance(definition.attr_text,str)}
        from pro_productivity import _sync_named_ranges_to_all_sheets
        _sync_named_ranges_to_all_sheets(editor)
        for index in range(editor.sheets_tabs.count()):editor.sheets_tabs.widget(index).recalculate_all()
        wb.close()
    else:
        t = editor.add_new_sheet(os.path.basename(path))
        csv_rows: list[list[str]] = []
        for enc in ("utf-8-sig", "cp1256", "latin-1"):
            try:
                with open(path, "r", encoding=enc) as f:
                    csv_rows = list(csv.reader(f))
                break
            except UnicodeDecodeError:
                continue
        if csv_rows:
            needed_r = len(csv_rows) + 10
            needed_c = max((len(r) for r in csv_rows), default=0) + 4
            if needed_r * needed_c > 1_000_000 or needed_r > 50000 or needed_c > 1000:
                raise ValueError("حجم CSV يتجاوز الحد الآمن للواجهة؛ استخدم عارض البيانات الضخمة.")
            if needed_r > t.rowCount():
                t.setRowCount(needed_r)
            if needed_c > t.columnCount():
                t.setColumnCount(needed_c)
                t.refresh_headers()
            for r, row in enumerate(csv_rows):
                for c, val in enumerate(row):
                    if val == "":
                        continue
                    it = QTableWidgetItem(val)
                    if val.startswith("="):
                        it.setData(ROLE_FORMULA, val)
                    t.setItem(r, c, it)
        t.recalculate_all()


def build_sheet_html_doc(table: SheetTableWidget) -> QTextDocument:
    """بناء مستند طباعة/PDF متكامل يدعم الهوامش، العناوين المتكررة، الرأس والتذييل، والشبكة."""
    direction = "rtl" if table.layoutDirection() == Qt.LayoutDirection.RightToLeft else "ltr"
    area = getattr(table, "custom_print_area", None)
    if area:
        r_lo, r_hi = min(area[0], area[2]), max(area[0], area[2])
        c_lo, c_hi = min(area[1], area[3]), max(area[1], area[3])
    else:
        r_lo, c_lo, r_hi, c_hi = 0, 0, table.rowCount() - 1, table.columnCount() - 1

    visible_rows: list[int] = []
    max_col = -1
    for r in range(max(0, r_lo), min(table.rowCount(), r_hi + 1)):
        if table.isRowHidden(r):
            continue
        row_has_data = False
        for c in range(max(0, c_lo), min(table.columnCount(), c_hi + 1)):
            if table.isColumnHidden(c):
                continue
            it = table.item(r, c)
            has_span = table.rowSpan(r, c) > 1 or table.columnSpan(r, c) > 1
            if it and (it.text().strip() or it.background().style() != Qt.BrushStyle.NoBrush or it.data(ROLE_BORDER)):
                row_has_data = True
                max_col = max(max_col, c)
            elif has_span:
                row_has_data = True
                max_col = max(max_col, min(table.columnCount() - 1, c + table.columnSpan(r, c) - 1))
        if row_has_data:
            visible_rows.append(r)

    visible_cols = [c for c in range(max(0, c_lo), max_col + 1) if not table.isColumnHidden(c)] if max_col >= c_lo else []

    if not visible_rows or not visible_cols:
        doc = QTextDocument()
        doc.setHtml(f"<html dir='{direction}'><body style='font-family:Tahoma;'><p></p></body></html>")
        return doc

    print_grid = bool(getattr(table, "print_gridlines", True))
    print_hdrs = bool(getattr(table, "print_headers", False))
    titles_cnt = max(0, int(getattr(table, "print_titles_rows", 0)))
    hdr_txt = str(getattr(table, "print_header_text", "") or "").strip()
    ftr_txt = str(getattr(table, "print_footer_text", "") or "").strip()

    scale_pct = max(40, min(150, int(getattr(table, "print_scale_percent", 100))))
    if int(getattr(table, "print_fit_width", 0)) == 1 and len(visible_cols) > 8:
        scale_pct = min(scale_pct, max(55, int(round(100 * 8 / len(visible_cols)))))
    scale_f = scale_pct / 100.0

    border_default = "1px solid #CBD5E1" if print_grid else "none"
    pad_px = max(2, int(round(5 * scale_f)))

    html_parts = [f"<html dir='{direction}'><body style='font-family:Tahoma;'>"]
    if hdr_txt:
        html_parts.append(f"<div style='text-align:center;color:#475569;font-size:10pt;margin-bottom:8px;border-bottom:1px solid #CBD5E1;padding-bottom:4px;'>{html.escape(hdr_txt)}</div>")

    covered: set[tuple[int, int]] = set()
    manual_r_breaks = getattr(table, "manual_row_breaks", set())

    def _render_row_html(r: int, force_hdr_cell: bool = False) -> str:
        row_buf = ["<tr>"]
        if print_hdrs:
            row_buf.append(f"<td style='border:1px solid #94A3B8;background-color:#F1F5F9;color:#334155;font-weight:bold;text-align:center;font-size:{max(7, int(round(9*scale_f)))}pt;'>{r + 1}</td>")
        for c in visible_cols:
            if (r, c) in covered:
                continue
            r_sp, c_sp = max(1, table.rowSpan(r, c)), max(1, table.columnSpan(r, c))
            vis_rsp = sum(1 for rr in range(r, min(table.rowCount(), r + r_sp)) if rr in visible_rows)
            vis_csp = sum(1 for cc in range(c, min(table.columnCount(), c + c_sp)) if cc in visible_cols)
            if r_sp > 1 or c_sp > 1:
                for rr in range(r, min(table.rowCount(), r + r_sp)):
                    for cc in range(c, min(table.columnCount(), c + c_sp)):
                        if (rr, cc) != (r, c):
                            covered.add((rr, cc))

            it = table.item(r, c)
            val = html.escape(it.text() if it else "").replace("\n", "<br>")
            styles = [f"border:{border_default}"]

            if it:
                bg = it.background()
                if bg.style() != Qt.BrushStyle.NoBrush:
                    if bg.gradient() and bg.gradient().stops():
                        styles.append(f"background-color:{bg.gradient().stops()[0][1].name()}")
                    elif bg.color().isValid():
                        styles.append(f"background-color:{bg.color().name()}")
                fg = it.foreground()
                if fg.style() != Qt.BrushStyle.NoBrush and fg.color().isValid():
                    styles.append(f"color:{fg.color().name()}")
                elif bg.style() != Qt.BrushStyle.NoBrush and bg.color().isValid():
                    styles.append("color:#0F172A" if bg.color().lightness() > 140 else "color:#FFFFFF")

                f = it.font()
                if f.bold() or force_hdr_cell: styles.append("font-weight:bold")
                if f.italic(): styles.append("font-style:italic")
                if f.underline(): styles.append("text-decoration:underline")
                pt = f.pointSize() if f.pointSize() > 0 else table.base_font_size
                styles.append(f"font-size:{max(6, int(round(pt * scale_f)))}pt")

                af = Qt.AlignmentFlag(it.textAlignment())
                styles.append("text-align:center" if (af & Qt.AlignmentFlag.AlignHCenter) else ("text-align:left" if (af & Qt.AlignmentFlag.AlignLeft) else "text-align:right"))

                b_spec = it.data(ROLE_BORDER)
                if isinstance(b_spec, dict):
                    b_col = html.escape(str(b_spec.get("color", "#0F172A")))
                    b_w = max(1, int(round(float(b_spec.get("width", 1.5)))))
                    b_st = "dashed" if b_spec.get("style") == "dash" else ("dotted" if b_spec.get("style") == "dot" else "solid")
                    for edge in b_spec.get("edges", []):
                        if edge in ("top", "bottom", "left", "right"):
                            styles.append(f"border-{edge}:{b_w}px {b_st} {b_col}")
                    if b_spec.get("double_bottom"):
                        styles.append(f"border-bottom:3px double {b_col}")
            else:
                styles.append(f"font-size:{max(6, int(round(table.base_font_size * scale_f)))}pt")

            tag = "th" if force_hdr_cell else "td"
            span_attrs = (f" rowspan='{vis_rsp}'" if vis_rsp > 1 else "") + (f" colspan='{vis_csp}'" if vis_csp > 1 else "")
            row_buf.append(f"<{tag}{span_attrs} style='{'; '.join(styles)}'>{val or '&nbsp;'}</{tag}>")
        row_buf.append("</tr>")
        return "".join(row_buf)

    thead_rows = visible_rows[:titles_cnt] if titles_cnt > 0 else []
    tbody_rows = visible_rows[titles_cnt:] if titles_cnt > 0 else visible_rows

    def _open_table_head() -> str:
        t_parts = [f"<table cellspacing='0' cellpadding='{pad_px}' style='border-collapse:collapse; width:100%;'>"]
        if print_hdrs or thead_rows:
            t_parts.append("<thead>")
            if print_hdrs:
                t_parts.append("<tr>")
                t_parts.append("<th style='border:1px solid #94A3B8;background-color:#E2E8F0;color:#1E293B;'>#</th>")
                for c in visible_cols:
                    t_parts.append(f"<th style='border:1px solid #94A3B8;background-color:#E2E8F0;color:#1E293B;font-size:{max(7, int(round(9*scale_f)))}pt;'>{col_index_to_letter(c)}</th>")
                t_parts.append("</tr>")
            for hr in thead_rows:
                t_parts.append(_render_row_html(hr, force_hdr_cell=True))
            t_parts.append("</thead>")
        t_parts.append("<tbody>")
        return "".join(t_parts)

    html_parts.append(_open_table_head())
    for idx_r, r in enumerate(tbody_rows):
        if idx_r > 0 and r in manual_r_breaks:
            html_parts.append("</tbody></table><div style='page-break-before:always;'></div>")
            html_parts.append(_open_table_head())
        html_parts.append(_render_row_html(r, force_hdr_cell=False))
    html_parts.append("</tbody></table>")

    if ftr_txt:
        html_parts.append(f"<div style='text-align:center;color:#475569;font-size:9pt;margin-top:10px;border-top:1px solid #CBD5E1;padding-top:4px;'>{html.escape(ftr_txt)}</div>")

    html_parts.append("</body></html>")
    doc = QTextDocument()
    doc.setHtml("".join(html_parts))
    return doc

# File I/O is transactional: failed reads retain the original workbook, and
# failed writes never truncate the user's existing file.
def save_workbook_to_path(editor, path: str) -> str:
    import os
    import tempfile
    path = os.fspath(path)
    if path.lower().endswith(".xlsx") and not HAS_OPENPYXL:
        raise RuntimeError("تثبيت openpyxl مطلوب لحفظ XLSX؛ لم يتم تغيير الملف.")
    if not path.lower().endswith((".xlsx", ".csv")):
        path += ".csv"
    fd, temporary = tempfile.mkstemp(prefix=".workbook-", suffix=os.path.splitext(path)[1], dir=os.path.dirname(os.path.abspath(path)))
    os.close(fd)
    try:
        _save_workbook_impl(editor, temporary)
        with open(temporary, "rb") as handle:
            os.fsync(handle.fileno())
        os.replace(temporary, path)
        return path
    finally:
        if os.path.exists(temporary):
            os.remove(temporary)


def open_workbook_from_path(editor, path: str) -> None:
    import os
    import zipfile
    from PySide6.QtWidgets import QTabWidget
    path = os.fspath(path)
    if not path.lower().endswith((".xlsx", ".csv")):
        raise ValueError("نوع الملف غير مدعوم؛ اختر XLSX أو CSV.")
    if os.path.getsize(path) > 100 * 1024 * 1024:
        raise ValueError("الملف كبير للواجهة؛ استخدم عارض البيانات الضخمة.")
    if path.lower().endswith(".xlsx"):
        if not HAS_OPENPYXL:
            raise RuntimeError("تثبيت openpyxl مطلوب لفتح XLSX.")
        with zipfile.ZipFile(path) as archive:
            entries = archive.infolist()
            if len(entries) > 10000 or sum(info.file_size for info in entries) > 200 * 1024 * 1024:
                raise ValueError("حجم محتويات المصنف المضغوط يتجاوز الحد الآمن.")
    original_tabs = editor.sheets_tabs
    staging = QTabWidget(editor)
    previous_updating = editor._updating
    previous_modified = editor.is_modified
    editor._updating = True
    editor.sheets_tabs = staging
    try:
        _open_workbook_impl(editor, path)
        if staging.count() == 0:
            raise ValueError("الملف لا يحتوي على أوراق قابلة للفتح.")
    except Exception:
        editor.is_modified = previous_modified
        raise
    else:
        blocked = original_tabs.blockSignals(True)
        try:
            old_widgets = [original_tabs.widget(i) for i in range(original_tabs.count())]
            while original_tabs.count():
                original_tabs.removeTab(0)
            while staging.count():
                widget, title = staging.widget(0), staging.tabText(0)
                staging.removeTab(0)
                original_tabs.addTab(widget, title)
            original_tabs.setCurrentIndex(0)
            for widget in old_widgets:
                widget.deleteLater()
        finally:
            original_tabs.blockSignals(blocked)
    finally:
        editor.sheets_tabs = original_tabs
        editor._updating = previous_updating
        staging.deleteLater()
    editor._on_sheet_changed()
