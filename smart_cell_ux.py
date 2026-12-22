"""
smart_cell_ux.py
الميزات التفاعلية الذكية على مستوى الخلية (من الوثيقة الأولى):
1) الوحدة الحية داخل الخلية (Live Unit Switcher ⇄) للعرض دون تغيير القيمة الأصلية.
2) رادار التكرار التوأم (Twin Radar ◎) لتنبيه الخلايا المتشابهة في العمود لحظياً أثناء الكتابة.
3) شريط دقة الأرقام البصرية (Precision Slider 00./0.).
4) أزرار التدرج السريع باللمس (Step-Stepper Cells -/+).
5) نفق التركيز (Focus Tunnel) لتعتيم غير الصف والعمود النشطين.
6) ختم بصمة التعديل الخفي (Silent Cell Stamp 🕒) مع نافذة فحص البصمة.
"""

from __future__ import annotations

import datetime
import difflib
import logging
import math

import shiboken6 as sip
from PySide6.QtCore import QEvent, QObject, Qt
from PySide6.QtWidgets import (
    QComboBox,
    QDialog,
    QFormLayout,
    QHBoxLayout,
    QInputDialog,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QSlider,
    QVBoxLayout,
)

from excel_features import ROLE_CELL_STAMP, ROLE_COMMENT, ROLE_FORMULA, ROLE_STEPPER
from formulas_engine import col_index_to_letter
from i18n import is_rtl
from theme_icons import get_dialog_stylesheet

logger = logging.getLogger(__name__)


def _ensure_table_state(table) -> None:
    """ضمان تهيئة الخصائص الديناميكية للجدول لتجنب أي AttributeError."""
    if not hasattr(table, "_col_unit_specs") or table._col_unit_specs is None:
        table._col_unit_specs = {}
    if not hasattr(table, "_twin_radar_matches") or table._twin_radar_matches is None:
        table._twin_radar_matches = set()
    if not hasattr(table, "_twin_radar_enabled"):
        table._twin_radar_enabled = True
    if not hasattr(table, "focus_tunnel_enabled"):
        table.focus_tunnel_enabled = False
    if not hasattr(table, "visual_precision"):
        table.visual_precision = None


# ==============================================================================
# 1. رادار التكرار التوأم الفوري (Twin Radar ◎)
# ==============================================================================

class _TwinRadarFilter(QObject):
    """يراقب الكتابة الحية داخل محرر الخلية لإضاءة الخلايا التوأم/المتشابهة في العمود."""

    def __init__(self, table):
        super().__init__(table)
        self.table = table

    def eventFilter(self, obj, event) -> bool:
        table = getattr(self, "table", None)
        if table is None or (not sip.isValid(table)):
            return False
        if obj is self.table.viewport() and event.type() in (QEvent.Type.ChildAdded, QEvent.Type.ChildPolished):
            child = event.child()
            if isinstance(child, QLineEdit) and not child.property("twinRadarConnected"):
                child.setProperty("twinRadarConnected", True)
                child.textEdited.connect(self._scan_twins)
                child.destroyed.connect(self._clear_twins)
        return False

    def _clear_twins(self) -> None:
        if (not sip.isValid(self.table)):
            return
        _ensure_table_state(self.table)
        if self.table._twin_radar_matches:
            self.table._twin_radar_matches.clear()
            self.table.viewport().update()

    def _scan_twins(self, text: str) -> None:
        if (not sip.isValid(self.table)):
            return
        t = self.table
        _ensure_table_state(t)
        if not t._twin_radar_enabled:
            self._clear_twins()
            return
        q = text.strip().lower()
        cur_r, cur_c = t.currentRow(), t.currentColumn()
        if len(q) < 2 or cur_c < 0 or q.startswith("="):
            self._clear_twins()
            return

        matches: set[tuple[int, int]] = set()
        limit = t.rowCount()
        for r in range(limit):
            if r == cur_r:
                continue
            it = t.item(r, cur_c)
            if not it:
                continue
            val = it.text().strip().lower()
            if not val:
                continue
            if val == q or (len(q) >= 3 and difflib.SequenceMatcher(None, q, val).ratio() >= 0.84):
                matches.add((r, cur_c))

        t._twin_radar_matches = matches
        t.viewport().update()


# ==============================================================================
# 2. نافذة الوحدة الحية (Live Unit Switcher ⇄)
# ==============================================================================

class LiveUnitDialog(QDialog):
    """تبديل وحدة عرض العمود (قطعة/كرتون، جرام/كيلو، عملة) بدون تغيير الأرقام الحقيقية."""

    def __init__(self, editor, col: int, parent=None):
        super().__init__(parent or editor)
        self.editor = editor
        self.col = col
        ar = (editor.lang == "ar")
        self.setWindowTitle("⇄ الوحدة الحية للعمود" if ar else "⇄ Live Unit Switcher")
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft if is_rtl(editor.lang) else Qt.LayoutDirection.LeftToRight)
        self.setFixedSize(370, 220)
        self.setStyleSheet(get_dialog_stylesheet(editor.theme))

        v = QVBoxLayout(self)
        form = QFormLayout()

        self.combo_preset = QComboBox(self)
        self._presets = [
            ("بدون تحويل (القيمة الأصلية)" if ar else "Original (1x)", 1.0, ""),
            ("تحويل إلى كرتون (÷ 12)" if ar else "To Cartons (/12)", 1.0 / 12.0, "كرتون" if ar else "ctn"),
            ("تحويل إلى دزينة (÷ 12)" if ar else "To Dozen (/12)", 1.0 / 12.0, "دزينة" if ar else "dz"),
            ("جرام -> كيلو (÷ 1000)" if ar else "g -> kg (/1000)", 0.001, "كجم" if ar else "kg"),
            ("كيلو -> طن (÷ 1000)" if ar else "kg -> ton (/1000)", 0.001, "طن" if ar else "t"),
            ("ألف -> مليون (÷ 1000)" if ar else "Thousands -> M", 0.001, "مليون" if ar else "M"),
            ("مخصص..." if ar else "Custom...", None, ""),
        ]
        for title, _, _ in self._presets:
            self.combo_preset.addItem(title)
        self.combo_preset.currentIndexChanged.connect(self._on_preset)

        self.txt_factor = QLineEdit("1.0", self)
        self.txt_label = QLineEdit("", self)
        self.txt_label.setPlaceholderText("مثال: كجم، كرتون، $" if ar else "e.g. kg, ctn")

        form.addRow(f"العمود {col_index_to_letter(col)}:" if ar else f"Column {col_index_to_letter(col)}:", self.combo_preset)
        form.addRow("معامل الضرب:" if ar else "Factor:", self.txt_factor)
        form.addRow("اللاحقة (الوحدة):" if ar else "Unit Label:", self.txt_label)
        v.addLayout(form)

        row = QHBoxLayout()
        b_ok = QPushButton("تطبيق العرض ✓" if ar else "Apply ✓", self)
        b_ok.clicked.connect(self._apply)
        b_rst = QPushButton("إلغاء الوحدة" if ar else "Reset", self)
        b_rst.setProperty("class", "DangerBtn")
        b_rst.clicked.connect(self._reset)
        row.addWidget(b_ok)
        row.addWidget(b_rst)
        v.addLayout(row)

        t = editor.current_table()
        if t:
            _ensure_table_state(t)
            cur = t._col_unit_specs.get(col)
            if cur:
                self.txt_factor.setText(str(cur.get("factor", 1.0)))
                self.txt_label.setText(str(cur.get("label", "")))

    def _on_preset(self, idx: int) -> None:
        _, fac, lbl = self._presets[idx]
        if fac is not None:
            self.txt_factor.setText(str(round(fac, 6)))
            self.txt_label.setText(lbl)

    def _apply(self) -> None:
        t = self.editor.current_table()
        if not t:
            return
        if not self.editor._check_not_locked(): return
        _ensure_table_state(t)
        ar = (self.editor.lang == "ar")
        try:
            factor = float(self.txt_factor.text().strip())
        except ValueError:
            QMessageBox.warning(
                self,
                "تنبيه" if ar else "Warning",
                "أدخل رقماً صحيحاً لمعامل التحويل." if ar else "Please enter a valid number for the factor.",
            )
            return
        if not math.isfinite(factor) or factor == 0.0:
            QMessageBox.warning(
                self,
                "تنبيه" if ar else "Warning",
                "يجب أن يكون معامل التحويل رقماً منتهياً ولا يساوي الصفر." if ar else "Factor must be a finite non-zero number.",
            )
            return

        lbl = self.txt_label.text().strip()
        if abs(factor - 1.0) < 1e-9 and not lbl:
            t._col_unit_specs.pop(self.col, None)
        else:
            t._col_unit_specs[self.col] = {"factor": factor, "label": lbl}
        t.viewport().update()
        self.editor.is_modified = True
        self.editor._notify_state_changed()
        self.accept()

    def _reset(self) -> None:
        if not self.editor._check_not_locked(): return
        t = self.editor.current_table()
        if t:
            _ensure_table_state(t)
            t._col_unit_specs.pop(self.col, None)
            self.editor.is_modified = True
            self.editor._notify_state_changed()
            t.viewport().update()
        self.accept()


def _open_live_unit_dialog(editor) -> None:
    t = editor.current_table()
    if not t:
        return
    col = max(0, t.currentColumn())
    LiveUnitDialog(editor, col, editor).exec()


# ==============================================================================
# 3. أوامر التدرج السريع (-/+)، البصمة الخفية، ودقة الكسور
# ==============================================================================

def _toggle_stepper_on_selection(editor) -> None:
    if not editor._check_not_locked():
        return
    t = editor.current_table()
    if not t:
        return
    ar = (editor.lang == "ar")
    items = editor._iter_selected_items_ensure()
    if not items:
        return

    # إذا كانت جميع الخلايا المحددة مفعّلة مسبقاً يتم إلغاء التفعيل، وإلا يتم التفعيل للجميع
    all_enabled = all(bool(it.data(ROLE_STEPPER)) for it in items)
    if all_enabled:
        for it in items:
            it.setData(ROLE_STEPPER, None)
        t.viewport().update()
        return

    step, ok = QInputDialog.getDouble(
        editor,
        "± أزرار التدرج السريع" if ar else "± Step-Stepper Cells",
        "مقدار الزيادة/النقصان في كل نقرة:" if ar else "Step value:",
        value=1.0, min=0.01, max=100000.0, decimals=2,
    )
    if ok:
        for it in items:
            if it.data(ROLE_FORMULA):
                continue
            if not it.text().strip():
                editor._set_cell_value(t, it.row(), it.column(), "0")
            it.setData(ROLE_STEPPER, {"step": step})
        t.viewport().update()


def _on_stepper_clicked(editor, row: int, col: int, sign: int) -> None:
    if not editor._check_not_locked():
        return
    t = editor.current_table()
    if not t:
        return
    it = t.item(row, col)
    if not it or it.data(ROLE_FORMULA):
        return
    spec = it.data(ROLE_STEPPER) or {}
    step = float(spec.get("step", 1.0)) * sign
    raw = it.text().replace(",", "").replace("ر.س", "").replace("$", "").strip()
    try:
        cur = float(raw or "0")
        if not math.isfinite(cur):
            cur = 0.0
    except ValueError:
        cur = 0.0
    nxt = cur + step
    txt = str(int(round(nxt))) if abs(nxt - round(nxt)) < 1e-9 else str(round(nxt, 4))
    editor._set_cell_value(t, row, col, txt)


def _stamp_cell_on_change(editor, table, item) -> None:
    if getattr(editor, "_updating", False) or item is None:
        return
    ts = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    table.blockSignals(True)
    try:
        item.setData(ROLE_CELL_STAMP, {"ts": ts})
        tip = item.toolTip() or ""
        if not item.data(ROLE_COMMENT) and not tip.startswith("⚠️ #"):
            item.setToolTip(f"🕒 آخر تعديل: {ts}" if editor.lang == "ar" else f"🕒 Modified: {ts}")
    finally:
        table.blockSignals(False)


def _show_cell_stamp_info(editor) -> None:
    t = editor.current_table()
    if not t:
        return
    r, c = max(0, t.currentRow()), max(0, t.currentColumn())
    it = t.item(r, c)
    stamp = it.data(ROLE_CELL_STAMP) if it else None
    ref = f"{col_index_to_letter(c)}{r + 1}"
    ar = (editor.lang == "ar")
    if isinstance(stamp, dict) and stamp.get("ts"):
        msg = f"الخلية {ref}\n🕒 آخر بصمة تعديل: {stamp['ts']}" if ar else f"Cell {ref}\n🕒 Last modified: {stamp['ts']}"
    else:
        msg = f"الخلية {ref} لا تحتوي على بصمة تعديل مسجلة في هذه الجلسة." if ar else f"No edit stamp for {ref}."
    QMessageBox.information(editor, "🕒 بصمة التعديل الخفي" if ar else "🕒 Cell Stamp", msg)


def _install_table_ux(editor, table) -> None:
    if table is None or getattr(table, "_smart_cell_ux_installed", False):
        return
    _ensure_table_state(table)
    table._smart_cell_ux_installed = True
    flt = _TwinRadarFilter(table)
    table._twin_radar_filter = flt
    table.viewport().installEventFilter(flt)
    if hasattr(table, "stepper_clicked"):
        table.stepper_clicked.connect(lambda r, c, s: _on_stepper_clicked(editor, r, c, s))
    table.itemChanged.connect(lambda it, tbl=table: _stamp_cell_on_change(editor, tbl, it))


def _attach_ui(editor) -> None:
    ar = (editor.lang == "ar")
    t0 = editor.current_table()
    if t0:
        _install_table_ux(editor, t0)

    b_unit = editor._make_raw_btn(
        "⇄ وحدة حية" if ar else "⇄ Unit",
        "unit_swap",
        lambda: _open_live_unit_dialog(editor),
    )
    b_radar = editor._make_raw_btn(
        "◎ رادار توأم" if ar else "◎ Radar",
        "radar",
        lambda chk: _toggle_radar(editor, chk),
        checkable=True,
    )
    b_radar.setChecked(True)
    b_step = editor._make_raw_btn(
        "± تدرج" if ar else "± Stepper",
        "dec_plus",
        lambda: _toggle_stepper_on_selection(editor),
    )
    b_focus = editor._make_raw_btn(
        "نفق التركيز" if ar else "Focus",
        "focus_tunnel",
        lambda chk: _toggle_focus_tunnel(editor, chk),
        checkable=True,
    )
    b_stamp = editor._make_raw_btn(
        "🕒 البصمة" if ar else "🕒 Stamp",
        "stamp",
        lambda: _show_cell_stamp_info(editor),
    )

    sl_prec = QSlider(Qt.Orientation.Horizontal, editor)
    sl_prec.setRange(-1, 6)
    sl_prec.setValue(-1)
    sl_prec.setFixedWidth(68)
    sl_prec.setToolTip("دقة الكسور البصرية (-1 = تلقائي)" if ar else "Visual Decimal Precision")
    lbl_prec = QLabel("0.?", editor)
    lbl_prec.setStyleSheet("font-size: 10px; font-weight: bold;")

    def _on_prec_changed(val: int) -> None:
        t = editor.current_table()
        if not t:
            return
        _ensure_table_state(t)
        t.visual_precision = None if val < 0 else val
        lbl_prec.setText("0.?" if val < 0 else f"0.{'0' * val}" if val > 0 else "0")
        t.viewport().update()

    sl_prec.valueChanged.connect(_on_prec_changed)
    editor._smart_cell_ux_widgets = (b_unit, b_radar, b_step, b_focus, b_stamp, sl_prec, lbl_prec)

    try:
        home_r1 = editor.ribbon_pages[0].layout().itemAt(0).layout()
        grp = editor._wrap_group(
            [b_unit, b_radar, b_step],
            "خلايا ذكية" if ar else "Smart Cells",
            [b_focus, b_stamp, lbl_prec, sl_prec],
        )
        home_r1.insertWidget(max(0, home_r1.count() - 1), grp)
    except Exception:
        logger.exception("فشل إرفاق مجموعة الخلايا الذكية بشريط الأدوات العلوي.")

    if hasattr(editor, "_command_registry"):
        editor._command_registry.extend([
            ("وحدة حية unit switcher", b_unit.click),
            ("رادار التوأم twin radar", b_radar.click),
            ("نفق التركيز focus tunnel", b_focus.click),
            ("بصمة الخلية stamp", b_stamp.click),
            ("تدرج سريع stepper", b_step.click),
        ])


def _toggle_radar(editor, checked: bool) -> None:
    t = editor.current_table()
    if t:
        _ensure_table_state(t)
        t._twin_radar_enabled = checked
        if not checked:
            t._twin_radar_matches.clear()
        t.viewport().update()


def _toggle_focus_tunnel(editor, checked: bool) -> None:
    t = editor.current_table()
    if t:
        _ensure_table_state(t)
        t.focus_tunnel_enabled = checked
        t.viewport().update()


def enable_smart_cell_ux(editor_cls) -> None:
    if getattr(editor_cls, "_smart_cell_ux_attached", False):
        return
    editor_cls._smart_cell_ux_attached = True

    orig_init = editor_cls.__init__
    orig_add_sheet = editor_cls.add_new_sheet

    def wrapped_init(self, *args, **kwargs):
        orig_init(self, *args, **kwargs)
        _attach_ui(self)

    def wrapped_add_sheet(self, name: str | None = None):
        t = orig_add_sheet(self, name)
        _install_table_ux(self, t)
        return t

    editor_cls.__init__ = wrapped_init
    editor_cls.add_new_sheet = wrapped_add_sheet
