"""
excel_features.py
الميزات الاحترافية المتقدمة للجدول:
- خطوط كثيرة + جملة عربية توضح شكل كل خط + معاينة حية.
- قائمة ألوان صغيرة + نافذة المزيد الحرة + تعبئة متدرجة + حدود متقدمة.
- معرض +22 نمط جدول احترافي + صنع نمطك الخاص.
- صورة حرة عائمة + محرر خلفية الورقة المباشر (8 مقابض + تدوير ↻).
- رسام الخلايا المتقدم (تحديد أخضر ومقبض التعبئة Fill Handle، Sparklines، التنسيق الشرطي بالنطاقات،
  إظهار الصيغ، نفق التركيز، رادار التكرار التوأم، الوحدة الحية، دقة الكسور، وبصمة التعديل).
"""

import math
from PySide6.QtCore import QEvent, QPoint, QPointF, QRect, QRectF, QTimer, Qt, Signal
from PySide6.QtGui import (
    QBrush,
    QColor,
    QFont,
    QFontDatabase,
    QPalette,
    QPainter,
    QPainterPath,
    QPen,
    QPolygon,
    QPixmap,
)
from PySide6.QtWidgets import (
    QCheckBox,
    QColorDialog,
    QComboBox,
    QDialog,
    QFormLayout,
    QFrame,
    QGridLayout,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QScrollArea,
    QStyle,
    QStyledItemDelegate,
    QVBoxLayout,
    QWidget,
)

from i18n import is_rtl, tr
from theme_icons import get_dialog_stylesheet, load_custom_table_styles, save_custom_table_styles


ROLE_BORDER = Qt.ItemDataRole.UserRole + 1
ROLE_DROPDOWN = Qt.ItemDataRole.UserRole + 2
ROLE_HYPERLINK = Qt.ItemDataRole.UserRole + 3
ROLE_COMMENT = Qt.ItemDataRole.UserRole + 4
ROLE_FORMULA = Qt.ItemDataRole.UserRole + 5

# أدوار الميزات المتقدمة الجديدة (تُخزن في الخلية دون تغيير قيمتها الحسابية)
ROLE_SPARKLINE = Qt.ItemDataRole.UserRole + 6
ROLE_UNIT_SPEC = Qt.ItemDataRole.UserRole + 7
ROLE_PRECISION = Qt.ItemDataRole.UserRole + 8
ROLE_CELL_STAMP = Qt.ItemDataRole.UserRole + 9
ROLE_FORMULA_LOCKED = Qt.ItemDataRole.UserRole + 10
ROLE_STEPPER = Qt.ItemDataRole.UserRole + 11
ROLE_NUMBER_FORMAT = Qt.ItemDataRole.UserRole + 12
ROLE_EXCEL_SOURCE = Qt.ItemDataRole.UserRole + 13

# ذاكرة مؤقتة للخطوط المثبتة على النظام لتسريع فتح المحرر والقوائم
_CACHED_FONTS: list[str] | None = None


def _is_finite_float(val) -> float | None:
    try:
        f = float(val)
        return f if math.isfinite(f) else None
    except (TypeError, ValueError):
        return None


# ==============================================================================
# القسم 1: الخطوط الكثيرة + جملة عربية توضح شكل الخط + المعاينة الحية
# ==============================================================================

def get_available_fonts() -> list[str]:
    global _CACHED_FONTS
    if _CACHED_FONTS is not None:
        return list(_CACHED_FONTS)
    preferred = [
        "Tahoma", "Arial", "Segoe UI", "Cairo", "Amiri",
        "Simplified Arabic", "Traditional Arabic", "Arabic Typesetting",
        "Sakkal Majalla", "Andalus", "Aldhabi", "Calibri", "Cambria",
        "Times New Roman", "Verdana", "Georgia", "Trebuchet MS",
        "Consolas", "Courier New", "Impact",
    ]
    installed = [f for f in QFontDatabase.families() if not f.startswith("@")]
    installed_set = set(installed)
    ordered = [f for f in preferred if f in installed_set]
    for f in installed:
        if f not in ordered:
            ordered.append(f)
    _CACHED_FONTS = ordered or preferred
    return list(_CACHED_FONTS)


class FontSampleDelegate(QStyledItemDelegate):
    def paint(self, painter, option, index) -> None:
        font_name = str(index.data(Qt.ItemDataRole.DisplayRole) or "")
        painter.save()
        if option.state & QStyle.StateFlag.State_Selected:
            painter.fillRect(option.rect, option.palette.highlight())
            text_col = option.palette.highlightedText().color()
        else:
            text_col = option.palette.text().color()

        painter.setPen(text_col)
        r = option.rect.adjusted(6, 0, -6, 0)
        painter.setFont(QFont(font_name, 11))
        painter.drawText(r, Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft, f"{font_name}  —  أبجد هوز (نموذج)")
        painter.restore()


class LivePreviewComboBox(QComboBox):
    popup_opened = Signal()
    preview_requested = Signal(str)
    committed = Signal(str)
    cancelled = Signal()

    def __init__(self, parent=None, show_font_samples: bool = False):
        super().__init__(parent)
        self._is_popup_open = False
        self._committed_on_close = False
        self._last_hover_row = -1
        self._cancel_timer = QTimer(self)
        self._cancel_timer.setSingleShot(True)
        self._cancel_timer.setInterval(0)
        self._cancel_timer.timeout.connect(self._check_cancelled)
        self.setMaxVisibleItems(15)
        self.view().setMouseTracking(True)
        self.view().viewport().setMouseTracking(True)
        self.view().viewport().installEventFilter(self)
        if show_font_samples:
            self.view().setMinimumWidth(290)
            self.setItemDelegate(FontSampleDelegate(self))
        self.highlighted.connect(self._on_highlighted)
        self.activated.connect(self._on_activated)

    def showPopup(self) -> None:
        self._cancel_timer.stop()
        self._is_popup_open = True
        self._committed_on_close = False
        self._last_hover_row = -1
        self.view().setMouseTracking(True)
        self.view().viewport().setMouseTracking(True)
        self.popup_opened.emit()
        super().showPopup()

    def hidePopup(self) -> None:
        super().hidePopup()
        self._is_popup_open = False
        if not self._committed_on_close:
            self._cancel_timer.start()

    def eventFilter(self, obj, event) -> bool:
        if obj is self.view().viewport() and event.type() == QEvent.Type.MouseMove and self._is_popup_open:
            idx = self.view().indexAt(event.position().toPoint())
            if idx.isValid() and idx.row() != self._last_hover_row:
                self._last_hover_row = idx.row()
                self._on_highlighted(idx.row())
        return super().eventFilter(obj, event)

    def _on_highlighted(self, index: int) -> None:
        if self._is_popup_open and 0 <= index < self.count():
            self.preview_requested.emit(self.itemText(index))

    def _on_activated(self, index: int) -> None:
        self._committed_on_close = True
        self._cancel_timer.stop()
        if 0 <= index < self.count():
            self.committed.emit(self.itemText(index))

    def _check_cancelled(self) -> None:
        if not self._committed_on_close:
            self.cancelled.emit()


# ==============================================================================
# القسم 2: قائمة الألوان الصغيرة + نافذة "المزيد..." الحرة + التعبئة المتدرجة
# ==============================================================================

_PALETTE_COLORS = [
    ["#FFFFFF", "#000000", "#1E293B", "#064E3B", "#78350F", "#7F1D1D", "#1E3A8A", "#4C1D95", "#0F766E", "#475569"],
    ["#F1F5F9", "#334155", "#475569", "#065F46", "#92400E", "#991B1B", "#1D4ED8", "#6D28D9", "#0D9488", "#64748B"],
    ["#E2E8F0", "#64748B", "#94A3B8", "#107C41", "#D97706", "#DC2626", "#2563EB", "#7C3AED", "#14B8A6", "#94A3B8"],
    ["#CBD5E1", "#94A3B8", "#CBD5E1", "#34D399", "#F59E0B", "#F87171", "#60A5FA", "#A78BFA", "#2DD4BF", "#CBD5E1"],
    ["#FEF3C7", "#D1FAE5", "#DBEAFE", "#FCE7F3", "#EDE9FE", "#FEE2E2", "#FFEDD5", "#CCFBF1", "#FEF9C3", "#F3D26B"],
]


def open_movable_color_dialog(initial: QColor, parent: QWidget, title: str, theme: str = "royal_night", on_live_preview=None) -> QColor | None:
    dlg = QColorDialog(initial, parent)
    dlg.setWindowTitle(title)
    dlg.setOption(QColorDialog.ColorDialogOption.DontUseNativeDialog, True)
    dlg.setSizeGripEnabled(True)
    dlg.setStyleSheet(get_dialog_stylesheet(theme))
    if parent:
        dlg.move(parent.geometry().left() + 24, parent.geometry().top() + 130)
    if on_live_preview:
        dlg.currentColorChanged.connect(on_live_preview)
    if dlg.exec() == QDialog.DialogCode.Accepted:
        return dlg.selectedColor()
    return None


class ExcelColorPopup(QFrame):
    preview_color = Signal(QColor)
    color_selected = Signal(QColor)
    clear_requested = Signal()
    more_requested = Signal()
    cancelled = Signal()

    def __init__(self, parent=None, allow_clear: bool = True, theme: str = "royal_night", lang: str = "ar"):
        super().__init__(parent, Qt.WindowType.Popup | Qt.WindowType.FramelessWindowHint)
        self._picked = False
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft if is_rtl(lang) else Qt.LayoutDirection.LeftToRight)

        if theme == "pearl_day":
            self.setStyleSheet("""
                QFrame { background-color: #FFFFFF; border: 1.5px solid #107C41; border-radius: 10px; }
                QLabel { color: #0F172A; font-size: 11px; font-weight: bold; border: none; }
                QPushButton[class="ActionItem"] {
                    background-color: #F1F5F9; color: #0F172A; border: 1px solid #94A3B8;
                    border-radius: 6px; padding: 5px 8px; font-size: 11px; font-weight: bold;
                }
                QPushButton[class="ActionItem"]:hover { background-color: #D1FAE5; border: 1px solid #107C41; }
            """)
        else:
            self.setStyleSheet("""
                QFrame { background-color: #161C1A; border: 1.5px solid #E5C158; border-radius: 10px; }
                QLabel { color: #FFFFFF; font-size: 11px; font-weight: bold; border: none; }
                QPushButton[class="ActionItem"] {
                    background-color: #1F2926; color: #FFFFFF; border: 1px solid rgba(229, 193, 88, 0.35);
                    border-radius: 6px; padding: 5px 8px; font-size: 11px; font-weight: bold;
                }
                QPushButton[class="ActionItem"]:hover { background-color: #065F46; border: 1px solid #F3D26B; }
            """)

        layout = QVBoxLayout(self)
        layout.setContentsMargins(8, 8, 8, 8)
        layout.setSpacing(6)

        lbl_txt = "اختر لوناً (مرّر للمعاينة):" if lang == "ar" else "Pick Color (Hover to preview):"
        layout.addWidget(QLabel(lbl_txt, self))

        grid = QGridLayout()
        grid.setSpacing(4)
        for r_idx, row in enumerate(_PALETTE_COLORS):
            for c_idx, hex_c in enumerate(row):
                btn = QPushButton("", self)
                btn.setFixedSize(22, 22)
                btn.setCursor(Qt.CursorShape.PointingHandCursor)
                btn.setStyleSheet(
                    f"QPushButton {{ background-color: {hex_c}; border: 1px solid #64748B; border-radius: 4px; }}"
                    f"QPushButton:hover {{ border: 2px solid #F59E0B; }}"
                )
                btn.setMouseTracking(True)
                btn.installEventFilter(self)
                btn.setProperty("hex_color", hex_c)
                btn.clicked.connect(lambda _c=False, h=hex_c: self._pick(QColor(h)))
                grid.addWidget(btn, r_idx, c_idx)
        layout.addLayout(grid)

        if allow_clear:
            clear_txt = "تلقائي / بدون لون" if lang == "ar" else "Automatic / No Color"
            btn_clear = QPushButton(clear_txt, self)
            btn_clear.setProperty("class", "ActionItem")
            btn_clear.clicked.connect(self._clear)
            layout.addWidget(btn_clear)

        more_txt = "🎨 المزيد من الألوان..." if lang == "ar" else "🎨 More Colors..."
        btn_more = QPushButton(more_txt, self)
        btn_more.setProperty("class", "ActionItem")
        btn_more.clicked.connect(self._more)
        layout.addWidget(btn_more)

    def eventFilter(self, obj, event) -> bool:
        if event.type() == QEvent.Type.Enter:
            hex_c = obj.property("hex_color")
            if hex_c:
                self.preview_color.emit(QColor(hex_c))
        return super().eventFilter(obj, event)

    def _pick(self, color: QColor) -> None:
        self._picked = True
        self.color_selected.emit(color)
        self.close()

    def _clear(self) -> None:
        self._picked = True
        self.clear_requested.emit()
        self.close()

    def _more(self) -> None:
        self._picked = True
        self.close()
        self.more_requested.emit()

    def hideEvent(self, event) -> None:
        if not self._picked:
            self.cancelled.emit()
        super().hideEvent(event)


class GradientFillDialog(QDialog):
    def __init__(self, editor, parent=None):
        super().__init__(parent)
        self.editor = editor
        self.theme = editor.settings.get("theme", "royal_night")
        self.lang = editor.settings.get("language", "ar")
        self.c1 = "#107C41"
        self.c2 = "#F3D26B"
        self.setWindowTitle("تعبئة متدرجة للخلايا" if self.lang == "ar" else "Gradient Cell Fill")
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft if is_rtl(self.lang) else Qt.LayoutDirection.LeftToRight)
        self.setFixedSize(360, 220)
        self.setStyleSheet(get_dialog_stylesheet(self.theme))

        layout = QVBoxLayout(self)
        self.b1 = QPushButton("اللون الأول" if self.lang == "ar" else "Color 1", self)
        self.b2 = QPushButton("اللون الثاني" if self.lang == "ar" else "Color 2", self)
        self._style_color_btn(self.b1, self.c1)
        self._style_color_btn(self.b2, self.c2)
        self.b1.clicked.connect(lambda: self._pick(1))
        self.b2.clicked.connect(lambda: self._pick(2))

        self.combo_dir = QComboBox(self)
        self.combo_dir.addItems(
            ["أفقي", "عمودي", "قطري"] if self.lang == "ar" else ["Horizontal", "Vertical", "Diagonal"]
        )

        b_ok = QPushButton("تطبيق التدرج ✓" if self.lang == "ar" else "Apply Gradient ✓", self)
        b_ok.clicked.connect(self._apply)

        layout.addWidget(self.b1)
        layout.addWidget(self.b2)
        layout.addWidget(self.combo_dir)
        layout.addWidget(b_ok)

    def _style_color_btn(self, btn: QPushButton, hex_c: str) -> None:
        fg = "#000000" if QColor(hex_c).lightness() > 128 else "#FFFFFF"
        btn.setStyleSheet(f"background-color: {hex_c}; color: {fg}; border: 1.5px solid #E5C158; padding: 7px;")

    def _pick(self, idx: int) -> None:
        init = QColor(self.c1 if idx == 1 else self.c2)
        c = open_movable_color_dialog(init, self, "اختر اللون", self.theme)
        if c:
            if idx == 1:
                self.c1 = c.name()
                self._style_color_btn(self.b1, self.c1)
            else:
                self.c2 = c.name()
                self._style_color_btn(self.b2, self.c2)

    def _apply(self) -> None:
        self.editor.apply_gradient_fill(self.c1, self.c2, self.combo_dir.currentIndex())
        self.accept()


# ==============================================================================
# القسم 3: نافذة الحدود الاحترافية
# ==============================================================================

class BordersDialog(QDialog):
    def __init__(self, editor, parent=None):
        super().__init__(parent)
        self.editor = editor
        self._popup = None
        self.theme = editor.settings.get("theme", "royal_night")
        self.lang = editor.settings.get("language", "ar")
        self.border_color = "#E5C158" if self.theme != "pearl_day" else "#0F172A"
        self.setWindowTitle("حدود وتسطير الخلايا" if self.lang == "ar" else "Cell Borders")
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft if is_rtl(self.lang) else Qt.LayoutDirection.LeftToRight)
        self.setFixedSize(440, 340)
        self.setStyleSheet(get_dialog_stylesheet(self.theme))
        self._build_ui()

    def _build_ui(self) -> None:
        layout = QVBoxLayout(self)
        layout.setSpacing(10)

        cfg_layout = QHBoxLayout()
        self.combo_style = QComboBox(self)
        self.styles_map = [
            ("متصل رفيع (1px)" if self.lang == "ar" else "Thin Solid (1px)", "solid", 1.2),
            ("متصل متوسط (2px)" if self.lang == "ar" else "Medium Solid (2px)", "solid", 2.2),
            ("متصل سميك (3px)" if self.lang == "ar" else "Thick Solid (3px)", "solid", 3.2),
            ("خط متقطع (Dashed)" if self.lang == "ar" else "Dashed", "dash", 1.8),
            ("خط منقط (Dotted)" if self.lang == "ar" else "Dotted", "dot", 1.8),
        ]
        for label, _, _ in self.styles_map:
            self.combo_style.addItem(label)

        self.btn_color = QPushButton("لون الحد 🎨" if self.lang == "ar" else "Border Color 🎨", self)
        self.btn_color.clicked.connect(self._choose_color)
        self._update_color_btn()

        cfg_layout.addWidget(QLabel("الخط:" if self.lang == "ar" else "Line:", self), 0)
        cfg_layout.addWidget(self.combo_style, 1)
        cfg_layout.addWidget(self.btn_color, 0)
        layout.addLayout(cfg_layout)

        grid = QGridLayout()
        grid.setSpacing(8)
        border_actions = [
            ("كافة الحدود" if self.lang == "ar" else "All Borders", "all"),
            ("حدود خارجية" if self.lang == "ar" else "Outside Box", "outer"),
            ("حدود داخلية" if self.lang == "ar" else "Inside Grid", "inner"),
            ("تسطير سفلي" if self.lang == "ar" else "Bottom", "bottom"),
            ("حد علوي" if self.lang == "ar" else "Top", "top"),
            ("حد أيمن" if self.lang == "ar" else "Right", "right"),
            ("حد أيسر" if self.lang == "ar" else "Left", "left"),
            ("سفلي مزدوج" if self.lang == "ar" else "Double Bottom", "double_bottom"),
            ("بلا حدود (مسح)" if self.lang == "ar" else "No Border", "none"),
        ]
        for idx, (label, mode) in enumerate(border_actions):
            btn = QPushButton(label, self)
            if mode == "none":
                btn.setProperty("class", "DangerBtn")
            btn.clicked.connect(lambda _c=False, m=mode: self._apply(m))
            grid.addWidget(btn, idx // 3, idx % 3)

        layout.addLayout(grid)

    def _update_color_btn(self) -> None:
        fg = "#000000" if QColor(self.border_color).lightness() > 128 else "#FFFFFF"
        self.btn_color.setStyleSheet(
            f"background-color: {self.border_color}; color: {fg}; border: 1.5px solid #F3D26B; padding: 6px 12px;"
        )

    def _dismiss_popup(self) -> None:
        if self._popup is not None:
            try:
                self._popup.close()
                self._popup.deleteLater()
            except RuntimeError:
                pass
            self._popup = None

    def _choose_color(self) -> None:
        self._dismiss_popup()
        popup = ExcelColorPopup(self, allow_clear=False, theme=self.theme, lang=self.lang)
        self._popup = popup
        popup.color_selected.connect(lambda c: self._set_border_color(c.name()))
        popup.more_requested.connect(self._open_more_border_color)
        popup.destroyed.connect(lambda _o=None: setattr(self, "_popup", None))
        popup.move(self.btn_color.mapToGlobal(QPoint(0, self.btn_color.height() + 4)))
        popup.show()

    def _open_more_border_color(self) -> None:
        self._dismiss_popup()
        c = open_movable_color_dialog(QColor(self.border_color), self, "لون الحدود", self.theme)
        if c:
            self._set_border_color(c.name())

    def _set_border_color(self, hex_c: str) -> None:
        self.border_color = hex_c
        self._update_color_btn()

    def _apply(self, mode: str) -> None:
        self._dismiss_popup()
        _, line_style, width = self.styles_map[self.combo_style.currentIndex()]
        self.editor.apply_advanced_borders(mode, self.border_color, width, line_style)
        self.accept()


# ==============================================================================
# القسم 4: معرض أنماط الجدول الاحترافي (+22 نمطاً + إضافة نمط خاص)
# ==============================================================================

BUILTIN_TABLE_STYLES = [
    {"name": "الزمرد الملكي", "hdr_bg": "#107C41", "hdr_fg": "#FFFFFF", "r1_bg": "#ECFDF5", "r1_fg": "#064E3B", "r2_bg": "#FFFFFF", "r2_fg": "#0F172A", "border": "#107C41"},
    {"name": "الذهب الفاخر", "hdr_bg": "#78350F", "hdr_fg": "#FEF3C7", "r1_bg": "#FFFBEB", "r1_fg": "#451A03", "r2_bg": "#FFFFFF", "r2_fg": "#1E293B", "border": "#D97706"},
    {"name": "الفحمي الذهبي", "hdr_bg": "#111827", "hdr_fg": "#F3D26B", "r1_bg": "#1F2937", "r1_fg": "#F9FAFB", "r2_bg": "#27303F", "r2_fg": "#E5E7EB", "border": "#E5C158"},
    {"name": "الزمرد الليلي", "hdr_bg": "#022C22", "hdr_fg": "#6EE7B7", "r1_bg": "#064E3B", "r1_fg": "#ECFDF5", "r2_bg": "#0A3A2D", "r2_fg": "#D1FAE5", "border": "#10B981"},
    {"name": "الأزرق المالي", "hdr_bg": "#1E3A8A", "hdr_fg": "#FFFFFF", "r1_bg": "#EFF6FF", "r1_fg": "#1E3A8A", "r2_bg": "#FFFFFF", "r2_fg": "#0F172A", "border": "#3B82F6"},
    {"name": "العقيق الداكن", "hdr_bg": "#7F1D1D", "hdr_fg": "#FEE2E2", "r1_bg": "#FEF2F2", "r1_fg": "#7F1D1D", "r2_bg": "#FFFFFF", "r2_fg": "#1F2937", "border": "#DC2626"},
    {"name": "اللؤلؤ الهادئ", "hdr_bg": "#334155", "hdr_fg": "#F8FAFC", "r1_bg": "#F8FAFC", "r1_fg": "#0F172A", "r2_bg": "#E2E8F0", "r2_fg": "#0F172A", "border": "#64748B"},
    {"name": "البنفسجي الملكي", "hdr_bg": "#4C1D95", "hdr_fg": "#EDE9FE", "r1_bg": "#F5F3FF", "r1_fg": "#4C1D95", "r2_bg": "#FFFFFF", "r2_fg": "#1E1B4B", "border": "#7C3AED"},
    {"name": "الفيروزي العصري", "hdr_bg": "#134E4A", "hdr_fg": "#CCFBF1", "r1_bg": "#F0FDFA", "r1_fg": "#115E59", "r2_bg": "#FFFFFF", "r2_fg": "#0F172A", "border": "#14B8A6"},
    {"name": "الرملي الدافئ", "hdr_bg": "#57534E", "hdr_fg": "#FDE68A", "r1_bg": "#FAFAF9", "r1_fg": "#292524", "r2_bg": "#F5F5F4", "r2_fg": "#292524", "border": "#A8A29E"},
    {"name": "الكحلي الفضي", "hdr_bg": "#0F172A", "hdr_fg": "#38BDF8", "r1_bg": "#1E293B", "r1_fg": "#F1F5F9", "r2_bg": "#283548", "r2_fg": "#E2E8F0", "border": "#38BDF8"},
    {"name": "الأخضر المحاسبي", "hdr_bg": "#14532D", "hdr_fg": "#FFFFFF", "r1_bg": "#F0FDF4", "r1_fg": "#14532D", "r2_bg": "#DCFCE7", "r2_fg": "#14532D", "border": "#16A34A"},
    {"name": "الوردي الرسمي", "hdr_bg": "#831843", "hdr_fg": "#FCE7F3", "r1_bg": "#FDF2F8", "r1_fg": "#831843", "r2_bg": "#FFFFFF", "r2_fg": "#1F2937", "border": "#DB2777"},
    {"name": "البرتقالي الإداري", "hdr_bg": "#9A3412", "hdr_fg": "#FFEDD5", "r1_bg": "#FFF7ED", "r1_fg": "#7C2D12", "r2_bg": "#FFFFFF", "r2_fg": "#1F2937", "border": "#EA580C"},
    {"name": "الأسود النيون", "hdr_bg": "#090D0C", "hdr_fg": "#34D399", "r1_bg": "#111917", "r1_fg": "#D1FAE5", "r2_bg": "#16221F", "r2_fg": "#A7F3D0", "border": "#10B981"},
    {"name": "العنابي الليلي", "hdr_bg": "#450A0A", "hdr_fg": "#FCA5A5", "r1_bg": "#1F1214", "r1_fg": "#FEE2E2", "r2_bg": "#2A1619", "r2_fg": "#FECACA", "border": "#EF4444"},
    {"name": "السماوي الفاتح", "hdr_bg": "#0369A1", "hdr_fg": "#FFFFFF", "r1_bg": "#F0F9FF", "r1_fg": "#0C4A6E", "r2_bg": "#E0F2FE", "r2_fg": "#0C4A6E", "border": "#0284C7"},
    {"name": "الزيتوني الكلاسيكي", "hdr_bg": "#3F6212", "hdr_fg": "#ECFCCB", "r1_bg": "#F7FEE7", "r1_fg": "#365314", "r2_bg": "#FFFFFF", "r2_fg": "#1F2937", "border": "#65A30D"},
    {"name": "المعدني الرمادي", "hdr_bg": "#18181B", "hdr_fg": "#F4F4F5", "r1_bg": "#27272A", "r1_fg": "#FAFAFA", "r2_bg": "#323236", "r2_fg": "#E4E4E7", "border": "#71717A"},
    {"name": "الأسود والأبيض", "hdr_bg": "#000000", "hdr_fg": "#FFFFFF", "r1_bg": "#F3F4F6", "r1_fg": "#000000", "r2_bg": "#FFFFFF", "r2_fg": "#000000", "border": "#000000"},
    {"name": "المخملي البنفسجي", "hdr_bg": "#2E1065", "hdr_fg": "#DDD6FE", "r1_bg": "#1B1233", "r1_fg": "#EDE9FE", "r2_bg": "#241845", "r2_fg": "#DDD6FE", "border": "#8B5CF6"},
    {"name": "الفواتير الرسمية", "hdr_bg": "#0F766E", "hdr_fg": "#FFFFFF", "r1_bg": "#F8FAFC", "r1_fg": "#0F172A", "r2_bg": "#F1F5F9", "r2_fg": "#0F172A", "border": "#0D9488"},
]


class CustomStyleCreatorDialog(QDialog):
    def __init__(self, theme: str = "royal_night", lang: str = "ar", parent=None):
        super().__init__(parent)
        self.theme = theme
        self.lang = lang
        self.setWindowTitle("صنع نمط جدول خاص" if lang == "ar" else "Create Custom Table Style")
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft if is_rtl(lang) else Qt.LayoutDirection.LeftToRight)
        self.setFixedSize(360, 300)
        self.setStyleSheet(get_dialog_stylesheet(theme))
        self.colors = {
            "hdr_bg": "#107C41", "hdr_fg": "#FFFFFF",
            "r1_bg": "#ECFDF5", "r1_fg": "#064E3B",
            "r2_bg": "#FFFFFF", "r2_fg": "#0F172A",
            "border": "#107C41",
        }
        layout = QVBoxLayout(self)
        self.txt_name = QLineEdit(self)
        self.txt_name.setPlaceholderText("اسم النمط" if lang == "ar" else "Style Name")
        layout.addWidget(QLabel("اسم النمط الجديد:" if lang == "ar" else "Style Name:"))
        layout.addWidget(self.txt_name)

        labels = [
            ("لون خلفية الرأس" if lang == "ar" else "Header Background", "hdr_bg"),
            ("لون نص الرأس" if lang == "ar" else "Header Text", "hdr_fg"),
            ("لون الصف الفردي" if lang == "ar" else "Odd Row Color", "r1_bg"),
            ("لون الصف الزوجي" if lang == "ar" else "Even Row Color", "r2_bg"),
            ("لون الحدود" if lang == "ar" else "Border Color", "border"),
        ]
        for title, key in labels:
            b = QPushButton(title, self)
            self._style_btn(b, self.colors[key])
            b.clicked.connect(lambda _c=False, k=key, btn=b: self._pick(k, btn))
            layout.addWidget(b)

        btn_save = QPushButton("حفظ النمط ✓" if lang == "ar" else "Save Style ✓", self)
        btn_save.clicked.connect(self.accept)
        layout.addWidget(btn_save)

    def _style_btn(self, btn: QPushButton, hex_c: str) -> None:
        fg = "#000000" if QColor(hex_c).lightness() > 128 else "#FFFFFF"
        btn.setStyleSheet(f"background-color: {hex_c}; color: {fg}; border: 1px solid #F3D26B;")

    def _pick(self, key: str, btn: QPushButton) -> None:
        c = open_movable_color_dialog(QColor(self.colors[key]), self, "اختر اللون", self.theme)
        if c:
            self.colors[key] = c.name()
            self._style_btn(btn, c.name())

    def get_style_dict(self) -> dict:
        res = dict(self.colors)
        res["name"] = self.txt_name.text().strip() or ("نمط مخصص" if self.lang == "ar" else "Custom Style")
        return res


class TableStylesGalleryDialog(QDialog):
    def __init__(self, editor, parent=None):
        super().__init__(parent)
        self.editor = editor
        self.theme = editor.settings.get("theme", "royal_night")
        self.lang = editor.settings.get("language", "ar")
        self.setWindowTitle("معرض أنماط الجداول" if self.lang == "ar" else "Table Styles Gallery")
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft if is_rtl(self.lang) else Qt.LayoutDirection.LeftToRight)
        self.resize(750, 520)
        self.setStyleSheet(get_dialog_stylesheet(self.theme))
        self._build_ui()

    def _build_ui(self) -> None:
        main_v = QVBoxLayout(self)
        top_row = QHBoxLayout()
        msg = "اختر نمطاً (يرسم الجدول فوراً سواء بنص أو بدون نص):" if self.lang == "ar" else "Choose a style (auto-detects data or draws a fresh table):"
        title = QLabel(msg, self)
        title.setStyleSheet("font-weight: bold; font-size: 13px;")
        btn_add = QPushButton("➕ صنع نمط خاص" if self.lang == "ar" else "➕ Custom Style", self)
        btn_add.clicked.connect(self._create_custom)
        top_row.addWidget(title, 1)
        top_row.addWidget(btn_add)
        main_v.addLayout(top_row)

        scroll = QScrollArea(self)
        scroll.setWidgetResizable(True)
        self.container = QWidget()
        self.grid = QGridLayout(self.container)
        self.grid.setSpacing(10)
        self.grid.setContentsMargins(10, 10, 10, 10)
        scroll.setWidget(self.container)
        main_v.addWidget(scroll)
        self._populate_gallery()

    def _populate_gallery(self) -> None:
        while self.grid.count():
            item = self.grid.takeAt(0)
            if item.widget():
                item.widget().deleteLater()
        all_styles = load_custom_table_styles() + BUILTIN_TABLE_STYLES
        for idx, st in enumerate(all_styles):
            self.grid.addWidget(self._make_style_card(st), idx // 4, idx % 4)

    def _make_style_card(self, st: dict) -> QFrame:
        card = QFrame(self.container)
        card_bg = "#F8FAFC" if self.theme == "pearl_day" else "#1A2623"
        card.setStyleSheet(f"QFrame {{ background-color: {card_bg}; border: 1.5px solid {st['border']}; border-radius: 9px; }}")
        v = QVBoxLayout(card)
        v.setContentsMargins(6, 6, 6, 6)
        v.setSpacing(2)

        h_lbl = QLabel(" العنوان | البيان " if self.lang == "ar" else " Header | Item ", card)
        h_lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
        h_lbl.setStyleSheet(f"background-color: {st['hdr_bg']}; color: {st['hdr_fg']}; font-weight: bold; font-size: 10px; padding: 3px;")

        r1_lbl = QLabel(" 1000 | نموذج " if self.lang == "ar" else " 1000 | Sample ", card)
        r1_lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
        r1_lbl.setStyleSheet(f"background-color: {st['r1_bg']}; color: {st['r1_fg']}; font-size: 10px; padding: 2px;")

        r2_lbl = QLabel(" 2500 | مثال " if self.lang == "ar" else " 2500 | Demo ", card)
        r2_lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
        r2_lbl.setStyleSheet(f"background-color: {st['r2_bg']}; color: {st['r2_fg']}; font-size: 10px; padding: 2px;")

        name_btn = QPushButton(st["name"], card)
        name_btn.clicked.connect(lambda _c=False, style_obj=st: self._choose(style_obj))

        v.addWidget(h_lbl)
        v.addWidget(r1_lbl)
        v.addWidget(r2_lbl)
        v.addWidget(name_btn)
        return card

    def _create_custom(self) -> None:
        dlg = CustomStyleCreatorDialog(self.theme, self.lang, self)
        if dlg.exec() == QDialog.DialogCode.Accepted:
            custom_list = load_custom_table_styles()
            custom_list.insert(0, dlg.get_style_dict())
            save_custom_table_styles(custom_list)
            self._populate_gallery()

    def _choose(self, style_obj: dict) -> None:
        self.editor.apply_table_style_smart(style_obj)
        self.accept()


# ==============================================================================
# القسم 5: الصورة العائمة + محرر خلفية الورقة (8 دوائر + تدوير ↻)
# ==============================================================================

class InteractiveImageFrame(QFrame):
    HANDLE_R = 5
    TOP_PAD = 28
    SIDE_PAD = 12
    BOT_PAD = 12
    MIN_SIZE = 70

    def __init__(self, image_path: str, parent: QWidget, opacity: float = 1.0, angle: float = 0.0):
        super().__init__(parent)
        self.image_path = image_path
        self.orig_pixmap = QPixmap(image_path)
        self._scaled_cache: QPixmap | None = None
        self._scaled_cache_key = None
        self.angle = angle
        self.opacity_val = opacity
        self.selected = True

        self._dragging = False
        self._resizing_edge: str | None = None
        self._rotating = False
        self._drag_offset = QPoint()
        self._start_geo = QRect()
        self._start_global = QPoint()

        self.setMouseTracking(True)
        self.setAttribute(Qt.WidgetAttribute.WA_TranslucentBackground)
        self.resize(260, 210)

    def set_image_source(self, image_path: str) -> None:
        self.image_path = image_path
        self.orig_pixmap = QPixmap(image_path)
        self._scaled_cache = None
        self._scaled_cache_key = None
        self.update()

    def _reset_interaction_state(self) -> None:
        self._dragging = False
        self._rotating = False
        self._resizing_edge = None

    def leaveEvent(self, event) -> None:
        if not (event.buttons() & Qt.MouseButton.LeftButton):
            self._reset_interaction_state()
        super().leaveEvent(event)

    def _img_rect(self) -> QRect:
        return QRect(self.SIDE_PAD, self.TOP_PAD, max(20, self.width() - 2 * self.SIDE_PAD), max(20, self.height() - self.TOP_PAD - self.BOT_PAD))

    def _rot_center(self) -> QPoint:
        return QPoint(self.width() // 2, 10)

    def _get_scaled_pixmap(self, target_size) -> QPixmap:
        key = (self.image_path, self.orig_pixmap.cacheKey(), target_size.width(), target_size.height())
        if self._scaled_cache is None or self._scaled_cache_key != key:
            self._scaled_cache = self.orig_pixmap.scaled(
                target_size, Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation
            )
            self._scaled_cache_key = key
        return self._scaled_cache

    def paintEvent(self, event) -> None:
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        painter.setRenderHint(QPainter.RenderHint.SmoothPixmapTransform)

        ir = self._img_rect()
        if not self.orig_pixmap.isNull():
            painter.save()
            painter.setOpacity(self.opacity_val)
            painter.translate(ir.center())
            painter.rotate(self.angle)
            scaled = self._get_scaled_pixmap(ir.size())
            painter.drawPixmap(int(-scaled.width() / 2), int(-scaled.height() / 2), scaled)
            painter.restore()

        if self.selected:
            painter.setPen(QPen(QColor("#107C41"), 1.5, Qt.PenStyle.DashLine))
            painter.drawRect(ir)

            rc = self._rot_center()
            painter.setPen(QPen(QColor("#107C41"), 1.5))
            painter.drawLine(rc + QPoint(0, 7), QPoint(ir.center().x(), ir.top()))
            painter.setBrush(QColor("#F3D26B"))
            painter.drawEllipse(rc, 8, 8)
            painter.setPen(QColor("#0F172A"))
            painter.drawText(QRect(rc.x() - 7, rc.y() - 8, 14, 16), Qt.AlignmentFlag.AlignCenter, "↻")

            pts = [
                ir.topLeft(), ir.topRight(), ir.bottomLeft(), ir.bottomRight(),
                QPoint(ir.center().x(), ir.top()), QPoint(ir.center().x(), ir.bottom()),
                QPoint(ir.left(), ir.center().y()), QPoint(ir.right(), ir.center().y()),
            ]
            painter.setPen(QPen(QColor("#064E3B"), 1.5))
            painter.setBrush(QColor("#FFFFFF"))
            for pt in pts:
                painter.drawEllipse(pt, self.HANDLE_R, self.HANDLE_R)

    def _detect_handle(self, pos: QPoint) -> str | None:
        if (pos - self._rot_center()).manhattanLength() <= 14:
            return "rot"
        ir = self._img_rect()
        pts = {
            "tl": ir.topLeft(), "tr": ir.topRight(), "bl": ir.bottomLeft(), "br": ir.bottomRight(),
            "t": QPoint(ir.center().x(), ir.top()), "b": QPoint(ir.center().x(), ir.bottom()),
            "l": QPoint(ir.left(), ir.center().y()), "r": QPoint(ir.right(), ir.center().y()),
        }
        for name, pt in pts.items():
            if (pos - pt).manhattanLength() <= 11:
                return name
        return None

    def mousePressEvent(self, event) -> None:
        self.selected = True
        self.raise_()
        if event.button() == Qt.MouseButton.LeftButton:
            pos = event.position().toPoint()
            self._start_global = event.globalPosition().toPoint()
            self._start_geo = self.geometry()
            h = self._detect_handle(pos)
            if h == "rot":
                self._rotating = True
            elif h:
                self._resizing_edge = h
            else:
                self._dragging = True
                self._drag_offset = pos
            event.accept()
            return
        super().mousePressEvent(event)

    def mouseMoveEvent(self, event) -> None:
        if (self._dragging or self._rotating or self._resizing_edge) and not (event.buttons() & Qt.MouseButton.LeftButton):
            self._reset_interaction_state()

        pos = event.position().toPoint()
        gpos = event.globalPosition().toPoint()
        p = self.parentWidget()
        pw, ph = (p.width(), p.height()) if p else (1200, 700)

        if self._rotating:
            center_parent = self.geometry().center()
            mouse_parent = self.mapToParent(pos)
            dx = mouse_parent.x() - center_parent.x()
            dy = mouse_parent.y() - center_parent.y()
            self.angle = (math.degrees(math.atan2(dy, dx)) + 90.0) % 360.0
            self.update()
            event.accept()
            return

        if self._resizing_edge:
            d = gpos - self._start_global
            rect = QRect(self._start_geo)
            e = self._resizing_edge
            if "l" in e:
                rect.setLeft(min(rect.right() - self.MIN_SIZE, max(-30, rect.left() + d.x())))
            if "r" in e:
                rect.setRight(max(rect.left() + self.MIN_SIZE, min(pw + 30, rect.right() + d.x())))
            if "t" in e:
                rect.setTop(min(rect.bottom() - self.MIN_SIZE, max(-30, rect.top() + d.y())))
            if "b" in e:
                rect.setBottom(max(rect.top() + self.MIN_SIZE, min(ph + 30, rect.bottom() + d.y())))
            self.setGeometry(rect)
            event.accept()
            return

        if self._dragging and (event.buttons() & Qt.MouseButton.LeftButton):
            nx = max(-40, min(self.x() + pos.x() - self._drag_offset.x(), max(0, pw - self.width() + 40)))
            ny = max(-40, min(self.y() + pos.y() - self._drag_offset.y(), max(0, ph - self.height() + 40)))
            self.move(nx, ny)
            event.accept()
            return

        h = self._detect_handle(pos)
        cursors = {
            "rot": Qt.CursorShape.CrossCursor,
            "tl": Qt.CursorShape.SizeFDiagCursor, "br": Qt.CursorShape.SizeFDiagCursor,
            "tr": Qt.CursorShape.SizeBDiagCursor, "bl": Qt.CursorShape.SizeBDiagCursor,
            "l": Qt.CursorShape.SizeHorCursor, "r": Qt.CursorShape.SizeHorCursor,
            "t": Qt.CursorShape.SizeVerCursor, "b": Qt.CursorShape.SizeVerCursor,
        }
        self.setCursor(cursors.get(h, Qt.CursorShape.OpenHandCursor))

    def mouseReleaseEvent(self, event) -> None:
        self._reset_interaction_state()
        super().mouseReleaseEvent(event)


class FloatingImageWidget(InteractiveImageFrame):
    def __init__(self, image_path: str, parent: QWidget):
        super().__init__(image_path, parent, opacity=1.0, angle=0.0)
        self.ctrl_bar = QFrame(self)
        self.ctrl_bar.setStyleSheet(
            "QFrame { background-color: rgba(15, 23, 42, 220); border: 1px solid #E5C158; border-radius: 6px; }"
            "QPushButton { background-color: #107C41; color: white; border-radius: 4px; padding: 2px 7px; font-size: 10px; font-weight: bold; }"
        )
        h = QHBoxLayout(self.ctrl_bar)
        h.setContentsMargins(4, 2, 4, 2)
        h.setSpacing(4)
        b_op = QPushButton("شفافية", self.ctrl_bar)
        b_op.clicked.connect(self._cycle_opacity)
        b_del = QPushButton("✕", self.ctrl_bar)
        b_del.setStyleSheet("background-color: #991B1B; color: white; border-radius: 4px; padding: 2px 7px; font-weight: bold;")
        b_del.clicked.connect(self.deleteLater)
        h.addWidget(b_op)
        h.addWidget(b_del)
        self.ctrl_bar.adjustSize()
        self.ctrl_bar.move(14, 30)
        self.show()
        self.raise_()

    def _cycle_opacity(self) -> None:
        levels = [1.0, 0.75, 0.5, 0.3]
        idx = levels.index(self.opacity_val) if self.opacity_val in levels else 0
        self.opacity_val = levels[(idx + 1) % len(levels)]
        self.update()

    def mouseDoubleClickEvent(self, event) -> None:
        self.selected = not self.selected
        self.ctrl_bar.setVisible(self.selected)
        self.update()


class BackgroundEditorOverlay(InteractiveImageFrame):
    committed = Signal(str, QRect, float, float)
    removed = Signal()

    def __init__(self, image_path: str, parent: QWidget, opacity: float = 0.28, angle: float = 0.0, lang: str = "ar"):
        super().__init__(image_path, parent, opacity=opacity, angle=angle)
        self.lang = lang
        self.show()
        self.raise_()

    def get_viewport_img_rect(self) -> QRect:
        ir = self._img_rect()
        return QRect(self.x() + ir.x(), self.y() + ir.y(), ir.width(), ir.height())


# ==============================================================================
# القسم 6: رسام الخلايا الاحترافي (Excel Selection + Sparklines + Smart Cell UX)
# ==============================================================================

def _parse_numeric_clean(raw_text: str) -> float | None:
    s = raw_text.strip()
    if not s or s.startswith("#") or s.startswith("="):
        return None
    clean = s.replace(",", "").replace("ر.س", "").replace("$", "").replace("%", "").strip()
    if not clean:
        return None
    return _is_finite_float(clean)


def _format_display_value(raw_text: str, unit_spec: dict | None, precision: int | None) -> str:
    """تنسيق عرض الأرقام للوحدة الحية أو دقة الكسور دون تغيير القيمة المخزنة."""
    s = raw_text.strip()
    if not s or s.startswith("#") or s.startswith("="):
        return raw_text
    if unit_spec is None and precision is None:
        return raw_text

    has_pct = s.endswith("%")
    has_sar = s.endswith("ر.س")
    num = _parse_numeric_clean(s)
    if num is None:
        return raw_text

    suffix = ""
    if unit_spec and not has_pct:
        factor = _is_finite_float(unit_spec.get("factor", 1.0))
        if factor is None:
            factor = 1.0
        if factor != 0:
            num = num * factor
        lbl = str(unit_spec.get("label", "")).strip()
        if lbl:
            suffix = f" {lbl}"

    if precision is not None:
        dec = max(0, min(8, int(precision)))
        formatted = f"{num:,.{dec}f}"
    else:
        formatted = f"{num:,.4f}".rstrip("0").rstrip(".") if not num.is_integer() else f"{int(round(num)):,}"

    if has_pct:
        return f"{formatted}%"
    if has_sar and not suffix:
        return f"{formatted} ر.س"
    return f"{formatted}{suffix}"


class CellDelegate(QStyledItemDelegate):
    """رسام الخلايا الموحّد (التحديد الأخضر، مقبض التعبئة، Sparklines، الشروط، والميزات الذكية)."""

    def __init__(self, table, is_dark: bool = True):
        super().__init__(table)
        self.table = table
        self.is_dark = is_dark

    def _is_cell_selected(self, row: int, col: int) -> bool:
        t = self.table
        for rng in t.selectedRanges():
            if rng.topRow() <= row <= rng.bottomRow() and rng.leftColumn() <= col <= rng.rightColumn():
                return True
        return t.currentRow() == row and t.currentColumn() == col

    def _match_conditional_rule(self, raw_text: str, row: int, col: int) -> dict | None:
        rules = getattr(self.table, "cond_rules", [])
        if not rules:
            return None
        text = raw_text.strip()
        if not text:
            return None
        num_val = _parse_numeric_clean(text)
        max_r = max(0, self.table.rowCount() - 1)
        max_c = max(0, self.table.columnCount() - 1)

        for rule in rules:
            if not isinstance(rule, dict):
                continue
            if all(k in rule for k in ("r1", "c1", "r2", "c2")):
                r1 = max(0, min(max_r, int(rule["r1"])))
                r2 = max(0, min(max_r, int(rule["r2"])))
                c1 = max(0, min(max_c, int(rule["c1"])))
                c2 = max(0, min(max_c, int(rule["c2"])))
                if not (min(r1, r2) <= row <= max(r1, r2) and min(c1, c2) <= col <= max(c1, c2)):
                    continue
            op, v1, v2 = rule.get("op"), str(rule.get("val1", "")), str(rule.get("val2", ""))
            if op == "duplicate" and text in getattr(self.table, "duplicate_cache", set()):
                return rule
            elif op == "contains" and v1 and v1.lower() in text.lower():
                return rule
            elif op == "equals_text" and text.lower() == v1.lower():
                return rule
            elif num_val is not None:
                n1 = _is_finite_float(v1)
                if n1 is not None:
                    if op == ">" and num_val > n1:
                        return rule
                    if op == "<" and num_val < n1:
                        return rule
                    if op == "=" and num_val == n1:
                        return rule
                    if op == "between":
                        n2 = _is_finite_float(v2)
                        if n2 is not None and min(n1, n2) <= num_val <= max(n1, n2):
                            return rule
        return None

    def initStyleOption(self, option, index) -> None:
        super().initStyleOption(option, index)

        zf = _is_finite_float(getattr(self.table, "zoom_factor", 1.0)) or 1.0
        if abs(zf - 1.0) > 0.01:
            item_font = index.data(Qt.ItemDataRole.FontRole)
            if isinstance(item_font, QFont) and item_font.pointSizeF() > 0:
                base_pt = item_font.pointSizeF()
            else:
                base_pt = float(getattr(self.table, "base_font_size", 11))
                if base_pt <= 0:
                    base_pt = option.font.pointSizeF() if option.font.pointSizeF() > 0 else 11.0
            option.font.setPointSizeF(max(6.0, base_pt * zf))

        # وضع إظهار الصيغ النصية بدلاً من النتائج
        if getattr(self.table, "show_formulas_mode", False):
            raw_f = index.data(ROLE_FORMULA)
            if isinstance(raw_f, str) and raw_f.startswith("="):
                option.text = raw_f
        else:
            # عرض الوحدة الحية أو دقة الكسور البصرية
            col_units = getattr(self.table, "_col_unit_specs", None)
            unit_spec = index.data(ROLE_UNIT_SPEC) or (col_units.get(index.column()) if isinstance(col_units, dict) else None)
            prec = index.data(ROLE_PRECISION)
            if prec is None:
                prec = getattr(self.table, "visual_precision", None)
            if unit_spec is not None or prec is not None:
                option.text = _format_display_value(option.text, unit_spec, prec)

        number_format = index.data(ROLE_NUMBER_FORMAT)
        if number_format and not getattr(self.table, "show_formulas_mode", False):
            option.text = format_number_display(option.text, number_format)

        bg_data = index.data(Qt.ItemDataRole.BackgroundRole)
        fg_data = index.data(Qt.ItemDataRole.ForegroundRole)
        has_bg = isinstance(bg_data, QBrush) and bg_data.style() != Qt.BrushStyle.NoBrush
        has_fg = isinstance(fg_data, QBrush) and fg_data.style() != Qt.BrushStyle.NoBrush

        if has_bg and not has_fg:
            c = bg_data.color()
            if not c.isValid() and bg_data.gradient() and bg_data.gradient().stops():
                c = bg_data.gradient().stops()[0][1]
            if c.isValid():
                auto_txt = QColor("#0F172A") if c.lightness() > 140 else QColor("#FFFFFF")
                option.palette.setColor(QPalette.ColorRole.Text, auto_txt)
        elif not has_bg and not has_fg:
            option.palette.setColor(QPalette.ColorRole.Text, QColor("#FFFFFF") if self.is_dark else QColor("#0F172A"))

        text = str(index.data(Qt.ItemDataRole.DisplayRole) or "")
        rule = self._match_conditional_rule(text, index.row(), index.column())
        if rule:
            option.backgroundBrush = QBrush(QColor(rule["bg"]))
            option.palette.setColor(QPalette.ColorRole.Text, QColor(rule["fg"]))

    def _draw_border_spec(self, painter: QPainter, r: QRect, spec) -> None:
        if not spec:
            return
        painter.save()
        if isinstance(spec, str):
            color = QColor("#E5C158") if self.is_dark else QColor("#0F172A")
            painter.setPen(QPen(color, 1.5))
            if spec == "all":
                painter.drawRect(r.adjusted(0, 0, -1, -1))
            elif spec == "bottom":
                painter.drawLine(r.bottomLeft(), r.bottomRight())
            elif spec == "top":
                painter.drawLine(r.topLeft(), r.topRight())
        elif isinstance(spec, dict):
            edges = set(spec.get("edges", []))
            color = QColor(spec.get("color", "#E5C158"))
            width = _is_finite_float(spec.get("width", 1.5)) or 1.5
            qt_style = {"solid": Qt.PenStyle.SolidLine, "dash": Qt.PenStyle.DashLine, "dot": Qt.PenStyle.DotLine}.get(spec.get("style", "solid"), Qt.PenStyle.SolidLine)
            painter.setPen(QPen(color, width, qt_style))
            if "top" in edges:
                painter.drawLine(r.topLeft(), r.topRight())
            if "bottom" in edges:
                painter.drawLine(r.bottomLeft(), r.bottomRight())
            if "left" in edges:
                painter.drawLine(r.topLeft(), r.bottomLeft())
            if "right" in edges:
                painter.drawLine(r.topRight(), r.bottomRight())
            if spec.get("double_bottom"):
                painter.drawLine(r.bottomLeft(), r.bottomRight())
                painter.drawLine(r.bottomLeft() - QPoint(0, 3), r.bottomRight() - QPoint(0, 3))
        painter.restore()

    def _draw_sparkline(self, painter: QPainter, r: QRect, sp: dict) -> None:
        vals = sp.get("values") or []
        if not isinstance(vals, (list, tuple)) or not vals:
            return
        nums: list[float] = []
        for v in vals:
            f = _is_finite_float(v)
            if f is not None:
                nums.append(f)
        if not nums:
            return

        area = r.adjusted(4, 4, -4, -4)
        if area.width() < 10 or area.height() < 6:
            return

        s_type = str(sp.get("type", "line")).lower()
        pos_col = QColor(sp.get("color", "#107C41"))
        neg_col = QColor(sp.get("neg_color", "#DC2626"))
        painter.save()
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)

        if s_type == "winloss":
            mid_y = area.center().y()
            painter.setPen(QPen(QColor("#94A3B8"), 0.8))
            painter.drawLine(area.left(), mid_y, area.right(), mid_y)
            step = area.width() / max(1, len(nums))
            bw = max(2.0, step * 0.65)
            half_h = max(2.0, area.height() * 0.42)
            for idx, v in enumerate(nums):
                x = area.left() + idx * step + (step - bw) / 2.0
                if v > 0:
                    painter.fillRect(QRectF(x, mid_y - half_h, bw, half_h), pos_col)
                elif v < 0:
                    painter.fillRect(QRectF(x, mid_y + 1, bw, half_h), neg_col)
            painter.restore()
            return

        mn, mx = min(nums), max(nums)
        if s_type == "column":
            low = min(0.0, mn)
            high = max(0.0, mx)
            span = (high - low) or 1.0
            zero_y = area.bottom() - ((0.0 - low) / span) * area.height()
            step = area.width() / max(1, len(nums))
            bw = max(2.0, step * 0.7)
            for idx, v in enumerate(nums):
                vy = area.bottom() - ((v - low) / span) * area.height()
                x = area.left() + idx * step + (step - bw) / 2.0
                top_y = min(vy, zero_y)
                h = max(1.5, abs(zero_y - vy))
                painter.fillRect(QRectF(x, top_y, bw, h), pos_col if v >= 0 else neg_col)
        else:
            span = (mx - mn) or 1.0
            step = area.width() / max(1, len(nums) - 1) if len(nums) > 1 else area.width()
            path = QPainterPath()
            pts: list[QPointF] = []
            for idx, v in enumerate(nums):
                px = area.left() + (idx * step if len(nums) > 1 else area.width() / 2.0)
                py = area.bottom() - ((v - mn) / span) * area.height()
                pt = QPointF(px, py)
                pts.append(pt)
                if idx == 0:
                    path.moveTo(pt)
                else:
                    path.lineTo(pt)
            painter.setPen(QPen(pos_col, 1.6))
            painter.drawPath(path)
            if pts:
                painter.setBrush(pos_col)
                painter.setPen(Qt.PenStyle.NoPen)
                painter.drawEllipse(pts[-1], 2.2, 2.2)

        painter.restore()

    def _draw_selection_and_handle(self, painter: QPainter, r: QRect, row: int, col: int) -> None:
        t = self.table
        ranges = t.selectedRanges()
        if ranges:
            rng = ranges[0]
            r1, c1, r2, c2 = rng.topRow(), rng.leftColumn(), rng.bottomRow(), rng.rightColumn()
        else:
            cr, cc = t.currentRow(), t.currentColumn()
            if cr < 0 or cc < 0:
                return
            r1 = r2 = cr
            c1 = c2 = cc

        if not (r1 <= row <= r2 and c1 <= col <= c2):
            return

        is_rtl_dir = (t.layoutDirection() == Qt.LayoutDirection.RightToLeft)
        sel_color = QColor("#107C41") if not self.is_dark else QColor("#22C55E")
        painter.save()
        painter.setPen(QPen(sel_color, 2))

        if row == r1:
            painter.drawLine(r.left(), r.top() + 1, r.right(), r.top() + 1)
        if row == r2:
            painter.drawLine(r.left(), r.bottom() - 1, r.right(), r.bottom() - 1)

        if is_rtl_dir:
            if col == c1:
                painter.drawLine(r.right() - 1, r.top(), r.right() - 1, r.bottom())
            if col == c2:
                painter.drawLine(r.left() + 1, r.top(), r.left() + 1, r.bottom())
        else:
            if col == c1:
                painter.drawLine(r.left() + 1, r.top(), r.left() + 1, r.bottom())
            if col == c2:
                painter.drawLine(r.right() - 1, r.top(), r.right() - 1, r.bottom())

        # مقبض التعبئة التلقائية (Fill Handle) في الزاوية السفلية
        if row == r2 and col == c2:
            hx = (r.left() + 1) if is_rtl_dir else (r.right() - 6)
            hy = r.bottom() - 6
            handle_rect = QRect(hx, hy, 6, 6)
            t._fill_handle_rect = handle_rect
            painter.setBrush(sel_color)
            painter.setPen(QPen(QColor("#FFFFFF"), 1))
            painter.drawRect(handle_rect)

        painter.restore()

    def paint(self, painter, option, index) -> None:
        super().paint(painter, option, index)
        r = option.rect
        row, col = index.row(), index.column()
        is_rtl_dir = (self.table.layoutDirection() == Qt.LayoutDirection.RightToLeft)

        sp = index.data(ROLE_SPARKLINE)
        if isinstance(sp, dict):
            self._draw_sparkline(painter, r, sp)

        self._draw_border_spec(painter, r, index.data(ROLE_BORDER))

        if index.data(ROLE_COMMENT):
            painter.save()
            painter.setPen(Qt.PenStyle.NoPen)
            painter.setBrush(QColor("#DC2626"))
            if is_rtl_dir:
                painter.drawPolygon(QPolygon([QPoint(r.right(), r.top()), QPoint(r.right() - 7, r.top()), QPoint(r.right(), r.top() + 7)]))
            else:
                painter.drawPolygon(QPolygon([QPoint(r.left(), r.top()), QPoint(r.left() + 7, r.top()), QPoint(r.left(), r.top() + 7)]))
            painter.restore()

        if index.data(ROLE_DROPDOWN):
            painter.save()
            painter.setPen(QColor("#107C41"))
            align = Qt.AlignmentFlag.AlignRight if is_rtl_dir else Qt.AlignmentFlag.AlignLeft
            painter.drawText(r.adjusted(4, 0, -4, 0), align | Qt.AlignmentFlag.AlignVCenter, "▾")
            painter.restore()

        if index.data(ROLE_CELL_STAMP):
            painter.save()
            painter.setPen(Qt.PenStyle.NoPen)
            painter.setBrush(QColor("#0EA5E9"))
            stamp_x = (r.left() + 5) if is_rtl_dir else (r.right() - 5)
            painter.drawEllipse(QPointF(stamp_x, r.top() + 5), 2.3, 2.3)
            painter.restore()

        # رادار التكرار التوأم
        twins = getattr(self.table, "_twin_radar_matches", None)
        if twins and (row, col) in twins:
            painter.save()
            painter.setPen(QPen(QColor("#F59E0B"), 2, Qt.PenStyle.DashLine))
            painter.drawRect(r.adjusted(1, 1, -2, -2))
            painter.restore()

        # نفق التركيز (تعتيم خفيف لغير الصف والعمود النشطين، مع الحفاظ على وضوح الخلايا المحددة)
        if getattr(self.table, "focus_tunnel_enabled", False):
            cr, cc = self.table.currentRow(), self.table.currentColumn()
            if cr >= 0 and cc >= 0 and row != cr and col != cc and not self._is_cell_selected(row, col):
                dim = QColor(10, 14, 18, 125) if self.is_dark else QColor(226, 232, 240, 130)
                painter.fillRect(r, dim)

        # أزرار التدرج السريع باللمس [-][+] عند التمرير
        if index.data(ROLE_STEPPER) and getattr(self.table, "_hover_rc", None) == (row, col):
            painter.save()
            bx = r.left() + 3 if is_rtl_dir else r.right() - 35
            by = r.center().y() - 8
            minus_r = QRect(bx, by, 15, 16)
            plus_r = QRect(bx + 17, by, 15, 16)
            self.table._stepper_rects = ((row, col), minus_r, plus_r)
            painter.setBrush(QColor("#107C41"))
            painter.setPen(Qt.PenStyle.NoPen)
            painter.drawRoundedRect(minus_r, 3, 3)
            painter.drawRoundedRect(plus_r, 3, 3)
            painter.setPen(QColor("#FFFFFF"))
            painter.setFont(QFont("Tahoma", 9, QFont.Weight.Bold))
            painter.drawText(minus_r, Qt.AlignmentFlag.AlignCenter, "-")
            painter.drawText(plus_r, Qt.AlignmentFlag.AlignCenter, "+")
            painter.restore()

        self._draw_selection_and_handle(painter, r, row, col)

    def createEditor(self, parent, option, index):
        if getattr(self.table, "formula_layer_frozen", False) and index.data(ROLE_FORMULA):
            return None
        if index.data(ROLE_FORMULA_LOCKED):
            return None
        options = index.data(ROLE_DROPDOWN)
        if isinstance(options, list) and options:
            combo = QComboBox(parent)
            combo.addItems(options)
            combo.setEditable(True)
            return combo
        return super().createEditor(parent, option, index)

    def setEditorData(self, editor, index) -> None:
        if isinstance(editor, QComboBox):
            val = str(index.data(Qt.ItemDataRole.DisplayRole) or "")
            idx = editor.findText(val)
            editor.setCurrentIndex(idx) if idx >= 0 else editor.setEditText(val)
        else:
            raw_formula = index.data(ROLE_FORMULA)
            if isinstance(editor, QLineEdit) and isinstance(raw_formula, str) and raw_formula.startswith("="):
                editor.setText(raw_formula)
            else:
                super().setEditorData(editor, index)

    def setModelData(self, editor, model, index) -> None:
        table = self.parent()
        table._cell_edit_in_progress = True
        try:
            if isinstance(editor, QComboBox):
                model.setData(index, editor.currentText(), Qt.ItemDataRole.EditRole)
            else:
                super().setModelData(editor, model, index)
        finally:
            table._cell_edit_in_progress = False


class ConditionalFormatDialog(QDialog):
    def __init__(self, table, editor, parent=None):
        super().__init__(parent)
        self.table = table
        self.editor = editor
        self.theme = editor.settings.get("theme", "royal_night")
        self.lang = editor.settings.get("language", "ar")
        self.used_custom_color = False
        self.bg_hex, self.fg_hex = "#7F1D1D", "#FEE2E2"
        self.setWindowTitle("التنسيق الشرطي" if self.lang == "ar" else "Conditional Formatting")
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft if is_rtl(self.lang) else Qt.LayoutDirection.LeftToRight)
        self.setFixedSize(410, 340)
        self.setStyleSheet(get_dialog_stylesheet(self.theme))
        self._build_ui()

    def _build_ui(self) -> None:
        ar = (self.lang == "ar")
        layout = QVBoxLayout(self)
        form = QFormLayout()
        self.combo_op = QComboBox(self)
        self.ops = [
            ("أكبر من (>)" if ar else "Greater Than (>)", ">"),
            ("أصغر من (<)" if ar else "Less Than (<)", "<"),
            ("يساوي رقماً (=)" if ar else "Equals (=)", "="),
            ("بين رقمين" if ar else "Between", "between"),
            ("يحتوي على نص" if ar else "Contains Text", "contains"),
            ("يطابق نصاً" if ar else "Equals Text", "equals_text"),
            ("القيم المكررة" if ar else "Duplicate Values", "duplicate"),
        ]
        for label, _ in self.ops:
            self.combo_op.addItem(label)

        self.txt_v1 = QLineEdit(self)
        self.txt_v2 = QLineEdit(self)
        self.combo_preset = QComboBox(self)
        self.presets = [
            ("أحمر تنبيهي" if ar else "Red Alert", "#7F1D1D", "#FEE2E2"),
            ("أخضر نجاح" if ar else "Green Success", "#107C41", "#FFFFFF"),
            ("ذهبي مميز" if ar else "Gold Highlight", "#78350F", "#FEF3C7"),
            ("أزرق سماوي" if ar else "Blue", "#1E3A8A", "#DBEAFE"),
        ]
        for name, _, _ in self.presets:
            self.combo_preset.addItem(name)
        self.combo_preset.currentIndexChanged.connect(lambda: setattr(self, "used_custom_color", False))

        self.chk_sel_only = QCheckBox("تطبيق على النطاق المحدد فقط" if ar else "Apply to selected range only", self)
        ranges = self.table.selectedRanges()
        has_multi = bool(ranges and (ranges[0].rowCount() > 1 or ranges[0].columnCount() > 1))
        self.chk_sel_only.setChecked(has_multi)

        form.addRow("الشرط:" if ar else "Rule:", self.combo_op)
        form.addRow("القيمة 1:" if ar else "Value 1:", self.txt_v1)
        form.addRow("القيمة 2:" if ar else "Value 2:", self.txt_v2)
        form.addRow("اللون:" if ar else "Color:", self.combo_preset)
        layout.addLayout(form)
        layout.addWidget(self.chk_sel_only)

        row_btns = QHBoxLayout()
        btn_add = QPushButton("تطبيق ✓" if ar else "Apply ✓", self)
        btn_add.clicked.connect(self._add_rule)
        btn_custom_c = QPushButton("لون مخصص" if ar else "Custom", self)
        btn_custom_c.clicked.connect(self._pick_custom_bg)
        btn_clear = QPushButton("مسح الكل" if ar else "Clear All", self)
        btn_clear.setProperty("class", "DangerBtn")
        btn_clear.clicked.connect(self._clear_rules)
        row_btns.addWidget(btn_add)
        row_btns.addWidget(btn_custom_c)
        row_btns.addWidget(btn_clear)
        layout.addLayout(row_btns)

        self.lbl_count = QLabel(f"القواعد النشطة: {len(self.table.cond_rules)}", self)
        layout.addWidget(self.lbl_count)

    def _pick_custom_bg(self) -> None:
        c = open_movable_color_dialog(QColor(self.bg_hex), self, "لون الشرط", self.theme)
        if c:
            self.used_custom_color = True
            self.bg_hex = c.name()
            self.fg_hex = "#FFFFFF" if c.lightness() < 128 else "#0F172A"

    def _add_rule(self) -> None:
        ar = (self.lang == "ar")
        _, op = self.ops[self.combo_op.currentIndex()]
        v1 = self.txt_v1.text().strip()
        v2 = self.txt_v2.text().strip()

        if op in (">", "<", "="):
            if _is_finite_float(v1) is None:
                QMessageBox.warning(
                    self,
                    "تنبيه" if ar else "Warning",
                    "يرجى إدخال قيمة رقمية صحيحة في الحقل الأول." if ar else "Please enter a valid numeric value in Value 1.",
                )
                return
        elif op == "between":
            n1, n2 = _is_finite_float(v1), _is_finite_float(v2)
            if n1 is None or n2 is None:
                QMessageBox.warning(
                    self,
                    "تنبيه" if ar else "Warning",
                    "يرجى إدخال قيمتين رقميتين صحيحتين لشرط (بين رقمين)." if ar else "Please enter two valid numbers for Between.",
                )
                return
            if n1 > n2:
                v1, v2 = str(n2), str(n1)

        _, p_bg, p_fg = self.presets[self.combo_preset.currentIndex()]
        bg = self.bg_hex if self.used_custom_color else p_bg
        fg = self.fg_hex if self.used_custom_color else p_fg
        before = self.editor._capture_table_state(self.table) if hasattr(self.editor, "_capture_table_state") else None
        rule = {"op": op, "val1": v1, "val2": v2, "bg": bg, "fg": fg}
        if self.chk_sel_only.isChecked():
            ranges = self.table.selectedRanges()
            if ranges:
                rng = ranges[0]
                rule["r1"], rule["c1"] = rng.topRow(), rng.leftColumn()
                rule["r2"], rule["c2"] = rng.bottomRow(), rng.rightColumn()
        self.table.cond_rules.append(rule)
        self.table.refresh_duplicates_cache()
        if before is not None and hasattr(self.editor, "_push_undo_snapshot"):
            self.editor._push_undo_snapshot(self.table, before)
        self.editor.is_modified = True
        self.table.viewport().update()
        self.accept()

    def _clear_rules(self) -> None:
        if self.table.cond_rules:
            before = self.editor._capture_table_state(self.table) if hasattr(self.editor, "_capture_table_state") else None
            self.table.cond_rules.clear()
            if before is not None and hasattr(self.editor, "_push_undo_snapshot"):
                self.editor._push_undo_snapshot(self.table, before)
            self.editor.is_modified = True
        self.table.viewport().update()
        self.lbl_count.setText("القواعد النشطة: 0")


class FindReplaceDialog(QDialog):
    def __init__(self, editor):
        super().__init__(editor)
        self.editor = editor
        self.theme = editor.settings.get("theme", "royal_night")
        self.lang = editor.settings.get("language", "ar")
        self.setWindowTitle(tr("find_replace", self.lang))
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft if is_rtl(self.lang) else Qt.LayoutDirection.LeftToRight)
        self.setFixedSize(380, 185)
        self.setStyleSheet(get_dialog_stylesheet(self.theme))

        layout = QVBoxLayout(self)
        self.txt_find = QLineEdit(self)
        self.txt_replace = QLineEdit(self)
        btns = QHBoxLayout()
        b_find = QPushButton("بحث عن التالي" if self.lang == "ar" else "Find Next", self)
        b_find.clicked.connect(self._find_next)
        b_rep = QPushButton("استبدال الكل" if self.lang == "ar" else "Replace All", self)
        b_rep.clicked.connect(self._replace_all)
        btns.addWidget(b_find)
        btns.addWidget(b_rep)
        layout.addWidget(QLabel("ابحث عن:" if self.lang == "ar" else "Find:"))
        layout.addWidget(self.txt_find)
        layout.addWidget(QLabel("استبدل بـ:" if self.lang == "ar" else "Replace with:"))
        layout.addWidget(self.txt_replace)
        layout.addLayout(btns)

    def _find_next(self) -> None:
        query = self.txt_find.text().strip()
        if not query:
            return
        t = self.editor.current_table()
        if not t:
            return
        rows, cols = t.rowCount(), t.columnCount()
        if rows <= 0 or cols <= 0:
            return
        start_idx = (max(0, t.currentRow()) * cols + max(0, t.currentColumn() + 1)) % (rows * cols)
        for offset in range(rows * cols):
            r, c = divmod((start_idx + offset) % (rows * cols), cols)
            it = t.item(r, c)
            if it and query.lower() in it.text().lower():
                t.setCurrentCell(r, c)
                return
        QMessageBox.information(self, "بحث", "لم يتم العثور على النص." if self.lang == "ar" else "Text not found.")

    def _replace_all(self) -> None:
        query, rep = self.txt_find.text(), self.txt_replace.text()
        if not query:
            return
        t = self.editor.current_table()
        if not t or t.is_locked:
            return
        before = self.editor._capture_table_state(t) if hasattr(self.editor, "_capture_table_state") else None
        count = 0
        self.editor._updating = True
        try:
            for r in range(t.rowCount()):
                for c in range(t.columnCount()):
                    it = t.item(r, c)
                    if it and query in it.text() and not it.data(ROLE_FORMULA) and not it.data(ROLE_FORMULA_LOCKED):
                        it.setText(it.text().replace(query, rep))
                        count += 1
        finally:
            self.editor._updating = False
        if count > 0:
            t.recalculate_all()
            t.refresh_duplicates_cache()
            if before is not None and hasattr(self.editor, "_push_undo_snapshot"):
                self.editor._push_undo_snapshot(t, before)
            self.editor.is_modified = True
            t.viewport().update()
        QMessageBox.information(self, "استبدال", f"تم استبدال {count} موضع." if self.lang == "ar" else f"Replaced {count} items.")


"""Non-destructive numeric display shared by the delegate and XLSX I/O."""
import re


def format_number_display(raw, spec):
    if not isinstance(spec, dict):
        return str(raw)
    try:
        value = float(str(raw).replace(',', '').strip())
        if not math.isfinite(value):
            return str(raw)
        decimals = max(0, min(15, int(spec.get('decimals', 2))))
    except (TypeError, ValueError, OverflowError):
        return str(raw)
    kind = spec.get('kind', 'number')
    if kind == 'percent':
        return f'{value * 100:.{decimals}f}%'
    if kind == 'currency':
        return f'{value:,.{decimals}f} ر.س'
    if kind == 'thousands':
        return f'{value:,.{decimals}f}'
    return f'{value:.{decimals}f}'


def excel_number_format(spec):
    if not isinstance(spec, dict):
        return 'General'
    try:
        decimals = max(0, min(15, int(spec.get('decimals', 2))))
    except (TypeError, ValueError, OverflowError):
        decimals = 2
    kind = spec.get('kind', 'number')
    digits = '0' + ('.' + '0' * decimals if decimals else '')
    if kind in ('currency', 'thousands'):
        digits = '#,##' + digits
    if kind == 'currency':
        return digits + ' "ر.س"'
    if kind == 'percent':
        return digits + '%'
    return digits


def parse_excel_number_format(pattern):
    if not isinstance(pattern, str) or pattern == 'General':
        return None
    # Date/time formats and text formats are deliberately not interpreted as numbers.
    plain = re.sub(r'"[^"]*"|\[[^\]]*\]|\\.', '', pattern)
    if re.search(r'[ymdhs@]', plain, re.I) or not re.search(r'[0#]', plain):
        return None
    match = re.search(r'\.([0#]+)', plain)
    decimals = min(15, len(match.group(1))) if match else 0
    kind = 'percent' if '%' in plain else ('currency' if 'ر.س' in pattern or '$' in pattern else ('thousands' if ',' in plain else 'number'))
    return {'kind': kind, 'decimals': decimals}
