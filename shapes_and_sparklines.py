"""
shapes_and_sparklines.py
1) معرض الأشكال المصنّف (نظام الطوابق): مستطيلات ومربعات، أشكال أساسية، خطوط وأسهم، نجوم وفقاعات شرح،
   بالإضافة إلى مربع نص، WordArt، مكتبة أيقونات SVG مصنّفة، نماذج 3D، و SmartArt.
2) مجموعة نص ورموز: رأس وتذييل الطباعة (Header & Footer) + إدراج الرموز والمعادلات الرياضية (Symbol/Equation).
3) أدوات الترتيب والطبقات (Z-index للأمام/للخلف، محاذاة، تدوير، تجميع/فك تجميع Group، وجزء التحديد Selection Pane)
   مع تفعيل/تعطيل الأزرار ديناميكياً حسب وجود عنصر محدد في الورقة الحالية.
4) خطوط المؤشر المصغرة داخل الخلية (Sparklines: Line / Column / WinLoss) مع التحديث التلقائي لأي نطاق.
"""

from __future__ import annotations

import datetime
import math
import re
import uuid
import weakref

from PySide6.QtCore import QPoint, QPointF, QRect, QSize, Qt, Signal, QTimer
from PySide6.QtGui import (
    QColor,
    QFont,
    QIcon,
    QPainter,
    QPainterPath,
    QPen,
    QPixmap,
    QPolygon,
    QPolygonF,
)
from PySide6.QtWidgets import (
    QAbstractItemView,
    QComboBox,
    QDialog,
    QFormLayout,
    QFrame,
    QGridLayout,
    QHBoxLayout,
    QInputDialog,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMenu,
    QPlainTextEdit,
    QMessageBox,
    QPushButton,
    QScrollArea,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

try:
    import shiboken6 as _sip
except ImportError:
    _sip = None

from excel_features import FloatingImageWidget, ROLE_SPARKLINE, open_movable_color_dialog
from formulas_engine import col_index_to_letter, letter_to_col_index
from i18n import is_rtl
from theme_icons import get_dialog_stylesheet, get_icon


# ==============================================================================
# دوال مساعدة للحالة والأمان
# ==============================================================================

_ARABIC_DIGITS_TRANS = str.maketrans("٠١٢٣٤٥٦٧٨٩", "0123456789")

_SHAPES_GALLERY_SPEC = [
    (
        "المستطيلات والمربعات",
        "Rectangles & Squares",
        [
            ("square", "مربع", "Square"),
            ("rect", "مستطيل", "Rectangle"),
            ("round_rect", "مستطيل مستدير", "Rounded Rect"),
            ("snip_rect", "مستطيل مقطوع", "Snipped Rect"),
        ],
    ),
    (
        "الأشكال الأساسية",
        "Basic Shapes",
        [
            ("circle", "دائرة", "Circle"),
            ("oval", "بيضاوي", "Oval"),
            ("triangle", "مثلث", "Triangle"),
            ("diamond", "معيّن", "Diamond"),
            ("hexagon", "سداسي", "Hexagon"),
            ("cloud", "سحابة", "Cloud"),
        ],
    ),
    (
        "الخطوط والأسهم",
        "Lines & Arrows",
        [
            ("line", "خط مستقيم", "Line"),
            ("arrow", "سهم يمين", "Right Arrow"),
            ("double_arrow", "سهم مزدوج", "Double Arrow"),
            ("down_arrow", "سهم لأسفل", "Down Arrow"),
        ],
    ),
    (
        "النجوم وفقاعات الشرح",
        "Stars & Callouts",
        [
            ("star", "نجمة خماسية", "5-Point Star"),
            ("ribbon_banner", "شارة / شريط", "Ribbon Banner"),
            ("callout_rect", "فقاعة مربعة", "Rect Callout"),
            ("callout_round", "فقاعة دائرية", "Oval Callout"),
        ],
    ),
]


def _is_obj_alive(obj) -> bool:
    if obj is None:
        return False
    if _sip is not None:
        try:
            if (not _sip.isValid(obj)):
                return False
        except TypeError:
            pass
    try:
        _ = obj.parent()
        return True
    except RuntimeError:
        return False


def _find_editor_from_widget(w: QWidget):
    cur = w
    while cur is not None:
        if hasattr(cur, "current_table") and hasattr(cur, "is_modified"):
            return cur
        cur = cur.parentWidget()
    return None


def _is_widget_sheet_locked(w: QWidget) -> bool:
    ed = _find_editor_from_widget(w)
    if ed is not None and hasattr(ed, "current_table"):
        t = ed.current_table()
        if t is not None and getattr(t, "is_locked", False):
            return True
    return False


def _mark_widget_modified(w: QWidget) -> None:
    ed = _find_editor_from_widget(w)
    if ed is not None:
        ed.is_modified = True


def _shade_color(color: QColor, factor: float) -> QColor:
    """تفتيح أو تغميق مضمون حتى مع الأسود والأبيض."""
    r, g, b, a = color.red(), color.green(), color.blue(), color.alpha()
    if factor >= 0:
        nr = int(r + (255 - r) * min(1.0, factor))
        ng = int(g + (255 - g) * min(1.0, factor))
        nb = int(b + (255 - b) * min(1.0, factor))
    else:
        k = max(0.0, 1.0 + factor)
        nr, ng, nb = int(r * k), int(g * k), int(b * k)
    return QColor(nr, ng, nb, a)


def _build_shape_path(kind: str, r: QRect) -> QPainterPath:
    path = QPainterPath()
    x, y, w, h = r.x(), r.y(), max(10, r.width()), max(10, r.height())
    cx, cy = x + w / 2.0, y + h / 2.0

    if kind in ("rect", "square", "textbox"):
        path.addRoundedRect(float(x), float(y), float(w), float(h), 4.0, 4.0)
    elif kind == "round_rect":
        rad = min(w, h) * 0.25
        path.addRoundedRect(float(x), float(y), float(w), float(h), rad, rad)
    elif kind == "snip_rect":
        c = min(w, h) * 0.22
        poly = QPolygonF([
            QPointF(x + c, y),
            QPointF(x + w - c, y),
            QPointF(x + w, y + c),
            QPointF(x + w, y + h - c),
            QPointF(x + w - c, y + h),
            QPointF(x + c, y + h),
            QPointF(x, y + h - c),
            QPointF(x, y + c),
        ])
        path.addPolygon(poly)
        path.closeSubpath()
    elif kind in ("circle", "oval"):
        path.addEllipse(float(x), float(y), float(w), float(h))
    elif kind == "triangle":
        path.addPolygon(QPolygonF([
            QPointF(cx, y),
            QPointF(x + w, y + h),
            QPointF(x, y + h),
        ]))
        path.closeSubpath()
    elif kind == "diamond":
        path.addPolygon(QPolygonF([
            QPointF(cx, y),
            QPointF(x + w, cy),
            QPointF(cx, y + h),
            QPointF(x, cy),
        ]))
        path.closeSubpath()
    elif kind == "hexagon":
        dx = w * 0.22
        path.addPolygon(QPolygonF([
            QPointF(x + dx, y),
            QPointF(x + w - dx, y),
            QPointF(x + w, cy),
            QPointF(x + w - dx, y + h),
            QPointF(x + dx, y + h),
            QPointF(x, cy),
        ]))
        path.closeSubpath()
    elif kind == "star":
        outer = min(w, h) * 0.48
        inner = outer * 0.40
        pts = []
        for i in range(10):
            ang = math.radians(-90 + i * 36)
            rad = outer if i % 2 == 0 else inner
            pts.append(QPointF(cx + rad * math.cos(ang), cy + rad * math.sin(ang)))
        path.addPolygon(QPolygonF(pts))
        path.closeSubpath()
    elif kind == "cloud":
        path.addEllipse(x + w * 0.16, y + h * 0.28, w * 0.36, h * 0.44)
        path.addEllipse(x + w * 0.36, y + h * 0.12, w * 0.36, h * 0.48)
        path.addEllipse(x + w * 0.56, y + h * 0.28, w * 0.34, h * 0.44)
        path.addRoundedRect(x + w * 0.12, y + h * 0.44, w * 0.76, h * 0.40, h * 0.18, h * 0.18)
        path.setFillRule(Qt.FillRule.WindingFill)
    elif kind == "arrow":
        shaft_h = max(6.0, h * 0.24)
        head_w = max(14.0, w * 0.34)
        path.addPolygon(QPolygonF([
            QPointF(x, cy - shaft_h),
            QPointF(x + w - head_w, cy - shaft_h),
            QPointF(x + w - head_w, y),
            QPointF(x + w, cy),
            QPointF(x + w - head_w, y + h),
            QPointF(x + w - head_w, cy + shaft_h),
            QPointF(x, cy + shaft_h),
        ]))
        path.closeSubpath()
    elif kind == "double_arrow":
        shaft_h = max(6.0, h * 0.22)
        head_w = max(12.0, w * 0.26)
        path.addPolygon(QPolygonF([
            QPointF(x, cy),
            QPointF(x + head_w, y),
            QPointF(x + head_w, cy - shaft_h),
            QPointF(x + w - head_w, cy - shaft_h),
            QPointF(x + w - head_w, y),
            QPointF(x + w, cy),
            QPointF(x + w - head_w, y + h),
            QPointF(x + w - head_w, cy + shaft_h),
            QPointF(x + head_w, cy + shaft_h),
            QPointF(x + head_w, y + h),
        ]))
        path.closeSubpath()
    elif kind == "down_arrow":
        shaft_w = max(6.0, w * 0.24)
        head_h = max(14.0, h * 0.34)
        path.addPolygon(QPolygonF([
            QPointF(cx - shaft_w, y),
            QPointF(cx + shaft_w, y),
            QPointF(cx + shaft_w, y + h - head_h),
            QPointF(x + w, y + h - head_h),
            QPointF(cx, y + h),
            QPointF(x, y + h - head_h),
            QPointF(cx - shaft_w, y + h - head_h),
        ]))
        path.closeSubpath()
    elif kind == "ribbon_banner":
        notch = min(w * 0.14, 18.0)
        path.addPolygon(QPolygonF([
            QPointF(x, y),
            QPointF(x + w, y),
            QPointF(x + w - notch, cy),
            QPointF(x + w, y + h),
            QPointF(x, y + h),
            QPointF(x + notch, cy),
        ]))
        path.closeSubpath()
    elif kind == "callout_rect":
        bh = h * 0.74
        path.addRoundedRect(float(x), float(y), float(w), bh, 8.0, 8.0)
        tail = QPainterPath()
        tail.moveTo(x + w * 0.26, y + bh - 1)
        tail.lineTo(x + w * 0.18, y + h)
        tail.lineTo(x + w * 0.42, y + bh - 1)
        tail.closeSubpath()
        path = path.united(tail)
    elif kind == "callout_round":
        bh = h * 0.74
        path.addEllipse(float(x), float(y), float(w), bh)
        tail = QPainterPath()
        tail.moveTo(x + w * 0.28, y + bh - 3)
        tail.lineTo(x + w * 0.16, y + h)
        tail.lineTo(x + w * 0.44, y + bh - 2)
        tail.closeSubpath()
        path = path.united(tail)
    else:
        path.addRoundedRect(float(x), float(y), float(w), float(h), 4.0, 4.0)

    return path


def _make_shape_preview_icon(kind: str, size: int = 34) -> QIcon:
    pix = QPixmap(size, size)
    pix.fill(Qt.GlobalColor.transparent)
    p = QPainter(pix)
    p.setRenderHint(QPainter.RenderHint.Antialiasing)
    r = QRect(4, 4, size - 8, size - 8)
    if kind == "line":
        p.setPen(QPen(QColor("#107C41"), 2.6, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap))
        p.drawLine(r.left(), r.bottom() - 3, r.right(), r.top() + 3)
    else:
        if kind in ("oval", "rect", "round_rect", "snip_rect", "arrow", "double_arrow", "ribbon_banner", "cloud"):
            r = QRect(3, 8, size - 6, size - 16)
        elif kind == "down_arrow":
            r = QRect(8, 3, size - 16, size - 6)
        p.setPen(QPen(QColor("#0F5132"), 1.5))
        p.setBrush(QColor("#107C41"))
        p.drawPath(_build_shape_path(kind, r))
    p.end()
    return QIcon(pix)


# ==============================================================================
# 1. الأشكال والرسومات العائمة (أشكال، أيقونات، 3D، SmartArt، مربع نص، WordArt)
# ==============================================================================

class _ShapeTextEditor(QPlainTextEdit):
    def keyPressEvent(self, event):
        if event.key() in (Qt.Key.Key_Return, Qt.Key.Key_Enter) and not (event.modifiers() & Qt.KeyboardModifier.ShiftModifier):
            self.parentWidget().finish_text_edit(True)
            event.accept()
        elif event.key() == Qt.Key.Key_Escape:
            self.parentWidget().finish_text_edit(False)
            event.accept()
        else:
            super().keyPressEvent(event)

    def focusOutEvent(self, event):
        super().focusOutEvent(event)
        owner = self.parentWidget()
        if owner is not None and owner._inline_editor is self:
            owner.finish_text_edit(True)


class FloatingShapeWidget(QFrame):
    """عنصر عائم فوق شبكة الجدول يدعم السحب، التحجيم، التدوير، والتجميع (Group)."""

    selected_signal = Signal(object, bool)
    HANDLE_R = 5
    MIN_SIZE = 44

    def __init__(
        self,
        shape_kind: str,
        parent: QWidget,
        text: str = "",
        fill_hex: str = "#FFFFFF",
        extra_data: str = "",
    ):
        super().__init__(parent)
        self.shape_kind = shape_kind
        if text:
            self.text = text
        elif shape_kind in ("textbox", "wordart"):
            self.text = "نص جديد"
        elif shape_kind == "smartart":
            self.text = "التخطيط | التنفيذ | المراجعة"
        else:
            self.text = ""

        self.extra_data = extra_data or (
            "ai_sparkle" if shape_kind == "icon" else ("cube" if shape_kind == "model3d" else "process")
        )
        self.fill_hex = "#FFFFFF" if shape_kind == "textbox" else fill_hex
        self.border_hex = "#107C41"
        self.text_hex = "#0F172A" if QColor(self.fill_hex).lightness() > 135 else "#FFFFFF"
        self._edit_mode = False
        self._inline_editor = None
        self.setFocusPolicy(Qt.FocusPolicy.StrongFocus)
        self.angle = 0.0
        self.selected = True
        self.group_id: str | None = None

        self._dragging = False
        self._resize_edge: str | None = None
        self._drag_off = QPoint()
        self._start_geo = QRect()
        self._start_glob = QPoint()

        self.setMouseTracking(True)
        self.setAttribute(Qt.WidgetAttribute.WA_TranslucentBackground)

        if shape_kind == "smartart":
            self.resize(290, 95)
        elif shape_kind == "model3d":
            self.resize(150, 140)
        elif shape_kind in ("icon", "square", "circle", "star"):
            self.resize(110, 110)
        elif shape_kind == "down_arrow":
            self.resize(90, 150)
        elif shape_kind == "line":
            self.resize(170, 56)
        elif shape_kind in ("arrow", "double_arrow", "wordart", "ribbon_banner"):
            self.resize(195, 78)
        elif shape_kind in ("callout_rect", "callout_round"):
            self.resize(175, 110)
        else:
            self.resize(160, 75 if shape_kind == "textbox" else 100)
        self.show()
        self.raise_()

    def _draw_3d_model(self, p: QPainter, r: QRect) -> None:
        cx, cy = r.center().x(), r.center().y()
        rad = min(r.width(), r.height()) * 0.36
        base_c = QColor(self.fill_hex)
        if not base_c.isValid():
            base_c = QColor("#107C41")
        light_c = _shade_color(base_c, 0.32)
        dark_c = _shade_color(base_c, -0.35)
        pen_c = QColor(self.border_hex) if QColor(self.border_hex).isValid() else QColor("#0F172A")
        if pen_c == base_c:
            pen_c = _shade_color(base_c, -0.55 if base_c.lightness() > 90 else 0.55)

        p.setPen(QPen(pen_c, 1.3))
        if self.extra_data == "pyramid":
            apex = QPointF(cx, cy - rad * 1.05)
            bl = QPointF(cx - rad * 0.9, cy + rad * 0.65)
            bm = QPointF(cx + rad * 0.05, cy + rad * 0.95)
            br = QPointF(cx + rad * 0.95, cy + rad * 0.55)
            p.setBrush(light_c)
            p.drawPolygon(QPolygonF([apex, bl, bm]))
            p.setBrush(dark_c)
            p.drawPolygon(QPolygonF([apex, bm, br]))
        else:
            dx = rad * 0.85
            dy = rad * 0.45
            top_pt = QPointF(cx, cy - rad * 0.95)
            mid_pt = QPointF(cx, cy - rad * 0.05)
            bot_pt = QPointF(cx, cy + rad * 0.95)
            left_top = QPointF(cx - dx, cy - rad * 0.5)
            right_top = QPointF(cx + dx, cy - rad * 0.5)
            left_bot = QPointF(cx - dx, cy + dy)
            right_bot = QPointF(cx + dx, cy + dy)

            p.setBrush(light_c)
            p.drawPolygon(QPolygonF([top_pt, right_top, mid_pt, left_top]))
            p.setBrush(base_c)
            p.drawPolygon(QPolygonF([left_top, mid_pt, bot_pt, left_bot]))
            p.setBrush(dark_c)
            p.drawPolygon(QPolygonF([mid_pt, right_top, right_bot, bot_pt]))

    def _draw_smartart(self, p: QPainter, r: QRect) -> None:
        nodes = [x.strip() for x in self.text.split("|") if x.strip()] or ["خطوة 1", "خطوة 2", "خطوة 3"]
        nodes = nodes[:5]
        n = len(nodes)
        gap = max(8, min(16, r.width() // max(1, n * 5)))
        nw = max(22, (r.width() - (n - 1) * gap) // n)
        total_w = n * nw + (n - 1) * gap
        start_x = r.left() + max(0, (r.width() - total_w) // 2)
        nh = min(56, max(24, r.height() - 12))
        y = r.center().y() - nh // 2

        ed = _find_editor_from_widget(self)
        rtl = bool(ed and is_rtl(getattr(ed, "lang", "ar")))

        base_hex = self.fill_hex.upper()
        if base_hex == "#107C41":
            palette = ["#107C41", "#2563EB", "#D97706", "#7C3AED", "#0D9488"]
        else:
            bc = QColor(self.fill_hex)
            palette = [
                _shade_color(bc, 0.0).name(),
                _shade_color(bc, -0.18).name(),
                _shade_color(bc, 0.18).name(),
                _shade_color(bc, -0.32).name(),
                _shade_color(bc, 0.30).name(),
            ]

        for idx, lbl in enumerate(nodes):
            slot = (n - 1 - idx) if rtl else idx
            x = start_x + slot * (nw + gap)
            box = QRect(x, y, nw, nh)
            col = QColor(palette[idx % len(palette)])
            p.setPen(QPen(col.darker(125), 1.5))
            p.setBrush(col)
            p.drawRoundedRect(box, 8, 8)

            txt_col = QColor("#0F172A") if col.lightness() > 155 else QColor("#FFFFFF")
            p.setPen(txt_col)
            p.setFont(QFont("Tahoma", 9, QFont.Weight.Bold))
            p.drawText(box.adjusted(3, 2, -3, -2), Qt.AlignmentFlag.AlignCenter | Qt.TextFlag.TextWordWrap, lbl)

            if idx < n - 1:
                ay = r.center().y()
                p.setPen(QPen(QColor("#475569"), 2))
                if rtl:
                    ax1 = x - 2
                    ax2 = x - gap + 2
                    p.drawLine(ax1, ay, ax2, ay)
                    p.drawLine(ax2, ay, ax2 + 4, ay - 3)
                    p.drawLine(ax2, ay, ax2 + 4, ay + 3)
                else:
                    ax1 = x + nw + 2
                    ax2 = x + nw + gap - 2
                    p.drawLine(ax1, ay, ax2, ay)
                    p.drawLine(ax2, ay, ax2 - 4, ay - 3)
                    p.drawLine(ax2, ay, ax2 - 4, ay + 3)

    def paintEvent(self, event) -> None:
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing)
        r = self.rect().adjusted(8, 8, -8, -8)

        p.save()
        ang = self.angle % 360.0
        if ang:
            center = QPointF(self.rect().center())
            rad = math.radians(ang)
            ca, sa = abs(math.cos(rad)), abs(math.sin(rad))
            rw, rh = max(1.0, float(r.width())), max(1.0, float(r.height()))
            rot_w = rw * ca + rh * sa
            rot_h = rw * sa + rh * ca
            scale = min(1.0, rw / rot_w, rh / rot_h)
            p.translate(center)
            p.rotate(ang)
            if scale < 1.0:
                p.scale(scale, scale)
            p.translate(-center)

        fill_c = QColor(self.fill_hex)
        if not fill_c.isValid():
            fill_c = QColor("#107C41")
        brd_c = QColor(self.border_hex)
        if not brd_c.isValid():
            brd_c = QColor("#107C41")

        if self.shape_kind == "icon":
            icon = get_icon(self.extra_data or "ai_sparkle", color_override=fill_c.name())
            pix = icon.pixmap(QSize(max(24, r.width() - 8), max(24, r.height() - 8)))
            if not pix.isNull():
                p.drawPixmap(r.center().x() - pix.width() // 2, r.center().y() - pix.height() // 2, pix)
        elif self.shape_kind == "model3d":
            self._draw_3d_model(p, r)
        elif self.shape_kind == "smartart":
            self._draw_smartart(p, r)
        elif self.shape_kind == "line":
            p.setPen(QPen(fill_c, 3.2, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap))
            p.drawLine(r.left(), r.center().y(), r.right(), r.center().y())
        elif self.shape_kind == "wordart":
            p.setFont(QFont("Tahoma", 18, QFont.Weight.Bold))
            flags = Qt.AlignmentFlag.AlignCenter | Qt.TextFlag.TextWordWrap
            p.setPen(QPen(_shade_color(fill_c, -0.45), 1.5))
            p.drawText(r.adjusted(2, 2, 2, 2), flags, self.text)
            p.setPen(QPen(fill_c, 1))
            p.drawText(r, flags, self.text)
        else:
            p.setPen(QPen(brd_c, 2))
            p.setBrush(fill_c)
            p.drawPath(_build_shape_path(self.shape_kind, r))

        if self.text and self._inline_editor is None and self.shape_kind not in ("wordart", "smartart", "icon", "model3d", "line"):
            p.setPen(QColor(self.text_hex))
            p.setFont(QFont("Tahoma", 10, QFont.Weight.Bold if self.shape_kind != "textbox" else QFont.Weight.Normal))
            text_rect = r.adjusted(6, 4, -6, -4)
            if self.shape_kind in ("callout_rect", "callout_round"):
                text_rect = QRect(r.left() + 6, r.top() + 4, max(10, r.width() - 12), max(10, int(r.height() * 0.72) - 8))
            p.drawText(text_rect, Qt.AlignmentFlag.AlignCenter | Qt.TextFlag.TextWordWrap, self.text)

        p.restore()

        if self.selected and self._edit_mode:
            sel_col = QColor("#F59E0B") if self.group_id else QColor("#2563EB")
            p.setPen(QPen(sel_col, 1.3, Qt.PenStyle.DashLine))
            p.drawRect(r)
            p.setBrush(QColor("#FFFFFF"))
            p.setPen(QPen(sel_col, 1.4))
            for pt in (r.topLeft(), r.topRight(), r.bottomLeft(), r.bottomRight()):
                p.drawEllipse(pt, self.HANDLE_R, self.HANDLE_R)

    def _detect_handle(self, pos: QPoint) -> str | None:
        r = self.rect().adjusted(8, 8, -8, -8)
        for name, pt in (("tl", r.topLeft()), ("tr", r.topRight()), ("bl", r.bottomLeft()), ("br", r.bottomRight())):
            if (pos - pt).manhattanLength() <= 11:
                return name
        return None

    def mousePressEvent(self, event) -> None:
        multi = bool(event.modifiers() & Qt.KeyboardModifier.ControlModifier)
        if multi and self.selected and event.button() == Qt.MouseButton.LeftButton:
            self.selected = False
            self.update()
            self.selected_signal.emit(self, True)
            event.accept()
            return

        self.selected = True
        self.raise_()
        self.selected_signal.emit(self, multi)
        self.update()
        if event.button() == Qt.MouseButton.LeftButton:
            if _is_widget_sheet_locked(self):
                event.accept()
                return
            pos = event.position().toPoint()
            if not self._edit_mode:
                self._dragging = False
                self._resize_edge = None
                if not self.text and self.shape_kind not in ("icon", "line", "model3d"):
                    self.begin_text_edit()
                event.accept()
                return
            self._start_glob = event.globalPosition().toPoint()
            self._start_geo = self.geometry()
            h = self._detect_handle(pos)
            if h:
                self._resize_edge = h
                self._dragging = False
            else:
                self._resize_edge = None
                self._dragging = True
                self._drag_off = pos
                self.setCursor(Qt.CursorShape.ClosedHandCursor)
            event.accept()
            return
        super().mousePressEvent(event)

    def mouseMoveEvent(self, event) -> None:
        if not self._edit_mode:
            self.setCursor(Qt.CursorShape.ArrowCursor)
            return
        pos = event.position().toPoint()
        gpos = event.globalPosition().toPoint()
        pw = self.parentWidget().width() if self.parentWidget() else 1200
        ph = self.parentWidget().height() if self.parentWidget() else 700

        if self._resize_edge:
            d = gpos - self._start_glob
            sg = self._start_geo
            x1, y1 = sg.x(), sg.y()
            x2, y2 = sg.x() + sg.width(), sg.y() + sg.height()
            e = self._resize_edge
            if "l" in e:
                x1 = min(x2 - self.MIN_SIZE, max(0, x1 + d.x()))
            if "r" in e:
                x2 = max(x1 + self.MIN_SIZE, min(pw, x2 + d.x()))
            if "t" in e:
                y1 = min(y2 - self.MIN_SIZE, max(0, y1 + d.y()))
            if "b" in e:
                y2 = max(y1 + self.MIN_SIZE, min(ph, y2 + d.y()))
            self.setGeometry(x1, y1, max(self.MIN_SIZE, x2 - x1), max(self.MIN_SIZE, y2 - y1))
            _mark_widget_modified(self)
            return

        if self._dragging and (event.buttons() & Qt.MouseButton.LeftButton):
            old_p = self.pos()
            raw_dx = (self.x() + pos.x() - self._drag_off.x()) - old_p.x()
            raw_dy = (self.y() + pos.y() - self._drag_off.y()) - old_p.y()

            members = [self]
            if self.group_id and self.parentWidget():
                members.extend(
                    peer for peer in self.parentWidget().findChildren(FloatingShapeWidget)
                    if peer is not self and peer.group_id == self.group_id
                )

            min_dx = max(-m.x() for m in members)
            max_dx = min(max(0, pw - m.width()) - m.x() for m in members)
            min_dy = max(-m.y() for m in members)
            max_dy = min(max(0, ph - m.height()) - m.y() for m in members)

            dx = max(min_dx, min(raw_dx, max_dx))
            dy = max(min_dy, min(raw_dy, max_dy))

            if dx != 0 or dy != 0:
                for m in members:
                    m.move(m.x() + dx, m.y() + dy)
                _mark_widget_modified(self)
            return

        h = self._detect_handle(pos)
        if h in ("tl", "br"):
            self.setCursor(Qt.CursorShape.SizeFDiagCursor)
        elif h in ("tr", "bl"):
            self.setCursor(Qt.CursorShape.SizeBDiagCursor)
        else:
            self.setCursor(Qt.CursorShape.OpenHandCursor)

    def mouseReleaseEvent(self, event) -> None:
        self._dragging = False
        self._resize_edge = None
        h = self._detect_handle(event.position().toPoint())
        if not h:
            self.setCursor(Qt.CursorShape.OpenHandCursor)
        super().mouseReleaseEvent(event)

    def mouseDoubleClickEvent(self, event) -> None:
        if _is_widget_sheet_locked(self):
            return
        self._edit_mode = True
        self.selected = True
        self.selected_signal.emit(self, False)
        if self.shape_kind == "model3d":
            self.extra_data = "pyramid" if self.extra_data == "cube" else "cube"
            _mark_widget_modified(self)
        elif self.shape_kind not in ("icon", "line"):
            self.begin_text_edit()
        self.update()
        if event is not None:
            event.accept()

    def begin_text_edit(self):
        if _is_widget_sheet_locked(self) or self.shape_kind in ("icon", "line", "model3d"):
            return
        self._edit_mode = True
        if self._inline_editor is None:
            edit = _ShapeTextEditor(self)
            self._inline_editor = edit
            edit.setPlainText(self.text)
            edit.setStyleSheet("QPlainTextEdit {background: white; color: #0F172A; border: 1px solid #0D9488; border-radius: 4px; padding: 2px;}")
            edit.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAsNeeded)
            edit.setGeometry(self.rect().adjusted(18, 18, -18, -18))
            edit.show()
            edit.raise_()
        self._inline_editor.setFocus()
        self._inline_editor.selectAll()
        self.update()

    def finish_text_edit(self, commit=True):
        edit = self._inline_editor
        if edit is None:
            return
        self._inline_editor = None
        if commit and not _is_widget_sheet_locked(self):
            value = edit.toPlainText()
            if value != self.text:
                self.text = value
                _mark_widget_modified(self)
        edit.hide()
        edit.deleteLater()
        self._edit_mode = False
        self._dragging = False
        self._resize_edge = None
        self.setCursor(Qt.CursorShape.ArrowCursor)
        self.setFocus()
        self.update()

    def resizeEvent(self, event):
        super().resizeEvent(event)
        if self._inline_editor is not None:
            self._inline_editor.setGeometry(self.rect().adjusted(18, 18, -18, -18))

    def keyPressEvent(self, event):
        if event.key() in (Qt.Key.Key_Return, Qt.Key.Key_Enter):
            self.finish_text_edit(True)
            self._edit_mode = False
            self.update()
            event.accept()
        elif event.key() == Qt.Key.Key_F2:
            self.begin_text_edit()
            event.accept()
        elif event.key() == Qt.Key.Key_Escape:
            self.finish_text_edit(False)
            self._edit_mode = False
            self.update()
            event.accept()
        else:
            super().keyPressEvent(event)

    def contextMenuEvent(self, event) -> None:
        ed = _find_editor_from_widget(self)
        ar = (getattr(ed, "lang", "ar") == "ar")
        menu = QMenu(self)
        a_txt = menu.addAction("✏️ تعديل النص / الشكل" if ar else "✏️ Edit Text / Shape")
        a_col = menu.addAction("🎨 تغيير اللون" if ar else "🎨 Change Color")
        a_del = menu.addAction("🗑️ حذف العنصر" if ar else "🗑️ Delete Item")
        chosen = menu.exec(event.globalPos())
        if chosen is None:
            return
        if _is_widget_sheet_locked(self):
            QMessageBox.information(
                self,
                "حماية الورقة" if ar else "Sheet Locked",
                "الورقة محمية ومقفلة ضد التعديل." if ar else "Sheet is locked.",
            )
            return
        if chosen == a_txt:
            self.mouseDoubleClickEvent(None)
        elif chosen == a_col:
            c = open_movable_color_dialog(QColor(self.fill_hex), self, "لون الشكل" if ar else "Shape Color")
            if c:
                self.fill_hex = c.name()
                if self.shape_kind != "textbox":
                    self.border_hex = _shade_color(c, -0.25).name()
                self.text_hex = "#0F172A" if c.lightness() > 135 else "#FFFFFF"
                self.update()
                _mark_widget_modified(self)
        elif chosen == a_del:
            if ed is not None and getattr(ed, "_selected_floating_obj", None) is self:
                ed._selected_floating_obj = None
                ed._refresh_contextual_states()
            _mark_widget_modified(self)
            self.hide()
            self.setParent(None)
            self.deleteLater()


# ==============================================================================
# 2. نوافذ: معرض الأشكال المصنّف، الأيقونات، الرأس والتذييل، والرموز/المعادلات
# ==============================================================================

class ShapesGalleryDialog(QDialog):
    """معرض الأشكال المصنّف بنظام الطوابق / الفئات على غرار إكسل."""

    def __init__(self, editor, parent=None):
        super().__init__(parent or editor)
        self.editor = editor
        ar = (editor.lang == "ar")
        self.setWindowTitle("🔷 معرض الأشكال المصنّف" if ar else "🔷 Shapes Gallery")
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft if is_rtl(editor.lang) else Qt.LayoutDirection.LeftToRight)
        self.resize(500, 440)
        self.setStyleSheet(get_dialog_stylesheet(editor.theme))

        root = QVBoxLayout(self)
        scroll = QScrollArea(self)
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.Shape.NoFrame)

        container = QWidget()
        v = QVBoxLayout(container)
        v.setSpacing(10)

        for title_ar, title_en, shapes in _SHAPES_GALLERY_SPEC:
            hdr = QLabel(f"▸ {title_ar if ar else title_en}", container)
            hdr.setStyleSheet(
                "font-weight: bold; font-size: 12px; color: #107C41; "
                "padding: 4px 2px; border-bottom: 1px solid rgba(16,124,65,0.28);"
            )
            v.addWidget(hdr)

            grid = QGridLayout()
            grid.setSpacing(6)
            for idx, (kind, lbl_ar, lbl_en) in enumerate(shapes):
                btn = QPushButton(lbl_ar if ar else lbl_en, container)
                btn.setIcon(_make_shape_preview_icon(kind))
                btn.setIconSize(QSize(24, 24))
                btn.setMinimumHeight(36)
                btn.clicked.connect(lambda _c=False, k=kind: self._pick(k))
                grid.addWidget(btn, idx // 3, idx % 3)
            v.addLayout(grid)

        v.addStretch(1)
        scroll.setWidget(container)
        root.addWidget(scroll)

    def _pick(self, kind: str) -> None:
        _insert_shape(self.editor, kind)
        self.accept()


class IconPickerDialog(QDialog):
    def __init__(self, editor, parent=None):
        super().__init__(parent or editor)
        self.editor = editor
        ar = (editor.lang == "ar")
        self.setWindowTitle("🎨 مكتبة الأيقونات المصنّفة" if ar else "🎨 Categorized Icons Library")
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft if is_rtl(editor.lang) else Qt.LayoutDirection.LeftToRight)
        self.resize(450, 380)
        self.setStyleSheet(get_dialog_stylesheet(editor.theme))

        root = QVBoxLayout(self)
        scroll = QScrollArea(self)
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.Shape.NoFrame)

        container = QWidget()
        v = QVBoxLayout(container)
        v.setSpacing(10)

        icon_groups = [
            (
                "الأعمال والبيانات",
                "Business & Data",
                [
                    ("stats", "رسم إحصائي", "Statistics"),
                    ("currency", "مال / عملة", "Currency"),
                    ("date", "تقويم", "Calendar"),
                    ("goal_seek", "هدف", "Target"),
                    ("ai_sparkle", "نجمة ذكية", "Smart AI"),
                    ("flash_fill", "برق / سرعة", "Quick Flash"),
                ],
            ),
            (
                "التواصل والأمان",
                "Communication & Security",
                [
                    ("lock", "قفل حماية", "Lock"),
                    ("comment", "تعليق", "Comment"),
                    ("link", "رابط", "Link"),
                    ("share", "مشاركة", "Share"),
                    ("audio", "صوت", "Audio"),
                ],
            ),
            (
                "التنقل والأدوات",
                "Navigation & Tools",
                [
                    ("home", "رئيسية", "Home"),
                    ("settings", "إعدادات", "Settings"),
                    ("apply_fx", "صح / اعتماد", "Confirm"),
                    ("search", "بحث", "Search"),
                    ("pin", "دبوس", "Pin"),
                ],
            ),
        ]

        for cat_ar, cat_en, icons_list in icon_groups:
            hdr = QLabel(f"▸ {cat_ar if ar else cat_en}", container)
            hdr.setStyleSheet(
                "font-weight: bold; font-size: 12px; color: #107C41; "
                "padding: 4px 2px; border-bottom: 1px solid rgba(16,124,65,0.28);"
            )
            v.addWidget(hdr)

            grid = QGridLayout()
            grid.setSpacing(6)
            for idx, (iname, title_ar, title_en) in enumerate(icons_list):
                b = QPushButton(title_ar if ar else title_en, container)
                b.setIcon(get_icon(iname))
                b.setMinimumHeight(34)
                b.clicked.connect(lambda _c=False, k=iname: self._pick(k))
                grid.addWidget(b, idx // 3, idx % 3)
            v.addLayout(grid)

        v.addStretch(1)
        scroll.setWidget(container)
        root.addWidget(scroll)

    def _pick(self, icon_name: str) -> None:
        _insert_shape(self.editor, "icon", extra_data=icon_name)
        self.accept()


class HeaderFooterDialog(QDialog):
    def __init__(self, editor, parent=None):
        super().__init__(parent or editor)
        self.editor = editor
        ar = (editor.lang == "ar")
        self.setWindowTitle("📄 رأس وتذييل الصفحة للطباعة" if ar else "📄 Print Header & Footer")
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft if is_rtl(editor.lang) else Qt.LayoutDirection.LeftToRight)
        self.setMinimumSize(420, 220)
        self.setStyleSheet(get_dialog_stylesheet(editor.theme))

        t = editor.current_table()
        v = QVBoxLayout(self)
        form = QFormLayout()
        self.txt_hdr = QLineEdit(getattr(t, "print_header_text", "") if t else "", self)
        self.txt_hdr.setPlaceholderText("مثال: التقرير المالي الشهري" if ar else "e.g. Monthly Report")
        self.txt_ftr = QLineEdit(getattr(t, "print_footer_text", "") if t else "", self)
        self.txt_ftr.setPlaceholderText("مثال: سري — صفحة مطبوعة" if ar else "e.g. Confidential")
        form.addRow("رأس الصفحة (Header):" if ar else "Header:", self.txt_hdr)
        form.addRow("تذييل الصفحة (Footer):" if ar else "Footer:", self.txt_ftr)
        v.addLayout(form)

        row = QHBoxLayout()
        b_date = QPushButton("📅 إضافة تاريخ اليوم للتذييل" if ar else "📅 Add Today's Date", self)
        b_date.clicked.connect(self._append_today)
        b_ok = QPushButton("حفظ وتطبيق ✓" if ar else "Save & Apply ✓", self)
        b_ok.clicked.connect(self._apply)
        row.addWidget(b_date)
        row.addWidget(b_ok)
        v.addLayout(row)

    def _append_today(self) -> None:
        today = datetime.date.today().strftime("%Y-%m-%d")
        cur = self.txt_ftr.text().strip()
        if today not in cur:
            self.txt_ftr.setText(f"{cur} {today}".strip())

    def _apply(self) -> None:
        t = self.editor.current_table()
        if not t or not self.editor._check_not_locked():
            return
        t.print_header_text = self.txt_hdr.text().strip()
        t.print_footer_text = self.txt_ftr.text().strip()
        self.editor.is_modified = True
        self.accept()


class SymbolEquationDialog(QDialog):
    def __init__(self, editor, mode: str = "symbol", parent=None):
        super().__init__(parent or editor)
        self.editor = editor
        self.mode = mode
        ar = (editor.lang == "ar")
        self.setWindowTitle(
            ("Ω إدراج رمز خاص" if mode == "symbol" else "π إدراج معادلة رياضية")
            if ar else ("Ω Insert Symbol" if mode == "symbol" else "π Insert Equation")
        )
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft if is_rtl(editor.lang) else Qt.LayoutDirection.LeftToRight)
        self.resize(410, 260)
        self.setStyleSheet(get_dialog_stylesheet(editor.theme))

        v = QVBoxLayout(self)
        grid = QGridLayout()
        if mode == "symbol":
            items = ["©", "®", "™", "±", "×", "÷", "≠", "≈", "≤", "≥", "∞", "∑", "√", "π", "°", "%", "‰", "€", "£", "$", "ر.س", "✓", "✗", "★"]
            cols = 6
        else:
            items = [
                "E = mc²", "a² + b² = c²", "Δ = b² - 4ac",
                "∑(xᵢ) / n", "y = mx + b", "A = πr²",
                "sin²θ + cos²θ = 1", "P(A|B) = P(A∩B)/P(B)",
            ]
            cols = 2

        for idx, val in enumerate(items):
            b = QPushButton(val, self)
            b.clicked.connect(lambda _c=False, s=val: self._insert(s))
            grid.addWidget(b, idx // cols, idx % cols)
        v.addLayout(grid)

    def _insert(self, text: str) -> None:
        t = self.editor.current_table()
        ar = (self.editor.lang == "ar")
        if not t or not self.editor._check_not_locked():
            return
        if self.mode == "equation":
            _insert_shape(self.editor, "textbox", text=text)
            self.accept()
            return

        r, c = t.currentRow(), t.currentColumn()
        if r < 0 or c < 0:
            QMessageBox.information(
                self,
                "تنبيه" if ar else "Notice",
                "حدد خلية أولاً لإدراج الرمز فيها." if ar else "Please select a cell first.",
            )
            return

        cur = t.get_raw_cell_text(r, c)
        if cur and cur.startswith("="):
            QMessageBox.warning(
                self,
                "تنبيه" if ar else "Notice",
                "الخلية تحتوي على معادلة حسابية؛ اختر خلية فارغة أو نصية لإدراج الرمز."
                if ar else "Cell contains a formula; select an empty or text cell.",
            )
            return

        self.editor._set_cell_value(t, r, c, f"{cur}{text}" if cur else text)
        self.accept()


# ==============================================================================
# 3. خطوط المؤشر داخل الخلية (Sparklines)
# ==============================================================================

def _parse_range_coords(ref: str) -> tuple[int, int, int, int] | None:
    cleaned = ref.strip().upper()
    if not cleaned:
        return None
    parts = cleaned.split(":")
    if len(parts) > 2:
        return None
    m1 = re.fullmatch(r"\$?([A-Z]+)\$?(\d+)", parts[0].strip())
    if not m1:
        return None
    c1, r1 = letter_to_col_index(m1.group(1)), int(m1.group(2)) - 1
    if r1 < 0 or c1 < 0:
        return None
    if len(parts) == 2:
        m2 = re.fullmatch(r"\$?([A-Z]+)\$?(\d+)", parts[1].strip())
        if not m2:
            return None
        c2, r2 = letter_to_col_index(m2.group(1)), int(m2.group(2)) - 1
        if r2 < 0 or c2 < 0:
            return None
        return min(r1, r2), min(c1, c2), max(r1, r2), max(c1, c2)
    return r1, c1, r1, c1


def _parse_numeric_cell_text(raw: str) -> float | None:
    s = raw.translate(_ARABIC_DIGITS_TRANS).strip()
    if not s:
        return None
    neg = False
    if s.startswith("(") and s.endswith(")"):
        neg = True
        s = s[1:-1].strip()
    for token in (",", " ", "ر.س", "AED", "SAR", "USD", "$", "€", "£", "%", "‰"):
        s = s.replace(token, "")
    if not s:
        return None
    try:
        val = float(s)
        return -val if neg else val
    except ValueError:
        return None


def _read_sparkline_values(table, ref: str) -> list[float]:
    coords = _parse_range_coords(ref)
    if not coords or table is None:
        return []
    r1, c1, r2, c2 = coords
    vals: list[float] = []
    for r in range(r1, min(table.rowCount(), r2 + 1)):
        for c in range(c1, min(table.columnCount(), c2 + 1)):
            it = table.item(r, c)
            if not it:
                continue
            num = _parse_numeric_cell_text(it.text())
            if num is not None:
                vals.append(num)
    return vals


def _discover_sparkline_cells(table) -> set[tuple[int, int]]:
    found: set[tuple[int, int]] = set()
    get_item = table.item
    for r in range(table.rowCount()):
        for c in range(table.columnCount()):
            it = get_item(r, c)
            if it is not None and isinstance(it.data(ROLE_SPARKLINE), dict):
                found.add((r, c))
    table._sparkline_cells = found
    return found


def _refresh_table_sparklines(table, changed_item=None) -> None:
    if table is None:
        return
    sp_cells: set[tuple[int, int]] | None = getattr(table, "_sparkline_cells", None)
    if sp_cells is None:
        sp_cells = _discover_sparkline_cells(table)
    elif changed_item is not None:
        rc = (changed_item.row(), changed_item.column())
        if isinstance(changed_item.data(ROLE_SPARKLINE), dict):
            sp_cells.add(rc)
        else:
            sp_cells.discard(rc)

    if not sp_cells:
        return

    updated = False
    stale: list[tuple[int, int]] = []
    was_blocked = table.blockSignals(True)
    try:
        for r, c in list(sp_cells):
            if r >= table.rowCount() or c >= table.columnCount():
                stale.append((r, c))
                continue
            it = table.item(r, c)
            if it is None:
                stale.append((r, c))
                continue
            sp = it.data(ROLE_SPARKLINE)
            if not isinstance(sp, dict):
                stale.append((r, c))
                continue
            src = sp.get("source")
            if src:
                new_vals = _read_sparkline_values(table, src)
                if new_vals != sp.get("values"):
                    sp_copy = dict(sp)
                    sp_copy["values"] = new_vals
                    it.setData(ROLE_SPARKLINE, sp_copy)
                    updated = True
    finally:
        table.blockSignals(was_blocked)

    for rc in stale:
        sp_cells.discard(rc)

    if updated:
        table.viewport().update()


class SparklineDialog(QDialog):
    def __init__(self, editor, default_type: str = "line", parent=None):
        super().__init__(parent or editor)
        self.editor = editor
        ar = (editor.lang == "ar")
        self.setWindowTitle("📈 إدراج خط مؤشر (Sparkline)" if ar else "📈 Insert Sparkline")
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft if is_rtl(editor.lang) else Qt.LayoutDirection.LeftToRight)
        self.setMinimumSize(380, 215)
        self.setStyleSheet(get_dialog_stylesheet(editor.theme))

        t = editor.current_table()
        cur_ref = f"{col_index_to_letter(max(0, t.currentColumn()))}{max(0, t.currentRow()) + 1}" if t else "A1"

        default_src = "B2:F2"
        if t:
            ranges = t.selectedRanges()
            if ranges:
                rng = ranges[0]
                if rng.rowCount() > 1 or rng.columnCount() > 1:
                    c1 = col_index_to_letter(rng.leftColumn())
                    c2 = col_index_to_letter(rng.rightColumn())
                    default_src = f"{c1}{rng.topRow() + 1}:{c2}{rng.bottomRow() + 1}"

        v = QVBoxLayout(self)
        form = QFormLayout()
        self.txt_src = QLineEdit(default_src, self)
        self.txt_dst = QLineEdit(cur_ref, self)
        self.combo_type = QComboBox(self)
        type_items = (
            [("line", "خط (Line)"), ("column", "عمود (Column)"), ("winloss", "ربح/خسارة (Win/Loss)")]
            if ar else
            [("line", "Line"), ("column", "Column"), ("winloss", "Win / Loss")]
        )
        for k, lbl in type_items:
            self.combo_type.addItem(lbl, k)
        idx = self.combo_type.findData(default_type)
        if idx >= 0:
            self.combo_type.setCurrentIndex(idx)

        form.addRow("نطاق البيانات:" if ar else "Data Range:", self.txt_src)
        form.addRow("الخلية الهدف:" if ar else "Target Cell:", self.txt_dst)
        form.addRow("النوع:" if ar else "Type:", self.combo_type)
        v.addLayout(form)

        b_ok = QPushButton("إدراج المؤشر ✓" if ar else "Insert ✓", self)
        b_ok.clicked.connect(self._apply)
        v.addWidget(b_ok)

    def _apply(self) -> None:
        t = self.editor.current_table()
        ar = (self.editor.lang == "ar")
        if not t or not self.editor._check_not_locked():
            return

        src = self.txt_src.text().strip().upper()
        src_coords = _parse_range_coords(src)
        if not src_coords:
            QMessageBox.warning(
                self,
                "تنبيه" if ar else "Notice",
                "نطاق البيانات غير صالح (مثال: B2:F2)." if ar else "Invalid data range (e.g. B2:F2).",
            )
            return

        dst_coords = _parse_range_coords(self.txt_dst.text().strip())
        if not dst_coords or dst_coords[0] != dst_coords[2] or dst_coords[1] != dst_coords[3]:
            QMessageBox.warning(
                self,
                "تنبيه" if ar else "Notice",
                "الخلية الهدف غير صالحة (مثال: G2)." if ar else "Invalid target cell (e.g. G2).",
            )
            return

        r1, c1, _, _ = dst_coords
        if r1 >= t.rowCount() or c1 >= t.columnCount():
            QMessageBox.warning(
                self,
                "تنبيه" if ar else "Notice",
                "الخلية الهدف تقع خارج حدود الجدول الحالية." if ar else "Target cell is outside table bounds.",
            )
            return

        vals = _read_sparkline_values(t, src)
        it = t.item(r1, c1)
        if it is None:
            it = QTableWidgetItem("")
            t.setItem(r1, c1, it)
        it.setData(ROLE_SPARKLINE, {
            "type": self.combo_type.currentData(),
            "source": src,
            "values": vals,
            "color": "#107C41",
            "neg_color": "#DC2626",
        })
        if not hasattr(t, "_sparkline_cells") or not isinstance(t._sparkline_cells, set):
            _discover_sparkline_cells(t)
        t._sparkline_cells.add((r1, c1))
        t.viewport().update()
        self.editor.is_modified = True
        self.accept()


# ==============================================================================
# 4. جزء التحديد والترتيب والتجميع (Selection Pane & Arrange & Group)
# ==============================================================================

class SelectionPaneDialog(QDialog):
    def __init__(self, editor, parent=None):
        super().__init__(parent or editor)
        self.editor = editor
        ar = (editor.lang == "ar")
        self.setWindowTitle("📋 جزء التحديد والعناصر العائمة" if ar else "📋 Selection Pane")
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft if is_rtl(editor.lang) else Qt.LayoutDirection.LeftToRight)
        self.resize(370, 320)
        self.setStyleSheet(get_dialog_stylesheet(editor.theme))

        v = QVBoxLayout(self)
        self.list_w = QListWidget(self)
        self.list_w.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
        self.list_w.itemSelectionChanged.connect(self._sync_selection_to_canvas)
        v.addWidget(self.list_w, 1)

        row = QHBoxLayout()
        b_vis = QPushButton("👁️ إظهار/إخفاء" if ar else "👁️ Show/Hide", self)
        b_vis.clicked.connect(self._toggle_vis)
        b_grp = QPushButton("🔗 تجميع" if ar else "🔗 Group", self)
        b_grp.clicked.connect(self._group_selected)
        b_del = QPushButton("🗑️ حذف" if ar else "🗑️ Delete", self)
        b_del.setProperty("class", "DangerBtn")
        b_del.clicked.connect(self._delete_sel)
        row.addWidget(b_vis)
        row.addWidget(b_grp)
        row.addWidget(b_del)
        v.addLayout(row)
        self._reload()

    def _reload(self) -> None:
        self.list_w.blockSignals(True)
        self.list_w.clear()
        t = self.editor.current_table()
        if t:
            vp = t.viewport()
            items = [
                w for w in (vp.findChildren(FloatingShapeWidget) + vp.findChildren(FloatingImageWidget))
                if w.parentWidget() is vp
            ]
            cur_sel = getattr(self.editor, "_selected_floating_obj", None)
            for idx, w in enumerate(items, start=1):
                kind = getattr(w, "shape_kind", "image")
                vis = "👁️" if w.isVisible() else "🚫"
                grp = " 🔗" if getattr(w, "group_id", None) else ""
                txt = getattr(w, "text", "") or ""
                it = QListWidgetItem(f"{vis} [{idx}] {kind}{grp} {txt[:18]}")
                it.setData(Qt.ItemDataRole.UserRole, w)
                self.list_w.addItem(it)
                if w is cur_sel or getattr(w, "selected", False):
                    it.setSelected(True)
        self.list_w.blockSignals(False)

    def _sync_selection_to_canvas(self) -> None:
        t = self.editor.current_table()
        if not t:
            return
        sel_objs = [it.data(Qt.ItemDataRole.UserRole) for it in self.list_w.selectedItems()]
        sel_set = {id(o) for o in sel_objs if _is_obj_alive(o)}
        vp = t.viewport()
        for w in vp.findChildren(FloatingShapeWidget) + vp.findChildren(FloatingImageWidget):
            if hasattr(w, "selected"):
                w.selected = id(w) in sel_set
                w.update()
        first_alive = next((o for o in sel_objs if _is_obj_alive(o) and o.isVisible()), None)
        self.editor._selected_floating_obj = first_alive
        self.editor._refresh_contextual_states()

    def _toggle_vis(self) -> None:
        if not self.editor._check_not_locked():
            return
        changed = False
        for it in self.list_w.selectedItems():
            w = it.data(Qt.ItemDataRole.UserRole)
            if not _is_obj_alive(w):
                continue
            new_vis = not w.isVisible()
            w.setVisible(new_vis)
            changed = True
            if not new_vis and getattr(self.editor, "_selected_floating_obj", None) is w:
                self.editor._selected_floating_obj = None
                self.editor._refresh_contextual_states()
        if changed:
            self.editor.is_modified = True
        self._reload()

    def _group_selected(self) -> None:
        if not self.editor._check_not_locked():
            return
        ws = [
            it.data(Qt.ItemDataRole.UserRole)
            for it in self.list_w.selectedItems()
            if isinstance(it.data(Qt.ItemDataRole.UserRole), FloatingShapeWidget)
        ]
        if len(ws) >= 2:
            gid = uuid.uuid4().hex[:8]
            for w in ws:
                w.group_id = gid
                w.selected = True
                w.update()
            self.editor._selected_floating_obj = ws[0]
            self.editor._refresh_contextual_states()
            self.editor.is_modified = True
            self._reload()

    def _delete_sel(self) -> None:
        if not self.editor._check_not_locked():
            return
        deleted_any = False
        for it in self.list_w.selectedItems():
            w = it.data(Qt.ItemDataRole.UserRole)
            if not _is_obj_alive(w):
                continue
            if getattr(self.editor, "_selected_floating_obj", None) is w:
                self.editor._selected_floating_obj = None
            w.hide()
            w.setParent(None)
            w.deleteLater()
            deleted_any = True
        if deleted_any:
            self.editor.is_modified = True
            self.editor._refresh_contextual_states()
        self._reload()


def _select_floating_obj(editor, obj, multi: bool = False) -> None:
    t = editor.current_table()
    if obj is not None and not _is_obj_alive(obj):
        obj = None
    if t and not multi:
        vp = t.viewport()
        for w in vp.findChildren(FloatingShapeWidget) + vp.findChildren(FloatingImageWidget):
            if w is not obj and hasattr(w, "selected"):
                w.selected = False
                w.update()
    if multi and obj is not None and not getattr(obj, "selected", True):
        if getattr(editor, "_selected_floating_obj", None) is obj:
            obj = None
            if t:
                for w in t.viewport().findChildren(FloatingShapeWidget):
                    if w.selected:
                        obj = w
                        break
    editor._selected_floating_obj = obj
    editor._refresh_contextual_states()


def _insert_shape(editor, kind: str, extra_data: str = "", text: str = "") -> None:
    t = editor.current_table()
    if not t or not editor._check_not_locked():
        return
    vp = t.viewport()
    shp = FloatingShapeWidget(kind, vp, text=text, extra_data=extra_data)

    existing_cnt = len(vp.findChildren(FloatingShapeWidget))
    step = ((existing_cnt - 1) % 6) * 18
    cx = max(20, (vp.width() - shp.width()) // 2 + step)
    cy = max(20, (vp.height() - shp.height()) // 2 + step)
    cx = min(cx, max(0, vp.width() - shp.width()))
    cy = min(cy, max(0, vp.height() - shp.height()))
    shp.move(cx, cy)

    shp_ref = weakref.ref(shp)
    ed_ref = weakref.ref(editor)

    def _on_destroyed(_o=None):
        ed = ed_ref()
        s = shp_ref()
        if ed is not None and (s is None or getattr(ed, "_selected_floating_obj", None) is s):
            ed._selected_floating_obj = None
            ed._refresh_contextual_states()

    shp.selected_signal.connect(lambda o, m, ed=editor: _select_floating_obj(ed, o, m))
    shp.destroyed.connect(_on_destroyed)
    editor.is_modified = True
    _select_floating_obj(editor, shp, False)
    if kind not in ("icon", "line", "model3d"):
        QTimer.singleShot(0, shp.begin_text_edit)


def _arrange_action(editor, action: str) -> None:
    obj = getattr(editor, "_selected_floating_obj", None)
    t = editor.current_table()
    if not _is_obj_alive(obj) or t is None or obj.parentWidget() is not t.viewport():
        editor._selected_floating_obj = None
        editor._refresh_contextual_states()
        return
    if not editor._check_not_locked():
        return

    try:
        if action == "front":
            obj.raise_()
            editor.is_modified = True
        elif action == "back":
            obj.lower()
            editor.is_modified = True
        elif action == "rotate":
            obj.angle = (getattr(obj, "angle", 0.0) + 45.0) % 360.0
            obj.update()
            editor.is_modified = True
        elif action == "align_center":
            obj.move(max(0, (t.viewport().width() - obj.width()) // 2), obj.y())
            editor.is_modified = True
        elif action == "group":
            selected = [w for w in t.viewport().findChildren(FloatingShapeWidget) if w.selected]
            if len(selected) >= 2:
                gid = uuid.uuid4().hex[:8]
                for w in selected:
                    w.group_id = gid
                    w.update()
                editor.is_modified = True
            else:
                QMessageBox.information(
                    editor,
                    "تجميع الأشكال" if editor.lang == "ar" else "Group Shapes",
                    "اضغط Ctrl وانقر على شكلين فأكثر لتجميعهما معاً." if editor.lang == "ar" else "Hold Ctrl and click 2+ shapes to group.",
                )
        elif action == "ungroup":
            gid = getattr(obj, "group_id", None)
            if gid:
                for w in t.viewport().findChildren(FloatingShapeWidget):
                    if w.group_id == gid:
                        w.group_id = None
                        w.update()
                editor.is_modified = True
    except RuntimeError:
        editor._selected_floating_obj = None
        editor._refresh_contextual_states()


def _attach_ui(editor) -> None:
    ar = (editor.lang == "ar")
    editor._selected_floating_obj = None

    b_gallery = editor._make_raw_btn("🔷 معرض الأشكال" if ar else "🔷 Shapes Gallery", "shapes", lambda: ShapesGalleryDialog(editor, editor).exec())
    b_rect = editor._make_raw_btn("▢ مستطيل" if ar else "▢ Rect", "shapes", lambda: _insert_shape(editor, "rect"))
    b_circ = editor._make_raw_btn("◯ دائرة" if ar else "◯ Circle", "shapes", lambda: _insert_shape(editor, "circle"))
    b_ico = editor._make_raw_btn("أيقونات" if ar else "Icons", "icons_3d", lambda: IconPickerDialog(editor, editor).exec())
    b_3d = editor._make_raw_btn("نماذج 3D" if ar else "3D Models", "icons_3d", lambda: _insert_shape(editor, "model3d", "cube"))
    b_smart = editor._make_raw_btn("SmartArt", "smartart", lambda: _insert_shape(editor, "smartart"))

    b_txt = editor._make_raw_btn("مربع نص" if ar else "TextBox", "textbox", lambda: _insert_shape(editor, "textbox"))
    b_wa = editor._make_raw_btn("WordArt", "textbox", lambda: _insert_shape(editor, "wordart"))
    b_hf = editor._make_raw_btn("رأس وتذييل" if ar else "Header/Footer", "header_footer", lambda: HeaderFooterDialog(editor, editor).exec())
    b_sym = editor._make_raw_btn("رمز Ω" if ar else "Symbol Ω", "symbol", lambda: SymbolEquationDialog(editor, "symbol", editor).exec())
    b_eq = editor._make_raw_btn("معادلة π" if ar else "Equation π", "fx", lambda: SymbolEquationDialog(editor, "equation", editor).exec())

    b_sp_line = editor._make_raw_btn("📈 خط" if ar else "📈 Line", "sparkline", lambda: SparklineDialog(editor, "line", editor).exec())
    b_sp_col = editor._make_raw_btn("📊 عمود" if ar else "📊 Column", "stats", lambda: SparklineDialog(editor, "column", editor).exec())
    b_sp_wl = editor._make_raw_btn("⚖️ ربح/خسارة" if ar else "⚖️ Win/Loss", "sparkline", lambda: SparklineDialog(editor, "winloss", editor).exec())

    b_fwd = editor._make_raw_btn("⬆ للأمام" if ar else "⬆ Front", "layers", lambda: _arrange_action(editor, "front"))
    b_bwd = editor._make_raw_btn("⬇ للخلف" if ar else "⬇ Back", "layers", lambda: _arrange_action(editor, "back"))
    b_rot = editor._make_raw_btn("↻ تدوير" if ar else "↻ Rotate", "reset_tbl", lambda: _arrange_action(editor, "rotate"))
    b_aln = editor._make_raw_btn("📐 توسيط" if ar else "📐 Align", "align_center", lambda: _arrange_action(editor, "align_center"))
    b_grp = editor._make_raw_btn("🔗 تجميع" if ar else "🔗 Group", "group_shapes", lambda: _arrange_action(editor, "group"))
    b_ugrp = editor._make_raw_btn("فك تجميع" if ar else "Ungroup", "ungroup_rows", lambda: _arrange_action(editor, "ungroup"))
    b_pane = editor._make_raw_btn("📋 التحديد" if ar else "📋 Pane", "sidebar", lambda: SelectionPaneDialog(editor, editor).exec())

    editor._arrange_ctx_btns = (b_fwd, b_bwd, b_rot, b_aln, b_grp, b_ugrp)
    editor._shapes_all_btns = (
        b_gallery, b_rect, b_circ, b_ico, b_3d, b_smart,
        b_txt, b_wa, b_hf, b_sym, b_eq,
        b_sp_line, b_sp_col, b_sp_wl,
        b_fwd, b_bwd, b_rot, b_aln, b_grp, b_ugrp, b_pane,
    )
    editor._shapes_ribbon_groups = []

    try:
        ins_r1 = editor.ribbon_pages[1].layout().itemAt(0).layout()
        grp_shapes = editor._wrap_group([b_gallery, b_rect, b_circ], "أشكال ورسومات" if ar else "Shapes & 3D", [b_ico, b_3d, b_smart])
        grp_spark = editor._wrap_group([b_sp_line, b_sp_col, b_sp_wl], "خطوط المؤشر" if ar else "Sparklines")
        grp_text = editor._wrap_group([b_txt, b_wa, b_hf], "نص ورموز" if ar else "Text & Symbols", [b_sym, b_eq])

        ins_r1.insertWidget(max(0, ins_r1.count() - 1), grp_shapes)
        ins_r1.insertWidget(max(0, ins_r1.count() - 1), grp_spark)
        ins_r1.insertWidget(max(0, ins_r1.count() - 1), grp_text)

        lay_r1 = editor.ribbon_pages[2].layout().itemAt(0).layout()
        grp_arr = editor._wrap_group([b_fwd, b_bwd, b_rot], "ترتيب (Arrange)" if ar else "Arrange", [b_aln, b_grp, b_ugrp, b_pane])
        lay_r1.insertWidget(max(0, lay_r1.count() - 1), grp_arr)

        editor._shapes_ribbon_groups = [
            (grp_shapes, "أشكال ورسومات", "Shapes & 3D"),
            (grp_spark, "خطوط المؤشر", "Sparklines"),
            (grp_text, "نص ورموز", "Text & Symbols"),
            (grp_arr, "ترتيب (Arrange)", "Arrange"),
        ]
    except Exception:
        pass

    if hasattr(editor, "_command_registry"):
        editor._command_registry.extend([
            ("معرض الاشكال shapes gallery", b_gallery.click),
            ("مستطيل rectangle", b_rect.click),
            ("دائرة circle", b_circ.click),
            ("ايقونات icons", b_ico.click),
            ("نماذج 3d", b_3d.click),
            ("smartart سمارت ارت", b_smart.click),
            ("مربع نص textbox", b_txt.click),
            ("wordart", b_wa.click),
            ("رأس وتذييل header footer", b_hf.click),
            ("رمز symbol", b_sym.click),
            ("معادلة equation", b_eq.click),
            ("خط مؤشر sparkline", b_sp_line.click),
            ("تجميع الاشكال group shapes", b_grp.click),
            ("جزء التحديد selection pane", b_pane.click),
        ])


def enable_shapes_and_sparklines(editor_cls) -> None:
    if getattr(editor_cls, "_shapes_sparklines_attached", False):
        return
    editor_cls._shapes_sparklines_attached = True

    orig_init = editor_cls.__init__
    orig_item_ch = editor_cls._on_item_changed
    orig_ctx = editor_cls._refresh_contextual_states
    orig_settings = editor_cls._on_settings_updated

    def wrapped_init(self, *args, **kwargs):
        orig_init(self, *args, **kwargs)
        _attach_ui(self)
        self._refresh_contextual_states()

    def wrapped_item_ch(self, table, item):
        orig_item_ch(self, table, item)
        _refresh_table_sparklines(table, item)

    def wrapped_ctx(self):
        orig_ctx(self)
        obj = getattr(self, "_selected_floating_obj", None)
        t = self.current_table() if hasattr(self, "current_table") else None
        has_obj = bool(_is_obj_alive(obj) and t is not None and obj.parentWidget() is t.viewport())
        if not has_obj and obj is not None:
            self._selected_floating_obj = None
        for b in getattr(self, "_arrange_ctx_btns", ()):
            b.setEnabled(has_obj)

    def wrapped_settings(self, new_settings: dict):
        orig_settings(self, new_settings)
        if hasattr(self, "_shapes_all_btns"):
            ar = (self.lang == "ar")
            (
                b_gallery, b_rect, b_circ, b_ico, b_3d, b_smart,
                b_txt, b_wa, b_hf, b_sym, b_eq,
                b_sp_line, b_sp_col, b_sp_wl,
                b_fwd, b_bwd, b_rot, b_aln, b_grp, b_ugrp, b_pane,
            ) = self._shapes_all_btns
            b_gallery.setText("🔷 معرض الأشكال" if ar else "🔷 Shapes Gallery")
            b_rect.setText("▢ مستطيل" if ar else "▢ Rect")
            b_circ.setText("◯ دائرة" if ar else "◯ Circle")
            b_ico.setText("أيقونات" if ar else "Icons")
            b_3d.setText("نماذج 3D" if ar else "3D Models")
            b_smart.setText("SmartArt")
            b_txt.setText("مربع نص" if ar else "TextBox")
            b_wa.setText("WordArt")
            b_hf.setText("رأس وتذييل" if ar else "Header/Footer")
            b_sym.setText("رمز Ω" if ar else "Symbol Ω")
            b_eq.setText("معادلة π" if ar else "Equation π")
            b_sp_line.setText("📈 خط" if ar else "📈 Line")
            b_sp_col.setText("📊 عمود" if ar else "📊 Column")
            b_sp_wl.setText("⚖️ ربح/خسارة" if ar else "⚖️ Win/Loss")
            b_fwd.setText("⬆ للأمام" if ar else "⬆ Front")
            b_bwd.setText("⬇ للخلف" if ar else "⬇ Back")
            b_rot.setText("↻ تدوير" if ar else "↻ Rotate")
            b_aln.setText("📐 توسيط" if ar else "📐 Align")
            b_grp.setText("🔗 تجميع" if ar else "🔗 Group")
            b_ugrp.setText("فك تجميع" if ar else "Ungroup")
            b_pane.setText("📋 التحديد" if ar else "📋 Pane")

            for grp, t_ar, t_en in getattr(self, "_shapes_ribbon_groups", []):
                if hasattr(grp, "setTitle"):
                    grp.setTitle(t_ar if ar else t_en)

    editor_cls.__init__ = wrapped_init
    editor_cls._on_item_changed = wrapped_item_ch
    editor_cls._refresh_contextual_states = wrapped_ctx
    editor_cls._on_settings_updated = wrapped_settings