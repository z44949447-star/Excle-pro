"""
draw_ink_overlay.py
تبويب رسم (Draw) فوق شبكة الخلايا:
- طبقة رسم حرة شفافة (InkCanvasOverlay) تدعم: السهم (التحديد العادي للجدول)، التحديد الحر (Lasso)،
  الممحاة، أقلام ملونة بسماكات مختلفة، وقلم التمييز (Highlighter).
- تحويل الحبر إلى شكل هندسي منتظم (دائرة، مستطيل، خط) + محول الكتابة بالحبر لمعادلة.
- إعادة عرض الكتابة بالحبر بالترتيب الزمني (Ink Replay) + إخفاء الحبر.
- مزامنة وضع الرسم واللون والسماكة واللغة عبر جميع الأوراق.
"""

from __future__ import annotations

import shiboken6 as sip

import math
import shutil
import subprocess

from PySide6.QtCore import QByteArray, QBuffer, QIODevice, QEvent, QObject, QPointF, QRectF, QTimer, Qt, Signal
from PySide6.QtGui import QImage, QColor, QPainter, QPainterPath, QPen
from PySide6.QtWidgets import (
    QComboBox,
    QInputDialog,
    QLabel,
    QMessageBox,
    QPushButton,
    QWidget,
)


def _point_to_segment_dist(pt: QPointF, a: QPointF, b: QPointF) -> float:
    dx, dy = b.x() - a.x(), b.y() - a.y()
    if dx == 0 and dy == 0:
        return math.hypot(pt.x() - a.x(), pt.y() - a.y())
    t = max(0.0, min(1.0, ((pt.x() - a.x()) * dx + (pt.y() - a.y()) * dy) / (dx * dx + dy * dy)))
    proj_x = a.x() + t * dx
    proj_y = a.y() + t * dy
    return math.hypot(pt.x() - proj_x, pt.y() - proj_y)


def _recognize_stroke_shape(pts: list[QPointF]) -> dict | None:
    """التعرف التلقائي على الشكل الهندسي المرسوم يدوياً (خط، دائرة، مستطيل)."""
    if len(pts) < 4:
        return None
    xs = [p.x() for p in pts]
    ys = [p.y() for p in pts]
    min_x, max_x = min(xs), max(xs)
    min_y, max_y = min(ys), max(ys)
    w, h = max_x - min_x, max_y - min_y
    if w < 12 and h < 12:
        return None

    path_len = sum(math.hypot(pts[i].x() - pts[i - 1].x(), pts[i].y() - pts[i - 1].y()) for i in range(1, len(pts)))
    start_end = math.hypot(pts[-1].x() - pts[0].x(), pts[-1].y() - pts[0].y())

    if start_end > 20 and path_len <= start_end * 1.18:
        return {"kind": "line", "p1": pts[0], "p2": pts[-1]}

    cx, cy = (min_x + max_x) / 2.0, (min_y + max_y) / 2.0
    rx, ry = max(1.0, w / 2.0), max(1.0, h / 2.0)
    norm_dists = [math.hypot((p.x() - cx) / rx, (p.y() - cy) / ry) for p in pts]
    mean_d = sum(norm_dists) / len(norm_dists)
    var_d = sum((d - mean_d) ** 2 for d in norm_dists) / len(norm_dists)

    rect = QRectF(min_x, min_y, w, h)
    if var_d < 0.045:
        return {"kind": "circle", "rect": rect}
    return {"kind": "rect", "rect": rect}


class InkCanvasOverlay(QObject):
    """طبقة رسم شفافة فوق viewport الجدول بدون تعطيل التمرير أو النقر في وضع السهم."""

    strokes_changed = Signal()

    def __init__(self, table):
        super().__init__(table)
        self.table = table
        self.strokes: list[dict] = []
        self.selected_indices: set[int] = set()
        self.mode: str = "select"  # select | pen | highlighter | eraser | lasso
        self.pen_color: str = "#107C41"
        self.pen_width: float = 3.0
        self.ink_hidden: bool = False

        self._active_pts: list[QPointF] = []
        self._lasso_pts: list[QPointF] = []
        self._drawing: bool = False
        self._dragging_selected: bool = False
        self._last_drag_pt: QPointF | None = None

        self._replay_timer = QTimer(self)
        self._replay_timer.timeout.connect(self._on_replay_tick)
        self._replay_limit: int | None = None

        self.canvas = _InkPainterWidget(self, table.viewport())
        self.canvas.setGeometry(table.viewport().rect())
        self.canvas.show()
        self.canvas.raise_()
        table.viewport().installEventFilter(self)
        self.set_mode("select")

    def set_mode(self, mode: str) -> None:
        self.mode = mode
        is_select = (mode == "select")
        self.canvas.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents, is_select)
        self.canvas.setCursor(Qt.CursorShape.ArrowCursor if is_select else Qt.CursorShape.CrossCursor)
        if is_select and self.selected_indices:
            self.selected_indices.clear()
            self.canvas.update()

    def set_hidden(self, hidden: bool) -> None:
        self.ink_hidden = hidden
        self.canvas.setVisible(not hidden)

    def clear_all_ink(self) -> None:
        self.stop_replay()
        self.strokes.clear()
        self.selected_indices.clear()
        self.canvas.update()
        self.strokes_changed.emit()

    def convert_last_to_shape(self) -> bool:
        targets = sorted(self.selected_indices) if self.selected_indices else ([len(self.strokes) - 1] if self.strokes else [])
        converted = False
        for idx in targets:
            if 0 <= idx < len(self.strokes):
                st = self.strokes[idx]
                if st.get("shape") is None:
                    shp = _recognize_stroke_shape(st["points"])
                    if shp:
                        st["shape"] = shp
                        converted = True
        if converted:
            self.canvas.update()
            self.strokes_changed.emit()
        return converted

    def start_replay(self) -> None:
        if not self.strokes:
            return
        self.set_hidden(False)
        self._replay_limit = 1
        self._replay_timer.start(180)
        self.canvas.update()

    def stop_replay(self) -> None:
        self._replay_timer.stop()
        self._replay_limit = None
        self.canvas.update()

    def _on_replay_tick(self) -> None:
        if self._replay_limit is None or self._replay_limit >= len(self.strokes):
            self.stop_replay()
            return
        self._replay_limit += 1
        self.canvas.update()

    def eventFilter(self, obj, event) -> bool:
        table = getattr(self, "table", None)
        canvas = getattr(self, "canvas", None)
        if table is None or canvas is None or (not sip.isValid(table)) or (not sip.isValid(canvas)):
            return False
        if obj is self.table.viewport() and event.type() == QEvent.Type.Resize:
            self.canvas.setGeometry(self.table.viewport().rect())
        return False

    def handle_mouse_press(self, pos: QPointF) -> None:
        if self.mode in ("pen", "highlighter"):
            self._drawing = True
            self._active_pts = [pos]
            self.selected_indices.clear()
        elif self.mode == "eraser":
            self._drawing = True
            self._erase_near(pos)
        elif self.mode == "lasso":
            if self.selected_indices and self._near_selected(pos):
                self._dragging_selected = True
                self._last_drag_pt = pos
            else:
                self._drawing = True
                self._lasso_pts = [pos]
                self.selected_indices.clear()
        self.canvas.update()

    def handle_mouse_move(self, pos: QPointF) -> None:
        if self._dragging_selected and self._last_drag_pt is not None:
            dx = pos.x() - self._last_drag_pt.x()
            dy = pos.y() - self._last_drag_pt.y()
            self._last_drag_pt = pos
            for idx in self.selected_indices:
                if not (0 <= idx < len(self.strokes)):
                    continue
                st = self.strokes[idx]
                st["points"] = [QPointF(p.x() + dx, p.y() + dy) for p in st["points"]]
                shp = st.get("shape")
                if shp:
                    if shp["kind"] == "line":
                        shp["p1"] = QPointF(shp["p1"].x() + dx, shp["p1"].y() + dy)
                        shp["p2"] = QPointF(shp["p2"].x() + dx, shp["p2"].y() + dy)
                    else:
                        shp["rect"] = shp["rect"].translated(dx, dy)
            self.canvas.update()
            return

        if not self._drawing:
            return
        if self.mode in ("pen", "highlighter"):
            self._active_pts.append(pos)
        elif self.mode == "eraser":
            self._erase_near(pos)
        elif self.mode == "lasso":
            self._lasso_pts.append(pos)
        self.canvas.update()

    def handle_mouse_release(self) -> None:
        if self._dragging_selected:
            self._dragging_selected = False
            self._last_drag_pt = None
            self.strokes_changed.emit()
            return
        if not self._drawing:
            return
        self._drawing = False
        if self.mode in ("pen", "highlighter") and len(self._active_pts) >= 2:
            is_hi = (self.mode == "highlighter")
            self.strokes.append({
                "points": list(self._active_pts),
                "color": "#FACC15" if is_hi and self.pen_color == "#107C41" else self.pen_color,
                "width": max(10.0, self.pen_width * 3.2) if is_hi else self.pen_width,
                "alpha": 0.38 if is_hi else 1.0,
                "shape": None,
            })
            self.strokes_changed.emit()
        elif self.mode == "lasso" and len(self._lasso_pts) >= 3:
            xs = [p.x() for p in self._lasso_pts]
            ys = [p.y() for p in self._lasso_pts]
            box = QRectF(min(xs), min(ys), max(xs) - min(xs), max(ys) - min(ys))
            for idx, st in enumerate(self.strokes):
                if any(box.contains(pt) for pt in st["points"]):
                    self.selected_indices.add(idx)

        self._active_pts.clear()
        self._lasso_pts.clear()
        self.canvas.update()

    def _erase_near(self, pos: QPointF) -> None:
        removed = False
        kept = []
        for st in self.strokes:
            pts = st["points"]
            hit = any(_point_to_segment_dist(pos, pts[i - 1], pts[i]) <= 10.0 for i in range(1, len(pts)))
            if hit:
                removed = True
            else:
                kept.append(st)
        if removed:
            self.strokes = kept
            self.selected_indices.clear()
            self.strokes_changed.emit()

    def _near_selected(self, pos: QPointF) -> bool:
        for idx in self.selected_indices:
            if 0 <= idx < len(self.strokes):
                for pt in self.strokes[idx]["points"]:
                    if math.hypot(pt.x() - pos.x(), pt.y() - pos.y()) <= 20:
                        return True
        return False


class _InkPainterWidget(QWidget):
    def __init__(self, ctrl: InkCanvasOverlay, parent=None):
        super().__init__(parent)
        self.ctrl = ctrl
        self.setAttribute(Qt.WidgetAttribute.WA_TranslucentBackground)
        self.setAttribute(Qt.WidgetAttribute.WA_NoSystemBackground)

    def mousePressEvent(self, event) -> None:
        if event.button() == Qt.MouseButton.LeftButton:
            self.ctrl.handle_mouse_press(event.position())
            event.accept()

    def mouseMoveEvent(self, event) -> None:
        self.ctrl.handle_mouse_move(event.position())
        event.accept()

    def mouseReleaseEvent(self, event) -> None:
        if event.button() == Qt.MouseButton.LeftButton:
            self.ctrl.handle_mouse_release()
            event.accept()

    def paintEvent(self, event) -> None:
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing)
        limit = self.ctrl._replay_limit
        strokes = self.ctrl.strokes[:limit] if limit is not None else self.ctrl.strokes

        for idx, st in enumerate(strokes):
            p.save()
            p.setOpacity(st.get("alpha", 1.0))
            col = QColor(st["color"])
            w = float(st["width"])
            if idx in self.ctrl.selected_indices:
                p.setPen(QPen(QColor("#2563EB"), w + 3, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap))
                self._draw_stroke_body(p, st)
            p.setPen(QPen(col, w, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap, Qt.PenJoinStyle.RoundJoin))
            self._draw_stroke_body(p, st)
            p.restore()

        if self.ctrl._active_pts:
            is_hi = (self.ctrl.mode == "highlighter")
            p.save()
            p.setOpacity(0.38 if is_hi else 1.0)
            col = QColor("#FACC15" if is_hi and self.ctrl.pen_color == "#107C41" else self.ctrl.pen_color)
            w = max(10.0, self.ctrl.pen_width * 3.2) if is_hi else self.ctrl.pen_width
            p.setPen(QPen(col, w, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap, Qt.PenJoinStyle.RoundJoin))
            self._draw_pts(p, self.ctrl._active_pts)
            p.restore()

        if self.ctrl._lasso_pts:
            p.save()
            p.setPen(QPen(QColor("#2563EB"), 1.5, Qt.PenStyle.DashLine))
            self._draw_pts(p, self.ctrl._lasso_pts)
            p.restore()

    def _draw_stroke_body(self, p: QPainter, st: dict) -> None:
        shp = st.get("shape")
        if shp:
            if shp["kind"] == "line":
                p.drawLine(shp["p1"], shp["p2"])
            elif shp["kind"] == "circle":
                p.drawEllipse(shp["rect"])
            elif shp["kind"] == "rect":
                p.drawRect(shp["rect"])
        else:
            self._draw_pts(p, st["points"])

    def _draw_pts(self, p: QPainter, pts: list[QPointF]) -> None:
        if len(pts) < 2:
            return
        path = QPainterPath()
        path.moveTo(pts[0])
        for pt in pts[1:]:
            path.lineTo(pt)
        p.drawPath(path)


# ==============================================================================
# الربط بتبويب "رسم" وتبويب "مراجعة" في ExcelWorkbookWindow
# ==============================================================================

def _get_draw_state(editor) -> dict:
    st = getattr(editor, "_draw_state", None)
    if st is None:
        st = {"mode": "select", "color": "#107C41", "width": 3.0, "hidden": False}
        editor._draw_state = st
    return st


def _sync_overlay_with_editor(editor, ov: InkCanvasOverlay) -> None:
    st = _get_draw_state(editor)
    ov.pen_color = st["color"]
    ov.pen_width = st["width"]
    ov.set_mode(st["mode"])
    ov.set_hidden(st["hidden"])


def _ensure_ink(editor, table) -> InkCanvasOverlay:
    ov = getattr(table, "_ink_overlay", None)
    if ov is None:
        ov = InkCanvasOverlay(table)
        table._ink_overlay = ov
        def ink_changed():
            editor.is_modified = True
            editor._refresh_contextual_states()
            editor._notify_state_changed()
        ov.strokes_changed.connect(ink_changed)
    _sync_overlay_with_editor(editor, ov)
    return ov


def _attach_draw_tab(editor) -> None:
    ar = (editor.lang == "ar")
    _get_draw_state(editor)
    t0 = editor.current_table()
    if t0:
        _ensure_ink(editor, t0)

    b_sel = editor._make_raw_btn("تحديد" if ar else "Select", "flow_arrow", lambda: _set_draw_mode(editor, "select"), checkable=True)
    b_las = editor._make_raw_btn("تحديد حر" if ar else "Lasso", "lasso", lambda: _set_draw_mode(editor, "lasso"), checkable=True)
    b_ers = editor._make_raw_btn("ممحاة" if ar else "Eraser", "eraser", lambda: _set_draw_mode(editor, "eraser"), checkable=True)
    b_pen = editor._make_raw_btn("قلم" if ar else "Pen", "draw_pen", lambda: _set_draw_mode(editor, "pen"), checkable=True)
    b_hil = editor._make_raw_btn("تمييز" if ar else "Highlighter", "highlighter", lambda: _set_draw_mode(editor, "highlighter"), checkable=True)
    b_sel.setChecked(True)
    editor._draw_mode_btns = {"select": b_sel, "lasso": b_las, "eraser": b_ers, "pen": b_pen, "highlighter": b_hil}

    c_col = QComboBox(editor)
    color_items = [
        ("أخضر #107C41", "Green", "#107C41"),
        ("أحمر #DC2626", "Red", "#DC2626"),
        ("أزرق #2563EB", "Blue", "#2563EB"),
        ("أسود #0F172A", "Black", "#0F172A"),
        ("أصفر #FACC15", "Yellow", "#FACC15"),
    ]
    for ar_lbl, en_lbl, hx in color_items:
        c_col.addItem(ar_lbl if ar else en_lbl, hx)
    c_col.currentIndexChanged.connect(lambda: _set_ink_style(editor, c_col.currentData(), None))

    c_width = QComboBox(editor)
    for w_val in (2, 3, 5, 8):
        c_width.addItem(f"{w_val} px", float(w_val))
    c_width.setCurrentIndex(1)
    c_width.currentIndexChanged.connect(lambda: _set_ink_style(editor, None, c_width.currentData()))

    b_to_shape = editor._make_raw_btn("حبر إلى شكل" if ar else "Ink to Shape", "ink_shape", lambda: _convert_ink_shape(editor))
    b_to_math = editor._make_raw_btn("حبر إلى معادلة" if ar else "Ink to Math", "fx", lambda: _convert_ink_math(editor))
    b_replay = editor._make_raw_btn("إعادة العرض" if ar else "Ink Replay", "ink_replay", lambda: _ensure_ink(editor, editor.current_table()).start_replay() if editor.current_table() else None)
    b_clr = editor._make_raw_btn("مسح الحبر" if ar else "Clear Ink", "clear", lambda: _ensure_ink(editor, editor.current_table()).clear_all_ink() if editor.current_table() else None)
    b_hide = editor._make_raw_btn("إخفاء الحبر" if ar else "Hide Ink", "hide_rc", lambda chk: _toggle_hide_ink(editor, chk), checkable=True)

    editor._draw_ctx_btns = (b_to_shape, b_replay, b_clr, b_hide)
    editor._draw_all_i18n = {
        "b_sel": (b_sel, "تحديد", "Select"),
        "b_las": (b_las, "تحديد حر", "Lasso"),
        "b_ers": (b_ers, "ممحاة", "Eraser"),
        "b_pen": (b_pen, "قلم", "Pen"),
        "b_hil": (b_hil, "تمييز", "Highlighter"),
        "b_to_shape": (b_to_shape, "حبر إلى شكل", "Ink to Shape"),
        "b_to_math": (b_to_math, "حبر إلى معادلة", "Ink to Math"),
        "b_replay": (b_replay, "إعادة العرض", "Ink Replay"),
        "b_clr": (b_clr, "مسح الحبر", "Clear Ink"),
        "b_hide": (b_hide, "إخفاء الحبر", "Hide Ink"),
        "c_col": (c_col, color_items),
    }

    try:
        draw_page = editor.ribbon_pages[5]
        r1 = draw_page.layout().itemAt(0).layout()
        old_lbls: set[QLabel] = set()
        while r1.count():
            it = r1.takeAt(0)
            w_old = it.widget()
            if w_old is not None:
                old_lbls.update(w_old.findChildren(QLabel))
                w_old.deleteLater()

        if hasattr(editor, "_group_labels"):
            editor._group_labels = [entry for entry in editor._group_labels if entry[0] not in old_lbls]
        if hasattr(editor, "lbl_draw_placeholder"):
            try:
                delattr(editor, "lbl_draw_placeholder")
            except Exception:
                pass

        grp_tools = editor._wrap_group([b_sel, b_las, b_ers, b_pen, b_hil], "أدوات الرسم" if ar else "Tools")
        grp_style = editor._wrap_group([c_col, c_width], "اللون والسماكة" if ar else "Pen Style")
        grp_conv = editor._wrap_group([b_to_shape, b_to_math], "تحويل" if ar else "Convert")
        grp_repl = editor._wrap_group([b_replay, b_clr], "إعادة وإظهار" if ar else "Replay")

        r1.addWidget(grp_tools)
        r1.addWidget(grp_style)
        r1.addWidget(grp_conv)
        r1.addWidget(grp_repl)
        r1.addStretch()

        rev_r1 = editor.ribbon_pages[6].layout().itemAt(0).layout()
        grp_ink_rev = editor._wrap_group([b_hide], "حبر" if ar else "Ink")
        rev_r1.insertWidget(max(0, rev_r1.count() - 1), grp_ink_rev)

        editor._draw_group_widgets = [
            (grp_tools, "أدوات الرسم", "Tools"),
            (grp_style, "اللون والسماكة", "Pen Style"),
            (grp_conv, "تحويل", "Convert"),
            (grp_repl, "إعادة وإظهار", "Replay"),
            (grp_ink_rev, "حبر", "Ink"),
        ]
    except Exception:
        pass


def _refresh_draw_tab_lang(editor) -> None:
    ar = (editor.lang == "ar")
    info = getattr(editor, "_draw_all_i18n", None)
    if not info:
        return
    for key, val in info.items():
        if key == "c_col":
            combo, items = val
            for idx, (ar_lbl, en_lbl, _hx) in enumerate(items):
                combo.setItemText(idx, ar_lbl if ar else en_lbl)
        else:
            btn, ar_t, en_t = val
            btn.setText(ar_t if ar else en_t)

    for grp, ar_t, en_t in getattr(editor, "_draw_group_widgets", []):
        try:
            for lbl in grp.findChildren(QLabel):
                if lbl.text() in (ar_t, en_t):
                    lbl.setText(ar_t if ar else en_t)
        except Exception:
            pass


def _set_draw_mode(editor, mode: str) -> None:
    _get_draw_state(editor)["mode"] = mode
    t = editor.current_table()
    if t:
        _ensure_ink(editor, t)
    for k, b in getattr(editor, "_draw_mode_btns", {}).items():
        b.blockSignals(True)
        b.setChecked(k == mode)
        b.blockSignals(False)


def _set_ink_style(editor, color_hex: str | None, width: float | None) -> None:
    st = _get_draw_state(editor)
    if color_hex:
        st["color"] = color_hex
    if width:
        st["width"] = width
    t = editor.current_table()
    if t:
        _ensure_ink(editor, t)


def _convert_ink_shape(editor) -> None:
    t = editor.current_table()
    if not t:
        return
    if not _ensure_ink(editor, t).convert_last_to_shape():
        QMessageBox.information(
            editor,
            "حبر إلى شكل" if editor.lang == "ar" else "Ink to Shape",
            "ارسم شكلاً أو حدد ضربة حبر أولاً." if editor.lang == "ar" else "Draw a stroke first.",
        )


def recognize_ink_expression(overlay):
    executable = shutil.which("tesseract")
    if executable is None:
        raise RuntimeError("يلزم تثبيت Tesseract OCR للتعرف المحلي على الرسم. لا تُرسل الصورة إلى الإنترنت.")
    selected = sorted(overlay.selected_indices) if overlay.selected_indices else range(len(overlay.strokes))
    strokes = [overlay.strokes[i] for i in selected if 0 <= i < len(overlay.strokes)]
    points = [p for stroke in strokes for p in stroke.get("points", [])]
    if not points: raise ValueError("ارسم المعادلة أو حدد ضرباتها أولاً / Draw or select ink first")
    minx, maxx = min(p.x() for p in points), max(p.x() for p in points)
    miny, maxy = min(p.y() for p in points), max(p.y() for p in points)
    scale = min(4.0, 3500/max(1, maxx-minx), 900/max(1, maxy-miny))
    image = QImage(max(80,int((maxx-minx)*scale)+48), max(70,int((maxy-miny)*scale)+48), QImage.Format.Format_RGB32)
    image.fill(Qt.GlobalColor.white)
    painter = QPainter(image);painter.setRenderHint(QPainter.RenderHint.Antialiasing)
    painter.translate(24-minx*scale,24-miny*scale);painter.scale(scale,scale)
    painter.setPen(QPen(Qt.GlobalColor.black,2,Qt.PenStyle.SolidLine,Qt.PenCapStyle.RoundCap))
    for stroke in strokes:
        pts=stroke.get("points",[])
        if len(pts)<2:continue
        path=QPainterPath();path.moveTo(pts[0])
        for point in pts[1:]:path.lineTo(point)
        painter.drawPath(path)
    painter.end()
    data=QByteArray();buffer=QBuffer(data);buffer.open(QIODevice.OpenModeFlag.WriteOnly);image.save(buffer,"PNG");buffer.close()
    result=subprocess.run([executable,"stdin","stdout","--psm","7","-l","eng","-c","tessedit_char_whitelist=0123456789+-*/().=xy^"],input=bytes(data),capture_output=True,timeout=20,check=True)
    text=result.stdout.decode("utf-8",errors="replace").strip().replace(" ","")
    if not text: raise ValueError("لم يتعرف المحرك على المعادلة بوضوح؛ أعد رسمها بحروف أكبر.")
    return text if text.startswith("=") else "="+text


def _convert_ink_math(editor):
    if not editor._check_not_locked(): return
    table=editor.current_table()
    if table is None:return
    try: expression=recognize_ink_expression(_ensure_ink(editor,table))
    except (RuntimeError,ValueError,subprocess.SubprocessError) as error:
        QMessageBox.warning(editor,"التعرف على الحبر / Ink Recognition",str(error));return
    expression,ok=QInputDialog.getText(editor,"نتيجة التعرف / Recognized Formula","راجع النتيجة قبل إدراجها؛ التعرف الآلي قد يخطئ / Review OCR result:",text=expression)
    if ok and expression.strip():
        editor._set_cell_value(table,max(0,table.currentRow()),max(0,table.currentColumn()),expression.strip())


def _toggle_hide_ink(editor, checked: bool) -> None:
    _get_draw_state(editor)["hidden"] = checked
    t = editor.current_table()
    if t:
        _ensure_ink(editor, t)


def enable_draw_ink(editor_cls) -> None:
    if getattr(editor_cls, "_draw_ink_attached", False):
        return
    editor_cls._draw_ink_attached = True

    orig_init = editor_cls.__init__
    orig_add_sheet = editor_cls.add_new_sheet
    orig_sheet_changed = editor_cls._on_sheet_changed
    orig_ctx = editor_cls._refresh_contextual_states
    orig_settings_upd = editor_cls._on_settings_updated

    def wrapped_init(self, *args, **kwargs):
        orig_init(self, *args, **kwargs)
        _attach_draw_tab(self)
        self._refresh_contextual_states()

    def wrapped_add_sheet(self, name: str | None = None):
        t = orig_add_sheet(self, name)
        _ensure_ink(self, t)
        return t

    def wrapped_sheet_changed(self):
        orig_sheet_changed(self)
        t = self.current_table() if hasattr(self, "sheets_tabs") else None
        if t is not None:
            _ensure_ink(self, t)
        self._refresh_contextual_states()

    def wrapped_ctx(self):
        orig_ctx(self)
        t = self.current_table() if hasattr(self, "sheets_tabs") else None
        ov = getattr(t, "_ink_overlay", None) if t else None
        has_ink = bool(ov and ov.strokes)
        for btn in getattr(self, "_draw_ctx_btns", ()):
            btn.setEnabled(has_ink)

    def wrapped_settings_upd(self, new_settings: dict):
        orig_settings_upd(self, new_settings)
        _refresh_draw_tab_lang(self)

    editor_cls.__init__ = wrapped_init
    editor_cls.add_new_sheet = wrapped_add_sheet
    editor_cls._on_sheet_changed = wrapped_sheet_changed
    editor_cls._refresh_contextual_states = wrapped_ctx
    editor_cls._on_settings_updated = wrapped_settings_upd