"""
sidebar_dock.py
العمود الجانبي القابل لتحميل صورة مخصصة + 7 أزرار شفافة قابلة للسحب والترتيب (F9).
يدعم الطي والإخفاء الكامل، وتبديل اللغة (عربي / إنجليزي) والثيم (ليلي / نهاري)،
ويحفظ تخطيطه في مجلد بيانات المستخدم عبر resolve_user_file().
"""

import json
import logging
import math
import os

from PySide6.QtCore import Qt, QPoint, QRect, QSize, Signal
from PySide6.QtGui import QAction, QColor, QIcon, QKeySequence, QPainter, QPen, QPixmap, QShortcut
from PySide6.QtWidgets import (
    QFileDialog,
    QFrame,
    QHBoxLayout,
    QLabel,
    QMenu,
    QMessageBox,
    QPushButton,
    QWidget,
)

from i18n import tr
from theme_icons import get_icon, resolve_user_file


logger = logging.getLogger(__name__)
SIDEBAR_LAYOUT_FILE = resolve_user_file("sidebar_layout.json")


def _safe_float(val, default: float) -> float:
    try:
        if isinstance(val, bool):
            return default
        num = float(val)
        return num if math.isfinite(num) else default
    except (TypeError, ValueError):
        return default


def _tr_hide(lang: str) -> str:
    txt = tr("sb_hide", lang)
    if txt and txt != "sb_hide":
        return txt
    return "إخفاء القائمة الجانبية" if lang == "ar" else "Hide Sidebar"


class SidebarDraggableButton(QPushButton):
    """زر العمود الجانبي: يظهر أنيقاً بدون صورة، ويصبح شفافاً تماماً عند تحميل صورة."""

    geometry_changed = Signal(object)
    HANDLE_SIZE = 8
    MIN_WIDTH = 50
    MIN_HEIGHT = 24

    def __init__(self, key_id: str, text_key: str, icon_name: str, parent: "SidebarOverlayPanel"):
        super().__init__(tr(text_key, parent.lang), parent)
        self.key_id = key_id
        self.text_key = text_key
        self.icon_name = icon_name
        self.panel = parent

        self.edit_mode = False
        self.has_bg_image = False
        self.theme_name = "pearl_day"

        self._dragging = False
        self._resizing_edge: str | None = None
        self._drag_offset = QPoint()
        self._start_geometry = QRect()
        self._start_global_pos = QPoint()
        self._moved_significantly = False

        self.setMouseTracking(True)
        self.setToolTip(tr(text_key, parent.lang))
        self.setIcon(get_icon(icon_name))
        self.setIconSize(QSize(18, 18))
        self._apply_style()

    def update_appearance(self, edit_mode: bool, has_bg_image: bool, theme_name: str, lang: str) -> None:
        self.edit_mode = edit_mode
        self.has_bg_image = has_bg_image
        self.theme_name = theme_name
        self._dragging = False
        self._resizing_edge = None

        label_text = tr(self.text_key, lang)
        self.setText(label_text)
        self.setToolTip(label_text)
        self.setCursor(Qt.CursorShape.OpenHandCursor if edit_mode else Qt.CursorShape.PointingHandCursor)

        if has_bg_image and not edit_mode:
            self.setIcon(QIcon())
        else:
            self.setIcon(get_icon(self.icon_name))

        self._apply_style()
        self.update()

    def _apply_style(self) -> None:
        if self.edit_mode:
            self.setStyleSheet("""
                QPushButton {
                    background-color: rgba(0, 180, 255, 50);
                    border: 1.5px dashed rgba(0, 229, 255, 240);
                    border-radius: 8px;
                    color: #FFFFFF;
                    font-size: 11px;
                    font-weight: bold;
                }
                QPushButton:hover { background-color: rgba(0, 180, 255, 75); }
            """)
            return

        if self.has_bg_image:
            self.setStyleSheet("""
                QPushButton {
                    background-color: transparent;
                    border: none;
                    border-radius: 8px;
                    color: transparent;
                }
                QPushButton:hover {
                    background-color: rgba(255, 255, 255, 22);
                    border: 1px solid rgba(243, 210, 107, 130);
                    border-radius: 8px;
                }
                QPushButton:pressed {
                    background-color: rgba(255, 255, 255, 42);
                    border: 1px solid rgba(243, 210, 107, 175);
                    border-radius: 8px;
                }
            """)
            return

        if self.theme_name == "pearl_day":
            self.setStyleSheet("""
                QPushButton {
                    background-color: #FFFFFF;
                    color: #1E293B; border: 1px solid #D1D5DB;
                    border-radius: 8px; padding: 6px; font-weight: bold; font-size: 11px;
                }
                QPushButton:hover {
                    background-color: #E5F3EC; border: 1px solid #107C41; color: #107C41;
                }
            """)
        else:
            self.setStyleSheet("""
                QPushButton {
                    background: qlineargradient(x1:0, y1:0, x2:1, y2:1,
                        stop:0 rgba(16, 68, 52, 0.78), stop:1 rgba(9, 34, 27, 0.90));
                    color: #FFFFFF; border: 1px solid rgba(34, 197, 94, 0.35);
                    border-radius: 8px; padding: 6px; font-weight: bold; font-size: 11px;
                }
                QPushButton:hover {
                    background-color: rgba(16, 124, 65, 0.45);
                    border: 1px solid #22C55E;
                }
            """)

    def _detect_handle(self, pos: QPoint) -> str | None:
        s = self.HANDLE_SIZE
        w, h = self.width(), self.height()
        x, y = pos.x(), pos.y()
        l, r, t, b = x <= s, x >= w - s, y <= s, y >= h - s
        if t and l:
            return "tl"
        if t and r:
            return "tr"
        if b and l:
            return "bl"
        if b and r:
            return "br"
        if l:
            return "l"
        if r:
            return "r"
        if t:
            return "t"
        if b:
            return "b"
        return None

    def _update_cursor(self, handle: str | None) -> None:
        cursors = {
            "tl": Qt.CursorShape.SizeFDiagCursor,
            "br": Qt.CursorShape.SizeFDiagCursor,
            "tr": Qt.CursorShape.SizeBDiagCursor,
            "bl": Qt.CursorShape.SizeBDiagCursor,
            "l": Qt.CursorShape.SizeHorCursor,
            "r": Qt.CursorShape.SizeHorCursor,
            "t": Qt.CursorShape.SizeVerCursor,
            "b": Qt.CursorShape.SizeVerCursor,
        }
        if handle in cursors:
            self.setCursor(cursors[handle])
        else:
            self.setCursor(Qt.CursorShape.ClosedHandCursor if self._dragging else Qt.CursorShape.OpenHandCursor)

    def paintEvent(self, event) -> None:
        super().paintEvent(event)
        if not self.edit_mode:
            return
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        s = self.HANDLE_SIZE
        w, h = self.width(), self.height()
        handles = [
            QRect(0, 0, s, s),
            QRect(w - s, 0, s, s),
            QRect(0, h - s, s, s),
            QRect(w - s, h - s, s, s),
        ]
        painter.setPen(QPen(QColor(15, 23, 42), 1))
        painter.setBrush(QColor(0, 229, 255, 240))
        for rect in handles:
            painter.drawRect(rect)

    def mousePressEvent(self, event) -> None:
        if not self.edit_mode:
            super().mousePressEvent(event)
            return
        if event.button() == Qt.MouseButton.LeftButton:
            pos = event.position().toPoint()
            self._start_global_pos = event.globalPosition().toPoint()
            self._start_geometry = self.geometry()
            self._moved_significantly = False
            self.raise_()
            self.panel.edit_bar.raise_()

            handle = self._detect_handle(pos)
            if handle:
                self._resizing_edge = handle
                self._dragging = False
            else:
                self._resizing_edge = None
                self._dragging = True
                self._drag_offset = pos
                self.setCursor(Qt.CursorShape.ClosedHandCursor)
            event.accept()
            return
        super().mousePressEvent(event)

    def mouseMoveEvent(self, event) -> None:
        if not self.edit_mode:
            super().mouseMoveEvent(event)
            return
        pos = event.position().toPoint()
        global_pos = event.globalPosition().toPoint()
        pw, ph = self.panel.width(), self.panel.height()
        top_min = self.panel.TOP_SAFE_Y

        if (global_pos - self._start_global_pos).manhattanLength() > 2:
            self._moved_significantly = True

        if self._resizing_edge:
            delta = global_pos - self._start_global_pos
            sg = self._start_geometry
            x1 = sg.x()
            y1 = sg.y()
            x2 = sg.x() + sg.width()
            y2 = sg.y() + sg.height()
            edge = self._resizing_edge

            if "l" in edge:
                x1 = min(x2 - self.MIN_WIDTH, max(0, x1 + delta.x()))
            if "r" in edge:
                x2 = max(x1 + self.MIN_WIDTH, min(pw, x2 + delta.x()))
            if "t" in edge:
                y1 = min(y2 - self.MIN_HEIGHT, max(top_min, y1 + delta.y()))
            if "b" in edge:
                y2 = max(y1 + self.MIN_HEIGHT, min(ph, y2 + delta.y()))

            self.setGeometry(x1, y1, max(self.MIN_WIDTH, x2 - x1), max(self.MIN_HEIGHT, y2 - y1))
            event.accept()
            return

        if self._dragging and (event.buttons() & Qt.MouseButton.LeftButton):
            max_x = max(0, pw - self.width())
            max_y = max(top_min, ph - self.height())
            nx = max(0, min(self.x() + pos.x() - self._drag_offset.x(), max_x))
            ny = max(top_min, min(self.y() + pos.y() - self._drag_offset.y(), max_y))
            self.move(nx, ny)
            event.accept()
            return

        self._update_cursor(self._detect_handle(pos))
        super().mouseMoveEvent(event)

    def mouseReleaseEvent(self, event) -> None:
        if not self.edit_mode:
            super().mouseReleaseEvent(event)
            return
        if event.button() == Qt.MouseButton.LeftButton:
            was_mod = self._dragging or self._resizing_edge is not None
            self._dragging = False
            self._resizing_edge = None
            self._update_cursor(self._detect_handle(event.position().toPoint()))
            if was_mod and self._moved_significantly:
                self.geometry_changed.emit(self)
            event.accept()
            return
        super().mouseReleaseEvent(event)


class SidebarOverlayPanel(QFrame):
    """العمود الجانبي: يقبل صورة خلفية وفوقها 7 أزرار شفافة مرتبة مع زر طي وإخفاء."""

    action_triggered = Signal(str)
    collapse_requested = Signal()
    TOP_SAFE_Y = 44

    def __init__(self, theme_name: str = "pearl_day", lang: str = "ar", parent: QWidget | None = None):
        super().__init__(parent)
        self.setObjectName("RightEmeraldDock")
        self.setFixedWidth(182)

        self.theme_name = theme_name
        self.lang = lang
        self.image_path: str | None = None
        self._cached_pixmap: QPixmap | None = None
        self._cached_pixmap_path: str | None = None
        self._last_scaled_size = QSize()

        self.edit_mode = False
        self.buttons: list[SidebarDraggableButton] = []
        self._rel_geometries: dict[str, tuple[float, float, float, float]] = {}

        self.bg_label = QLabel(self)
        self.bg_label.setGeometry(0, 0, self.width(), self.height())
        self.bg_label.setStyleSheet("background: transparent;")

        self.brand_label = QLabel(tr("sb_brand", self.lang), self)
        self.brand_label.setAlignment(Qt.AlignmentFlag.AlignCenter)

        self.btn_collapse = QPushButton("✕", self)
        self.btn_collapse.setFixedSize(24, 24)
        self.btn_collapse.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_collapse.setToolTip(_tr_hide(self.lang))
        self.btn_collapse.clicked.connect(self._request_collapse)

        self._create_buttons()
        self._create_mini_edit_bar()
        self._load_saved_layout()
        self._refresh_visuals()

        shortcut = QShortcut(QKeySequence("F9"), self)
        shortcut.setContext(Qt.ShortcutContext.WidgetWithChildrenShortcut)
        shortcut.activated.connect(self.toggle_edit_mode)

    def _create_buttons(self) -> None:
        specs = [
            ("new_workbook", "sb_new", "new_file"),
            ("open", "sb_open", "open"),
            ("save", "sb_save", "save"),
            ("save_as", "sb_save_as", "save_as"),
            ("print", "sb_print", "print"),
            ("settings", "sb_settings", "settings"),
            ("account", "sb_account", "account"),
        ]
        for key_id, text_key, icon_name in specs:
            btn = SidebarDraggableButton(key_id, text_key, icon_name, self)
            btn.clicked.connect(lambda _c=False, k=key_id: self._on_btn_clicked(k))
            btn.geometry_changed.connect(self._on_btn_geometry_changed)
            self.buttons.append(btn)

        self._place_buttons_default()

    def _place_buttons_default(self) -> None:
        w = max(160, self.width())
        h = max(480, self.height())
        self.brand_label.setGeometry(34, 14, max(40, w - 68), 44)

        start_y = 76
        btn_h = 44
        gap = 10
        for idx, btn in enumerate(self.buttons):
            y = start_y + idx * (btn_h + gap)
            btn.setGeometry(12, y, w - 24, btn_h)
            self._rel_geometries[btn.key_id] = (12 / w, y / h, (w - 24) / w, btn_h / h)

    def _create_mini_edit_bar(self) -> None:
        self.edit_bar = QFrame(self)
        self.edit_bar.setStyleSheet(
            "QFrame { background-color: rgba(15,23,42,235); border: 1px solid #00E5FF; border-radius: 8px; }"
            "QPushButton { background-color: #107C41; color: white; border-radius: 4px; padding: 3px 5px; font-size: 10px; font-weight: bold; }"
            "QPushButton:hover { background-color: #159950; }"
        )
        h = QHBoxLayout(self.edit_bar)
        h.setContentsMargins(3, 3, 3, 3)
        h.setSpacing(3)
        self.edit_bar.setLayoutDirection(
            Qt.LayoutDirection.RightToLeft if self.lang == "ar" else Qt.LayoutDirection.LeftToRight
        )

        self.b_img = QPushButton(tr("sb_edit_img", self.lang), self.edit_bar)
        self.b_img.clicked.connect(self.pick_sidebar_image)
        self.b_rst = QPushButton(tr("sb_edit_reset", self.lang), self.edit_bar)
        self.b_rst.clicked.connect(self.reset_positions)
        self.b_ok = QPushButton(tr("sb_edit_done", self.lang), self.edit_bar)
        self.b_ok.clicked.connect(self.toggle_edit_mode)

        h.addWidget(self.b_img)
        h.addWidget(self.b_rst)
        h.addWidget(self.b_ok)
        self.edit_bar.setGeometry(8, 6, max(40, self.width() - 16), 34)
        self.edit_bar.hide()

    def _request_collapse(self) -> None:
        if self.edit_mode:
            self.edit_mode = False
            self.edit_bar.hide()
            self.save_layout()
            self._refresh_visuals()
        self.collapse_requested.emit()

    def contextMenuEvent(self, event) -> None:
        menu = QMenu(self)
        act_img = QAction(tr("sb_ctx_img", self.lang), self)
        act_img.triggered.connect(self.pick_sidebar_image)
        menu.addAction(act_img)

        if self._get_valid_pixmap() is not None:
            act_clear = QAction(tr("sb_ctx_clear", self.lang), self)
            act_clear.triggered.connect(self.clear_sidebar_image)
            menu.addAction(act_clear)

        act_edit = QAction(tr("sb_ctx_edit_off" if self.edit_mode else "sb_ctx_edit_on", self.lang), self)
        act_edit.triggered.connect(self.toggle_edit_mode)
        menu.addAction(act_edit)

        menu.addSeparator()
        act_hide = QAction(_tr_hide(self.lang), self)
        act_hide.triggered.connect(self._request_collapse)
        menu.addAction(act_hide)

        menu.exec(event.globalPos())

    def pick_sidebar_image(self) -> None:
        path, _ = QFileDialog.getOpenFileName(
            self,
            tr("sb_ctx_img", self.lang),
            "",
            "Images (*.png *.jpg *.jpeg *.bmp *.webp);;All Files (*)",
        )
        if not path:
            return
        pix = QPixmap(path)
        if pix.isNull():
            msg = "ملف الصورة غير صالح أو تالف." if self.lang == "ar" else "Selected image file is invalid or corrupted."
            QMessageBox.warning(self, tr("sb_brand", self.lang), msg)
            return
        self.image_path = path
        self._cached_pixmap = pix
        self._cached_pixmap_path = path
        self._last_scaled_size = QSize()
        self._refresh_visuals()
        self.save_layout()

    def clear_sidebar_image(self) -> None:
        self.image_path = None
        self._cached_pixmap = None
        self._cached_pixmap_path = None
        self._last_scaled_size = QSize()
        self._refresh_visuals()
        self.save_layout()

    def toggle_edit_mode(self) -> None:
        self.edit_mode = not self.edit_mode
        if self.edit_mode:
            self.edit_bar.show()
            self.edit_bar.raise_()
        else:
            self.edit_bar.hide()
            self.save_layout()
        self._refresh_visuals()

    def reset_positions(self) -> None:
        self._place_buttons_default()
        self.save_layout()

    def set_theme_and_language(self, theme_name: str, lang: str) -> None:
        self.theme_name = theme_name
        self.lang = lang
        self.brand_label.setText(tr("sb_brand", lang))
        self.btn_collapse.setToolTip(_tr_hide(lang))
        self.b_img.setText(tr("sb_edit_img", lang))
        self.b_rst.setText(tr("sb_edit_reset", lang))
        self.b_ok.setText(tr("sb_edit_done", lang))
        self.edit_bar.setLayoutDirection(
            Qt.LayoutDirection.RightToLeft if lang == "ar" else Qt.LayoutDirection.LeftToRight
        )
        self._refresh_visuals()

    def _get_valid_pixmap(self) -> QPixmap | None:
        if not self.image_path or not os.path.exists(self.image_path):
            self.image_path = None
            self._cached_pixmap = None
            self._cached_pixmap_path = None
            return None
        if self._cached_pixmap is None or self._cached_pixmap_path != self.image_path:
            pix = QPixmap(self.image_path)
            if pix.isNull():
                self.image_path = None
                self._cached_pixmap = None
                self._cached_pixmap_path = None
                return None
            self._cached_pixmap = pix
            self._cached_pixmap_path = self.image_path
            self._last_scaled_size = QSize()
        return self._cached_pixmap

    def _refresh_visuals(self) -> None:
        pix = self._get_valid_pixmap()
        has_img = pix is not None
        if has_img:
            cur_size = self.size()
            if cur_size.width() > 0 and cur_size.height() > 0 and cur_size != self._last_scaled_size:
                self.bg_label.setPixmap(
                    pix.scaled(cur_size, Qt.AspectRatioMode.IgnoreAspectRatio, Qt.TransformationMode.SmoothTransformation)
                )
                self._last_scaled_size = QSize(cur_size)
            self.brand_label.hide()
        else:
            self.bg_label.clear()
            self._last_scaled_size = QSize()
            self.brand_label.show()
            color = "#107C41" if self.theme_name == "pearl_day" else "#FFFFFF"
            self.brand_label.setStyleSheet(
                f"font-size: 14px; font-weight: bold; color: {color}; background: transparent; border: none;"
            )

        if self.theme_name == "pearl_day":
            self.btn_collapse.setStyleSheet(
                "QPushButton { background-color: #FFFFFF; color: #107C41; border: 1px solid #D1D5DB; border-radius: 12px; font-weight: bold; font-size: 11px; }"
                "QPushButton:hover { background-color: #DC2626; color: #FFFFFF; border-color: #DC2626; }"
            )
        else:
            self.btn_collapse.setStyleSheet(
                "QPushButton { background-color: rgba(255,255,255,0.12); color: #FFFFFF; border: 1px solid rgba(255,255,255,0.22); border-radius: 12px; font-weight: bold; font-size: 11px; }"
                "QPushButton:hover { background-color: #DC2626; color: #FFFFFF; border-color: #EF4444; }"
            )

        if self.edit_mode:
            self.btn_collapse.hide()
            self.edit_bar.show()
            self.edit_bar.raise_()
        else:
            self.edit_bar.hide()
            c_x = 8 if self.lang == "ar" else max(8, self.width() - 32)
            self.btn_collapse.move(c_x, 8)
            self.btn_collapse.show()
            self.btn_collapse.raise_()

        for btn in self.buttons:
            btn.update_appearance(self.edit_mode, has_img, self.theme_name, self.lang)

    def _on_btn_clicked(self, key_id: str) -> None:
        if not self.edit_mode:
            self.action_triggered.emit(key_id)

    def _on_btn_geometry_changed(self, btn: SidebarDraggableButton) -> None:
        w, h = max(1, self.width()), max(1, self.height())
        self._rel_geometries[btn.key_id] = (btn.x() / w, btn.y() / h, btn.width() / w, btn.height() / h)
        self.save_layout()

    def _apply_ratios(self) -> None:
        w, h = self.width(), self.height()
        if w <= 20 or h <= self.TOP_SAFE_Y + 20:
            return
        self.brand_label.setGeometry(34, 14, max(40, w - 68), 44)
        for btn in self.buttons:
            ratio = self._rel_geometries.get(btn.key_id)
            if not ratio:
                continue
            rx, ry, rw, rh = ratio
            bw = max(btn.MIN_WIDTH, min(w, int(round(rw * w))))
            bh = max(btn.MIN_HEIGHT, min(max(btn.MIN_HEIGHT, h - self.TOP_SAFE_Y), int(round(rh * h))))
            bx = max(0, min(max(0, w - bw), int(round(rx * w))))
            by = max(self.TOP_SAFE_Y, min(max(self.TOP_SAFE_Y, h - bh), int(round(ry * h))))
            btn.setGeometry(bx, by, bw, bh)

    def save_layout(self) -> None:
        w, h = max(1, self.width()), max(1, self.height())
        btns_data = {}
        if w > 20 and h > self.TOP_SAFE_Y + 20:
            for btn in self.buttons:
                self._rel_geometries[btn.key_id] = (btn.x() / w, btn.y() / h, btn.width() / w, btn.height() / h)

        for btn in self.buttons:
            ratio = self._rel_geometries.get(btn.key_id)
            if not ratio:
                continue
            rx, ry, rw, rh = ratio
            btns_data[btn.key_id] = {
                "rx": round(rx, 6),
                "ry": round(ry, 6),
                "rw": round(rw, 6),
                "rh": round(rh, 6),
            }

        img_val = self.image_path if self._get_valid_pixmap() is not None else None
        tmp = f"{SIDEBAR_LAYOUT_FILE}.tmp.{os.getpid()}"
        try:
            parent_dir = os.path.dirname(SIDEBAR_LAYOUT_FILE)
            if parent_dir:
                os.makedirs(parent_dir, exist_ok=True)
            with open(tmp, "w", encoding="utf-8") as f:
                json.dump({"image_path": img_val, "buttons": btns_data}, f, ensure_ascii=False, indent=2)
            os.replace(tmp, SIDEBAR_LAYOUT_FILE)
        except (OSError, TypeError, ValueError) as exc:
            logger.warning("تعذر حفظ تخطيط الشريط الجانبي: %s", exc)
        finally:
            if os.path.exists(tmp):
                try:
                    os.remove(tmp)
                except OSError:
                    pass

    def _load_saved_layout(self) -> None:
        if not os.path.exists(SIDEBAR_LAYOUT_FILE):
            return
        try:
            with open(SIDEBAR_LAYOUT_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
        except (OSError, ValueError, TypeError) as exc:
            logger.warning("تعذر قراءة ملف تخطيط الشريط الجانبي: %s", exc)
            return

        if not isinstance(data, dict):
            return

        saved_img = data.get("image_path")
        if isinstance(saved_img, str) and saved_img and os.path.exists(saved_img):
            pix = QPixmap(saved_img)
            if not pix.isNull():
                self.image_path = saved_img
                self._cached_pixmap = pix
                self._cached_pixmap_path = saved_img

        saved_btns = data.get("buttons")
        if not isinstance(saved_btns, dict):
            return

        for btn in self.buttons:
            cfg = saved_btns.get(btn.key_id)
            if not isinstance(cfg, dict):
                continue
            if not all(k in cfg for k in ("rx", "ry", "rw", "rh")):
                continue
            rx = max(0.0, min(0.95, _safe_float(cfg.get("rx"), -1.0)))
            ry = max(0.0, min(0.95, _safe_float(cfg.get("ry"), -1.0)))
            rw = max(0.05, min(1.0, _safe_float(cfg.get("rw"), -1.0)))
            rh = max(0.03, min(1.0, _safe_float(cfg.get("rh"), -1.0)))
            if any(v < 0.0 for v in (rx, ry, rw, rh)):
                continue
            self._rel_geometries[btn.key_id] = (rx, ry, min(rw, 1.0 - rx), min(rh, 1.0 - ry))

        self._apply_ratios()

    def resizeEvent(self, event) -> None:
        super().resizeEvent(event)
        self.bg_label.resize(self.size())
        self.edit_bar.setGeometry(8, 6, max(40, self.width() - 16), 34)
        self._apply_ratios()
        self._refresh_visuals()