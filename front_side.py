import json
import os
import sys
import traceback
from PySide6.QtCore import Qt, QPoint, QRect
from PySide6.QtGui import QColor, QKeySequence, QPainter, QPen, QPixmap, QShortcut
from PySide6.QtWidgets import (
    QApplication,
    QFileDialog,
    QFrame,
    QHBoxLayout,
    QLabel,
    QMenu,
    QMessageBox,
    QPushButton,
    QWidget,
)

from app_stability import install_stability_hooks, get_stability, measure_block
from excel_editor import ExcelWorkbookWindow
from theme_icons import SettingsDialog, resolve_user_file


def get_app_dir() -> str:
    """إرجاع مجلد البرنامج الدائم (بجانب ملف .py أو بجانب ملف .exe)."""
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


LAYOUT_FILE = resolve_user_file("layout.json")


class ResizableDraggableButton(QPushButton):
    """زر شفاف فوق الخلفية (أو ظاهر بأناقة عند غياب الصورة) قابل للسحب والتحجيم."""

    HANDLE_SIZE = 10
    MIN_WIDTH = 36
    MIN_HEIGHT = 22

    def __init__(self, key_id: str, text: str, parent: "TransparentOverlayApp"):
        super().__init__(text, parent)
        self.key_id = key_id
        self.app_window = parent
        self.edit_mode = False
        self.has_bg_image = False
        self._dragging = False
        self._resizing_edge: str | None = None
        self._drag_offset = QPoint()
        self._start_geometry = QRect()
        self._start_global_pos = QPoint()
        self._moved_significantly = False

        self.setMouseTracking(True)
        self._apply_style()

    def set_has_bg_image(self, has_bg: bool) -> None:
        self.has_bg_image = has_bg
        self._apply_style()
        self.update()

    def set_edit_mode(self, enabled: bool) -> None:
        self.edit_mode = enabled
        self._dragging = False
        self._resizing_edge = None
        self.setCursor(
            Qt.CursorShape.OpenHandCursor if enabled else Qt.CursorShape.PointingHandCursor
        )
        self._apply_style()
        self.update()

    def _apply_style(self) -> None:
        if self.edit_mode:
            self.setStyleSheet("""
                QPushButton {
                    background-color: rgba(0, 180, 255, 45);
                    border: 1.5px dashed rgba(0, 220, 255, 230);
                    border-radius: 6px;
                    color: rgba(255, 255, 255, 245);
                    font-size: 12px;
                    font-weight: bold;
                }
                QPushButton:hover {
                    background-color: rgba(0, 180, 255, 70);
                }
            """)
        elif self.has_bg_image:
            self.setStyleSheet("""
                QPushButton {
                    background-color: transparent;
                    border: none;
                    color: transparent;
                }
                QPushButton:hover {
                    background-color: rgba(255, 255, 255, 18);
                    border: 1px solid rgba(255, 255, 255, 70);
                    border-radius: 6px;
                }
                QPushButton:pressed {
                    background-color: rgba(255, 255, 255, 38);
                }
            """)
        else:
            self.setStyleSheet("""
                QPushButton {
                    background-color: rgba(16, 124, 65, 0.85);
                    border: 1px solid rgba(255, 255, 255, 0.25);
                    border-radius: 8px;
                    color: #FFFFFF;
                    font-size: 13px;
                    font-weight: bold;
                    padding: 6px 10px;
                }
                QPushButton:hover {
                    background-color: #107C41;
                    border: 1.5px solid #6EE7B7;
                }
                QPushButton:pressed {
                    background-color: #0B5D30;
                }
            """)

    def _detect_handle(self, pos: QPoint) -> str | None:
        s = self.HANDLE_SIZE
        w, h = self.width(), self.height()
        x, y = pos.x(), pos.y()

        on_left = x <= s
        on_right = x >= w - s
        on_top = y <= s
        on_bottom = y >= h - s

        if on_top and on_left:
            return "tl"
        if on_top and on_right:
            return "tr"
        if on_bottom and on_left:
            return "bl"
        if on_bottom and on_right:
            return "br"
        if on_left:
            return "l"
        if on_right:
            return "r"
        if on_top:
            return "t"
        if on_bottom:
            return "b"
        return None

    def _update_cursor_for_handle(self, handle: str | None) -> None:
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
            self.setCursor(
                Qt.CursorShape.ClosedHandCursor if self._dragging else Qt.CursorShape.OpenHandCursor
            )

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
            QRect(w // 2 - s // 2, 0, s, s),
            QRect(w // 2 - s // 2, h - s, s, s),
            QRect(0, h // 2 - s // 2, s, s),
            QRect(w - s, h // 2 - s // 2, s, s),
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
        pw = self.app_window.width()
        ph = self.app_window.height()

        if (global_pos - self._start_global_pos).manhattanLength() > 2:
            self._moved_significantly = True

        if self._resizing_edge:
            delta = global_pos - self._start_global_pos
            rect = QRect(self._start_geometry)
            edge = self._resizing_edge

            if "l" in edge:
                rect.setLeft(min(rect.right() - self.MIN_WIDTH, max(0, rect.left() + delta.x())))
            if "r" in edge:
                rect.setRight(max(rect.left() + self.MIN_WIDTH, min(pw, rect.right() + delta.x())))
            if "t" in edge:
                rect.setTop(min(rect.bottom() - self.MIN_HEIGHT, max(0, rect.top() + delta.y())))
            if "b" in edge:
                rect.setBottom(max(rect.top() + self.MIN_HEIGHT, min(ph, rect.bottom() + delta.y())))

            self.setGeometry(rect)
            event.accept()
            return

        if self._dragging and (event.buttons() & Qt.MouseButton.LeftButton):
            new_x = self.x() + pos.x() - self._drag_offset.x()
            new_y = self.y() + pos.y() - self._drag_offset.y()
            new_x = max(0, min(new_x, max(0, pw - self.width())))
            new_y = max(0, min(new_y, max(0, ph - self.height())))
            self.move(new_x, new_y)
            event.accept()
            return

        self._update_cursor_for_handle(self._detect_handle(pos))
        super().mouseMoveEvent(event)

    def mouseReleaseEvent(self, event) -> None:
        if not self.edit_mode:
            super().mouseReleaseEvent(event)
            return

        if event.button() == Qt.MouseButton.LeftButton:
            was_modified = self._dragging or self._resizing_edge is not None
            self._dragging = False
            self._resizing_edge = None
            self._update_cursor_for_handle(self._detect_handle(event.position().toPoint()))

            if was_modified and self._moved_significantly:
                self.app_window.update_button_ratio(self)
                self.app_window.save_layout(silent=True)

            event.accept()
            return

        super().mouseReleaseEvent(event)


class TransparentOverlayApp(QWidget):
    def __init__(self, image_path: str | None = None):
        super().__init__()
        self.image_path = image_path if (image_path and os.path.exists(image_path)) else None
        self.has_bg_image = False
        self.edit_mode = False
        self.buttons: list[ResizableDraggableButton] = []
        self._rel_geometries: dict[str, tuple[float, float, float, float]] = {}
        self.editor_window: ExcelWorkbookWindow | None = None

        self.setWindowTitle("المصنف — الشاشة الرئيسية")
        self._fit_to_screen()

        self.bg_label = QLabel(self)
        self.bg_label.setGeometry(0, 0, self.width(), self.height())

        self._create_buttons()
        self._create_edit_toolbar()
        self._load_background(self.image_path)
        self._load_saved_layout()
        self._setup_shortcuts()

    def _fit_to_screen(self) -> None:
        screen = QApplication.primaryScreen()
        if screen is not None:
            avail: QRect = screen.availableGeometry()
            w = max(800, int(avail.width() * 0.85))
            h = max(520, int(avail.height() * 0.85))
            self.resize(w, h)
            self.move(
                avail.x() + (avail.width() - w) // 2,
                avail.y() + (avail.height() - h) // 2,
            )
        else:
            self.resize(1200, 720)

    def _load_background(self, image_path: str | None) -> None:
        if image_path and os.path.exists(image_path):
            if getattr(self, "_cached_bg_path", None) != image_path:
                self._cached_bg_path = image_path
                self._cached_bg_pixmap = QPixmap(image_path)
            pixmap = self._cached_bg_pixmap
            if not pixmap.isNull():
                self.has_bg_image = True
                scaled = pixmap.scaled(
                    self.size(),
                    Qt.AspectRatioMode.IgnoreAspectRatio,
                    Qt.TransformationMode.SmoothTransformation,
                )
                self.bg_label.setStyleSheet("")
                self.bg_label.setText("")
                self.bg_label.setPixmap(scaled)
                for btn in self.buttons:
                    btn.set_has_bg_image(True)
                return

        # معالجة غياب الصورة المحلية بعرض خلفية أنيقة وأزرار واضحة
        self.has_bg_image = False
        self.bg_label.clear()
        self.bg_label.setStyleSheet(
            "QLabel { background: qlineargradient(x1:0, y1:0, x2:1, y2:1, "
            "stop:0 #0B2E1B, stop:0.5 #0F172A, stop:1 #111827); "
            "color: #E2E8F0; font-size: 13px; padding: 18px; }"
        )
        self.bg_label.setAlignment(Qt.AlignmentFlag.AlignTop | Qt.AlignmentFlag.AlignHCenter)
        self.bg_label.setText("المصنف — الشاشة الرئيسية (انقر بالزر الأيمن أو F2 لتعيين صورة خلفية)")
        for btn in self.buttons:
            btn.set_has_bg_image(False)

    def _create_buttons(self) -> None:
        specs = [
            ("home", "الصفحة الرئيسية"),
            ("new", "جديد"),
            ("open", "فتح"),
            ("account", "حساب"),
            ("feedback", "ملاحظات"),
            ("options", "خيارات"),
            ("blank_workbook", "مصنف جديد فارغ"),
            ("recent", "الأخيرة"),
            ("pinned", "مثبّت"),
            ("more_workbooks", "مصنفات إضافية"),
        ]

        for btn_id, label in specs:
            btn = ResizableDraggableButton(btn_id, label, self)
            btn.clicked.connect(lambda checked=False, b_id=btn_id: self.on_button_clicked(b_id))
            self.buttons.append(btn)

        self._place_buttons_in_center()

    def _place_buttons_in_center(self) -> None:
        cols = 3
        btn_w, btn_h = 155, 52
        gap_x, gap_y = 14, 14
        rows = (len(self.buttons) + cols - 1) // cols

        total_w = cols * btn_w + (cols - 1) * gap_x
        total_h = rows * btn_h + (rows - 1) * gap_y
        start_x = (self.width() - total_w) // 2
        start_y = (self.height() - total_h) // 2

        for idx, btn in enumerate(self.buttons):
            r = idx // cols
            c = idx % cols
            btn.setGeometry(
                start_x + c * (btn_w + gap_x),
                start_y + r * (btn_h + gap_y),
                btn_w,
                btn_h,
            )
            self.update_button_ratio(btn)

    def _create_edit_toolbar(self) -> None:
        """شريط تحكم يظهر فقط أثناء وضع التعديل."""
        self.toolbar = QFrame(self)
        self.toolbar.setStyleSheet("""
            QFrame {
                background-color: rgba(15, 23, 42, 225);
                border: 1px solid rgba(0, 220, 255, 160);
                border-radius: 8px;
            }
            QPushButton {
                background-color: #107C41;
                color: white;
                border: none;
                border-radius: 5px;
                padding: 6px 12px;
                font-size: 12px;
                font-weight: bold;
            }
            QPushButton:hover {
                background-color: #0B5D30;
            }
        """)
        layout = QHBoxLayout(self.toolbar)
        layout.setContentsMargins(8, 6, 8, 6)
        layout.setSpacing(8)

        btn_change_img = QPushButton("تغيير الخلفية", self.toolbar)
        btn_change_img.clicked.connect(self.change_background_image)

        btn_clear_img = QPushButton("إزالة الخلفية", self.toolbar)
        btn_clear_img.clicked.connect(self.clear_background_image)

        btn_reset = QPushButton("إعادة الترتيب للوسط", self.toolbar)
        btn_reset.clicked.connect(self.reset_positions)

        btn_done = QPushButton("حفظ وإخفاء التعديل (F2)", self.toolbar)
        btn_done.clicked.connect(self.toggle_edit_mode)

        layout.addWidget(btn_change_img)
        layout.addWidget(btn_clear_img)
        layout.addWidget(btn_reset)
        layout.addWidget(btn_done)

        self.toolbar.adjustSize()
        self.toolbar.move(14, 14)
        self.toolbar.hide()

    def _setup_shortcuts(self) -> None:
        QShortcut(QKeySequence("F2"), self).activated.connect(self.toggle_edit_mode)
        QShortcut(QKeySequence("Ctrl+Z, A"), self).activated.connect(self.toggle_edit_mode)
        QShortcut(QKeySequence("Ctrl+A, L"), self).activated.connect(lambda: self.save_layout(silent=False))

    def contextMenuEvent(self, event) -> None:
        menu = QMenu(self)
        a_chg = menu.addAction("🖼️ تعيين / تغيير صورة الخلفية...")
        a_clr = menu.addAction("🧹 إزالة صورة الخلفية") if self.has_bg_image else None
        menu.addSeparator()
        a_edit = menu.addAction("✋ تبديل وضع تعديل الأزرار (F2)")
        a_rst = menu.addAction("↺ إعادة ترتيب الأزرار للوسط")

        chosen = menu.exec(event.globalPos())
        if chosen == a_chg:
            self.change_background_image()
        elif a_clr and chosen == a_clr:
            self.clear_background_image()
        elif chosen == a_edit:
            self.toggle_edit_mode()
        elif chosen == a_rst:
            self.reset_positions()

    def toggle_edit_mode(self) -> None:
        self.edit_mode = not self.edit_mode
        for btn in self.buttons:
            btn.set_edit_mode(self.edit_mode)

        if self.edit_mode:
            self.toolbar.show()
            self.toolbar.raise_()
        else:
            self.toolbar.hide()
            self.save_layout(silent=False)

    def change_background_image(self) -> None:
        new_path = pick_image_from_computer()
        if new_path and os.path.exists(new_path):
            self.image_path = new_path
            self._load_background(new_path)
            self.save_layout(silent=False)

    def clear_background_image(self) -> None:
        self.image_path = None
        self._load_background(None)
        self.save_layout(silent=False)

    def reset_positions(self) -> None:
        self._place_buttons_in_center()
        self.save_layout(silent=False)

    def update_button_ratio(self, btn: ResizableDraggableButton) -> None:
        w = max(1, self.width())
        h = max(1, self.height())
        self._rel_geometries[btn.key_id] = (
            btn.x() / w,
            btn.y() / h,
            btn.width() / w,
            btn.height() / h,
        )

    def _apply_ratios_to_buttons(self) -> None:
        w, h = self.width(), self.height()
        for btn in self.buttons:
            ratio = self._rel_geometries.get(btn.key_id)
            if ratio:
                rx, ry, rw, rh = ratio
                btn.setGeometry(
                    int(round(rx * w)),
                    int(round(ry * h)),
                    max(btn.MIN_WIDTH, int(round(rw * w))),
                    max(btn.MIN_HEIGHT, int(round(rh * h))),
                )

    def save_layout(self, silent: bool = True) -> None:
        buttons_data = {}
        for btn in self.buttons:
            self.update_button_ratio(btn)
            rx, ry, rw, rh = self._rel_geometries[btn.key_id]
            buttons_data[btn.key_id] = {
                "rx": round(rx, 6),
                "ry": round(ry, 6),
                "rw": round(rw, 6),
                "rh": round(rh, 6),
            }

        data = {
            "image_path": self.image_path or "",
            "buttons": buttons_data,
        }
        tmp = LAYOUT_FILE + ".tmp"
        try:
            os.makedirs(os.path.dirname(LAYOUT_FILE), exist_ok=True)
            with open(tmp, "w", encoding="utf-8") as f:
                json.dump(data, f, ensure_ascii=False, indent=2)
            os.replace(tmp, LAYOUT_FILE)
        except OSError as e:
            get_stability().log_improvement(
                f"[تعثر حفظ تخطيط الواجهة] {e} | التوصية: التحقق من صلاحيات الكتابة في مجلد الإعدادات."
            )
            if os.path.exists(tmp):
                try:
                    os.remove(tmp)
                except OSError:
                    pass

        if not silent:
            print(f"[تم الحفظ]: تم حفظ الترتيب تلقائياً في {LAYOUT_FILE}")

    def _load_saved_layout(self) -> None:
        if not os.path.exists(LAYOUT_FILE):
            return
        try:
            with open(LAYOUT_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
            saved_btns = data.get("buttons", {})
            for btn in self.buttons:
                cfg = saved_btns.get(btn.key_id)
                if not cfg:
                    continue
                if "rx" in cfg:
                    self._rel_geometries[btn.key_id] = (
                        float(cfg["rx"]),
                        float(cfg["ry"]),
                        float(cfg["rw"]),
                        float(cfg["rh"]),
                    )
                else:
                    win_w = max(1, self.width())
                    win_h = max(1, self.height())
                    self._rel_geometries[btn.key_id] = (
                        int(cfg.get("x", btn.x())) / win_w,
                        int(cfg.get("y", btn.y())) / win_h,
                        int(cfg.get("width", btn.width())) / win_w,
                        int(cfg.get("height", btn.height())) / win_h,
                    )
            if self.has_bg_image:
                self._apply_ratios_to_buttons()
        except (OSError, ValueError, TypeError) as e:
            get_stability().log_improvement(
                f"[تعثر قراءة ملف layout.json] {e} | التوصية: إعادة حفظ التخطيط الافتراضي."
            )

    def resizeEvent(self, event) -> None:
        self.bg_label.resize(self.size())
        self._load_background(self.image_path)
        if self.has_bg_image:
            self._apply_ratios_to_buttons()
        super().resizeEvent(event)

    def closeEvent(self, event) -> None:
        self.save_layout(silent=True)
        super().closeEvent(event)

    def on_button_clicked(self, button_id: str) -> None:
        if self.edit_mode:
            return

        try:
            if button_id in ("blank_workbook", "new"):
                with measure_block("فتح مصنف جديد فارغ", threshold_ms=800, tip="مراجعة تهيئة الجداول الأولية"):
                    self.editor_window = ExcelWorkbookWindow(open_on_start=False, home_window=self)
                    self._open_editors = getattr(self, "_open_editors", [])
                    self._open_editors.append(self.editor_window)
                    self.editor_window.show()

            elif button_id in ("open", "more_workbooks"):
                with measure_block("فتح مصنف موجود", threshold_ms=1000, tip="تحميل البيانات الكبيرة في خيط خلفي"):
                    self.editor_window = ExcelWorkbookWindow(open_on_start=True, home_window=self)
                    self._open_editors = getattr(self, "_open_editors", [])
                    self._open_editors.append(self.editor_window)
                    self.editor_window.show()

            elif button_id == "options":
                dlg = SettingsDialog(self)
                if self.editor_window is not None:
                    dlg.settings_updated.connect(self.editor_window._on_settings_updated)
                dlg.exec()

            elif button_id == "home":
                pass
            elif button_id == "recent":
                QMessageBox.information(self, "معلومة", "هذه الوظيفة غير متوفرة في النسخة الحالية؛ لم يتم تنفيذ أي إجراء.")
            elif button_id == "pinned":
                QMessageBox.information(self, "معلومة", "هذه الوظيفة غير متوفرة في النسخة الحالية؛ لم يتم تنفيذ أي إجراء.")
            elif button_id == "account":
                QMessageBox.information(self, "معلومة", "هذه الوظيفة غير متوفرة في النسخة الحالية؛ لم يتم تنفيذ أي إجراء.")
            elif button_id == "feedback":
                QMessageBox.information(self, "معلومة", "هذه الوظيفة غير متوفرة في النسخة الحالية؛ لم يتم تنفيذ أي إجراء.")
        except Exception as e:
            get_stability().log_critical(
                title=f"خطأ عند الضغط على زر ({button_id})",
                details=str(e),
                traceback_text=traceback.format_exc(),
                show_popup=True,
            )


def pick_image_from_computer() -> str | None:
    file_path, _ = QFileDialog.getOpenFileName(
        None,
        "اختر صورة الخلفية (أو اضغط إلغاء للاستمرار بالخلفية الافتراضية)",
        "",
        "Images (*.png *.jpg *.jpeg *.bmp *.webp);;All Files (*)",
    )
    return file_path if file_path else None


def get_initial_image() -> str | None:
    """استرجاع الصورة المحفوظة إن وجدت على الجهاز، ومعالجة غيابها بأمان."""
    if os.path.exists(LAYOUT_FILE):
        try:
            with open(LAYOUT_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
            saved_img = data.get("image_path")
            if isinstance(saved_img, str) and saved_img.strip() and os.path.exists(saved_img):
                return saved_img
            # في حال وجود layout.json مع غياب الصورة محلياً نستمر بالخلفية الافتراضية
            return None
        except (OSError, ValueError, TypeError):
            return None
    return None


if __name__ == "__main__":
    app = QApplication(sys.argv)
    stability = install_stability_hooks("ExcelWorkbookApp")
    selected_image = get_initial_image()
    window = TransparentOverlayApp(selected_image)
    window.show()
    sys.exit(app.exec())
