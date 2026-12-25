"""
ai_chat_panel.py
واجهة المساعد الذكي الاحترافية المدمجة:
- فقاعات دردشة متقدمة (زر نسخ بالرأس + صناديق أكواد/برومبت منسقة + معاينة الصور + إعادة المحاولة).
- تمرير سلس بعجلة الماوس من أي نقطة فوق الفقاعات.
- شريط أزرار سريعة ذكية فوق الإدخال (نسّق / افحص / رسم / أصلح خلية).
- شريط رأس نظيف يضم السجل، محادثة جديدة، الوصفات، البحث 🌐، الصوت المباشر 🗣️، الموديل، الوضع، والإعدادات.
- حقل إدخال يضم (+)، المايكروفون 🎤، وزر الإرسال/الإيقاف.
"""

import datetime
import math
import html
import json
import os
import re
import time
import xml.etree.ElementTree as ET
import zipfile

from PySide6.QtCore import QEvent, QObject, QPoint, QTimer, Qt, Signal
from PySide6.QtGui import QFont, QKeyEvent, QPixmap, QTextOption
from PySide6.QtWidgets import (
    QApplication,
    QCheckBox,
    QDialog,
    QFileDialog,
    QFrame,
    QHBoxLayout,
    QInputDialog,
    QLabel,
    QListWidget,
    QListWidgetItem,
    QMenu,
    QPushButton,
    QScrollArea,
    QSizePolicy,
    QStackedWidget,
    QTextEdit,
    QTextBrowser,
    QVBoxLayout,
    QWidget,
)

from ai_settings import (
    AISettingsDialog,
    PROVIDERS,
    clear_all_chats,
    delete_chat_session,
    detect_capabilities,
    get_api_key,
    load_ai_config,
    load_all_chats,
    save_ai_config,
    save_chat_session,
)
from ai_worker import AIChatWorker, AIImageGenWorker, GENERATED_IMAGES_DIR
from formulas_engine import col_index_to_letter
from i18n import is_rtl
from theme_icons import get_dialog_stylesheet
from web_search_service import result_message

try:
    from PySide6.QtMultimedia import QCamera, QImageCapture, QMediaCaptureSession, QMediaDevices
    from PySide6.QtMultimediaWidgets import QVideoWidget
    HAS_MULTIMEDIA = True
except ImportError:
    HAS_MULTIMEDIA = False


_FENCE = "`" * 3
MAX_ATTACHED_TEXT_CHARS = 500_000  # حد كبير يسمح بقراءة كتاب كامل تقريباً
MAX_PDF_PAGES = 1500


def _extract_text_actions_status(raw_reply: str) -> tuple[str, list[dict], bool]:
    """استخراج النص النظيف والأوامر من رد الذكاء مع كشف كتل JSON المعطوبة."""
    actions: list[dict] = []
    clean_text = raw_reply
    had_bad_json = False

    pattern = rf"{_FENCE}(?:json)?\s*([\s\S]*?){_FENCE}"
    blocks = list(re.finditer(pattern, raw_reply, re.IGNORECASE))
    if blocks:
        for m in blocks:
            raw_block = m.group(1).strip()
            is_json_tag = m.group(0).lower().startswith(f"{_FENCE}json")
            try:
                parsed = json.loads(raw_block)
                matched = []
                if isinstance(parsed, dict):
                    if isinstance(parsed.get("actions"), list):
                        matched = [a for a in parsed["actions"] if isinstance(a, dict)]
                    elif "action" in parsed:
                        matched = [parsed]
                elif isinstance(parsed, list):
                    matched = [a for a in parsed if isinstance(a, dict)]

                example_context = raw_reply[:m.start()].lower()
                is_example = any(word in example_context for word in ("مثال", "للتوضيح", "example", "illustration"))
                if matched and is_example and not (isinstance(parsed, dict) and isinstance(parsed.get("actions"), list)):
                    matched = []
                if matched:
                    actions.extend(matched)
                    clean_text = clean_text.replace(m.group(0), "")
                # Non-action JSON is an explanation/example and stays visible.
            except Exception:
                if is_json_tag or raw_block.startswith("{") or raw_block.startswith("["):
                    had_bad_json = True
                    clean_text = clean_text.replace(m.group(0), "")
        clean_text = clean_text.strip()
    else:
        stripped = raw_reply.strip()
        if stripped.startswith("{") and stripped.endswith("}"):
            try:
                parsed = json.loads(stripped)
                if isinstance(parsed, dict):
                    if isinstance(parsed.get("actions"), list):
                        actions.extend([a for a in parsed["actions"] if isinstance(a, dict)])
                        clean_text = ""
                    elif "action" in parsed:
                        actions.append(parsed)
                        clean_text = ""
            except Exception:
                had_bad_json = True

    return clean_text, actions, had_bad_json


def extract_text_and_actions(raw_reply: str) -> tuple[str, list[dict]]:
    clean_text, actions, _ = _extract_text_actions_status(raw_reply)
    return clean_text, actions


def _extract_docx_text(file_path: str) -> str:
    try:
        import docx
        doc = docx.Document(file_path)
        parts = [p.text.strip() for p in doc.paragraphs if p.text and p.text.strip()]
        for tbl in doc.tables:
            for row in tbl.rows:
                vals = [cell.text.strip().replace("\n", " ") for cell in row.cells]
                if any(vals):
                    parts.append(" | ".join(vals))
        return "\n".join(parts)[:MAX_ATTACHED_TEXT_CHARS]
    except ImportError:
        pass
    except Exception:
        pass

    try:
        w_ns = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
        with zipfile.ZipFile(file_path, "r") as zf:
            if "word/document.xml" not in zf.namelist():
                return ""
            root = ET.fromstring(zf.read("word/document.xml"))
        lines: list[str] = []
        body = root.find(f"{w_ns}body")
        if body is None:
            return ""
        for child in body:
            if child.tag == f"{w_ns}p":
                txt = "".join(t.text or "" for t in child.iter(f"{w_ns}t")).strip()
                if txt:
                    lines.append(txt)
            elif child.tag == f"{w_ns}tbl":
                for tr in child.findall(f".//{w_ns}tr"):
                    cells = []
                    for tc in tr.findall(f"{w_ns}tc"):
                        c_txt = " ".join(
                            "".join(t.text or "" for t in p.iter(f"{w_ns}t")).strip()
                            for p in tc.findall(f"{w_ns}p")
                        ).strip()
                        cells.append(c_txt)
                    if any(cells):
                        lines.append(" | ".join(cells))
        return "\n".join(lines)[:MAX_ATTACHED_TEXT_CHARS]
    except Exception:
        return ""


def _extract_pdf_text(file_path: str) -> tuple[str, bool]:
    for mod_name in ("pypdf", "pdfplumber"):
        try:
            if mod_name == "fitz":
                import fitz
                with fitz.open(file_path) as doc:
                    pages = [page.get_text("text") for page in doc[:MAX_PDF_PAGES]]
                return "\n".join(pages).strip()[:MAX_ATTACHED_TEXT_CHARS], True
            if mod_name == "pypdf":
                import pypdf
                reader = pypdf.PdfReader(file_path)
                pages = [(p.extract_text() or "") for p in reader.pages[:MAX_PDF_PAGES]]
                return "\n".join(pages).strip()[:MAX_ATTACHED_TEXT_CHARS], True
            if mod_name == "PyPDF2":
                import PyPDF2
                reader = PyPDF2.PdfReader(file_path)
                pages = [(p.extract_text() or "") for p in reader.pages[:MAX_PDF_PAGES]]
                return "\n".join(pages).strip()[:MAX_ATTACHED_TEXT_CHARS], True
            if mod_name == "pdfplumber":
                import pdfplumber
                with pdfplumber.open(file_path) as pdf:
                    pages = [(p.extract_text() or "") for p in pdf.pages[:MAX_PDF_PAGES]]
                return "\n".join(pages).strip()[:MAX_ATTACHED_TEXT_CHARS], True
        except ImportError:
            continue
        except Exception:
            continue
    return "", False


def read_attached_file_text(file_path: str) -> str:
    if not file_path or not os.path.exists(file_path):
        return ""
    low = file_path.lower()
    if low.endswith(".docx"):
        return _extract_docx_text(file_path)
    if low.endswith(".pdf"):
        text, _ = _extract_pdf_text(file_path)
        return text
    if low.endswith(".xlsx"):
        try:
            from fast_xlsx import workbook_to_text
            fast_text = workbook_to_text(
                file_path, max_sheets=20, max_rows=1000, max_cols=60,
                max_chars=MAX_ATTACHED_TEXT_CHARS,
            )
            if fast_text:
                return fast_text
        except Exception:
            pass
        try:
            import openpyxl
            wb = openpyxl.load_workbook(file_path, data_only=True)
            sections: list[str] = []
            for sname in wb.sheetnames[:20]:
                ws = wb[sname]
                lines = []
                for row in ws.iter_rows(max_row=1000, max_col=60, values_only=True):
                    vals = ["" if v is None else str(v) for v in row]
                    if any(vals):
                        lines.append(" | ".join(vals))
                if lines:
                    sections.append(f"[{sname}]\n" + "\n".join(lines))
            return "\n\n".join(sections)[:MAX_ATTACHED_TEXT_CHARS]
        except Exception:
            return ""
    if low.endswith(".doc"):
        return ""
    try:
        with open(file_path, "r", encoding="utf-8-sig", errors="replace") as f:
            return f.read(MAX_ATTACHED_TEXT_CHARS)
    except Exception:
        return ""


class ChatHistoryDialog(QDialog):
    chat_selected = Signal(dict)

    def __init__(self, theme: str = "pearl_day", lang: str = "ar", parent=None):
        super().__init__(parent)
        self.theme = theme
        self.lang = lang
        ar = (lang == "ar")
        self.setWindowTitle("📜 سجل المحادثات" if ar else "📜 Chat History")
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft if is_rtl(lang) else Qt.LayoutDirection.LeftToRight)
        self.resize(440, 420)
        self.setStyleSheet(get_dialog_stylesheet(theme))
        self._build_ui()

    def _build_ui(self) -> None:
        ar = (self.lang == "ar")
        layout = QVBoxLayout(self)

        self.list_widget = QListWidget(self)
        bg = "#F8FAFC" if self.theme == "pearl_day" else "#141E1C"
        fg = "#0F172A" if self.theme == "pearl_day" else "#F8FAFC"
        self.list_widget.setStyleSheet(f"QListWidget {{ background-color: {bg}; color: {fg}; border-radius: 8px; padding: 4px; }}")
        self.list_widget.itemDoubleClicked.connect(self._open_selected)
        layout.addWidget(self.list_widget, 1)

        btns = QHBoxLayout()
        b_open = QPushButton("فتح المحادثة" if ar else "Open Chat", self)
        b_open.clicked.connect(self._open_selected)
        b_del = QPushButton("حذف المحدد" if ar else "Delete Selected", self)
        b_del.setProperty("class", "DangerBtn")
        b_del.clicked.connect(self._delete_selected)
        b_clr = QPushButton("مسح الكل" if ar else "Clear All", self)
        b_clr.setProperty("class", "DangerBtn")
        b_clr.clicked.connect(self._clear_all)
        btns.addWidget(b_open)
        btns.addWidget(b_del)
        btns.addWidget(b_clr)
        layout.addLayout(btns)
        self._reload()

    def _reload(self) -> None:
        self.list_widget.clear()
        for ch in load_all_chats():
            title = ch.get("title", "محادثة")
            dt = ch.get("updated_at", "")
            cnt = len(ch.get("messages", []))
            item = QListWidgetItem(f"💬 {title}   ({cnt})  —  {dt}")
            item.setData(Qt.ItemDataRole.UserRole, ch)
            self.list_widget.addItem(item)

    def _open_selected(self) -> None:
        item = self.list_widget.currentItem()
        if item:
            self.chat_selected.emit(item.data(Qt.ItemDataRole.UserRole))
            self.accept()

    def _delete_selected(self) -> None:
        item = self.list_widget.currentItem()
        if item:
            delete_chat_session(item.data(Qt.ItemDataRole.UserRole).get("id", ""))
            self._reload()

    def _clear_all(self) -> None:
        clear_all_chats()
        self._reload()


class CameraCaptureDialog(QDialog):
    captured = Signal(str)

    def __init__(self, theme: str = "pearl_day", lang: str = "ar", parent=None):
        super().__init__(parent)
        self.theme = theme
        self.lang = lang
        self.camera = None
        self.image_capture = None
        ar = (lang == "ar")
        self.setWindowTitle("📷 الكاميرا والتقاط الصورة" if ar else "📷 Camera & Screen Capture")
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft if is_rtl(lang) else Qt.LayoutDirection.LeftToRight)
        self.resize(480, 380)
        self.setStyleSheet(get_dialog_stylesheet(theme))
        self._build_ui()

    def _build_ui(self) -> None:
        ar = (self.lang == "ar")
        layout = QVBoxLayout(self)
        self.has_cam = False

        if HAS_MULTIMEDIA:
            cams = QMediaDevices.videoInputs()
            if cams:
                self.has_cam = True
                self.video_widget = QVideoWidget(self)
                layout.addWidget(self.video_widget, 1)
                self.camera = QCamera(cams[0], self)
                self.session = QMediaCaptureSession(self)
                self.image_capture = QImageCapture(self)
                self.image_capture.imageSaved.connect(self._on_cam_saved)
                self.session.setCamera(self.camera)
                self.session.setVideoOutput(self.video_widget)
                self.session.setImageCapture(self.image_capture)
                self.camera.start()

        if not self.has_cam:
            lbl = QLabel(
                "لم يتم العثور على كاميرا متصلة.\nيمكنك التقاط صورة مباشرة لشاشة الجدول وإرسالها للذكاء!"
                if ar else "No camera detected. Capture your screen directly!",
                self,
            )
            lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
            lbl.setWordWrap(True)
            layout.addWidget(lbl, 1)

        btns = QHBoxLayout()
        if self.has_cam:
            b_snap = QPushButton("📸 التقاط من الكاميرا" if ar else "📸 Capture Camera", self)
            b_snap.clicked.connect(self._snap_camera)
            btns.addWidget(b_snap)
        b_scr = QPushButton("🖥️ التقاط صورة الشاشة" if ar else "🖥️ Capture Screen", self)
        b_scr.clicked.connect(self._snap_screen)
        btns.addWidget(b_scr)
        layout.addLayout(btns)

    def _out_path(self) -> str:
        os.makedirs(GENERATED_IMAGES_DIR, exist_ok=True)
        return os.path.join(GENERATED_IMAGES_DIR, f"capture_{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}.png")

    def _snap_camera(self) -> None:
        if self.image_capture:
            self.image_capture.captureToFile(self._out_path())

    def _on_cam_saved(self, _req_id: int, file_path: str) -> None:
        self.captured.emit(file_path)
        self.accept()

    def _snap_screen(self) -> None:
        self.hide()
        QTimer.singleShot(180, self._do_grab)

    def _do_grab(self) -> None:
        screen = QApplication.primaryScreen()
        if screen:
            path = self._out_path()
            screen.grabWindow(0).save(path, "PNG")
            self.captured.emit(path)
        self.accept()

    def closeEvent(self, event) -> None:
        if self.camera:
            self.camera.stop()
        super().closeEvent(event)


class PlusToolsPopup(QFrame):
    pick_file_clicked = Signal()
    camera_clicked = Signal()
    pick_image_clicked = Signal()
    gen_image_clicked = Signal()
    smart_table_clicked = Signal()
    thinking_toggled = Signal(bool)
    settings_clicked = Signal()

    def __init__(self, theme: str, lang: str, caps: dict, is_thinking: bool, parent=None):
        super().__init__(parent, Qt.WindowType.Popup | Qt.WindowType.FramelessWindowHint)
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft if is_rtl(lang) else Qt.LayoutDirection.LeftToRight)
        self.setFixedWidth(310)
        ar = (lang == "ar")
        align_dir = "right" if ar else "left"

        if theme == "pearl_day":
            self.setStyleSheet(f"""
                QFrame#PlusSheet {{ background-color: #FFFFFF; border: 1.5px solid #107C41; border-radius: 18px; }}
                QPushButton.TileBtn {{
                    background-color: #F1F5F9; color: #0F172A; border: 1px solid #CBD5E1;
                    border-radius: 14px; padding: 10px 6px; font-weight: bold; font-size: 11px;
                }}
                QPushButton.TileBtn:hover {{ background-color: #D1FAE5; border: 1px solid #107C41; }}
                QPushButton.TileBtn:disabled {{ background-color: #E2E8F0; color: #94A3B8; border: 1px solid #CBD5E1; }}
                QPushButton.RowBtn {{
                    background-color: transparent; color: #0F172A; border: none; border-radius: 10px;
                    padding: 8px 10px; font-weight: bold; font-size: 12px; text-align: {align_dir};
                }}
                QPushButton.RowBtn:hover {{ background-color: #F1F5F9; }}
                QPushButton.RowBtn:disabled {{ color: #94A3B8; }}
                QLabel {{ color: #475569; font-size: 10px; background: transparent; border: none; }}
                QCheckBox {{ color: #0F172A; font-weight: bold; font-size: 12px; spacing: 8px; padding: 6px 10px; }}
                QCheckBox::indicator {{ width: 34px; height: 18px; border-radius: 9px; background: #CBD5E1; }}
                QCheckBox::indicator:checked {{ background: #107C41; }}
            """)
        else:
            self.setStyleSheet(f"""
                QFrame#PlusSheet {{ background-color: #1A1D21; border: 1px solid #333942; border-radius: 18px; }}
                QPushButton.TileBtn {{
                    background-color: #262A30; color: #F1F5F9; border: 1px solid #353B44;
                    border-radius: 14px; padding: 10px 6px; font-weight: bold; font-size: 11px;
                }}
                QPushButton.TileBtn:hover {{ background-color: #107C41; border: 1px solid #22C55E; }}
                QPushButton.TileBtn:disabled {{ background-color: #1F2226; color: #525866; border: 1px solid #2A2E33; }}
                QPushButton.RowBtn {{
                    background-color: transparent; color: #F1F5F9; border: none; border-radius: 10px;
                    padding: 8px 10px; font-weight: bold; font-size: 12px; text-align: {align_dir};
                }}
                QPushButton.RowBtn:hover {{ background-color: #262A30; }}
                QPushButton.RowBtn:disabled {{ color: #525866; }}
                QLabel {{ color: #94A3B8; font-size: 10px; background: transparent; border: none; }}
                QCheckBox {{ color: #F1F5F9; font-weight: bold; font-size: 12px; spacing: 8px; padding: 6px 10px; }}
                QCheckBox::indicator {{ width: 34px; height: 18px; border-radius: 9px; background: #374151; }}
                QCheckBox::indicator:checked {{ background: #22C55E; }}
            """)

        self.setObjectName("PlusSheet")
        v = QVBoxLayout(self)
        v.setContentsMargins(12, 12, 12, 12)
        v.setSpacing(6)

        tiles = QHBoxLayout()
        tiles.setSpacing(8)

        b_files = QPushButton("📎\n" + ("الملفات" if ar else "Files"), self)
        b_files.setProperty("class", "TileBtn")
        b_files.setFixedHeight(64)
        b_files.setToolTip("Word (.docx), PDF, Excel, CSV, TXT" if ar else "Word, PDF, Excel, CSV, TXT")
        b_files.clicked.connect(lambda: (self.close(), self.pick_file_clicked.emit()))

        b_cam = QPushButton("📷\n" + ("الكاميرا" if ar else "Camera"), self)
        b_cam.setProperty("class", "TileBtn")
        b_cam.setFixedHeight(64)
        b_cam.setEnabled(caps["vision"])
        if not caps["vision"]:
            b_cam.setToolTip(caps["vision_reason"])
        b_cam.clicked.connect(lambda: (self.close(), self.camera_clicked.emit()))

        b_imgs = QPushButton("🖼️\n" + ("الصور" if ar else "Images"), self)
        b_imgs.setProperty("class", "TileBtn")
        b_imgs.setFixedHeight(64)
        b_imgs.setEnabled(caps["vision"])
        if not caps["vision"]:
            b_imgs.setToolTip(caps["vision_reason"])
        b_imgs.clicked.connect(lambda: (self.close(), self.pick_image_clicked.emit()))

        tiles.addWidget(b_files)
        tiles.addWidget(b_cam)
        tiles.addWidget(b_imgs)
        v.addLayout(tiles)
        v.addSpacing(4)

        b_gen = QPushButton(("🎨  إنشاء الصور وتعديلها" if ar else "🎨  Generate & Edit Images"), self)
        b_gen.setProperty("class", "RowBtn")
        b_gen.setEnabled(caps["image_gen"])
        if not caps["image_gen"]:
            b_gen.setToolTip(caps["image_gen_reason"])
        b_gen.clicked.connect(lambda: (self.close(), self.gen_image_clicked.emit()))
        v.addWidget(b_gen)

        b_tbl = QPushButton(("📊  تصنيع جدول ذكي في الورقة" if ar else "📊  Auto-Build Smart Table"), self)
        b_tbl.setProperty("class", "RowBtn")
        b_tbl.clicked.connect(lambda: (self.close(), self.smart_table_clicked.emit()))
        v.addWidget(b_tbl)

        self.chk_think = QCheckBox("🧠  وضع التفكير العميق" if ar else "🧠  Deep Thinking Mode", self)
        self.chk_think.setChecked(is_thinking)
        self.chk_think.toggled.connect(self.thinking_toggled.emit)
        v.addWidget(self.chk_think)

        b_cfg = QPushButton(("⚙️  إعدادات المزود والمفتاح" if ar else "⚙️  Provider & API Key Settings"), self)
        b_cfg.setProperty("class", "RowBtn")
        b_cfg.clicked.connect(lambda: (self.close(), self.settings_clicked.emit()))
        v.addWidget(b_cfg)


class ChatInputBox(QTextEdit):
    send_pressed = Signal()

    def keyPressEvent(self, event: QKeyEvent) -> None:
        if event.key() in (Qt.Key.Key_Return, Qt.Key.Key_Enter) and not (event.modifiers() & Qt.KeyboardModifier.ShiftModifier):
            event.accept()
            self.send_pressed.emit()
            return
        super().keyPressEvent(event)


class _ChatWheelFilter(QObject):
    """يمرّر حركة عجلة الماوس من أي نقطة داخل الفقاعات إلى شريط تمرير المحادثة."""

    def __init__(self, scroll_area: QScrollArea, parent=None):
        super().__init__(parent)
        self.scroll_area = scroll_area

    def eventFilter(self, obj, event) -> bool:
        if event.type() == QEvent.Type.Wheel:
            sb = self.scroll_area.verticalScrollBar()
            delta = event.angleDelta().y()
            if delta != 0:
                sb.setValue(sb.value() - int(delta * 0.65))
                return True
        return super().eventFilter(obj, event)


def _format_inline_rich(text: str, is_dark: bool) -> str:
    escaped = html.escape(text)
    code_bg = "#1E293B" if is_dark else "#E2E8F0"
    code_fg = "#FDE68A" if is_dark else "#065F46"
    escaped = re.sub(r"\*\*(.+?)\*\*", r"<b>\1</b>", escaped)
    escaped = re.sub(
        r"`([^`]+)`",
        rf"<code style='background-color:{code_bg};color:{code_fg};padding:1px 4px;border-radius:3px;font-family:Consolas,monospace;'>\1</code>",
        escaped,
    )
    return escaped.replace("\n", "<br>")


def _split_text_and_code_boxes(text: str) -> list[tuple[str, str, str]]:
    """تقسيم الرد إلى نصوص عادية وصناديق أكواد/برومبت مستقلة."""
    pattern = re.compile(r"```([a-zA-Z0-9_\-\u0600-\u06FF]*)\s*\n?([\s\S]*?)```")
    parts: list[tuple[str, str, str]] = []
    pos = 0
    for m in pattern.finditer(text):
        if m.start() > pos:
            chunk = text[pos:m.start()].strip()
            if chunk:
                parts.append(("text", "", chunk))
        lang_tag = (m.group(1) or "code / prompt").strip()
        code_body = m.group(2).strip("\n")
        parts.append(("code", lang_tag, code_body))
        pos = m.end()
    if pos < len(text):
        tail = text[pos:].strip()
        if tail:
            parts.append(("text", "", tail))
    if not parts and text.strip():
        parts.append(("text", "", text))
    return parts


class _GrowingChatText(QTextBrowser):
    def __init__(self, text, parent=None, rich=True):
        super().__init__(parent)
        self.setReadOnly(True)
        self.setOpenLinks(False)
        self.setOpenExternalLinks(False)
        self.setFrameShape(QFrame.Shape.NoFrame)
        self.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)
        self.setMinimumWidth(0)
        self.document().setDocumentMargin(2)
        option = self.document().defaultTextOption()
        option.setWrapMode(QTextOption.WrapMode.WrapAtWordBoundaryOrAnywhere)
        self.document().setDefaultTextOption(option)
        if rich:
            self.setHtml(text)
        else:
            self.setPlainText(text)
        self.document().contentsChanged.connect(self._fit_height)

    def _fit_height(self):
        width = max(12, self.viewport().width())
        self.document().setTextWidth(width)
        height = max(24, math.ceil(self.document().size().height()) + 6)
        if height != self.height():
            self.setFixedHeight(height)
            self.updateGeometry()

    def resizeEvent(self, event):
        super().resizeEvent(event)
        self._fit_height()

    def showEvent(self, event):
        super().showEvent(event)
        self._fit_height()


class ChatBubbleWidget(QWidget):
    """فقاعة دردشة احترافية (زر نسخ بالرأس + صناديق أكواد/برومبت + معاينة صور + إعادة محاولة)."""

    insert_image_to_sheet = Signal(str)
    retry_requested = Signal()

    def __init__(
        self,
        sender_type: str,
        text: str,
        theme: str = "pearl_day",
        lang: str = "ar",
        image_path: str = "",
        show_insert_btn: bool = False,
        show_retry_btn: bool = False,
        parent=None,
    ):
        super().__init__(parent)
        self.sender_type = sender_type
        self.raw_text = text
        self.image_path = image_path
        self.theme = theme
        self.lang = lang
        self.btn_retry: QPushButton | None = None
        self._text_labels: list[QLabel] = []
        self._code_frames: list[tuple[QFrame, QLabel, QPushButton, QLabel]] = []

        outer = QHBoxLayout(self)
        outer.setContentsMargins(4, 2, 4, 2)

        self.bubble = QFrame(self)
        self.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Preferred)
        self.bubble.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Preferred)
        self.bubble.setMinimumWidth(0)
        b_layout = QVBoxLayout(self.bubble)
        b_layout.setContentsMargins(11, 8, 11, 8)
        b_layout.setSpacing(6)

        hdr = QHBoxLayout()
        hdr.setSpacing(6)
        self.role_lbl = QLabel(self.bubble)
        self.btn_copy_msg = QPushButton("📋 نسخ" if lang == "ar" else "📋 Copy", self.bubble)
        self.btn_copy_msg.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_copy_msg.setVisible(bool(text.strip()))
        self.btn_copy_msg.clicked.connect(lambda: self._copy_text(self.raw_text, self.btn_copy_msg))
        hdr.addWidget(self.role_lbl, 1)
        hdr.addWidget(self.btn_copy_msg)
        b_layout.addLayout(hdr)

        if image_path and os.path.exists(image_path):
            pix = QPixmap(image_path)
            if not pix.isNull():
                img_lbl = QLabel(self.bubble)
                img_lbl.setPixmap(pix.scaled(220, 165, Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation))
                img_lbl.setStyleSheet("border: none; background: transparent;")
                b_layout.addWidget(img_lbl)

        is_dark = (theme != "pearl_day")
        for kind, tag, body in _split_text_and_code_boxes(text):
            if kind == "code":
                box = QFrame(self.bubble)
                bv = QVBoxLayout(box)
                bv.setContentsMargins(8, 6, 8, 8)
                bv.setSpacing(4)
                top_b = QHBoxLayout()
                tag_lbl = QLabel(tag.upper(), box)
                cp_btn = QPushButton("📋 نسخ" if lang == "ar" else "📋 Copy", box)
                cp_btn.setCursor(Qt.CursorShape.PointingHandCursor)
                cp_btn.clicked.connect(lambda _c=False, c=body, b=cp_btn: self._copy_text(c, b))
                top_b.addWidget(tag_lbl, 1)
                top_b.addWidget(cp_btn)

                code_lbl = _GrowingChatText(body, box, rich=False)
                code_lbl.setFont(QFont("Consolas", 9))

                bv.addLayout(top_b)
                bv.addWidget(code_lbl)
                b_layout.addWidget(box)
                self._code_frames.append((box, tag_lbl, cp_btn, code_lbl))
            else:
                lbl = _GrowingChatText(_format_inline_rich(body, is_dark), self.bubble)
                b_layout.addWidget(lbl)
                self._text_labels.append(lbl)

        if show_insert_btn and image_path:
            btn_ins = QPushButton("➕ إدراج في الجدول" if lang == "ar" else "➕ Insert into Sheet", self.bubble)
            btn_ins.clicked.connect(lambda: self.insert_image_to_sheet.emit(image_path))
            b_layout.addWidget(btn_ins)

        if show_retry_btn:
            self.btn_retry = QPushButton("🔄 إعادة المحاولة" if lang == "ar" else "🔄 Retry", self.bubble)
            self.btn_retry.setCursor(Qt.CursorShape.PointingHandCursor)
            self.btn_retry.clicked.connect(self._on_retry_clicked)
            b_layout.addWidget(self.btn_retry)

        outer.addWidget(self.bubble, 1)

        self.apply_style(theme, lang)

    def _copy_text(self, content: str, btn: QPushButton) -> None:
        QApplication.clipboard().setText(content)
        orig = "📋 نسخ" if self.lang == "ar" else "📋 Copy"
        btn.setText("✓ تم النسخ" if self.lang == "ar" else "✓ Copied")

        def _restore() -> None:
            try:
                btn.setText(orig)
            except RuntimeError:
                pass

        QTimer.singleShot(1200, _restore)

    def _on_retry_clicked(self) -> None:
        if self.btn_retry is not None:
            self.btn_retry.setEnabled(False)
            self.btn_retry.hide()
        self.retry_requested.emit()

    def apply_style(self, theme: str, lang: str) -> None:
        self.theme = theme
        self.lang = lang
        ar = (lang == "ar")
        if self.sender_type == "user":
            self.role_lbl.setText("أنت" if ar else "You")
            bg, fg, border, role_c = ("#107C41", "#FFFFFF", "#0B5D30", "#D1FAE5") if theme == "pearl_day" else ("#16382E", "#F8FAFC", "#2D6A56", "#6EE7B7")
        elif self.sender_type == "error":
            self.role_lbl.setText("تنبيه" if ar else "Notice")
            bg, fg, border, role_c = ("#FEE2E2", "#7F1D1D", "#EF4444", "#991B1B") if theme == "pearl_day" else ("#3F1215", "#FEE2E2", "#F87171", "#FCA5A5")
        else:
            self.role_lbl.setText("✦ المساعد الذكي" if ar else "✦ AI Assistant")
            bg, fg, border, role_c = ("#FFFFFF", "#0F172A", "#CBD5E1", "#107C41") if theme == "pearl_day" else ("#161B20", "#E2E8F0", "#2A323B", "#93C5FD")

        self.bubble.setStyleSheet(f"QFrame {{ background-color: {bg}; border: 1px solid {border}; border-radius: 14px; }}")
        self.role_lbl.setStyleSheet(f"color: {role_c}; font-size: 10px; font-weight: bold; border: none; background: transparent;")
        self.btn_copy_msg.setStyleSheet(
            f"QPushButton {{ background: rgba(128,128,128,0.14); color: {fg}; border: none; border-radius: 6px; padding: 2px 7px; font-size: 10px; font-weight: bold; }}"
            f"QPushButton:hover {{ background: rgba(128,128,128,0.28); }}"
        )
        for lbl in self._text_labels:
            lbl.setStyleSheet(f"color: {fg}; font-size: 12px; border: none; background: transparent;")
        for box, tag_lbl, cp_btn, code_lbl in self._code_frames:
            c_bg = "#0F172A" if theme == "pearl_day" else "#0A0E12"
            c_brd = "#334155" if theme == "pearl_day" else "#3B4252"
            box.setStyleSheet(f"QFrame {{ background-color: {c_bg}; border: 1px solid {c_brd}; border-radius: 9px; }}")
            tag_lbl.setStyleSheet("color: #94A3B8; font-size: 10px; font-weight: bold; border: none; background: transparent;")
            cp_btn.setStyleSheet(
                "QPushButton { background: #1E293B; color: #E2E8F0; border: 1px solid #475569; border-radius: 5px; padding: 2px 7px; font-size: 10px; }"
                "QPushButton:hover { background: #107C41; color: #FFFFFF; }"
            )
            code_lbl.setStyleSheet("color: #E2E8F0; font-size: 11px; border: none; background: transparent;")
        if self.btn_retry is not None:
            self.btn_retry.setStyleSheet(
                "QPushButton { background-color: #DC2626; color: #FFFFFF; border: none; border-radius: 8px; padding: 5px 10px; font-weight: bold; font-size: 11px; }"
                "QPushButton:hover { background-color: #B91C1C; }"
            )


class AIChatPanel(QFrame):
    actions_requested = Signal(list)
    stop_execution_requested = Signal()
    insert_image_requested = Signal(str)
    revert_snapshot_requested = Signal(list)

    # إشارات توافق لمنع تكرار الحقن من الملحقات القديمة أثناء التحديث
    _web_search_ui_patched = True
    _has_builtin_pro_ui = True
    WORKER_WATCHDOG_MS = 450000  # حماية أخيرة: لا تبقى الواجهة عالقة على "جاري الإرسال" أبداً

    def __init__(self, theme: str = "pearl_day", lang: str = "ar", parent=None):
        super().__init__(parent)
        self.setObjectName("AIChatPanel")
        self.theme = theme
        self.lang = lang
        self.history: list[dict[str, str]] = []
        self.bubbles: list[ChatBubbleWidget] = []
        self._current_chat_id: str | None = None
        self._attached_image_path: str | None = None
        self._attached_file_path: str | None = None
        self._last_user_image_path: str | None = None
        self._pending_voice_path: str | None = None
        self._visual_inspect_count = 0
        self._web_search_enabled = False
        self._worker = None
        self._detached_workers: list = []
        self._pending_image_prompt: str | None = None
        self._last_request_payload: dict | None = None
        self._plus_popup = None
        self.context_provider = None
        self.editor_cls = None
        self.editor_ref = None
        self._last_snapshot: list[dict] = []
        self._last_actions: list[dict] = []
        self._auto_heal_count = 0
        self._watchdog = QTimer(self)
        self._watchdog.setSingleShot(True)
        self._watchdog.timeout.connect(self._on_watchdog_timeout)
        self._busy_phase = ""
        self._busy_started = 0.0
        self._busy_timer = QTimer(self)
        self._busy_timer.setInterval(1000)
        self._busy_timer.timeout.connect(self._update_busy_elapsed)

        self.setMinimumWidth(300)
        self._build_ui()
        self.set_theme_and_language(theme, lang)

        app_inst = QApplication.instance()
        if app_inst is not None:
            app_inst.aboutToQuit.connect(self.shutdown_workers)

    def _build_ui(self) -> None:
        layout = QVBoxLayout(self)
        layout.setContentsMargins(10, 10, 10, 10)
        layout.setSpacing(7)

        # 1) الرأس العلوي المرتب: السجل، جديد، وصفات، 🌐 بحث الويب، 🗣️ صوت حي، الموديل، الوضع، إعدادات
        header = QHBoxLayout()
        header.setSpacing(4)

        self.btn_history = QPushButton("📜", self)
        self.btn_history.setObjectName("TopIconBtn")
        self.btn_history.setFixedSize(29, 29)
        self.btn_history.clicked.connect(self.open_history_dialog)

        self.btn_new_chat = QPushButton("✏️", self)
        self.btn_new_chat.setObjectName("TopIconBtn")
        self.btn_new_chat.setFixedSize(29, 29)
        self.btn_new_chat.clicked.connect(self.start_new_chat)

        self.btn_recipes = QPushButton("⚡", self)
        self.btn_recipes.setObjectName("TopIconBtn")
        self.btn_recipes.setFixedSize(29, 29)
        self.btn_recipes.clicked.connect(self._open_recipes_menu)

        self.btn_web_search = QPushButton("🌐", self)
        self.btn_web_search.setObjectName("TopIconBtn")
        self.btn_web_search.setCheckable(True)
        self.btn_web_search.setChecked(False)
        self.btn_web_search.setFixedSize(29, 29)
        self.btn_web_search.clicked.connect(self._on_web_search_toggled)

        self.btn_live = QPushButton("🗣️", self)
        self.btn_live.setObjectName("TopIconBtn")
        self.btn_live.setCheckable(True)
        self.btn_live.setFixedSize(29, 29)

        self.btn_model_pill = QPushButton(self)
        self.btn_model_pill.setObjectName("ModelPillBtn")
        self.btn_model_pill.clicked.connect(self.open_ai_settings)

        self.btn_mode_pill = QPushButton(self)
        self.btn_mode_pill.setObjectName("ModelPillBtn")
        self.btn_mode_pill.clicked.connect(self._cycle_execution_mode)

        self.btn_ai_settings = QPushButton("⚙️", self)
        self.btn_ai_settings.setObjectName("TopIconBtn")
        self.btn_ai_settings.setFixedSize(29, 29)
        self.btn_ai_settings.clicked.connect(self.open_ai_settings)

        header.addWidget(self.btn_history)
        header.addWidget(self.btn_new_chat)
        header.addWidget(self.btn_recipes)
        header.addWidget(self.btn_web_search)
        header.addWidget(self.btn_live)
        header.addStretch(1)
        header.addWidget(self.btn_ai_settings)
        layout.addLayout(header)
        model_row = QHBoxLayout()
        model_row.setSpacing(4)
        self.btn_model_pill.setMinimumWidth(0)
        self.btn_model_pill.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Fixed)
        self.btn_model_pill.setMinimumHeight(29)
        self.btn_mode_pill.setMinimumHeight(29)
        model_row.addWidget(self.btn_model_pill, 1)
        model_row.addWidget(self.btn_mode_pill)
        layout.addLayout(model_row)

        # 2) منطقة الترحيب + سجل الفقاعات مع تمرير عجلة الماوس الشامل
        self.stack = QStackedWidget(self)

        welcome_page = QWidget(self)
        wv = QVBoxLayout(welcome_page)
        wv.addStretch()
        self.lbl_sparkle = QLabel("✦", welcome_page)
        self.lbl_sparkle.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.lbl_sparkle.setStyleSheet("font-size: 38px; color: #107C41; background: transparent; border: none;")

        self.lbl_welcome_title = QLabel(welcome_page)
        self.lbl_welcome_title.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.lbl_welcome_sub = QLabel(welcome_page)
        self.lbl_welcome_sub.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.lbl_welcome_sub.setWordWrap(True)

        wv.addWidget(self.lbl_sparkle)
        wv.addWidget(self.lbl_welcome_title)
        wv.addWidget(self.lbl_welcome_sub)
        wv.addStretch()

        self.scroll_area = QScrollArea(self)
        self.scroll_area.setWidgetResizable(True)
        self.scroll_area.setObjectName("AIChatScroll")
        self.scroll_area.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.messages_container = QWidget()
        self.messages_container.setObjectName("AIMessagesContainer")
        self.messages_layout = QVBoxLayout(self.messages_container)
        self.messages_layout.setContentsMargins(2, 6, 2, 6)
        self.messages_layout.setSpacing(8)
        self.messages_layout.addStretch()
        self.scroll_area.setWidget(self.messages_container)

        self._wheel_filter = _ChatWheelFilter(self.scroll_area, self)
        self.scroll_area.viewport().installEventFilter(self._wheel_filter)
        self.messages_container.installEventFilter(self._wheel_filter)

        self.stack.addWidget(welcome_page)
        self.stack.addWidget(self.scroll_area)
        layout.addWidget(self.stack, 1)

        # 3) شريط الحالة والإيقاف
        status_row = QHBoxLayout()
        self.thinking_lbl = QLabel(self)
        self.thinking_lbl.setObjectName("ThinkingLabel")
        self.thinking_lbl.hide()

        self.btn_stop_exec = QPushButton("⏹️", self)
        self.btn_stop_exec.setObjectName("StopExecBtn")
        self.btn_stop_exec.clicked.connect(self.stop_execution_requested.emit)
        self.btn_stop_exec.hide()

        status_row.addWidget(self.thinking_lbl, 1)
        status_row.addWidget(self.btn_stop_exec)
        layout.addLayout(status_row)

        # 4) شريط الأزرار السريعة الذكية (نسّق / افحص / رسم / أصلح خلية)
        self._quick_chips_bar = QFrame(self)
        self._quick_chips_bar.setObjectName("QuickChipsBar")
        chips_h = QHBoxLayout(self._quick_chips_bar)
        chips_h.setContentsMargins(2, 0, 2, 0)
        chips_h.setSpacing(4)

        self.btn_chip_style = QPushButton(self._quick_chips_bar)
        self.btn_chip_audit = QPushButton(self._quick_chips_bar)
        self.btn_chip_chart = QPushButton(self._quick_chips_bar)
        self.btn_chip_fix = QPushButton(self._quick_chips_bar)

        self.btn_chip_style.clicked.connect(lambda: self._quick_send(
            "نسّق الجدول الحالي بألوان احترافية متناسقة وحدود و autofit" if self.lang == "ar" else "Format current table professionally"
        ))
        self.btn_chip_audit.clicked.connect(lambda: self._quick_send(
            "افحص صحة بيانات الجدول الحالي واذكر الأخطاء" if self.lang == "ar" else "Audit current sheet data"
        ))
        self.btn_chip_chart.clicked.connect(lambda: self._quick_send(
            "ارسم رسماً بيانياً مناسباً للجدول الحالي" if self.lang == "ar" else "Create a chart for current table"
        ))
        self.btn_chip_fix.clicked.connect(self._fix_cell_err)

        for b in (self.btn_chip_style, self.btn_chip_audit, self.btn_chip_chart, self.btn_chip_fix):
            b.setProperty("class", "QuickChipBtn")
            b.setCursor(Qt.CursorShape.PointingHandCursor)
            chips_h.addWidget(b)
        layout.addWidget(self._quick_chips_bar)

        # 5) شريحة المرفقات + شريحة وضع الصور التفاعلي
        self.attach_chip = QFrame(self)
        self.attach_chip.setObjectName("AttachChip")
        chip_h = QHBoxLayout(self.attach_chip)
        chip_h.setContentsMargins(8, 3, 8, 3)
        self.lbl_attach = QLabel(self.attach_chip)
        b_rem = QPushButton("✕", self.attach_chip)
        b_rem.setFixedSize(20, 20)
        b_rem.clicked.connect(self._clear_attachments)
        chip_h.addWidget(self.lbl_attach, 1)
        chip_h.addWidget(b_rem)
        self.attach_chip.hide()
        layout.addWidget(self.attach_chip)

        self.img_mode_chip = QFrame(self)
        self.img_mode_chip.setObjectName("AttachChip")
        img_ch_h = QHBoxLayout(self.img_mode_chip)
        img_ch_h.setContentsMargins(8, 3, 8, 3)
        self.lbl_img_mode = QLabel(self.img_mode_chip)
        self.btn_img_mode_off = QPushButton("✕", self.img_mode_chip)
        self.btn_img_mode_off.setFixedSize(20, 20)
        img_ch_h.addWidget(self.lbl_img_mode, 1)
        img_ch_h.addWidget(self.btn_img_mode_off)
        self.img_mode_chip.hide()
        layout.addWidget(self.img_mode_chip)

        # 6) حقل الإدخال السفلي: (+)، مربع الكتابة، المايكروفون 🎤، وزر الإرسال ➤
        self.input_pill = QFrame(self)
        self.input_pill.setObjectName("InputPill")
        in_h = QHBoxLayout(self.input_pill)
        in_h.setContentsMargins(8, 5, 8, 5)
        in_h.setSpacing(5)

        self.btn_plus = QPushButton("+", self.input_pill)
        self.btn_plus.setObjectName("PlusCircleBtn")
        self.btn_plus.setFixedSize(33, 33)
        self.btn_plus.clicked.connect(self._open_plus_menu)

        self.txt_input = ChatInputBox(self.input_pill)
        self.txt_input.setFixedHeight(42)
        self.txt_input.send_pressed.connect(self.send_message)

        self.btn_mic = QPushButton("🎤", self.input_pill)
        self.btn_mic.setObjectName("PlusCircleBtn")
        self.btn_mic.setFixedSize(33, 33)

        self.btn_send = QPushButton("➤", self.input_pill)
        self.btn_send.setObjectName("SendCircleBtn")
        self.btn_send.setFixedSize(35, 35)
        self.btn_send.clicked.connect(self._on_send_or_stop_clicked)

        in_h.addWidget(self.btn_plus)
        in_h.addWidget(self.txt_input, 1)
        in_h.addWidget(self.btn_mic)
        in_h.addWidget(self.btn_send)
        layout.addWidget(self.input_pill)

    def _quick_send(self, txt: str) -> None:
        self.txt_input.setPlainText(txt)
        self.send_message()

    def _fix_cell_err(self) -> None:
        ed = self.editor_ref or self.window()
        if not hasattr(ed, "current_table"):
            return
        t = ed.current_table()
        if not t:
            return
        r, c = max(0, t.currentRow()), max(0, t.currentColumn())
        ref = f"{col_index_to_letter(c)}{r + 1}"
        info = t.formula_engine.get_cell_error_info(r, c) if hasattr(t.formula_engine, "get_cell_error_info") else None
        raw = t.get_raw_cell_text(r, c)
        if info:
            self._quick_send(f"أصلح الخطأ في الخلية {ref} (المعادلة: {raw} | الخطأ: {info['code']} - {info['reason']})")
        else:
            self._quick_send(f"افحص الخلية {ref} ({raw}) وأصلحها أو اشرحها إن كانت سليمة.")

    def _on_web_search_toggled(self, checked: bool) -> None:
        self._web_search_enabled = checked
        ar = (self.lang == "ar")
        if checked:
            self.btn_web_search.setStyleSheet("background-color: #0284C7; color: #FFFFFF; border-radius: 14px;")
            self.btn_web_search.setToolTip("البحث عبر الإنترنت: مفعّل ✓" if ar else "Web Search: ON ✓")
        else:
            self.btn_web_search.setStyleSheet("")
            self.btn_web_search.setToolTip("البحث عبر الإنترنت (اختياري — مطفأ الآن)" if ar else "Web Search (Optional — Off)")

    def _cleanup_detached_worker(self, wk) -> None:
        if wk in self._detached_workers:
            self._detached_workers.remove(wk)
        wk.deleteLater()

    def shutdown_workers(self) -> None:
        w = self._worker
        self._worker = None
        self._pending_image_prompt = None
        self._busy_timer.stop()
        self._busy_phase = ""
        if w is not None:
            for sig_name in ("reply_ready", "error_occurred", "image_ready", "finished", "progress"):
                sig = getattr(w, sig_name, None)
                if sig is not None:
                    try:
                        sig.disconnect()
                    except Exception:
                        pass
            w.cancel()
            w.setParent(None)
            if w.isRunning():
                if not w.wait(800):
                    self._detached_workers.append(w)
                    w.finished.connect(lambda wk=w: self._cleanup_detached_worker(wk))
                else:
                    w.deleteLater()
            else:
                w.deleteLater()

    def closeEvent(self, event) -> None:
        self.shutdown_workers()
        super().closeEvent(event)

    def _update_model_pill(self) -> None:
        cfg = load_ai_config()
        pid = cfg.get("provider", "gemini")
        model = cfg.get("models", {}).get(pid, "")
        t_mode = cfg.get("thinking_mode", "normal")
        mode_icon = "🧠" if t_mode == "thinking" else "⚡"
        p_short = next((lbl.split(" ")[0] for i_id, lbl in PROVIDERS if i_id == pid), pid)
        self.btn_model_pill.setText(f"{mode_icon} {p_short} • {model[:11]} ▾")

        ex_mode = cfg.get("execution_mode", "ai_and_tools")
        ar = (self.lang == "ar")
        mode_labels = {
            "ai_and_tools": "⚡ الأدوات+الذكاء" if ar else "⚡ AI+Tools",
            "tools_only": "🛠️ الأدوات فقط" if ar else "🛠️ Tools Only",
            "ai_only": "🧠 الذكاء فقط" if ar else "🧠 AI Only",
        }
        self.btn_mode_pill.setText(mode_labels.get(ex_mode, "⚡"))

    def set_theme_and_language(self, theme: str, lang: str) -> None:
        self.theme = theme
        self.lang = lang
        ar = (lang == "ar")

        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft if is_rtl(lang) else Qt.LayoutDirection.LeftToRight)
        self.lbl_welcome_title.setText("مرحباً، لنبدأ" if ar else "Hello, let's start")
        self.lbl_welcome_sub.setText(
            "اسألني أي سؤال أو اطلب تصميم وتنسيق جدولك\nواضغط + لرفع ملفات Word و PDF والصور وتبديل وضع التفكير"
            if ar else "Ask anything or command your sheet\nClick + for Word, PDF, Excel, camera, images & thinking mode"
        )
        self.btn_history.setToolTip("سجل المحادثات" if ar else "Chat History")
        self.btn_new_chat.setToolTip("محادثة جديدة" if ar else "New Chat")
        self.btn_recipes.setToolTip("الوصفات الجاهزة" if ar else "AI Recipes")
        self.btn_web_search.setToolTip(
            ("البحث عبر الإنترنت: مفعّل ✓" if self._web_search_enabled else "البحث عبر الإنترنت (اختياري — مطفأ الآن)")
            if ar else ("Web Search: ON ✓" if self._web_search_enabled else "Web Search (Optional — Off)")
        )
        self.btn_live.setToolTip("التحدث المباشر بالصوت (تتكلم ويرد بصوته)" if ar else "Live Voice Chat")
        self.btn_mic.setToolTip("تسجيل رسالة صوتية وإرسالها" if ar else "Record & Send Voice")
        self.btn_mode_pill.setToolTip("تبديل وضع عمل الذكاء" if ar else "Switch Execution Mode")
        self.btn_ai_settings.setToolTip("إعدادات المزود" if ar else "AI Settings")
        self.btn_plus.setToolTip("إضافة ملفات (Word/PDF/Excel)، صور، وأدوات" if ar else "Add files, camera & tools")
        self.txt_input.setPlaceholderText("اسأل المساعد..." if ar else "Ask Assistant...")
        self.btn_send.setToolTip(("إيقاف" if ar else "Stop") if self._worker else ("إرسال" if ar else "Send"))
        self.btn_stop_exec.setText("⏹️ إيقاف" if ar else "⏹️ Stop")
        self.lbl_img_mode.setText("🎨 وضع إنشاء الصور مفعّل — خطط ثم اطلب رسمها" if ar else "🎨 Image Mode Active — Plan then generate")

        self.btn_chip_style.setText("🎨 نسّق" if ar else "🎨 Style")
        self.btn_chip_audit.setText("🩺 افحص" if ar else "🩺 Audit")
        self.btn_chip_chart.setText("📊 رسم" if ar else "📊 Chart")
        self.btn_chip_fix.setText("🔧 أصلح خلية" if ar else "🔧 Fix Cell")
        self._update_model_pill()

        if theme == "pearl_day":
            self.setStyleSheet("""
                QFrame#AIChatPanel { background: #F8FAFC; border-left: 1px solid #D1D5DB; border-right: 1px solid #D1D5DB; }
                QScrollArea#AIChatScroll, QWidget#AIMessagesContainer { background: transparent; border: none; }
                QPushButton#TopIconBtn { background: #FFFFFF; color: #107C41; border: 1px solid #CBD5E1; border-radius: 14px; font-size: 12px; }
                QPushButton#TopIconBtn:hover { background: #D1FAE5; border-color: #107C41; }
                QPushButton#ModelPillBtn { background: #FFFFFF; color: #064E3B; border: 1px solid #A7F3D0; border-radius: 13px; padding: 3px 7px; font-weight: bold; font-size: 10px; }
                QFrame#QuickChipsBar { background: transparent; border: none; }
                QPushButton.QuickChipBtn { background: rgba(16,124,65,0.10); color: #065F46; border: 1px solid rgba(16,124,65,0.35); border-radius: 10px; padding: 3px 6px; font-size: 10px; font-weight: bold; }
                QPushButton.QuickChipBtn:hover { background: #107C41; color: #FFFFFF; }
                QFrame#InputPill { background-color: #FFFFFF; border: 1.5px solid #107C41; border-radius: 20px; }
                QFrame#AttachChip { background-color: #FFFFFF; border: 1px solid #107C41; border-radius: 10px; }
                QTextEdit { background: transparent; color: #0F172A; border: none; font-size: 12px; padding-top: 6px; }
                QPushButton#PlusCircleBtn { background-color: #F1F5F9; color: #107C41; border: none; border-radius: 16px; font-size: 16px; font-weight: bold; }
                QPushButton#PlusCircleBtn:hover { background-color: #D1FAE5; }
                QPushButton#SendCircleBtn { background-color: #107C41; color: #FFFFFF; border: none; border-radius: 17px; font-size: 15px; font-weight: bold; }
                QPushButton#SendCircleBtn:hover { background-color: #0B5D30; }
                QPushButton#StopExecBtn { background-color: #DC2626; color: white; border-radius: 8px; padding: 4px 8px; font-weight: bold; }
                QLabel#ThinkingLabel { color: #107C41; font-weight: bold; font-size: 11px; }
            """)
            self.lbl_welcome_title.setStyleSheet("font-size: 20px; font-weight: bold; color: #064E3B; border: none;")
            self.lbl_welcome_sub.setStyleSheet("font-size: 11px; color: #475569; border: none;")
        else:
            self.setStyleSheet("""
                QFrame#AIChatPanel { background: qlineargradient(x1:0, y1:0, x2:0, y2:1, stop:0 #06090D, stop:0.65 #091118, stop:1 #0B1922); border-left: 1px solid #26313A; border-right: 1px solid #26313A; }
                QScrollArea#AIChatScroll, QWidget#AIMessagesContainer { background: transparent; border: none; }
                QPushButton#TopIconBtn { background: #141B22; color: #E2E8F0; border: 1px solid #26313A; border-radius: 14px; font-size: 12px; }
                QPushButton#TopIconBtn:hover { background: #1E293B; border: 1px solid #22C55E; }
                QPushButton#ModelPillBtn { background: #141B22; color: #E2E8F0; border: 1px solid #2A3441; border-radius: 13px; padding: 3px 7px; font-weight: bold; font-size: 10px; }
                QPushButton#ModelPillBtn:hover { border: 1px solid #22C55E; }
                QFrame#QuickChipsBar { background: transparent; border: none; }
                QPushButton.QuickChipBtn { background: rgba(34,197,94,0.14); color: #D1FAE5; border: 1px solid rgba(34,197,94,0.38); border-radius: 10px; padding: 3px 6px; font-size: 10px; font-weight: bold; }
                QPushButton.QuickChipBtn:hover { background: #107C41; color: #FFFFFF; }
                QFrame#InputPill { background-color: #191E24; border: 1px solid #303843; border-radius: 20px; }
                QFrame#AttachChip { background-color: #1A2421; border: 1px solid #34D399; border-radius: 10px; }
                QTextEdit { background: transparent; color: #F8FAFC; border: none; font-size: 12px; padding-top: 6px; }
                QPushButton#PlusCircleBtn { background-color: #252B33; color: #F1F5F9; border: none; border-radius: 16px; font-size: 16px; font-weight: bold; }
                QPushButton#PlusCircleBtn:hover { background-color: #333C47; }
                QPushButton#SendCircleBtn { background-color: #107C41; color: #FFFFFF; border: none; border-radius: 17px; font-size: 15px; font-weight: bold; }
                QPushButton#SendCircleBtn:hover { background-color: #059669; }
                QPushButton#StopExecBtn { background-color: #991B1B; color: white; border-radius: 8px; padding: 4px 8px; font-weight: bold; }
                QLabel#ThinkingLabel { color: #93C5FD; font-weight: bold; font-size: 11px; }
            """)
            self.lbl_welcome_title.setStyleSheet("font-size: 20px; font-weight: bold; color: #F1F5F9; border: none;")
            self.lbl_welcome_sub.setStyleSheet("font-size: 11px; color: #94A3B8; border: none;")

        for b in self.bubbles:
            b.apply_style(theme, lang)

    def _cycle_execution_mode(self) -> None:
        order = ["ai_and_tools", "tools_only", "ai_only"]
        cfg = load_ai_config()
        cur = cfg.get("execution_mode", "ai_and_tools")
        nxt = order[(order.index(cur) + 1) % len(order)] if cur in order else "ai_and_tools"
        cfg["execution_mode"] = nxt
        save_ai_config(cfg)
        self._update_model_pill()

    def register_last_execution(self, snapshot: list[dict], actions: list[dict]) -> None:
        self._last_snapshot = snapshot
        self._last_actions = list(actions)

    def _revert_last_ai_changes(self) -> None:
        if self._last_snapshot:
            self.revert_snapshot_requested.emit(self._last_snapshot)

    def _open_recipes_menu(self) -> None:
        try:
            from tools_registry import load_recipes, save_recipe
        except ImportError:
            return
        menu = QMenu(self)
        ar = (self.lang == "ar")
        a_save = menu.addAction("💾 حفظ آخر جدول كـ وصفة جاهزة" if ar else "💾 Save Last Actions as Recipe") if self._last_actions else None
        if a_save:
            menu.addSeparator()
        recipes = load_recipes()
        act_map = {}
        for rec in recipes[:15]:
            act_map[menu.addAction(f"⚡ {rec['title']}")] = rec
        if not recipes and not a_save:
            act_empty = menu.addAction("لا توجد وصفات محفوظة بعد" if ar else "No recipes yet")
            act_empty.setEnabled(False)

        chosen = menu.exec(self.btn_recipes.mapToGlobal(QPoint(0, self.btn_recipes.height() + 4)))
        if a_save and chosen == a_save:
            name, ok = QInputDialog.getText(self, "💾 وصفة جديدة", "اسم الوصفة:" if ar else "Recipe name:")
            if ok and name.strip():
                save_recipe(name, self._last_actions)
        elif chosen in act_map:
            self.actions_requested.emit(act_map[chosen]["actions"])

    def feed_tool_result_to_ai(self, feedback_text: str, is_error_retry: bool | None = None) -> None:
        if self._worker is not None and self._worker.isRunning():
            return
        if is_error_retry is None:
            is_error_retry = feedback_text.strip().startswith("تنبيه:")
        if is_error_retry:
            if self._auto_heal_count >= 2:
                return
            self._auto_heal_count += 1

        self._last_request_payload = {
            "kind": "chat",
            "prompt_for_ai": feedback_text,
            "img_path": None,
            "file_path": None,
        }
        self._start_chat_worker(feedback_text, None, None)

    def _open_plus_menu(self) -> None:
        cfg = load_ai_config()
        pid = cfg.get("provider", "gemini")
        model = cfg.get("models", {}).get(pid, "")
        caps = detect_capabilities(pid, model, get_api_key(pid), bool(cfg.get("custom_vision_enabled", False)), self.lang)
        is_think = (cfg.get("thinking_mode", "normal") == "thinking")

        popup = PlusToolsPopup(self.theme, self.lang, caps, is_think, self)
        self._plus_popup = popup
        popup.pick_file_clicked.connect(self._pick_any_file)
        popup.camera_clicked.connect(self._open_camera_capture)
        popup.pick_image_clicked.connect(self._pick_image_to_attach)
        popup.gen_image_clicked.connect(self._trigger_image_generation)
        popup.smart_table_clicked.connect(self._quick_smart_table_prompt)
        popup.thinking_toggled.connect(self._on_thinking_toggled)
        popup.settings_clicked.connect(self.open_ai_settings)

        popup.adjustSize()
        pos = self.btn_plus.mapToGlobal(QPoint(0, -popup.height() - 8))
        screen = QApplication.primaryScreen()
        if screen:
            avail = screen.availableGeometry()
            pos = QPoint(
                max(avail.left() + 8, min(pos.x(), avail.right() - popup.width() - 8)),
                max(avail.top() + 8, min(pos.y(), avail.bottom() - popup.height() - 8)),
            )
        popup.move(pos)
        popup.show()

    def _on_thinking_toggled(self, checked: bool) -> None:
        cfg = load_ai_config()
        cfg["thinking_mode"] = "thinking" if checked else "normal"
        save_ai_config(cfg)
        self._update_model_pill()

    def _quick_smart_table_prompt(self) -> None:
        self.txt_input.setPlainText(
            "صمّم لي جدولاً احترافياً منسقاً بالألوان والحدود لـ: "
            if self.lang == "ar" else "Design a formatted table with colors and borders for: "
        )
        self.txt_input.setFocus()
        cursor = self.txt_input.textCursor()
        cursor.movePosition(cursor.MoveOperation.End)
        self.txt_input.setTextCursor(cursor)

    def open_ai_settings(self) -> None:
        dlg = AISettingsDialog(self)
        dlg.ai_settings_saved.connect(lambda _c: self._update_model_pill())
        dlg.exec()

    def open_history_dialog(self) -> None:
        dlg = ChatHistoryDialog(self.theme, self.lang, self)
        dlg.chat_selected.connect(self._load_chat_from_history)
        dlg.exec()

    def _load_chat_from_history(self, chat_data: dict) -> None:
        self._clear_bubbles_only()
        self._current_chat_id = chat_data.get("id")
        self.history = [dict(m) for m in chat_data.get("messages", [])]
        for m in self.history:
            self._append_bubble(m.get("role", "user"), m.get("content", ""), image_path=m.get("image_path", ""))
        self.stack.setCurrentIndex(1 if self.bubbles else 0)

    def start_new_chat(self) -> None:
        if self._worker is not None:
            self.stop_ai_request()
        self._current_chat_id = None
        self._last_request_payload = None
        self._auto_heal_count = 0
        self.history.clear()
        self._clear_attachments()
        self._clear_bubbles_only()
        self.stack.setCurrentIndex(0)

    def _clear_bubbles_only(self) -> None:
        for b in self.bubbles:
            b.deleteLater()
        self.bubbles.clear()

    def _pick_any_file(self) -> None:
        path, _ = QFileDialog.getOpenFileName(
            self,
            "اختر ملفاً" if self.lang == "ar" else "Select File",
            "",
            "All Supported (*.docx *.pdf *.xlsx *.csv *.tsv *.txt *.md *.json *.xml *.html *.log *.py);;"
            "Word & PDF (*.docx *.pdf);;Spreadsheets (*.xlsx *.csv *.tsv);;All Files (*)",
        )
        if path:
            self._attached_file_path = path
            self._attached_image_path = None
            ext = os.path.splitext(path)[1].lower()
            icon = "📄" if ext in (".docx", ".pdf") else ("📊" if ext in (".xlsx", ".csv", ".tsv") else "📎")
            self.lbl_attach.setText(f"{icon} {os.path.basename(path)}")
            self.attach_chip.show()

    def _pick_image_to_attach(self) -> None:
        path, _ = QFileDialog.getOpenFileName(self, "اختر صورة", "", "Images (*.png *.jpg *.jpeg *.bmp *.webp)")
        if path:
            self._set_attached_image(path)

    def _open_camera_capture(self) -> None:
        dlg = CameraCaptureDialog(self.theme, self.lang, self)
        dlg.captured.connect(self._set_attached_image)
        dlg.exec()

    def _set_attached_image(self, path: str) -> None:
        self._attached_image_path = path
        self._attached_file_path = None
        self.lbl_attach.setText(f"🖼️ {os.path.basename(path)}")
        self.attach_chip.show()

    def _clear_attachments(self) -> None:
        self._attached_image_path = None
        self._attached_file_path = None
        self.attach_chip.hide()

    def _append_bubble(
        self,
        sender_type: str,
        text: str,
        image_path: str = "",
        show_insert_btn: bool = False,
        show_retry_btn: bool = False,
    ) -> None:
        self.stack.setCurrentIndex(1)
        bubble = ChatBubbleWidget(
            sender_type, text, self.theme, self.lang,
            image_path, show_insert_btn, show_retry_btn, self.messages_container,
        )
        bubble.insert_image_to_sheet.connect(self.insert_image_requested.emit)
        if show_retry_btn:
            bubble.retry_requested.connect(self._retry_last_request)
        bubble.installEventFilter(self._wheel_filter)
        for ch in bubble.findChildren(QWidget):
            ch.installEventFilter(self._wheel_filter)
        self.bubbles.append(bubble)
        self.messages_layout.insertWidget(self.messages_layout.count() - 1, bubble)
        QTimer.singleShot(30, self._scroll_to_bottom)

    def _scroll_to_bottom(self) -> None:
        sb = self.scroll_area.verticalScrollBar()
        sb.setValue(sb.maximum())

    def _on_send_or_stop_clicked(self) -> None:
        if self._worker is not None:
            self.stop_ai_request()
        else:
            self.send_message()

    def stop_ai_request(self) -> None:
        self._watchdog.stop()
        w = self._worker
        self._worker = None
        self._pending_image_prompt = None
        if w is not None:
            for sig_name in ("reply_ready", "error_occurred", "image_ready", "finished", "progress"):
                sig = getattr(w, sig_name, None)
                if sig is not None:
                    try:
                        sig.disconnect()
                    except Exception:
                        pass
            w.cancel()
            w.setParent(None)
            if w.isRunning():
                self._detached_workers.append(w)
                w.finished.connect(lambda wk=w: self._cleanup_detached_worker(wk))
            else:
                w.deleteLater()

        if self._last_request_payload and self._last_request_payload.get("kind") == "chat":
            if self.history and self.history[-1].get("role") == "user":
                self.history.pop()

        self._set_busy(False)
        msg = "⏹️ تم إيقاف الرسالة قبل اكتمالها." if self.lang == "ar" else "⏹️ Request stopped."
        self._append_bubble("error", msg, show_retry_btn=bool(self._last_request_payload))

    def _start_chat_worker(self, prompt_for_ai: str, img_path: str | None, file_path: str | None = None) -> None:
        ar = (self.lang == "ar")
        self.history.append({"role": "user", "content": prompt_for_ai, "image_path": img_path or ""})
        try:
            self._current_chat_id = save_chat_session(self._current_chat_id, self.history)

            cfg = load_ai_config()
            pid = cfg.get("provider", "gemini")
            model = cfg.get("models", {}).get(pid, "gemini-2.5-flash")
            base_url = cfg.get("custom_base_url", "")
            t_mode = cfg.get("thinking_mode", "normal")
            ex_mode = cfg.get("execution_mode", "ai_and_tools")
            api_key = get_api_key(pid)
            sheet_ctx = self.context_provider() if callable(self.context_provider) else ""

            self._set_busy(True, ("⏳ جاري التفكير..." if t_mode == "thinking" else "⚡ جاري الإرسال..."))
            worker = AIChatWorker(
                provider=pid, model=model, api_key=api_key, history=self.history,
                base_url=base_url, lang=self.lang, thinking_mode=t_mode,
                sheet_context=sheet_ctx, image_path=img_path,
                execution_mode=ex_mode, editor_cls=self.editor_cls,
                attachment_path=file_path, parent=self,
            )
            self._worker = worker
            worker.reply_ready.connect(self._on_reply_ready)
            worker.error_occurred.connect(self._on_worker_error)
            worker.progress.connect(self._on_worker_progress)
            worker.finished.connect(self._on_worker_finished)
            worker.start()
            self._watchdog.start(self.WORKER_WATCHDOG_MS)
        except Exception as exc:
            self._worker = None
            self._set_busy(False)
            if self.history and self.history[-1].get("role") == "user":
                self.history.pop()
            self._append_bubble(
                "error",
                f"⚠️ تعذر بدء طلب المساعد: {exc}" if ar else f"⚠️ Could not start the assistant request: {exc}",
                show_retry_btn=bool(self._last_request_payload),
            )

    def _on_watchdog_timeout(self) -> None:
        w = self._worker
        if w is None:
            return
        for sig_name in ("reply_ready", "error_occurred", "image_ready", "finished", "progress"):
            sig = getattr(w, sig_name, None)
            if sig is not None:
                try:
                    sig.disconnect()
                except Exception:
                    pass
        try:
            w.cancel()
        except Exception:
            pass
        self._worker = None
        if w.isRunning():
            self._detached_workers.append(w)
            w.finished.connect(lambda wk=w: self._cleanup_detached_worker(wk))
        self._set_busy(False)
        if self._last_request_payload and self._last_request_payload.get("kind") == "chat":
            if self.history and self.history[-1].get("role") == "user":
                self.history.pop()
        self._append_bubble(
            "error",
            "⏱️ تجاوز الطلب الوقت المسموح ولم يصل رد. جرّب مرة أخرى أو غيّر النموذج."
            if self.lang == "ar" else "⏱️ The request exceeded the allowed time. Retry or switch models.",
            show_retry_btn=bool(self._last_request_payload),
        )

    def send_message(self) -> None:
        if self._worker is not None and self._worker.isRunning():
            return
        self._auto_heal_count = 0
        self._visual_inspect_count = 0

        user_text = self.txt_input.toPlainText().strip()
        img_path = self._attached_image_path
        file_path = self._attached_file_path
        if img_path and os.path.exists(img_path):
            self._last_user_image_path = img_path
        if not user_text and not img_path and not file_path:
            return
        if not user_text:
            user_text = "حلّل هذا المرفق." if self.lang == "ar" else "Analyze this attachment."

        prompt_for_ai = user_text
        if file_path:
            ext = os.path.splitext(file_path)[1].lower()
            cfg = load_ai_config()
            pid = cfg.get("provider", "gemini")
            ar = (self.lang == "ar")

            if ext == ".doc":
                self._append_bubble("error", "⚠️ صيغة .doc القديمة غير مدعومة؛ احفظ الملف بصيغة .docx ثم أعد رفعه." if ar else "⚠️ Legacy .doc is unsupported; please save as .docx.")
                return

            file_content = read_attached_file_text(file_path)
            if ext == ".pdf" and not file_content and pid != "gemini":
                _, has_pdf_lib = _extract_pdf_text(file_path)
                if not has_pdf_lib:
                    self._append_bubble("error", "⚠️ لقراءة ملفات PDF مع هذا المزود ثبّت: pip install pypdf\nأو اختر مزود Google Gemini (يقرأ PDF مباشرة)." if ar else "⚠️ Install pypdf or use Gemini for native PDF.")
                    return

            if file_content:
                prompt_for_ai = f"{user_text}\n\n[محتوى الملف: {os.path.basename(file_path)}]\n{file_content}"
            elif ext == ".pdf" and pid == "gemini":
                prompt_for_ai = f"{user_text}\n\n[ملف PDF مرفق: {os.path.basename(file_path)}]"

        self.txt_input.clear()
        self._clear_attachments()
        self._append_bubble("user", user_text + (f"\n📎 {os.path.basename(file_path)}" if file_path else ""), image_path=img_path or "")

        self._last_request_payload = {
            "kind": "chat",
            "prompt_for_ai": prompt_for_ai,
            "img_path": img_path,
            "file_path": file_path,
        }
        self._start_chat_worker(prompt_for_ai, img_path, file_path)

    def _start_image_worker(self, prompt: str, auto_insert: bool) -> None:
        cfg = load_ai_config()
        pid = cfg.get("provider", "gemini")
        api_key = get_api_key(pid)

        self._set_busy(True, "🎨 جاري رسم الصورة..." if self.lang == "ar" else "🎨 Generating image...")
        worker = AIImageGenWorker(pid, api_key, prompt, self.lang, self)
        self._worker = worker
        worker.image_ready.connect(lambda path, p: self._on_image_generated(path, p, auto_insert))
        worker.error_occurred.connect(self._on_worker_error)
        worker.finished.connect(self._on_worker_finished)
        worker.start()

    def _trigger_image_generation(self, custom_prompt: str | None = None, auto_insert: bool = False) -> None:
        if self._worker is not None and self._worker.isRunning():
            return
        prompt = custom_prompt or self.txt_input.toPlainText().strip()
        if not prompt:
            prompt, ok = QInputDialog.getText(self, "🎨 إنشاء صورة", "صف الصورة:" if self.lang == "ar" else "Describe image:")
            if not ok or not prompt.strip():
                return
        else:
            self.txt_input.clear()

        self._append_bubble("user", f"🎨 {prompt}")
        self._last_request_payload = {
            "kind": "image",
            "prompt": prompt,
            "auto_insert": auto_insert,
        }
        self._start_image_worker(prompt, auto_insert)

    def _retry_last_request(self) -> None:
        if self._worker is not None and self._worker.isRunning():
            return
        req = self._last_request_payload
        if not req:
            return
        if req.get("kind") == "image":
            self._start_image_worker(req["prompt"], bool(req.get("auto_insert", False)))
        else:
            self._start_chat_worker(req["prompt_for_ai"], req.get("img_path"), req.get("file_path"))

    def _on_image_generated(self, path: str, prompt: str, auto_insert: bool) -> None:
        if self.sender() is not None and self.sender() is not self._worker:
            return
        self._last_request_payload = None
        self._append_bubble("assistant", prompt, image_path=path, show_insert_btn=True)
        if auto_insert:
            self.insert_image_requested.emit(path)

    def _update_busy_elapsed(self) -> None:
        if not self._busy_phase:
            return
        secs = int(max(0.0, time.monotonic() - self._busy_started))
        suffix = f" ({secs} ث)" if self.lang == "ar" else f" ({secs}s)"
        self.thinking_lbl.setText(f"{self._busy_phase}{suffix}")

    def _on_worker_progress(self, text: str) -> None:
        if self.sender() is not None and self.sender() is not self._worker:
            return
        if self._worker is None or not self._busy_phase:
            return
        self._busy_phase = text
        self._update_busy_elapsed()

    def _set_busy(self, busy: bool, status_text: str = "") -> None:
        ar = (self.lang == "ar")
        self.btn_send.setEnabled(True)
        if busy:
            self.btn_send.setText("⏹")
            self.btn_send.setToolTip("إيقاف" if ar else "Stop")
            self.btn_send.setStyleSheet(
                "background-color: #DC2626; color: #FFFFFF; border: none; border-radius: 17px; font-size: 14px; font-weight: bold;"
            )
            self._busy_phase = status_text or ("⚡ جاري الإرسال..." if ar else "⚡ Sending...")
            self._busy_started = time.monotonic()
            self._update_busy_elapsed()
            self._busy_timer.start()
        else:
            self.btn_send.setText("➤")
            self.btn_send.setToolTip("إرسال" if ar else "Send")
            self.btn_send.setStyleSheet("")
            self._busy_timer.stop()
            self._busy_phase = ""

        if status_text and not busy:
            self.thinking_lbl.setText(status_text)
        self.thinking_lbl.setVisible(busy)
        if busy:
            QTimer.singleShot(20, self._scroll_to_bottom)

    def set_execution_progress(self, running: bool, text: str = "") -> None:
        self.btn_stop_exec.setVisible(running)
        if running and text:
            self.thinking_lbl.setText(text)
            self.thinking_lbl.setVisible(True)
        elif not running and self._worker is None:
            self.thinking_lbl.hide()

    def _show_web_search_result(self, worker) -> None:
        result = getattr(worker, "web_search_result", None)
        if result is not None and result.status != "cancelled":
            self._append_bubble("assistant" if result.hits else "error", result_message(result, self.lang))

    def _on_reply_ready(self, raw_reply: str) -> None:
        worker = self.sender() or self._worker
        if worker is not None and worker is not self._worker:
            return
        try:
            self._deliver_reply(raw_reply, worker)
        except Exception as exc:
            ar = (self.lang == "ar")
            self._last_request_payload = None
            if isinstance(raw_reply, str) and raw_reply.strip():
                self._append_bubble("assistant", raw_reply.strip())
            else:
                self._append_bubble(
                    "error",
                    f"⚠️ تعذر عرض رد المساعد: {exc}" if ar else f"⚠️ Could not display the assistant reply: {exc}",
                )

    def _deliver_reply(self, raw_reply: str, worker) -> None:
        self._last_request_payload = None

        clean_text, actions, had_bad_json = _extract_text_actions_status(raw_reply)
        ar = (self.lang == "ar")
        searching = bool(getattr(worker, "web_search_enabled", False))
        if searching and (actions or had_bad_json):
            actions = []
            had_bad_json = False
            notice = ("لم تُنفَّذ أوامر من هذا الرد لأن وضع البحث للقراءة فقط."
                      if ar else "No actions were run because search mode is read-only.")
            clean_text = f"{clean_text}\n\n{notice}" if clean_text else notice
        if clean_text:
            display_text = clean_text
        elif actions:
            display_text = "🤖 جاري التجهيز والتنفيذ على الجدول..." if ar else "🤖 Executing on sheet..."
        elif had_bad_json:
            display_text = "⚠️ أرسل المساعد أوامر JSON غير صالحة، يرجى إعادة المحاولة." if ar else "⚠️ AI returned malformed JSON actions. Please retry."
        else:
            display_text = raw_reply.strip()

        history_content = display_text
        if actions:
            parts = []
            for a in actions[:8]:
                k = str(a.get("action", ""))
                if k == "write_table":
                    parts.append(f"write_table@{a.get('start','A1')}({len(a.get('rows',[]))}r)")
                else:
                    ref = a.get("cell") or a.get("col") or a.get("name") or a.get("mode") or ""
                    col_v = a.get("color") or a.get("style") or ""
                    parts.append(f"{k}:{ref} {col_v}".strip())
            if len(actions) > 8:
                parts.append(f"+{len(actions) - 8}")
            history_content += f"\n[نُفّذ: {', '.join(parts)}]"

        self.history.append({"role": "assistant", "content": history_content})
        self._current_chat_id = save_chat_session(self._current_chat_id, self.history)
        self._append_bubble("error" if (had_bad_json and not actions and not clean_text) else "assistant", display_text)
        if searching:
            self._show_web_search_result(worker)

        if had_bad_json and not actions and clean_text:
            self._append_bubble("error", "⚠️ تعذر قراءة أوامر الجدول (JSON غير مكتمل)." if ar else "⚠️ Could not parse sheet actions (malformed JSON).")

        if actions:
            sheet_actions = []
            for act in actions:
                if act.get("action") == "generate_image" and act.get("prompt"):
                    self._pending_image_prompt = act["prompt"]
                else:
                    sheet_actions.append(act)
            if sheet_actions:
                self.actions_requested.emit(sheet_actions)
                if self.bubbles:
                    b_undo = QPushButton("↩️ تراجع عن تعديل الذكاء" if ar else "↩️ Undo AI Edit", self.bubbles[-1].bubble)
                    b_undo.setCursor(Qt.CursorShape.PointingHandCursor)
                    b_undo.clicked.connect(lambda: (b_undo.hide(), self._revert_last_ai_changes()))
                    self.bubbles[-1].bubble.layout().addWidget(b_undo)

    def _on_worker_error(self, error_msg: str) -> None:
        if self.sender() is not None and self.sender() is not self._worker:
            return
        if self._last_request_payload and self._last_request_payload.get("kind") == "chat":
            if self.history and self.history[-1].get("role") == "user":
                self.history.pop()
        self._append_bubble("error", error_msg, show_retry_btn=bool(self._last_request_payload))
        self._show_web_search_result(self.sender() or self._worker)

    def _on_worker_finished(self) -> None:
        finished_worker = self.sender()
        if finished_worker is not None:
            finished_worker.deleteLater()
        if finished_worker is not None and finished_worker is not self._worker and (self._worker is None or self._worker.isRunning()):
            # عامل قديم انتهى بعد استبداله بطلب جديد: لا نلمس حالة الطلب الحالي.
            return
        was_current = finished_worker is None or finished_worker is self._worker
        self._watchdog.stop()
        self._worker = None
        self._set_busy(False)
        if was_current:
            if self._pending_image_prompt:
                prompt = self._pending_image_prompt
                self._pending_image_prompt = None
                self._trigger_image_generation(prompt, auto_insert=True)
            try:
                    from gemini_fallback_addon import enable_gemini_fallback_ui
                    enable_gemini_fallback_ui(AIChatPanel)
            except ImportError:
                pass