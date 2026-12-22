"""
smart_grid_tools.py
أدوات الشريط والتنقل والحماية غير التقليدية (الميزات الـ 9):
1) شريط المسودة الحسابية الفورية (=±/) لحساب التعبير وحقن النتيجة في الخلية مباشرة.
2) الخريطة المصغرة للجدول (Mini-Map Radar) بتحديث ذكي ومخزّن مؤقتاً لتغطية كامل البيانات.
3) دبابيس الخلايا المرجعية (Cell Pins 📌) للانتقال الفوري للخلايا المهمة.
4) الأعمدة القابلة للطي (Accordion Columns ⊞/⊟) لتجميع وإخفاء التفاصيل الفرعية بأمان.
5) مؤشر اتجاه الإدخال الحي (Dynamic Flow Arrow ↵) لتبديل اتجاه Enter (أسفل/يسار/يمين) مع مزامنة الأوراق.
6) تجميد طبقة الصيغ (Formula Layer Freeze fx🔒) لحماية المعادلات مع السماح بإدخال البيانات.
7) سلة محذوفات الخلايا (Cell Trash Bin 🗑️) لاستعادة آخر القيم المحذوفة مع احترام الحماية.
8) قوالب الإدخال السريع (Snippet Stamp ⚡) لإدراج صفوف/قيم متكررة وحساب معادلاتها فوراً.
9) التنبيه الصوتي بالإيقاع (Audio Rhythm Feedback 🔊) بمانع تكرار ذكي للتمييز بين القيم والأخطاء.
"""

from __future__ import annotations

import datetime
import json
import os
import threading
import time

from PySide6.QtCore import QEvent, QObject, QMimeData, QPoint, QRect, QTimer, Qt
from PySide6.QtGui import QColor, QPainter, QPen, QPixmap
from PySide6.QtWidgets import (
    QApplication,
    QAbstractItemView,
    QTableWidgetItem,
    QDialog,
    QFrame,
    QHBoxLayout,
    QInputDialog,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMenu,
    QMessageBox,
    QPushButton,
    QVBoxLayout,
)

from excel_features import ROLE_FORMULA, ROLE_FORMULA_LOCKED
from formulas_engine import col_index_to_letter
from i18n import is_rtl
from theme_icons import get_dialog_stylesheet, resolve_user_file

try:
    import winsound
    HAS_WINSOUND = True
except ImportError:
    HAS_WINSOUND = False


SNIPPETS_FILE = resolve_user_file("smart_snippets.json")
_ARABIC_DIGITS_TRANS = str.maketrans("٠١٢٣٤٥٦٧٨٩", "0123456789")
_LAST_AUDIO_LOCK = threading.Lock()
_LAST_AUDIO_TS = 0.0

DEFAULT_SNIPPETS = [
    {"title": "تاريخ اليوم + حالة مدفوع", "values": ["=اليوم()", "مدفوع"]},
    {"title": "بند مصروف قياسي", "values": ["مصروف تشغيلي", "0", "معتمد"]},
    {"title": "ملخص إجمالي الصف", "values": ["الإجمالي", "=جمع(B2:B10)"]},
]


def _load_snippets() -> list[dict]:
    if not os.path.exists(SNIPPETS_FILE):
        return [dict(x) for x in DEFAULT_SNIPPETS]
    try:
        with open(SNIPPETS_FILE, "r", encoding="utf-8") as f:
            data = json.load(f)
        if isinstance(data, list):
            valid = [
                {
                    "title": str(item["title"]).strip(),
                    "values": [str(v) for v in item["values"]],
                }
                for item in data
                if isinstance(item, dict)
                and isinstance(item.get("title"), str)
                and item["title"].strip()
                and isinstance(item.get("values"), list)
            ]
            if valid:
                return valid
    except (OSError, ValueError, TypeError):
        pass
    return [dict(x) for x in DEFAULT_SNIPPETS]


def _save_snippets(items: list[dict]) -> None:
    tmp = f"{SNIPPETS_FILE}.tmp.{os.getpid()}"
    try:
        parent_dir = os.path.dirname(SNIPPETS_FILE)
        if parent_dir:
            os.makedirs(parent_dir, exist_ok=True)
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(items[:40], f, ensure_ascii=False, indent=2)
        os.replace(tmp, SNIPPETS_FILE)
    except (OSError, TypeError, ValueError):
        pass
    finally:
        if os.path.exists(tmp):
            try:
                os.remove(tmp)
            except OSError:
                pass


def _scroll_to_cell(table, r: int, c: int) -> None:
    if r < 0 or c < 0 or r >= table.rowCount() or c >= table.columnCount():
        return
    it = table.item(r, c)
    if it is not None:
        table.scrollToItem(it)
    else:
        idx = table.model().index(r, c)
        if idx.isValid():
            table.scrollTo(idx)


def _is_cell_formula_protected(table, r: int, c: int) -> bool:
    it = table.item(r, c)
    if it is not None and bool(it.data(ROLE_FORMULA_LOCKED)):
        return True
    if getattr(table, "formula_layer_frozen", False):
        raw = table.get_raw_cell_text(r, c) if hasattr(table, "get_raw_cell_text") else (it.text() if it else "")
        if str(raw).strip().startswith("=") or (it is not None and bool(it.data(ROLE_FORMULA))):
            return True
    return False


# ==============================================================================
# 1. التنبيه الصوتي بالإيقاع (Audio Rhythm Feedback)
# ==============================================================================

def _play_tone_async(kind: str) -> None:
    global _LAST_AUDIO_TS
    now = time.monotonic()
    with _LAST_AUDIO_LOCK:
        if now - _LAST_AUDIO_TS < 0.09:
            return
        _LAST_AUDIO_TS = now

    if HAS_WINSOUND and os.name == "nt":
        def _beep() -> None:
            try:
                if kind == "error":
                    winsound.Beep(300, 75)
                    winsound.Beep(250, 95)
                elif kind == "negative":
                    winsound.Beep(420, 85)
                else:
                    winsound.Beep(880, 35)
            except Exception:
                pass
        threading.Thread(target=_beep, daemon=True).start()
    else:
        try:
            import math, struct
            from PySide6.QtCore import QByteArray,QBuffer,QIODevice
            from PySide6.QtMultimedia import QAudioFormat,QAudioSink
            frequency={'error':260,'negative':420,'ok':880}.get(kind,880)
            duration=0.09 if kind!='ok' else 0.04
            rate=22050
            pcm=b''.join(struct.pack('<h',int(2800*math.sin(2*math.pi*frequency*i/rate))) for i in range(int(rate*duration)))
            fmt=QAudioFormat();fmt.setSampleRate(rate);fmt.setChannelCount(1);fmt.setSampleFormat(QAudioFormat.SampleFormat.Int16)
            app=QApplication.instance()
            sink=QAudioSink(fmt,app);buffer=QBuffer(sink);buffer.setData(QByteArray(pcm));buffer.open(QIODevice.OpenModeFlag.ReadOnly)
            sink._buffer=buffer;sink.start(buffer);QTimer.singleShot(350, sink.deleteLater)
        except (ImportError,RuntimeError):QApplication.beep()


def _on_item_audio_feedback(editor, table, item) -> None:
    if getattr(editor, "_updating", False) or item is None:
        return
    if not getattr(table, "_audio_rhythm_enabled", False):
        return
    txt = item.text().strip()
    if not txt:
        return
    if txt.startswith("#"):
        _play_tone_async("error")
        return

    clean = txt.translate(_ARABIC_DIGITS_TRANS).strip()
    neg_paren = clean.startswith("(") and clean.endswith(")")
    if neg_paren:
        clean = clean[1:-1].strip()
    for token in (",", " ", "ر.س", "AED", "SAR", "USD", "$", "€", "£", "%"):
        clean = clean.replace(token, "")
    try:
        num = float(clean)
        if neg_paren:
            num = -num
        _play_tone_async("negative" if num < 0 else "ok")
    except ValueError:
        rule=getattr(table,'_validation_rules',{}).get((item.row(),item.column()),{})
        numeric=rule.get('type') in ('decimal','integer','whole','number') or any(key in str(rule).lower() for key in ('decimal','integer','whole','number'))
        _play_tone_async('error' if numeric else 'ok')


# ==============================================================================
# 2. الخريطة المصغرة للجدول (Mini-Map Radar)
# ==============================================================================

class TableMiniMapWidget(QFrame):
    """خريطة مصغرة تفاعلية تعرض توزيع البيانات والمعادلات والأخطاء للانتقال السريع."""

    def __init__(self, editor, parent=None):
        super().__init__(parent)
        self.editor = editor
        self.setFixedWidth(124)
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self.refresh_tooltip()
        self._cache_pix: QPixmap | None = None
        self._dirty = True
        self._cached_extent = (1, 1)
        self._debounce_timer = QTimer(self)
        self._debounce_timer.setSingleShot(True)
        self._debounce_timer.setInterval(70)
        self._debounce_timer.timeout.connect(self._rebuild_and_paint)
        self.hide()

    def refresh_tooltip(self) -> None:
        ar = (getattr(self.editor, "lang", "ar") == "ar")
        self.setToolTip("انقر على أي منطقة للانتقال إليها فوراً" if ar else "Click anywhere to jump")

    def mark_dirty(self, immediate: bool = False) -> None:
        self._dirty = True
        if not self.isVisible():
            return
        if immediate:
            self._debounce_timer.stop()
            self._rebuild_and_paint()
        elif not self._debounce_timer.isActive():
            self._debounce_timer.start()

    def _rebuild_and_paint(self) -> None:
        self._dirty = True
        self.update()

    def _compute_cache(self, t) -> None:
        is_dark = (self.editor.theme != "pearl_day")
        ar = (getattr(self.editor, "lang", "ar") == "ar")
        w, h = max(20, self.width()), max(40, self.height())
        pix = QPixmap(w, h)
        p = QPainter(pix)

        bg = QColor("#14191D") if is_dark else QColor("#F8FAFC")
        brd = QColor("#2E373F") if is_dark else QColor("#D1D5DB")
        p.fillRect(0, 0, w, h, bg)
        p.setPen(QPen(brd, 1))
        p.drawRect(0, 0, w - 1, h - 1)

        p.setPen(QColor("#107C41") if not is_dark else QColor("#4ADE80"))
        p.drawText(QRect(4, 2, w - 8, 16), Qt.AlignmentFlag.AlignCenter, "🗺️ الخريطة" if ar else "🗺️ Mini-Map")

        row_cnt = t.rowCount()
        col_cnt = t.columnCount()
        get_item = t.item

        points: list[tuple[int, int, int]] = []  # (r, c, kind: 0=data, 1=formula, 2=err)
        max_used_r = 0
        max_used_c = 0

        for r in range(row_cnt):
            for c in range(col_cnt):
                it = get_item(r, c)
                if it is None:
                    continue
                txt = it.text().strip()
                if not txt:
                    continue
                if r > max_used_r:
                    max_used_r = r
                if c > max_used_c:
                    max_used_c = c
                if txt.startswith("#"):
                    points.append((r, c, 2))
                elif it.data(ROLE_FORMULA):
                    points.append((r, c, 1))
                else:
                    points.append((r, c, 0))

        cr, cc = max(0, t.currentRow()), max(0, t.currentColumn())
        disp_r = max(1, row_cnt)
        disp_c = max(1, col_cnt)
        self._cached_extent = (disp_r, disp_c)

        pad_x, pad_y = 6, 20
        draw_w = max(20, w - pad_x * 2)
        draw_h = max(40, h - pad_y - 8)
        cw = draw_w / max(1, disp_c)
        rh = draw_h / max(1, disp_r)
        is_rtl_dir = (t.layoutDirection() == Qt.LayoutDirection.RightToLeft)

        col_err = QColor("#EF4444")
        col_fx = QColor("#3B82F6")
        col_val = QColor("#107C41") if not is_dark else QColor("#34D399")
        bw = max(2, int(cw))
        bh = max(2, int(rh))

        for r, c, kind in points:
            if r >= disp_r or c >= disp_c:
                continue
            x = pad_x + ((disp_c - 1 - c) if is_rtl_dir else c) * cw
            y = pad_y + r * rh
            p.fillRect(int(x), int(y), bw, bh, col_err if kind == 2 else (col_fx if kind == 1 else col_val))

        p.end()
        self._cache_pix = pix
        self._dirty = False

    def resizeEvent(self, event) -> None:
        super().resizeEvent(event)
        self._dirty = True

    def paintEvent(self, event) -> None:
        t = self.editor.current_table()
        if not t:
            p = QPainter(self)
            is_dark = (self.editor.theme != "pearl_day")
            p.fillRect(self.rect(), QColor("#14191D") if is_dark else QColor("#F8FAFC"))
            return

        if self._dirty or self._cache_pix is None or self._cache_pix.size() != self.size():
            self._compute_cache(t)

        p = QPainter(self)
        if self._cache_pix is not None:
            p.drawPixmap(0, 0, self._cache_pix)

        disp_r, disp_c = self._cached_extent
        cr, cc = max(0, t.currentRow()), max(0, t.currentColumn())
        if cr < disp_r and cc < disp_c:
            pad_x, pad_y = 6, 20
            draw_w = max(20, self.width() - pad_x * 2)
            draw_h = max(40, self.height() - pad_y - 8)
            cw = draw_w / max(1, disp_c)
            rh = draw_h / max(1, disp_r)
            is_rtl_dir = (t.layoutDirection() == Qt.LayoutDirection.RightToLeft)
            cx = pad_x + ((disp_c - 1 - cc) if is_rtl_dir else cc) * cw
            cy = pad_y + cr * rh
            p.setPen(QPen(QColor("#F59E0B"), 1.6))
            p.setBrush(Qt.BrushStyle.NoBrush)
            p.drawRect(QRect(int(cx) - 1, int(cy) - 1, max(4, int(cw) + 2), max(4, int(rh) + 2)))

    def mousePressEvent(self, event) -> None:
        t = self.editor.current_table()
        if not t or event.button() != Qt.MouseButton.LeftButton:
            return
        disp_r, disp_c = self._cached_extent
        max_r = min(t.rowCount(), max(1, disp_r))
        max_c = min(t.columnCount(), max(1, disp_c))
        pad_x, pad_y = 6, 20
        draw_w = max(20, self.width() - pad_x * 2)
        draw_h = max(40, self.height() - pad_y - 8)
        pos = event.position().toPoint()
        r = max(0, min(max_r - 1, int((pos.y() - pad_y) / draw_h * max_r)))
        c_raw = max(0, min(max_c - 1, int((pos.x() - pad_x) / draw_w * max_c)))
        c = (max_c - 1 - c_raw) if (t.layoutDirection() == Qt.LayoutDirection.RightToLeft) else c_raw
        t.setCurrentCell(r, c)
        _scroll_to_cell(t, r, c)
        self.update()


# ==============================================================================
# 3. سلة محذوفات الخلايا (Cell Trash Bin 🗑️)
# ==============================================================================

def _show_trash_dialog(editor):
    dialog = getattr(editor, '_trash_dialog', None)
    import shiboken6
    if dialog is None or not shiboken6.isValid(dialog):
        dialog = CellTrashDialog(editor, editor)
        editor._trash_dialog = dialog
    dialog._reload();dialog.show();dialog.raise_();dialog.activateWindow()


class CellTrashDialog(QDialog):
    def __init__(self, editor, parent=None):
        super().__init__(parent or editor)
        self.editor = editor
        self.source_table = editor.current_table()
        ar = (editor.lang == "ar")
        self.setWindowTitle("🗑️ سلة محذوفات الخلايا" if ar else "🗑️ Cell Trash Bin")
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft if is_rtl(editor.lang) else Qt.LayoutDirection.LeftToRight)
        self.resize(440, 350)
        self.setStyleSheet(get_dialog_stylesheet(editor.theme))

        v = QVBoxLayout(self)
        self.list_w = _TrashDragList(self)
        self.list_w.setDragEnabled(True)
        self.list_w.setDragDropMode(QAbstractItemView.DragDropMode.DragOnly)
        self._drop_filter = _TrashDropFilter(self)
        self.editor.current_table().viewport().setAcceptDrops(True)
        self.editor.current_table().viewport().installEventFilter(self._drop_filter)
        v.addWidget(self.list_w, 1)

        btns = QHBoxLayout()
        b_orig = QPushButton("↩️ استعادة لموقعها الأصلي" if ar else "↩️ Restore Original", self)
        b_orig.clicked.connect(lambda: self._restore(to_current=False))
        b_cur = QPushButton("📥 استعادة للخلية الحالية" if ar else "📥 Restore to Current", self)
        b_cur.clicked.connect(lambda: self._restore(to_current=True))
        b_clr = QPushButton("إفراغ السلة" if ar else "Empty Trash", self)
        b_clr.setProperty("class", "DangerBtn")
        b_clr.clicked.connect(self._clear_trash)
        btns.addWidget(b_orig)
        btns.addWidget(b_cur)
        btns.addWidget(b_clr)
        v.addLayout(btns)
        self._reload()

    def _reload(self) -> None:
        self.list_w.clear()
        t = self.editor.current_table()
        if t is not self.source_table:
            import shiboken6
            if self.source_table is not None and shiboken6.isValid(self.source_table):
                self.source_table.viewport().removeEventFilter(self._drop_filter)
            self.source_table = t
            if t is not None:
                t.viewport().setAcceptDrops(True)
                t.viewport().installEventFilter(self._drop_filter)
        trash = getattr(t, "_cell_trash", []) if t else []
        for idx, entry in enumerate(reversed(trash)):
            it = QListWidgetItem(f"[{entry['ref']}]  {entry['raw'][:45]}   ({entry['ts']})")
            it.setData(Qt.ItemDataRole.UserRole, len(trash) - 1 - idx)
            self.list_w.addItem(it)

    def _restore(self, to_current):
        item=self.list_w.currentItem()
        if item is None:return
        table=self.editor.current_table()
        row=table.currentRow() if to_current else None
        col=table.currentColumn() if to_current else None
        self.restore_entry(item.data(Qt.ItemDataRole.UserRole),row,col)

    def restore_entry(self,idx,row=None,col=None):
        table=self.editor.current_table()
        if table is not self.source_table or table is None or not self.editor._check_not_locked():return False
        trash=getattr(table,'_cell_trash',[])
        if not isinstance(idx,int) or not 0<=idx<len(trash):return False
        entry=trash[idx];r=entry['r'] if row is None else row;c=entry.get('c',0) if col is None else col
        if r<0 or c<0:return False
        if entry.get('kind')=='row':
            r=min(r,table.rowCount())
            if getattr(table,'formula_layer_frozen',False):return False
            before=self.editor._capture_table_state(table)
            table.insertRow(r)
            for cc,source in enumerate(entry.get('items',[])):
                if cc>=table.columnCount():table.setColumnCount(cc+1)
                if source is not None:
                    previous=self.editor._updating;self.editor._updating=True
                    try:table.setItem(r,cc,source.clone())
                    finally:self.editor._updating=previous
            table.setRowHeight(r,entry.get('height',table.DEFAULT_ROW_H));table.setRowHidden(r,entry.get('hidden',False))
            for cc,span in entry.get('spans',[]):
                if span>1:table.setSpan(r,cc,1,span)
        else:
            if r>=table.rowCount() or c>=table.columnCount() or _is_cell_formula_protected(table,r,c):return False
            if table.get_raw_cell_text(r,c).strip():return False
            before=self.editor._capture_table_state(table)
            source=entry.get('item')
            if source is not None:
                previous=self.editor._updating;self.editor._updating=True
                try:table.setItem(r,c,source.clone())
                finally:self.editor._updating=previous
            else:self.editor._set_cell_value(table,r,c,entry['raw'],record_undo=False,recalc=False)
        table.recalculate_all();table.refresh_headers()
        trash.pop(idx)
        self.editor._push_undo_snapshot(table,before);self.editor.is_modified=True
        self._reload();return True

    def _clear_trash(self) -> None:
        t = self.editor.current_table()
        if not t:
            return
        if t and isinstance(getattr(t, "_cell_trash", None), list):
            t._cell_trash.clear()
        self._reload()


def _push_to_trash(table, r: int, c: int, old_raw: str) -> None:
    if not old_raw or not str(old_raw).strip():
        return
    if not isinstance(getattr(table, "_cell_trash", None), list):
        table._cell_trash = []
    table._cell_trash.append({
        "r": r,
        "c": c,
        "ref": f"{col_index_to_letter(c)}{r + 1}",
        "raw": str(old_raw),
        "item": table.item(r,c).clone() if table.item(r,c) is not None else None,
        "ts": datetime.datetime.now().strftime("%H:%M:%S"),
    })
    if len(table._cell_trash) > 50:
        table._cell_trash.pop(0)


# ==============================================================================
# 4. الدبابيس المرجعية (📌)، طي الأعمدة (⊞)، القوالب (⚡)، والمسودة الحسابية (=±/)
# ==============================================================================

def _open_pins_menu(editor, anchor_btn: QPushButton) -> None:
    t = editor.current_table()
    if not t:
        return
    if not isinstance(getattr(t, "_pinned_cells", None), list):
        t._pinned_cells = []
    ar = (editor.lang == "ar")
    r, c = max(0, t.currentRow()), max(0, t.currentColumn())
    cur_ref = f"{col_index_to_letter(c)}{r + 1}"

    menu = QMenu(editor)
    is_pinned = (r, c) in t._pinned_cells
    a_toggle = menu.addAction(
        (f"إلغاء تثبيت {cur_ref}" if is_pinned else f"📌 تثبيت الخلية الحالية ({cur_ref})")
        if ar else (f"Unpin {cur_ref}" if is_pinned else f"📌 Pin Current ({cur_ref})")
    )
    menu.addSeparator()
    pin_map = {}
    for pr, pc in list(t._pinned_cells):
        if 0 <= pr < t.rowCount() and 0 <= pc < t.columnCount():
            p_ref = f"{col_index_to_letter(pc)}{pr + 1}"
            it = t.item(pr, pc)
            preview = (it.text().strip()[:20] if it else "")
            pin_map[menu.addAction(f"📍 {p_ref}  {preview}")] = (pr, pc)

    chosen = menu.exec(anchor_btn.mapToGlobal(QPoint(0, anchor_btn.height() + 4)))
    if chosen == a_toggle:
        if is_pinned:
            t._pinned_cells.remove((r, c))
        else:
            t._pinned_cells.append((r, c))
        editor.is_modified = True
    elif chosen in pin_map:
        pr, pc = pin_map[chosen]
        if 0 <= pr < t.rowCount() and 0 <= pc < t.columnCount():
            t.setCurrentCell(pr, pc)
            _scroll_to_cell(t, pr, pc)


def _sync_accordion_hidden_columns(table) -> None:
    groups = getattr(table, "_accordion_groups", [])
    if not isinstance(groups, list):
        return
    col_cnt = table.columnCount()
    managed: set[int] = set()
    should_hide: set[int] = set()
    for g in groups:
        if not isinstance(g, dict):
            continue
        c1 = max(0, int(g.get("c1", 0)))
        c2 = min(col_cnt - 1, int(g.get("c2", -1)))
        if c1 >= c2:
            continue
        for cc in range(c1 + 1, c2 + 1):
            managed.add(cc)
            if g.get("collapsed"):
                should_hide.add(cc)
    for cc in managed:
        table.setColumnHidden(cc, cc in should_hide)


def _open_accordion_menu(editor, anchor_btn: QPushButton) -> None:
    t = editor.current_table()
    if not t:
        return
    if not isinstance(getattr(t, "_accordion_groups", None), list):
        t._accordion_groups = []
    ar = (editor.lang == "ar")
    menu = QMenu(editor)
    a_create = menu.addAction("➕ تجميع الأعمدة المحددة للطي" if ar else "➕ Group Selected Columns")
    menu.addSeparator()

    grp_map = {}
    for g in t._accordion_groups:
        if not isinstance(g, dict):
            continue
        c1 = max(0, min(t.columnCount() - 1, int(g.get("c1", 0))))
        c2 = max(0, min(t.columnCount() - 1, int(g.get("c2", 0))))
        if c1 >= c2:
            continue
        icon = "⊞ فتح" if g.get("collapsed") else "⊟ طي"
        lbl = f"{icon}: {g.get('label', '')} ({col_index_to_letter(c1)}:{col_index_to_letter(c2)})"
        grp_map[menu.addAction(lbl)] = g

    if t._accordion_groups:
        menu.addSeparator()
        a_clear = menu.addAction("فك كل المجموعات وإظهار الأعمدة" if ar else "Ungroup All")
    else:
        a_clear = None

    chosen = menu.exec(anchor_btn.mapToGlobal(QPoint(0, anchor_btn.height() + 4)))
    if chosen is None:
        return
    if not editor._check_not_locked():
        return

    if chosen == a_create:
        ranges = t.selectedRanges()
        if not ranges or ranges[0].columnCount() < 2:
            QMessageBox.information(
                editor,
                "طي الأعمدة" if ar else "Column Accordion",
                "حدد عمودين متجاورين على الأقل." if ar else "Select at least 2 adjacent columns.",
            )
            return
        rng = ranges[0]
        name, ok = QInputDialog.getText(
            editor,
            "⊞ مجموعة أعمدة" if ar else "Column Group",
            "اسم المجموعة:" if ar else "Group label:",
        )
        if ok:
            lbl = name.strip() or f"{col_index_to_letter(rng.leftColumn())}:{col_index_to_letter(rng.rightColumn())}"
            t._accordion_groups.append({
                "c1": rng.leftColumn(),
                "c2": rng.rightColumn(),
                "label": lbl,
                "collapsed": True,
            })
            _sync_accordion_hidden_columns(t)
            editor.is_modified = True
    elif chosen in grp_map:
        g = grp_map[chosen]
        g["collapsed"] = not g.get("collapsed", False)
        _sync_accordion_hidden_columns(t)
        editor.is_modified = True
    elif a_clear and chosen == a_clear:
        for g in t._accordion_groups:
            if isinstance(g, dict):
                g["collapsed"] = False
        _sync_accordion_hidden_columns(t)
        t._accordion_groups.clear()
        editor.is_modified = True


def _open_snippets_menu(editor, anchor_btn: QPushButton) -> None:
    t = editor.current_table()
    if not t:
        return
    ar = (editor.lang == "ar")
    snippets = _load_snippets()
    menu = QMenu(editor)
    a_save = menu.addAction("💾 حفظ الصف/التحديد الحالي كقالب سريع" if ar else "💾 Save Selection as Snippet")
    menu.addSeparator()
    snip_map = {}
    for sn in snippets:
        snip_map[menu.addAction(f"⚡ {sn['title']}")] = sn

    chosen = menu.exec(anchor_btn.mapToGlobal(QPoint(0, anchor_btn.height() + 4)))
    if chosen == a_save:
        ranges = t.selectedRanges()
        if not ranges:
            QMessageBox.information(editor, "⚡ القوالب" if ar else "Snippets", "حدد صفاً أو نطاق خلايا أولاً." if ar else "Select cells first.")
            return
        rng = ranges[0]
        vals = [t.get_raw_cell_text(rng.topRow(), c) for c in range(rng.leftColumn(), rng.rightColumn() + 1)]
        if not any(v.strip() for v in vals if isinstance(v, str)):
            QMessageBox.information(editor, "⚡ القوالب" if ar else "Snippets", "الصف المحدد فارغ." if ar else "Selected row is empty.")
            return
        title, ok = QInputDialog.getText(editor, "⚡ قالب جديد" if ar else "New Snippet", "اسم القالب:" if ar else "Name:")
        if ok and title.strip():
            snippets.insert(0, {"title": title.strip(), "values": vals})
            _save_snippets(snippets)
    elif chosen in snip_map and editor._check_not_locked():
        vals = snip_map[chosen].get("values", [])
        r, c = t.currentRow(), t.currentColumn()
        if r < 0 or c < 0:
            QMessageBox.information(editor, "⚡ القوالب" if ar else "Snippets", "حدد خلية بداية الإدراج أولاً." if ar else "Select a target cell first.")
            return
        changes = []
        skipped_locked = False
        for off, v in enumerate(vals):
            cc = c + off
            if cc >= t.columnCount():
                break
            if _is_cell_formula_protected(t, r, cc):
                skipped_locked = True
                continue
            old_v = t.get_raw_cell_text(r, cc)
            new_v = str(v)
            changes.append((r, cc, old_v, new_v))
            is_fx = new_v.strip().startswith("=")
            editor._set_cell_value(t, r, cc, new_v, record_undo=False, recalc=is_fx)
        if changes:
            if t.formula_engine.auto_calc:
                t.recalculate_dependents([(rr, cc) for rr, cc, _, _ in changes])
            if hasattr(editor, "_push_delta_undo"):
                editor._push_delta_undo(t, changes)
        if skipped_locked:
            QMessageBox.information(
                editor,
                "حماية الصيغ" if ar else "Formula Protection",
                "تم تخطي بعض الخلايا لأنها تحتوي على معادلات محمية."
                if ar else "Some cells were skipped because they contain protected formulas.",
            )


def _install_table_tools(editor, table) -> None:
    if table is None or getattr(table, "_smart_grid_tools_installed", False):
        return
    table._smart_grid_tools_installed = True
    if not isinstance(getattr(table, "_cell_trash", None), list):
        table._cell_trash = []
    if not isinstance(getattr(table, "_pinned_cells", None), list):
        table._pinned_cells = []
    if not isinstance(getattr(table, "_accordion_groups", None), list):
        table._accordion_groups = []
    if not hasattr(table, "_audio_rhythm_enabled"):
        table._audio_rhythm_enabled = False

    table.itemChanged.connect(lambda it, tbl=table: _on_item_audio_feedback(editor, tbl, it))
    table.itemChanged.connect(lambda _it: editor._minimap.mark_dirty() if hasattr(editor, "_minimap") else None)
    table.currentCellChanged.connect(
        lambda *_: editor._minimap.update() if hasattr(editor, "_minimap") and editor._minimap.isVisible() else None
    )


def _sync_smart_tools_ui(editor) -> None:
    t = editor.current_table() if hasattr(editor, "current_table") else None
    if t is not None:
        _install_table_tools(editor, t)

    ar = (getattr(editor, "lang", "ar") == "ar")
    refs = getattr(editor, "_smart_tools_refs", None)
    if refs:
        enter_dir = getattr(t, "enter_direction", "down") if t is not None else "down"
        flow_labels = {
            "down": "↵ أسفل" if ar else "↵ Down",
            "left": "← يسار" if ar else "← Left",
            "right": "→ يمين" if ar else "→ Right",
        }
        caption = flow_labels.get(enter_dir, flow_labels["down"])
        flow = refs["btn_flow"]
        if flow.property('professionalCaption') is not None:
            flow.setProperty('professionalCaption', caption);flow.setToolTip(caption);flow.setText('')
        else: flow.setText(caption)

        btn_audio = refs["btn_audio"]
        was_b = btn_audio.blockSignals(True)
        btn_audio.setChecked(bool(getattr(t, "_audio_rhythm_enabled", False)) if t else False)
        btn_audio.blockSignals(was_b)

        btn_flz = refs["btn_flz"]
        was_f = btn_flz.blockSignals(True)
        btn_flz.setChecked(bool(getattr(t, "formula_layer_frozen", False)) if t else False)
        btn_flz.blockSignals(was_f)

    minimap = getattr(editor, "_minimap", None)
    if minimap is not None and minimap.isVisible():
        minimap.mark_dirty(immediate=True)


def _attach_ui(editor) -> None:
    ar = (editor.lang == "ar")

    minimap = TableMiniMapWidget(editor, editor)
    editor._minimap = minimap
    if hasattr(editor, "main_splitter"):
        editor.main_splitter.addWidget(minimap)

    t0 = editor.current_table()
    if t0:
        _install_table_tools(editor, t0)

    txt_scratch = QLineEdit(editor)
    txt_scratch.setFixedWidth(128)
    txt_scratch.setPlaceholderText("=±/ مسودة سريعة..." if ar else "=±/ Scratchpad...")
    txt_scratch.setToolTip("اكتب عملية حسابية واضغط Enter لحقن النتيجة في الخلية" if ar else "Type math and press Enter")

    def _run_scratchpad() -> None:
        cur_ar = (getattr(editor, "lang", "ar") == "ar")
        if not editor._check_not_locked():
            return
        t = editor.current_table()
        expr = txt_scratch.text().strip()
        if not t or not expr:
            return
        r, c = t.currentRow(), t.currentColumn()
        if r < 0 or c < 0:
            QMessageBox.information(
                editor,
                "مسودة حسابية" if cur_ar else "Scratchpad",
                "حدد خلية أولاً لحقن النتيجة فيها." if cur_ar else "Select a target cell first.",
            )
            return
        if _is_cell_formula_protected(t, r, c):
            QMessageBox.warning(
                editor,
                "حماية الصيغ" if cur_ar else "Formula Protection",
                "هذه الخلية تحتوي على معادلة محمية." if cur_ar else "This cell contains a protected formula.",
            )
            return
        ok, res = t.formula_engine.evaluate_expression(expr, r, c)
        if ok:
            editor._set_cell_value(t, r, c, res)
            txt_scratch.clear()
        else:
            QMessageBox.warning(
                editor,
                "مسودة حسابية" if cur_ar else "Scratchpad",
                f"تعبير غير صالح ({res})" if cur_ar else f"Invalid expression ({res})",
            )

    txt_scratch.returnPressed.connect(_run_scratchpad)

    btn_flow = editor._make_raw_btn("↵ أسفل" if ar else "↵ Down", "flow_arrow", lambda: _cycle_enter_dir(editor, btn_flow))
    btn_snip = editor._make_raw_btn("⚡ قوالب" if ar else "⚡ Snippets", "flash_fill", lambda: _open_snippets_menu(editor, btn_snip))
    btn_trash = editor._make_raw_btn("🗑️ السلة" if ar else "🗑️ Trash", "trash", lambda: _show_trash_dialog(editor))
    btn_audio = editor._make_raw_btn("🔊 صوت" if ar else "🔊 Audio", "audio", lambda chk: _toggle_audio(editor, chk), checkable=True)

    btn_map = editor._make_raw_btn(
        "🗺️ خريطة" if ar else "🗺️ MiniMap",
        "minimap",
        lambda chk: (minimap.setVisible(chk), minimap.mark_dirty(immediate=True) if chk else None),
        checkable=True,
    )
    btn_pins = editor._make_raw_btn("📌 دبابيس" if ar else "📌 Pins", "pin", lambda: _open_pins_menu(editor, btn_pins))
    btn_acc = editor._make_raw_btn("⊞ طي أعمدة" if ar else "⊞ Accordion", "group_rows", lambda: _open_accordion_menu(editor, btn_acc))
    btn_flz = editor._make_raw_btn("fx🔒 قفل الصيغ" if ar else "fx🔒 Lock Fx", "lock", lambda chk: _toggle_formula_freeze(editor, chk), checkable=True)

    editor._smart_tools_refs = {
        "txt_scratch": txt_scratch,
        "btn_flow": btn_flow,
        "btn_snip": btn_snip,
        "btn_trash": btn_trash,
        "btn_audio": btn_audio,
        "btn_map": btn_map,
        "btn_pins": btn_pins,
        "btn_acc": btn_acc,
        "btn_flz": btn_flz,
    }
    editor._smart_ribbon_groups = []

    try:
        home_r1 = editor.ribbon_pages[0].layout().itemAt(0).layout()
        grp_entry = editor._wrap_group([txt_scratch, btn_flow], "مسودة وإدخال" if ar else "Quick Entry", [btn_snip, btn_trash, btn_audio])
        home_r1.insertWidget(max(0, home_r1.count() - 1), grp_entry)

        view_r1 = editor.ribbon_pages[7].layout().itemAt(0).layout()
        grp_nav = editor._wrap_group([btn_map, btn_pins, btn_acc, btn_flz], "تصفح وحماية ذكية" if ar else "Smart Nav")
        view_r1.insertWidget(max(0, view_r1.count() - 1), grp_nav)

        editor._smart_ribbon_groups = [
            (grp_entry, "مسودة وإدخال", "Quick Entry"),
            (grp_nav, "تصفح وحماية ذكية", "Smart Nav"),
        ]
    except Exception:
        pass

    orig_set_val = editor._set_cell_value

    def wrapped_set_val(table, row: int, col: int, text: str, record_undo: bool = True, recalc: bool = True) -> None:
        if text is None or not str(text).strip():
            it = table.item(row, col)
            if it and not _is_cell_formula_protected(table,row,col):
                old_raw = table.get_raw_cell_text(row, col)
                if str(old_raw).strip():
                    _push_to_trash(table, row, col, old_raw)
        orig_set_val(table, row, col, "" if text is None else text, record_undo=record_undo, recalc=recalc)

    editor._set_cell_value = wrapped_set_val

    if hasattr(editor, "sheets_tabs"):
        editor.sheets_tabs.currentChanged.connect(lambda _idx: _sync_smart_tools_ui(editor))

    if hasattr(editor, "_command_registry"):
        editor._command_registry.extend([
            ("مسودة حسابية scratchpad", txt_scratch.setFocus),
            ("اتجاه الادخال enter flow", btn_flow.click),
            ("خريطة مصغرة minimap", btn_map.click),
            ("دبابيس pins bookmarks", btn_pins.click),
            ("طي اعمدة accordion", btn_acc.click),
            ("سلة المحذوفات trash", btn_trash.click),
            ("قوالب سريعة snippets", btn_snip.click),
            ("تنبيه صوتي audio rhythm", btn_audio.click),
            ("تجميد الصيغ formula lock", btn_flz.click),
        ])


def _cycle_enter_dir(editor, btn: QPushButton) -> None:
    t = editor.current_table()
    if not t:
        return
    order = ["down", "left", "right"]
    cur = getattr(t, "enter_direction", "down")
    nxt = order[(order.index(cur) + 1) % len(order)] if cur in order else "down"
    t.enter_direction = nxt
    editor.is_modified = True
    ar = (editor.lang == "ar")
    labels = {
        "down": "↵ أسفل" if ar else "↵ Down",
        "left": "← يسار" if ar else "← Left",
        "right": "→ يمين" if ar else "→ Right",
    }
    caption=labels[nxt]
    if btn.property('professionalCaption') is not None:
        btn.setProperty('professionalCaption',caption);btn.setToolTip(caption);btn.setText('')
    else:btn.setText(caption)


def _toggle_audio(editor, checked: bool) -> None:
    t = editor.current_table()
    if t:
        t._audio_rhythm_enabled = checked


def _toggle_formula_freeze(editor, checked: bool) -> None:
    t = editor.current_table()
    if t:
        t.formula_layer_frozen = checked
        editor.is_modified = True


def enable_smart_grid_tools(editor_cls) -> None:
    if getattr(editor_cls, "_smart_grid_tools_attached", False):
        return
    editor_cls._smart_grid_tools_attached = True

    orig_init = editor_cls.__init__
    orig_add_sheet = editor_cls.add_new_sheet
    orig_ctx = getattr(editor_cls, "_refresh_contextual_states", None)
    orig_settings = getattr(editor_cls, "_on_settings_updated", None)

    def wrapped_init(self, *args, **kwargs):
        orig_init(self, *args, **kwargs)
        _attach_ui(self)
        _sync_smart_tools_ui(self)

    def wrapped_add_sheet(self, name: str | None = None):
        t = orig_add_sheet(self, name)
        if t is not None:
            _install_table_tools(self, t)
        return t

    def wrapped_ctx(self):
        if callable(orig_ctx):
            orig_ctx(self)
        _sync_smart_tools_ui(self)

    def wrapped_settings(self, new_settings: dict):
        if callable(orig_settings):
            orig_settings(self, new_settings)
        refs = getattr(self, "_smart_tools_refs", None)
        if refs:
            ar = (getattr(self, "lang", "ar") == "ar")
            refs["txt_scratch"].setPlaceholderText("=±/ مسودة سريعة..." if ar else "=±/ Scratchpad...")
            refs["txt_scratch"].setToolTip(
                "اكتب عملية حسابية واضغط Enter لحقن النتيجة في الخلية" if ar else "Type math and press Enter"
            )
            refs["btn_snip"].setText("⚡ قوالب" if ar else "⚡ Snippets")
            refs["btn_trash"].setText("🗑️ السلة" if ar else "🗑️ Trash")
            refs["btn_audio"].setText("🔊 صوت" if ar else "🔊 Audio")
            refs["btn_map"].setText("🗺️ خريطة" if ar else "🗺️ MiniMap")
            refs["btn_pins"].setText("📌 دبابيس" if ar else "📌 Pins")
            refs["btn_acc"].setText("⊞ طي أعمدة" if ar else "⊞ Accordion")
            refs["btn_flz"].setText("fx🔒 قفل الصيغ" if ar else "fx🔒 Lock Fx")
            _sync_smart_tools_ui(self)

        minimap = getattr(self, "_minimap", None)
        if minimap is not None:
            minimap.refresh_tooltip()
            minimap.mark_dirty(immediate=True)

        for grp, t_ar, t_en in getattr(self, "_smart_ribbon_groups", []):
            if hasattr(grp, "setTitle"):
                grp.setTitle(t_ar if getattr(self, "lang", "ar") == "ar" else t_en)

    editor_cls.__init__ = wrapped_init
    editor_cls.add_new_sheet = wrapped_add_sheet
    if callable(orig_ctx):
        editor_cls._refresh_contextual_states = wrapped_ctx
    if callable(orig_settings):
        editor_cls._on_settings_updated = wrapped_settings

class _TrashDragList(QListWidget):
    def mimeData(self,items):
        data=QMimeData()
        if items:data.setData('application/x-smartexcel-trash',str(items[0].data(Qt.ItemDataRole.UserRole)).encode('ascii'))
        return data

class _TrashDropFilter(QObject):
    def __init__(self,dialog):super().__init__(dialog);self.dialog=dialog
    def eventFilter(self,obj,event):
        if event.type() in (QEvent.Type.DragEnter,QEvent.Type.DragMove,QEvent.Type.Drop) and event.mimeData().hasFormat('application/x-smartexcel-trash'):
            table=self.dialog.editor.current_table()
            if obj is not table.viewport():return False
            if event.type()==QEvent.Type.Drop:
                index=table.indexAt(event.position().toPoint())
                if not index.isValid():return True
                try:idx=int(bytes(event.mimeData().data('application/x-smartexcel-trash')).decode('ascii'))
                except ValueError:return True
                if self.dialog.restore_entry(idx,index.row(),index.column()):event.acceptProposedAction()
            else:event.acceptProposedAction()
            return True
        return False


def _push_row_to_trash(table,row):
    if not isinstance(getattr(table,'_cell_trash',None),list):table._cell_trash=[]
    table._cell_trash.append({'kind':'row','r':row,'c':0,'ref':str(row+1),
        'raw':' | '.join(table.get_raw_cell_text(row,c) for c in range(table.columnCount())),
        'ts':datetime.datetime.now().strftime('%H:%M:%S'),
        'items':[table.item(row,c).clone() if table.item(row,c) is not None else None for c in range(table.columnCount())],
        'height':table.rowHeight(row),'hidden':table.isRowHidden(row),
        'spans':[(c,table.columnSpan(row,c)) for c in range(table.columnCount()) if table.columnSpan(row,c)>1]})
    if len(table._cell_trash)>50:table._cell_trash.pop(0)
