"""
ai_bridge.py
جسر الأتمتة الشاملة بين المساعد الذكي ومحرر الجداول:
1) يركّب لوحة الدردشة داخل QSplitter مع وضع زر الذكاء في _title_bar_layout.
2) يوفّر سجل @ai_tool الموحد لتسجيل ميزات المحرر والإضافات تلقائياً.
3) يدمج جميع أدوات الأتمتة (الجدول، الخلفية، الصور، التبويبات، الإخفاء، التنسيق الشرطي بالنطاقات، والفحص البصري).
4) يدعم تشغيل استعلامات DuckDB SQL مباشرة على بيانات الورقة (duckdb_query).
5) يحفظ لقطة تراجع (AI Snapshot) قبل التنفيذ، ويدعم العرض التدريجي وحساب المعادلات تلقائياً.
"""

from __future__ import annotations

from collections import deque
import datetime
import math
import os
import re
from typing import Callable

from PySide6.QtCore import QTimer, QRect, Qt
from PySide6.QtGui import QColor, QFont
from PySide6.QtWidgets import (
    QMessageBox,
    QHBoxLayout,
    QPushButton,
    QSplitter,
    QTableWidgetItem,
    QTableWidgetSelectionRange,
)

from excel_features import (
    BUILTIN_TABLE_STYLES,
    FloatingImageWidget,
    ROLE_BORDER,
    ROLE_COMMENT,
    ROLE_DROPDOWN,
    ROLE_HYPERLINK,
)
from formulas_engine import col_index_to_letter
from theme_icons import (
    get_base_dir,
    get_icon,
    load_app_settings,
    load_custom_table_styles,
    save_app_settings,
)

try:
    from ai_chat_panel import AIChatPanel
except ImportError:
    AIChatPanel = None


# علم لمنع إعادة الحقن من ملف التوافق ai_pro_addon.py
_pro_addon_patched = True

_REGISTERED_TOOLS: dict[str, dict] = {}

_EXTRA_BUILTIN_TOOLS = {
    "application_feature", "feature_info", "twin_radar", "radar", "twin_radar_toggle",
    "sheet_background", "floating_image", "tab_color", "rename_sheet",
    "switch_sheet", "delete_sheet", "hide_row", "hide_col", "unhide_all",
    "set_gridlines", "set_headers", "set_zoom", "fullscreen", "replace_text",
    "remove_duplicates", "split_col", "hyperlink", "number_format",
    "audit_data", "toggle_kpi_bar", "undo", "redo", "inspect_sheet_visual",
    "duckdb_query", "sql_query",
}

_FALLBACK_ALLOWED_METHODS = frozenset({
    "undo", "redo", "copy_selection", "cut_selection", "paste_selection",
    "clear_selection", "clear_formatting", "clear_all_selection", "clear_entire_sheet",
    "toggle_bold", "toggle_italic", "toggle_underline", "toggle_strike",
    "toggle_merge_cells", "toggle_wrap_text", "autofill_selection", "auto_sum_selection",
    "format_currency", "format_percent", "format_thousands",
    "add_row", "delete_selected_row", "add_column", "delete_selected_column",
    "insert_today_date", "toggle_rtl_direction", "toggle_freeze_top_row",
    "toggle_freeze_first_col", "toggle_autofit_columns_rows", "toggle_gridlines",
    "toggle_headers_visibility", "clear_all_filters", "remove_duplicates_in_col",
    "toggle_fullscreen", "reset_table_card_position", "sort_column",
})


# ==============================================================================
# القسم 1: سجل الأدوات الموحد (@ai_tool)
# ==============================================================================

def register_ai_tool(
    name: str,
    description: str,
    params: dict[str, str] | None = None,
    handler: Callable | None = None,
) -> None:
    key = str(name).strip().lower()
    if not key:
        return
    _REGISTERED_TOOLS[key] = {
        "name": key,
        "description": str(description).strip(),
        "params": dict(params or {}),
        "handler": handler,
    }
    try:
        from ai_tool_registry import register_tool
        register_tool(
            key,
            _REGISTERED_TOOLS[key]["description"],
            _REGISTERED_TOOLS[key]["params"],
            handler if callable(handler) else None,
            source="plugin",
        )
    except Exception:
        pass


def ai_tool(name: str, description: str, params: dict[str, str] | None = None):
    def decorator(fn: Callable):
        register_ai_tool(name, description, params, fn)
        return fn
    return decorator


def get_registered_tools() -> dict[str, dict]:
    return dict(_REGISTERED_TOOLS)


# ==============================================================================
# القسم 2: دوال الألوان والنطاقات وسياق الجدول الغني
# ==============================================================================

def _parse_qcolor(val) -> QColor | None:
    if not val:
        return None
    s = str(val).strip()
    if not s or s.lower() in ("none", "transparent", "null"):
        return None
    m = re.fullmatch(r"rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)(?:\s*,\s*[\d.]+)?\s*\)", s, re.IGNORECASE)
    if m:
        return QColor(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    if re.fullmatch(r"[0-9A-Fa-f]{6}", s):
        s = "#" + s
    c = QColor(s)
    return c if c.isValid() else None


def _letters_to_col(letters: str) -> int:
    m = re.search(r"([A-Za-z]+)", str(letters or "").strip())
    if not m:
        return 0
    col = 0
    for ch in m.group(1).upper():
        col = col * 26 + (ord(ch) - 64)
    return max(0, col - 1)


def _safe_int(val, default: int, min_v: int, max_v: int) -> int:
    try:
        m = re.search(r"-?\d+", str(val))
        if m:
            return max(min_v, min(max_v, int(m.group(0))))
    except Exception:
        pass
    return default


def _parse_single_ref(ref: str) -> tuple[int, int] | None:
    m = re.fullmatch(r"\$?([A-Za-z]+)\$?(\d+)", ref.strip())
    if not m:
        return None
    c = _letters_to_col(m.group(1))
    r = int(m.group(2)) - 1
    return (r, c) if (r >= 0 and c >= 0) else None


MAX_AI_ROWS = 10000
MAX_AI_COLS = 512
MAX_AI_CELLS = 250000
MAX_AI_STEPS = 20000


def _ensure_table_size(table, max_row: int, max_col: int) -> None:
    rows = max(table.rowCount(), max_row + 1)
    cols = max(table.columnCount(), max_col + 1)
    if max_row < 0 or max_col < 0 or rows > MAX_AI_ROWS or cols > MAX_AI_COLS or rows * cols > MAX_AI_CELLS:
        raise ValueError("النطاق المطلوب كبير جداً أو غير صالح؛ قسّم الطلب إلى أجزاء أصغر.")
    if max_row >= table.rowCount():
        table.setRowCount(min(MAX_AI_ROWS, max_row + 1))
    if max_col >= table.columnCount():
        table.setColumnCount(min(MAX_AI_COLS, max_col + 1))
        table.refresh_headers()


def _parse_range(ref_str: str, table) -> tuple[int, int, int, int] | None:
    if not ref_str or table is None:
        return None
    parts = ref_str.strip().split(":", 1)
    start = _parse_single_ref(parts[0])
    if not start:
        raise ValueError("بداية نطاق الخلايا غير صالحة.")
    end = _parse_single_ref(parts[1]) if len(parts) == 2 else start
    if not end:
        raise ValueError("نهاية نطاق الخلايا غير صالحة.")

    r1, r2 = min(start[0], end[0]), max(start[0], end[0])
    c1, c2 = min(start[1], end[1]), max(start[1], end[1])
    _ensure_table_size(table, r2, c2)
    return r1, c1, r2, c2


def _parse_range_or_col(ref_str: str, table) -> tuple[int, int, int, int] | None:
    if not ref_str or table is None:
        return None
    s = str(ref_str).strip().upper()
    m_col = re.fullmatch(r"\$?([A-Z]+)(?::\$?([A-Z]+))?", s)
    if m_col:
        c1 = _letters_to_col(m_col.group(1))
        c2 = _letters_to_col(m_col.group(2) or m_col.group(1))
        return 0, min(c1, c2), max(0, table.rowCount() - 1), max(c1, c2)
    return _parse_range(s, table)


def _select_range_visually(table, r1: int, c1: int, r2: int, c2: int) -> None:
    table.clearSelection()
    table.setCurrentCell(r1, c1)
    table.setRangeSelected(QTableWidgetSelectionRange(r1, c1, r2, c2), True)
    it = table.item(r1, c1)
    if it is not None:
        table.scrollToItem(it)


def _match_table_style(wanted: str) -> dict:
    all_st = load_custom_table_styles() + BUILTIN_TABLE_STYLES
    w = wanted.strip()
    for s in all_st:
        if s["name"] == w:
            return s
    w_low = w.lower()
    for s in all_st:
        if w_low and (w_low in s["name"].lower() or s["name"].lower() in w_low):
            return s
    hints = {
        "أزرق": "الأزرق المالي", "blue": "الأزرق المالي", "ذهبي": "الذهب الفاخر", "gold": "الذهب الفاخر",
        "أحمر": "العقيق الداكن", "red": "العقيق الداكن", "أسود": "الفحمي الذهبي", "dark": "الفحمي الذهبي",
        "كحلي": "الكحلي الفضي", "بنفسجي": "البنفسجي الملكي", "برتقالي": "البرتقالي الإداري",
    }
    for k, target_name in hints.items():
        if k in w_low:
            for s in all_st:
                if s["name"] == target_name:
                    return s
    if not all_st:
        raise ValueError("لا توجد أنماط جدول متاحة.")
    return all_st[0]


def collect_sheet_context(editor) -> str:
    """جمع ملخص غني لحالة الجدول والتنسيق والخلفية والأوراق لإرساله للذكاء الاصطناعي."""
    t = editor.current_table()
    if not t:
        return ""

    sheet_names = [editor.sheets_tabs.tabText(i) for i in range(editor.sheets_tabs.count())]
    active_sheet = editor.sheets_tabs.tabText(editor.sheets_tabs.currentIndex())
    cur_r, cur_c = max(0, t.currentRow()), max(0, t.currentColumn())
    cur_cell = f"{col_index_to_letter(cur_c)}{cur_r + 1}"

    ranges = t.selectedRanges()
    sel_txt = cur_cell
    if ranges:
        rng = ranges[0]
        sel_txt = (
            f"{col_index_to_letter(rng.leftColumn())}{rng.topRow() + 1}:"
            f"{col_index_to_letter(rng.rightColumn())}{rng.bottomRow() + 1}"
        )

    merges = []
    cells_info = []
    for r in range(min(t.rowCount(), 60)):
        for c in range(min(t.columnCount(), 18)):
            r_sp, c_sp = t.rowSpan(r, c), t.columnSpan(r, c)
            if r_sp > 1 or c_sp > 1:
                merges.append(f"{col_index_to_letter(c)}{r + 1}:{col_index_to_letter(c + c_sp - 1)}{r + r_sp}")

            it = t.item(r, c)
            if not it:
                continue
            raw = t.get_raw_cell_text(r, c) if hasattr(t, "get_raw_cell_text") else it.text()
            txt = raw.strip()
            has_bg = it.background().style() != Qt.BrushStyle.NoBrush
            has_fg = it.foreground().style() != Qt.BrushStyle.NoBrush
            is_bold = it.font().bold()
            has_brd = bool(it.data(ROLE_BORDER))
            if not txt and not has_bg and not has_brd:
                continue

            tags = []
            if is_bold:
                tags.append("B")
            if has_bg and it.background().color().isValid():
                tags.append(f"bg:{it.background().color().name()}")
            if has_fg and it.foreground().color().isValid():
                tags.append(f"fg:{it.foreground().color().name()}")
            if has_brd:
                tags.append("brd")
            tag_str = f"[{','.join(tags)}]" if tags else ""
            cells_info.append(f"{col_index_to_letter(c)}{r + 1}={txt[:30]}{tag_str}")
            if len(cells_info) >= 110:
                break
        if len(cells_info) >= 110:
            break

    bg_status = (
        f"صورة خلفية موجودة (الشفافية {int(round(t.bg_opacity * 100))}%، التدوير {int(round(t.bg_angle))}°)"
        if getattr(t, "bg_path", None) else "لا توجد صورة خلفية للورقة"
    )
    has_last_img = bool(hasattr(editor, "ai_panel") and getattr(editor.ai_panel, "_last_user_image_path", None))
    named_map = getattr(editor, "_named_ranges", {})
    named_txt = f" | النطاقات المسماة: {named_map}" if named_map else ""
    merges_txt = f"\nخلايا مدمجة: {', '.join(merges[:20])}" if merges else ""
    cells_str = ", ".join(cells_info) if cells_info else "الورقة فارغة حالياً"

    panel = getattr(editor, "ai_panel", None)
    catalogue = list(getattr(panel, "_image_catalog", [])) if panel is not None else []
    image_info = [f"image_index={i}: {os.path.basename(path)}" for i,path in enumerate(catalogue) if os.path.isfile(path)]
    rect = getattr(t, "bg_rect", None)
    geometry = f"x={rect.x()}, y={rect.y()}, width={rect.width()}, height={rect.height()}" if rect else "default"
    image_context = f"\nصور متاحة للأدوات: {'; '.join(image_info) or 'لا توجد'}\nموضع وحجم الخلفية: {geometry}; fit={getattr(t, 'bg_fit', 'contain')}"
    return (
        f"الأوراق: {', '.join(sheet_names)} | النشطة: {active_sheet} | الخلية: {cur_cell} | التحديد: {sel_txt} | "
        f"التكبير: {int(round(getattr(t, 'zoom_factor', 1.0) * 100))}% | الشبكة: {'ظاهرة' if t.showGrid() else 'مخفية'} | "
        f"العناوين: {'ظاهرة' if t.horizontalHeader().isVisible() else 'مخفية'} | خلفية الورقة: {bg_status} | "
        f"صورة مرفقة حديثاً: {'نعم' if has_last_img else 'لا'} | قواعد شرطية: {len(getattr(t, 'cond_rules', []))} | "
        f"المظهر: {editor.theme} | اللغة: {editor.lang}{named_txt}{merges_txt}{image_context}\nمحتوى وتنسيق الخلايا: {cells_str}"
        + _feature_context(editor)
    )


def capture_sheet_snapshot(table) -> list[dict]:
    snap: list[dict] = []
    if not table:
        return snap
    snap.append({"_meta": True, "table": table,
                 "rows": table.rowCount(), "cols": table.columnCount(),
                 "row_heights": [table.rowHeight(r) for r in range(table.rowCount())],
                 "col_widths": [table.columnWidth(c) for c in range(table.columnCount())],
                 "base_row_heights": dict(getattr(table, "_base_row_heights", {})),
                 "base_col_widths": dict(getattr(table, "_base_col_widths", {})),
                 "cond_rules": [dict(rule) for rule in getattr(table, "cond_rules", [])],
                 "background": {"path": table.bg_path, "rect": QRect(table.bg_rect) if table.bg_rect else None,
                                "angle": table.bg_angle, "opacity": table.bg_opacity,
                                "fit": getattr(table, "bg_fit", "contain"), "crop": getattr(table, "bg_crop", None)},
                 "floating_images": [{"path": w.image_path, "geometry": QRect(w.geometry()),
                                      "pixmap": w.orig_pixmap.copy(), "angle": w.angle, "opacity": w.opacity_val}
                                     for w in table.viewport().findChildren(FloatingImageWidget)]})
    for r in range(table.rowCount()):
        for c in range(table.columnCount()):
            it = table.item(r, c)
            r_sp, c_sp = table.rowSpan(r, c), table.columnSpan(r, c)
            if it or r_sp > 1 or c_sp > 1:
                snap.append({
                    "r": r,
                    "c": c,
                    "item": it.clone() if it else None,
                    "r_sp": r_sp,
                    "c_sp": c_sp,
                })
    return snap


def restore_sheet_snapshot(editor, snap: list[dict]) -> None:
    meta = next((entry for entry in snap if entry.get("_meta")), {})
    t = meta.get("table")
    if t is None or editor.sheets_tabs.indexOf(t) < 0:
        raise ValueError("تعذر التراجع: الورقة الأصلية لم تعد موجودة.")
    if t.is_locked:
        raise ValueError("تعذر التراجع: الورقة الأصلية محمية.")
    editor.sheets_tabs.setCurrentWidget(t)
    previous_updating = editor._updating
    editor._updating = True
    try:
        t.clearContents()
        for r in range(t.rowCount()):
            for c in range(t.columnCount()):
                if t.rowSpan(r, c) > 1 or t.columnSpan(r, c) > 1:
                    t.setSpan(r, c, 1, 1)
        t.setRowCount(meta.get("rows", t.rowCount()))
        t.setColumnCount(meta.get("cols", t.columnCount()))
        t.refresh_headers()
        for r, height in enumerate(meta.get("row_heights", [])):
            t.setRowHeight(r, height)
        for c, width in enumerate(meta.get("col_widths", [])):
            t.setColumnWidth(c, width)
        t._base_row_heights = dict(meta.get("base_row_heights", {}))
        t._base_col_widths = dict(meta.get("base_col_widths", {}))
        for entry in snap:
            if entry.get("_meta"):
                t.cond_rules = [dict(rule) for rule in entry.get("cond_rules", [])]
                continue
            r, c = entry["r"], entry["c"]
            if entry["item"] is not None:
                t.setItem(r, c, entry["item"].clone())
            if entry["r_sp"] > 1 or entry["c_sp"] > 1:
                t.setSpan(r, c, entry["r_sp"], entry["c_sp"])
    finally:
        editor._updating = previous_updating
    if "background" in meta:
        bg = meta["background"]
        t.set_background_commit(bg["path"], bg["rect"], bg["angle"], bg["opacity"])
        t.bg_fit, t.bg_crop = bg["fit"], bg["crop"]
    if "floating_images" in meta:
        for widget in t.viewport().findChildren(FloatingImageWidget):
            widget.hide()
            widget.setParent(None)
            widget.deleteLater()
        for image in meta["floating_images"]:
            widget = FloatingImageWidget(image["path"], t.viewport())
            widget.orig_pixmap = image["pixmap"].copy()
            widget.setGeometry(image["geometry"])
            widget.angle, widget.opacity_val = image["angle"], image["opacity"]
            widget.show()
    if hasattr(t, "recalculate_all"):
        t.recalculate_all()
    t.refresh_duplicates_cache()
    t.viewport().update()
    editor.is_modified = True


# ==============================================================================
# القسم 3: تنفيذ أدوات DuckDB SQL والفحص البصري والأدوات المتقدمة
# ==============================================================================

def _execute_duckdb_sql_tool(editor, act: dict) -> None:
    """AI SQL is read-only, single-statement, externally sandboxed and time-limited."""
    import threading
    t = editor.current_table()
    sql = str(act.get("sql") or act.get("query") or "").strip()
    if t is None or not sql:
        raise ValueError("الورقة أو الاستعلام غير متاح.")
    from duckdb_engine import HAS_DUCKDB, _build_duckdb_conn, _extract_headers_and_rows
    if not HAS_DUCKDB:
        raise ValueError("مكتبة DuckDB غير مثبتة.")
    parsed = _extract_headers_and_rows(t)
    if not parsed:
        raise ValueError("الورقة لا تحتوي على جدول صالح للاستعلام.")
    headers, rows, _ = parsed
    con, _ = _build_duckdb_conn(headers, rows, sandbox=True)
    watchdog = None
    try:
        statements = con.extract_statements(sql)
        import duckdb
        if len(statements) != 1 or statements[0].type != duckdb.StatementType.SELECT:
            raise ValueError("يسمح للمساعد باستعلام قراءة واحد فقط.")
        watchdog = threading.Timer(5.0, con.interrupt)
        watchdog.daemon = True
        watchdog.start()
        cur = con.execute(sql)
        out_cols = [d[0] for d in cur.description] if cur.description else []
        out_rows = cur.fetchmany(501)
    finally:
        if watchdog is not None:
            watchdog.cancel()
            watchdog.join()
        con.close()
    if len(out_rows) > 500:
        editor.ai_panel._append_bubble("error", "تم عرض أول 500 صف فقط؛ حدّد الاستعلام للحصول على بقية النتائج.")
        out_rows = out_rows[:500]
    mode = str(act.get("output", "auto")).lower()
    if mode == "auto":
        mode = "chat" if len(out_rows) <= 1 and len(out_cols) <= 2 else "new_sheet"
    if mode == "cell":
        rng = _parse_range(str(act.get("target_cell") or act.get("cell") or "A1"), t)
        if rng and out_rows and out_rows[0]:
            val = out_rows[0][0]
            editor._set_cell_value(t, rng[0], rng[1], "" if val is None else str(val))
        return
    if mode == "chat" or not out_cols:
        lines = [" | ".join(out_cols)]
        lines.extend(" | ".join("" if v is None else str(v) for v in row) for row in out_rows[:25])
        if len(out_rows) > 25:
            lines.append(f"... (+{len(out_rows) - 25})")
        editor.ai_panel._append_bubble("assistant", "نتيجة استعلام البيانات:\n```text\n" + "\n".join(lines) + "\n```")
        return
    dst = editor.add_new_sheet(str(act.get("sheet_name") or "SQL_Result"))
    _ensure_table_size(dst, len(out_rows), max(0, len(out_cols) - 1))
    old = editor._updating
    editor._updating = True
    try:
        for c, header in enumerate(out_cols):
            item = QTableWidgetItem(header)
            item.setBackground(QColor("#107C41"))
            item.setForeground(QColor("#FFFFFF"))
            font = item.font()
            font.setBold(True)
            item.setFont(font)
            dst.setItem(0, c, item)
        for r, row in enumerate(out_rows, 1):
            for c, value in enumerate(row):
                dst.setItem(r, c, QTableWidgetItem("" if value is None else str(value)))
        dst.resizeColumnsToContents()
    finally:
        editor._updating = old
    editor.is_modified = True


def _finite_number(value, default, minimum=-100000, maximum=100000):
    try:
        value = float(default if value is None else value)
    except (TypeError, ValueError):
        raise ValueError("القيمة الرقمية غير صالحة")
    if not math.isfinite(value):
        raise ValueError("القيمة الرقمية غير صالحة")
    return max(minimum, min(maximum, value))


def _resolve_action_image(editor, act, current=None):
    panel = getattr(editor, "ai_panel", None)
    if act.get("path"):
        path = os.path.abspath(os.path.expanduser(str(act["path"])))
        if not os.path.isfile(path):
            raise ValueError("مسار الصورة غير موجود")
        return path
    images = []
    if panel is not None:
        for attr in ("_image_catalog", "_attached_image_paths", "_last_user_image_paths"):
            for path in getattr(panel, attr, []) or []:
                if isinstance(path, dict):
                    path = path.get("path")
                if isinstance(path, str) and os.path.isfile(path) and path not in images:
                    images.append(path)
        for attr in ("_attached_image_path", "_last_user_image_path"):
            path = getattr(panel, attr, None)
            if path and os.path.isfile(path) and path not in images:
                images.append(path)
    if "image_index" in act:
        index = int(act["image_index"])
        if not 0 <= index < len(images):
            raise ValueError("رقم الصورة خارج قائمة الصور المرفقة")
        return images[index]
    if current and os.path.isfile(current) and act.get("mode") not in ("set_last_image", "insert_last_image", "set", "insert"):
        return current
    if images:
        return images[-1]
    if current and os.path.isfile(current):
        return current
    raise ValueError("لا توجد صورة مرفقة أو خلفية حالية")


def _image_rect(act, current):
    width = int(_finite_number(act.get("width"), current.width(), 1, 4096))
    height = int(_finite_number(act.get("height"), current.height(), 1, 4096))
    x = int(_finite_number(act.get("x"), current.x())) + int(_finite_number(act.get("dx"), 0))
    y = int(_finite_number(act.get("y"), current.y())) + int(_finite_number(act.get("dy"), 0))
    return QRect(x, y, width, height)


def _crop_rect(crop, pixmap):
    if crop is None:
        return None
    if not isinstance(crop, (tuple, list)) or len(crop) != 4:
        raise ValueError("القص يتطلب x,y,width,height")
    x,y,w,h = [int(_finite_number(v, 0)) for v in crop]
    rect = QRect(x,y,w,h).intersected(pixmap.rect())
    if rect.isEmpty():
        raise ValueError("منطقة القص خارج الصورة")
    return [rect.x(), rect.y(), rect.width(), rect.height()]


def _execute_extra_app_tool(editor, act: dict) -> bool:
    kind = str(act.get("action", "")).lower()
    t = editor.current_table()
    if t is None:
        return False

    if kind in ("duckdb_query", "sql_query"):
        _execute_duckdb_sql_tool(editor, act)
        return True

    if kind == "sheet_background":
        mode = str(act.get("mode", "move")).lower()
        before = editor._capture_table_state(t)
        if mode == "remove":
            t.set_background_commit(None, None, 0, 0.15)
            t.bg_crop = None
        else:
            path = _resolve_action_image(editor, act, t.bg_path)
            rect = t.bg_rect or QRect(t.viewport().width()//4, t.viewport().height()//4,
                                     max(1,t.viewport().width()//2), max(1,t.viewport().height()//2))
            rect = _image_rect(act, rect)
            opacity = _finite_number(act.get("opacity"), t.bg_opacity, 0, 100)
            if opacity > 1:
                opacity /= 100
            angle = _finite_number(act.get("angle"), t.bg_angle)
            fit = str(act.get("fit", getattr(t, "bg_fit", "contain"))).lower()
            if fit not in ("contain", "cover", "stretch"):
                raise ValueError("وضع حجم الخلفية غير صالح")
            from excel_sheet_widget import load_sheet_pixmap
            preview = load_sheet_pixmap(path)
            crop = _crop_rect(act.get("crop", getattr(t,"bg_crop",None) if path == t.bg_path else None), preview)
            t.set_background_commit(path, rect, angle, opacity)
            t.bg_fit, t.bg_crop = fit, crop
        editor._push_undo_snapshot(t, before)
        editor.is_modified = True
        t.viewport().update()
        return True

    if kind == "floating_image":
        mode = str(act.get("mode", "insert")).lower()
        before = editor._capture_table_state(t)
        widgets = t.viewport().findChildren(FloatingImageWidget)
        if mode == "remove_all":
            for widget in widgets:
                widget.hide()
                widget.setParent(None)
                widget.deleteLater()
        else:
            if mode in ("move", "resize", "set_opacity", "rotate", "crop"):
                index = int(act.get("target_index", 0))
                if not 0 <= index < len(widgets):
                    raise ValueError("رقم الصورة العائمة غير صالح")
                widget = widgets[index]
            else:
                path = _resolve_action_image(editor, act)
                from excel_sheet_widget import load_sheet_pixmap
                preview = load_sheet_pixmap(path)
                crop = _crop_rect(act.get("crop"), preview)
                widget = FloatingImageWidget(path, t.viewport())
                widget.orig_pixmap = preview.copy(QRect(*crop)) if crop is not None else preview
                widget.move(20,20)
            if mode == "crop":
                crop = _crop_rect(act.get("crop"), widget.orig_pixmap)
                if crop is not None:
                    widget.orig_pixmap = widget.orig_pixmap.copy(QRect(*crop))
            widget.setGeometry(_image_rect(act, widget.geometry()))
            opacity = _finite_number(act.get("opacity"), widget.opacity_val, 0, 100)
            widget.opacity_val = opacity/100 if opacity > 1 else opacity
            widget.angle = _finite_number(act.get("angle"), getattr(widget,"angle",0)) % 360
            widget.show()
            widget.update()
        editor._push_undo_snapshot(t, before)
        editor.is_modified = True
        return True

    if kind == "tab_color":
        c = _parse_qcolor(act.get("color"))
        if c:
            editor.sheets_tabs.tabBar().setTabTextColor(editor.sheets_tabs.currentIndex(), c)
        return True

    if kind == "rename_sheet":
        name = str(act.get("name", "")).strip()
        if name:
            editor.sheets_tabs.setTabText(editor.sheets_tabs.currentIndex(), name)
        return True

    if kind == "switch_sheet":
        target = str(act.get("name", "")).strip().lower()
        for i in range(editor.sheets_tabs.count()):
            if editor.sheets_tabs.tabText(i).strip().lower() == target:
                editor.sheets_tabs.setCurrentIndex(i)
                return True
        raise ValueError("الورقة المطلوب الانتقال إليها غير موجودة.")

    if kind == "delete_sheet" and editor.sheets_tabs.count() > 1:
        target = str(act.get("name", "")).strip().lower()
        if not target:
            editor.sheets_tabs.removeTab(editor.sheets_tabs.currentIndex())
        else:
            for i in range(editor.sheets_tabs.count()):
                if editor.sheets_tabs.tabText(i).strip().lower() == target:
                    editor.sheets_tabs.removeTab(i)
                    break
        return True

    if kind == "hide_row":
        r = max(0, int(act.get("row", 1)) - 1)
        if r < t.rowCount():
            t.setRowHidden(r, bool(act.get("hidden", True)))
        return True

    if kind == "hide_col":
        c = _letters_to_col(str(act.get("col", "A")))
        if c < t.columnCount():
            t.setColumnHidden(c, bool(act.get("hidden", True)))
        return True

    if kind == "unhide_all":
        for r in range(t.rowCount()):
            t.setRowHidden(r, False)
        for c in range(t.columnCount()):
            t.setColumnHidden(c, False)
        return True

    if kind == "set_gridlines":
        t.setShowGrid(bool(act.get("visible", True)))
        return True

    if kind == "set_headers":
        vis = bool(act.get("visible", True))
        t.horizontalHeader().setVisible(vis)
        t.verticalHeader().setVisible(vis)
        return True

    if kind == "set_zoom" and hasattr(editor, "zoom_slider"):
        pct = max(50, min(200, int(act.get("percent", 100))))
        editor.zoom_slider.setValue(pct)
        return True

    if kind == "fullscreen":
        want = bool(act.get("enabled", True))
        editor.showFullScreen() if want else editor.showNormal()
        return True

    if kind == "replace_text":
        q = str(act.get("find", ""))
        rep = str(act.get("replace", ""))
        if q:
            before = editor._capture_table_state(t)
            editor._updating = True
            try:
                for r in range(t.rowCount()):
                    for c in range(t.columnCount()):
                        it = t.item(r, c)
                        if it and q in it.text() and not it.data(Qt.ItemDataRole.UserRole + 5):
                            it.setText(it.text().replace(q, rep))
            finally:
                editor._updating = False
            t.recalculate_all()
            editor._push_undo_snapshot(t, before)
            editor.is_modified = True
        return True

    if kind == "remove_duplicates":
        c = _letters_to_col(str(act.get("col", "A")))
        before = editor._capture_table_state(t)
        seen = set()
        for r in range(t.rowCount()):
            it = t.item(r, c)
            val = it.text().strip() if it else ""
            if val:
                if val in seen:
                    editor._set_cell_value(t, r, c, "", record_undo=False, recalc=False)
                else:
                    seen.add(val)
        t.recalculate_all()
        editor._push_undo_snapshot(t, before)
        return True

    if kind == "split_col":
        rng = _parse_range(str(act.get("cell", "A1")), t)
        sep = str(act.get("sep", " "))
        if not rng or not sep:
            raise ValueError("نطاق التقسيم أو الفاصل غير صالح.")
        r1, c1, r2, c2 = rng
        plan = {}
        for r in range(r1, r2 + 1):
            for c in range(c1, c2 + 1):
                item = t.item(r, c)
                if not item or not item.text():
                    continue
                parts = item.text().split(sep)
                for offset, part in enumerate(parts):
                    target = (r, c + offset)
                    if target in plan:
                        raise ValueError("نتائج تقسيم الأعمدة تتداخل؛ اختر عموداً واحداً.")
                    existing = t.item(*target)
                    if offset and existing and existing.text():
                        raise ValueError("لن يتم التقسيم لأنه سيستبدل بيانات موجودة في خلايا مجاورة.")
                    plan[target] = part.strip()
        if plan:
            _ensure_table_size(t, max(r for r, c in plan), max(c for r, c in plan))
            before = editor._capture_table_state(t)
            for (r, c), value in plan.items():
                editor._set_cell_value(t, r, c, value, record_undo=False, recalc=False)
            t.recalculate_all()
            editor._push_undo_snapshot(t, before)
            editor.is_modified = True
        return True

    if kind == "hyperlink":
        rng = _parse_range(str(act.get("cell", "A1")), t)
        url = str(act.get("url", "")).strip()
        if rng and url:
            r1, c1, _, _ = rng
            it = t.item(r1, c1) or QTableWidgetItem(str(act.get("text") or url))
            if act.get("text"):
                it.setText(str(act["text"]))
            it.setData(ROLE_HYPERLINK, url)
            f = it.font()
            f.setUnderline(True)
            it.setFont(f)
            it.setForeground(QColor("#2563EB"))
            t.setItem(r1, c1, it)
        return True

    if kind == "number_format":
        rng = _parse_range(str(act.get("cell", "A1")), t)
        if rng:
            _select_range_visually(t, *rng)
        ftype = str(act.get("type", "thousands")).lower()
        if ftype == "currency":
            editor.format_currency()
        elif ftype == "percent":
            editor.format_percent()
        elif ftype == "decimals":
            try:
                delta = int(act.get("delta", 1))
            except (TypeError, ValueError):
                delta = 1
            editor.change_decimals(delta)
        else:
            editor.format_thousands()
        return True

    if kind == "audit_data":
        try:
            from duckdb_engine import audit_sheet_health
            rep = audit_sheet_health(t, editor.lang)
            if hasattr(editor, "ai_panel"):
                editor.ai_panel._append_bubble("assistant", f"🩺 تقرير صحة البيانات:\n{rep['summary']}")
        except ImportError:
            pass
        return True

    if kind == "toggle_kpi_bar" and hasattr(editor, "kpi_bar"):
        vis = bool(act.get("visible", True))
        editor.kpi_bar.setVisible(vis)
        if vis:
            editor.kpi_bar.refresh_kpis()
        return True

    if kind == "undo":
        editor.undo()
        return True

    if kind == "redo":
        editor.redo()
        return True

    return False


def _trigger_visual_inspection(editor, ai_panel) -> None:
    if getattr(ai_panel, "_visual_inspect_count", 0) >= 1:
        ai_panel._visual_inspect_count = 0
        return
    try:
        from ai_settings import detect_capabilities, get_api_key, load_ai_config
        cfg = load_ai_config()
        pid = cfg.get("provider", "gemini")
        caps = detect_capabilities(pid, cfg.get("models", {}).get(pid, ""), get_api_key(pid), bool(cfg.get("custom_vision_enabled", False)), editor.lang)
        if not caps.get("vision"):
            ai_panel.feed_tool_result_to_ai("الموديل الحالي لا يدعم الرؤية البصرية.", is_error_retry=False)
            return
    except Exception:
        return

    t = editor.current_table()
    if not t:
        return
    out_dir = os.path.join(get_base_dir(), "generated_images")
    os.makedirs(out_dir, exist_ok=True)
    snap_path = os.path.join(out_dir, f"sheet_inspect_{datetime.datetime.now().strftime('%H%M%S')}.png")
    target_w = editor.sheet_card if hasattr(editor, "sheet_card") else t
    pix = target_w.grab()
    if pix.isNull():
        return
    pix.save(snap_path, "PNG")
    ai_panel._visual_inspect_count = getattr(ai_panel, "_visual_inspect_count", 0) + 1
    prompt = (
        "هذه لقطة للجدول الحالي بعد التنفيذ. راجعها بصرياً وأصلح أي تداخل أو قص للنصوص إن وجد."
        if editor.lang == "ar" else "Inspect this sheet screenshot and fix any visual issues if needed."
    )
    ai_panel._start_chat_worker(prompt, snap_path, None)


# ==============================================================================
# القسم 4: منفّذ الأوامر التدريجي المرئي (QTimer خطوة بخطوة + Goose)
# ==============================================================================

class SheetAutomationRunner:
    """ينفذ قائمة أوامر الذكاء الاصطناعي خطوة بخطوة بفاصل مرئي مع دعم @ai_tool و Goose."""

    STEP_DELAY_MS = 120

    def __init__(self, editor, ai_panel):
        self.editor = editor
        self.ai_panel = ai_panel
        self.queue: deque[dict] = deque()
        self.total_steps = 0
        self.done_steps = 0
        self._goose_worker = None
        self._target_table = None
        self._stopped = False
        self._step_errors: list[str] = []
        self._had_write_table = False
        self._pending_visual_inspect = False

        self.timer = QTimer(editor)
        self.timer.timeout.connect(self._execute_next_step)

    def _expand_actions(self, actions: list[dict]) -> list[dict]:
        expanded: list[dict] = []
        for act in actions:
            if str(act.get("action", "")).lower() == "write_table":
                start_ref = str(act.get("start") or act.get("cell") or "A1").strip()
                start = _parse_single_ref(start_ref)
                if start is None:
                    raise ValueError("عنوان بداية الجدول غير صالح.")
                sr, sc = start
                rows = act.get("rows", [])
                if not isinstance(rows, list) or len(rows) > MAX_AI_ROWS:
                    raise ValueError("صفوف الجدول غير صالحة أو كثيرة جداً.")
                for r_off, row_vals in enumerate(rows):
                    vals = row_vals if isinstance(row_vals, list) else [row_vals]
                    if len(vals) > MAX_AI_COLS:
                        raise ValueError("عدد أعمدة الجدول كبير جداً.")
                    r_idx = sr + r_off
                    end_c = sc + max(0, len(vals) - 1)
                    cell_span = f"{col_index_to_letter(sc)}{r_idx + 1}:{col_index_to_letter(end_c)}{r_idx + 1}"
                    expanded.append({
                        "action": "_write_row",
                        "row": r_idx,
                        "col": sc,
                        "values": vals,
                        "cell": cell_span,
                    })
            else:
                expanded.append(act)
        if len(expanded) > MAX_AI_STEPS:
            raise ValueError("عدد خطوات التنفيذ كبير جداً.")
        return expanded

    def start_actions(self, actions: list[dict]) -> None:
        try:
            import tools_registry as tr_mod
            from ai_settings import load_ai_config
            tr_mod._KNOWN_ACTIONS.update(_REGISTERED_TOOLS.keys())
            tr_mod._KNOWN_ACTIONS.update(_EXTRA_BUILTIN_TOOLS)
            mode = load_ai_config().get("execution_mode", "ai_and_tools")
            actions, warnings = tr_mod.validate_and_fix_actions(actions, mode, editor_cls=self.editor.__class__)
            for warning in warnings[:10]:
                self.ai_panel._append_bubble("error", warning)
        except Exception as exc:
            self.ai_panel._append_bubble("error", f"تعذر التحقق من الأوامر؛ لم يتم التنفيذ: {exc}")
            return
        if not actions:
            return

        self._had_write_table = any(str(a.get("action", "")).lower() == "write_table" for a in actions if isinstance(a, dict))
        self._pending_visual_inspect = any(str(a.get("action", "")).lower() == "inspect_sheet_visual" for a in actions if isinstance(a, dict))
        filtered = [a for a in actions if isinstance(a, dict) and str(a.get("action", "")).lower() != "inspect_sheet_visual"]

        if not filtered and self._pending_visual_inspect:
            self._pending_visual_inspect = False
            QTimer.singleShot(80, lambda: _trigger_visual_inspection(self.editor, self.ai_panel))
            return

        try:
            expanded = self._expand_actions(filtered)
            if len(self.queue) + len(expanded) > MAX_AI_STEPS:
                raise ValueError("عدد الخطوات المتراكمة كبير جداً.")
        except (ValueError, TypeError) as exc:
            self.ai_panel._append_bubble("error", str(exc))
            return
        if not expanded:
            return

        t = self.editor.current_table()
        if t and not self.timer.isActive() and self._goose_worker is None:
            self._target_table = t
            self._stopped = False
            self.ai_panel.register_last_execution(capture_sheet_snapshot(t), filtered)
            self._step_errors.clear()

        self.queue.extend(expanded)
        if not self.timer.isActive() and self._goose_worker is None:
            self.total_steps = len(self.queue)
            self.done_steps = 0
            delay = 25 if len(self.queue) > 20 else self.STEP_DELAY_MS
            self.timer.start(delay)
        else:
            self.total_steps += len(expanded)

    def stop(self) -> None:
        self._stopped = True
        self.timer.stop()
        self.queue.clear()
        if self._goose_worker is not None:
            self._goose_worker.cancel()
            self._goose_worker = None
        self.ai_panel.set_execution_progress(False)

    def _finish_queue_visuals(self) -> None:
        t = self.editor.current_table()
        if t:
            if hasattr(t, "recalculate_all"):
                try:
                    t.recalculate_all()
                except Exception as error:
                    self._step_errors.append("recalculate: " + str(error))
            if self._had_write_table:
                self._had_write_table = False
                t.fit_columns()
            t.clearSelection()
            t.viewport().update()
        if self._pending_visual_inspect:
            self._pending_visual_inspect = False
            QTimer.singleShot(120, lambda: _trigger_visual_inspection(self.editor, self.ai_panel))

    def _execute_next_step(self) -> None:
        if not self.queue:
            self.timer.stop()
            self.ai_panel.set_execution_progress(False)
            self._finish_queue_visuals()
            if self._step_errors:
                errs = " | ".join(self._step_errors[:3])
                self._step_errors.clear()
                self.ai_panel.feed_tool_result_to_ai(
                    f"تنبيه: فشلت بعض الخطوات: {errs}. أصلحها وأعد إرسال الأوامر الناقصة."
                )
            return

        if self._target_table is None or self.editor.sheets_tabs.indexOf(self._target_table) < 0:
            self.stop()
            self.ai_panel._append_bubble("error", "توقف التنفيذ لأن الورقة المستهدفة حُذفت.")
            return
        self.editor.sheets_tabs.setCurrentWidget(self._target_table)
        t = self._target_table
        if t.is_locked:
            self.stop()
            self.ai_panel._append_bubble("error", "🔒 الورقة محمية بكلمة مرور، تعذر تعديلها." if self.editor.lang == "ar" else "🔒 Sheet is locked.")
            return

        act = self.queue.popleft()
        self.done_steps += 1
        name = str(act.get("action", "")).lower()

        if name == "goose_run":
            self.timer.stop()
            self._run_goose_action(str(act.get("task", "")))
            return

        lbl_name = "كتابة صف" if (name == "_write_row" and self.editor.lang == "ar") else name
        target_lbl = act.get("cell", "")
        ar = (self.editor.lang == "ar")
        prog_msg = (
            f"🤖 جاري التجهيز ({self.done_steps}/{self.total_steps}): {lbl_name} {target_lbl}"
            if ar else f"🤖 Executing ({self.done_steps}/{self.total_steps}): {lbl_name} {target_lbl}"
        )
        self.ai_panel.set_execution_progress(True, prog_msg)

        try:
            interactive = name == "application_feature"
            if interactive:
                self.timer.stop()  # Modal confirmation must not execute following AI steps reentrantly.
            try:
                self._run_single_action(act)
            finally:
                if interactive and self.queue and not self._stopped:
                    self.timer.start(self.STEP_DELAY_MS)
            if name in ("application_feature", "add_sheet", "switch_sheet", "delete_sheet", "duckdb_query", "sql_query"):
                self._target_table = self.editor.current_table()
            from ai_tool_registry import is_read_action
            if name not in ("feature_info", "select", "audit_data", "inspect_sheet_visual") and not is_read_action(name):
                self.editor.is_modified = True
                if hasattr(self.editor, "_notify_state_changed"):
                    self.editor._notify_state_changed()
        except Exception as e:
            self._step_errors.append(f"{name}: {e}")
            print(f"[تحذير تنفيذ أمر AI]: {act} -> {e}")

        if not self.queue:
            self._execute_next_step()

    def _run_goose_action(self, task: str) -> None:
        ar = (self.editor.lang == "ar")
        try:
            from goose_bridge import GooseTaskWorker, request_goose_permission
        except ImportError:
            self._step_errors.append("أداة Goose غير متوفرة حالياً.")
            self.timer.start(self.STEP_DELAY_MS)
            return

        if not request_goose_permission(task, self.editor):
            self.ai_panel._append_bubble("error", "⛔ تم رفض إذن تشغيل Goose." if ar else "⛔ Goose permission denied.")
            self._step_errors.append("رفض المستخدم إذن تشغيل Goose لهذه المهمة.")
            self.timer.start(self.STEP_DELAY_MS)
            return

        self.ai_panel.set_execution_progress(True, "🪿 جاري تشغيل Goose..." if ar else "🪿 Running Goose...")
        w = GooseTaskWorker(task, lang=self.editor.lang, parent=self.editor)
        self._goose_worker = w
        w.step_progress.connect(lambda msg: self.ai_panel.set_execution_progress(True, msg))
        w.task_finished.connect(self._on_goose_done)
        w.task_failed.connect(self._on_goose_fail)
        w.finished.connect(w.deleteLater)
        w.start()

    def _on_goose_done(self, result_text: str) -> None:
        self._goose_worker = None
        if self._stopped:
            return
        self.ai_panel.set_execution_progress(False)
        self.ai_panel._append_bubble("assistant", f"🪿 نتيجة Goose:\n{result_text[:500]}")
        self.ai_panel.feed_tool_result_to_ai(
            f"نتيجة مهمة Goose:\n{result_text}\nالآن نفّذ المطلوب على الجدول إن لزم."
        )
        if not self._stopped:
            self.timer.start(self.STEP_DELAY_MS)

    def _on_goose_fail(self, err_msg: str) -> None:
        self._goose_worker = None
        if self._stopped:
            return
        self._step_errors.append(f"Goose: {err_msg}")
        self.ai_panel.set_execution_progress(False)
        self.ai_panel._append_bubble("error", err_msg)
        if not self._stopped:
            self.timer.start(self.STEP_DELAY_MS)

    def _run_single_action(self, act: dict) -> None:
        ed = self.editor
        t = ed.current_table()
        if t is None:
            return
        kind = str(act.get("action", "")).lower()

        from ai_tool_registry import handle_ai_action
        if handle_ai_action(ed, act):
            return

        tool_info = _REGISTERED_TOOLS.get(kind)
        if tool_info and callable(tool_info.get("handler")):
            tool_info["handler"](ed, act)
            return

        if _execute_extra_app_tool(ed, act):
            return

        if kind == "_write_row":
            r_idx = max(0, int(act.get("row", 0)))
            c_start = max(0, int(act.get("col", 0)))
            vals = act.get("values", [])
            _ensure_table_size(t, r_idx, c_start + max(0, len(vals) - 1))
            changes = []
            ed._batch_ai_edit = True
            try:
                for c_off, v in enumerate(vals):
                    col = c_start + c_off
                    old = t.get_raw_cell_text(r_idx, col) if t.item(r_idx, col) else ""
                    value = "" if v is None else str(v)
                    ed._set_cell_value(t, r_idx, col, value, record_undo=False, recalc=False)
                    if old != value:
                        changes.append((r_idx, col, old, value))
            finally:
                ed._batch_ai_edit = False
                t.refresh_duplicates_cache()
                if changes:
                    ed._push_delta_undo(t, changes)
            _select_range_visually(t, r_idx, c_start, r_idx, c_start + max(0, len(vals) - 1))
            return

        if kind == "clear_sheet":
            ed.clear_entire_sheet()
            return

        cell_ref = str(act.get("cell", "")).strip()
        rng_coords = _parse_range(cell_ref, t) if cell_ref else None
        if rng_coords:
            _select_range_visually(t, *rng_coords)

        if kind == "select":
            return

        if kind == "write":
            if rng_coords:
                r1, c1, r2, c2 = rng_coords
                val = str(act.get("value", ""))
                for r in range(r1, r2 + 1):
                    for c in range(c1, c2 + 1):
                        ed._set_cell_value(t, r, c, val, recalc=False)
                if hasattr(t, "recalculate_all"):
                    t.recalculate_all()
            return

        if kind in ("bold", "italic", "underline", "strike"):
            val = bool(act.get("value", True))
            ed._updating = True
            try:
                for it in ed._iter_selected_items_ensure():
                    f = it.font()
                    if kind == "bold": f.setBold(val)
                    elif kind == "italic": f.setItalic(val)
                    elif kind == "underline": f.setUnderline(val)
                    elif kind == "strike": f.setStrikeOut(val)
                    it.setFont(f)
            finally:
                ed._updating = False
            ed.is_modified = True
            return

        if kind == "font":
            sz = _safe_int(act["size"], 11, 6, 72) if act.get("size") is not None else None
            ed._commit_font_change(family=act.get("family"), size=sz)
            return

        if kind == "fill":
            ed._commit_color_change(_parse_qcolor(act.get("color")), is_bg=True)
            return

        if kind == "gradient":
            c1 = _parse_qcolor(act.get("color1"))
            c2 = _parse_qcolor(act.get("color2"))
            ed.apply_gradient_fill(
                c1.name() if c1 else "#107C41",
                c2.name() if c2 else "#F3D26B",
                _safe_int(act.get("direction", 0), 0, 0, 2),
            )
            return

        if kind == "text_color":
            ed._commit_color_change(_parse_qcolor(act.get("color")), is_bg=False)
            return

        if kind == "align":
            h_map = {"right": Qt.AlignmentFlag.AlignRight, "center": Qt.AlignmentFlag.AlignCenter, "left": Qt.AlignmentFlag.AlignLeft}
            v_map = {"top": Qt.AlignmentFlag.AlignTop, "middle": Qt.AlignmentFlag.AlignVCenter, "bottom": Qt.AlignmentFlag.AlignBottom}
            if act.get("h") in h_map:
                ed.set_h_align(h_map[act["h"]])
            if act.get("v") in v_map:
                ed.set_v_align(v_map[act["v"]])
            return

        if kind == "borders":
            bc = _parse_qcolor(act.get("color"))
            ed.apply_advanced_borders(
                str(act.get("mode", "all")),
                bc.name() if bc else "#107C41",
                float(act.get("width", 1.5)),
                str(act.get("style", "solid")),
            )
            return

        if kind == "merge" and rng_coords:
            r1, c1, r2, c2 = rng_coords
            if r2 > r1 or c2 > c1:
                before = ed._capture_table_state(t)
                t.setSpan(r1, c1, r2 - r1 + 1, c2 - c1 + 1)
                ed._push_undo_snapshot(t, before)
                t.viewport().update()
                ed.is_modified = True
            return

        if kind == "table_style":
            ed.apply_table_style_smart(_match_table_style(str(act.get("style", ""))))
            return

        if kind == "autofill":
            ed.autofill_selection()
            return

        if kind == "comment" and rng_coords:
            r1, c1, _, _ = rng_coords
            it = t.item(r1, c1) or QTableWidgetItem("")
            txt = str(act.get("text", "")).strip()
            it.setData(ROLE_COMMENT, txt or None)
            it.setToolTip(txt)
            t.setItem(r1, c1, it)
            t.viewport().update()
            return

        if kind == "dropdown":
            opts = act.get("options", [])
            if isinstance(opts, list):
                for it in ed._iter_selected_items_ensure():
                    it.setData(ROLE_DROPDOWN, [str(x) for x in opts] if opts else None)
                t.viewport().update()
            return

        if kind == "cond_format":
            bg_c = _parse_qcolor(act.get("bg"))
            fg_c = _parse_qcolor(act.get("fg"))
            rule = {
                "op": str(act.get("op", ">")),
                "val1": str(act.get("val1", "50")),
                "val2": str(act.get("val2", "")),
                "bg": bg_c.name() if bg_c else "#7F1D1D",
                "fg": fg_c.name() if fg_c else "#FEE2E2",
            }
            if cell_ref:
                coords = _parse_range_or_col(cell_ref, t)
                if coords:
                    rule["cell"] = cell_ref.upper()
                    rule["r1"], rule["c1"], rule["r2"], rule["c2"] = coords
            t.cond_rules.append(rule)
            t.refresh_duplicates_cache()
            t.viewport().update()
            ed.is_modified = True
            return

        if kind == "add_sheet":
            ed.add_new_sheet(str(act.get("name", "")) or None)
            return

        if kind == "insert_row":
            r_idx = max(0, _safe_int(act.get("row", 1), 1, 1, t.rowCount() + 1) - 1)
            t.setCurrentCell(r_idx, max(0, t.currentColumn()))
            ed.add_row()
            return

        if kind == "delete_row":
            r_idx = max(0, _safe_int(act.get("row", 1), 1, 1, t.rowCount()) - 1)
            t.setCurrentCell(r_idx, max(0, t.currentColumn()))
            ed.delete_selected_row()
            return

        if kind == "insert_col":
            c_idx = _letters_to_col(str(act.get("col", "A")))
            t.setCurrentCell(max(0, t.currentRow()), max(0, c_idx))
            ed.add_column()
            return

        if kind == "delete_col":
            c_idx = _letters_to_col(str(act.get("col", "A")))
            t.setCurrentCell(max(0, t.currentRow()), max(0, c_idx))
            ed.delete_selected_column()
            return

        if kind == "sort":
            c_idx = _letters_to_col(str(act.get("col", "A")))
            t.setCurrentCell(max(0, t.currentRow()), max(0, c_idx))
            ed.sort_column(bool(act.get("ascending", True)))
            return

        if kind == "filter":
            c_idx = _letters_to_col(str(act.get("col", "A")))
            q = str(act.get("query", "")).strip().lower()
            for r in range(t.rowCount()):
                if t.frozen_rows > 0 and r == t._frozen_row_idx:
                    continue
                it = t.item(r, c_idx)
                t.setRowHidden(r, bool(q) and (q not in (it.text().lower() if it else "")))
            return

        if kind == "clear_filter":
            ed.clear_all_filters()
            return

        if kind == "autofit":
            t.resizeColumnsToContents()
            t.resizeRowsToContents()
            return

        if kind == "freeze_top":
            if not t.is_top_frozen:
                ed.toggle_freeze_top_row()
            return

        if kind == "set_col_width":
            c_idx = _letters_to_col(str(act.get("col", "A")))
            w_val = _safe_int(act.get("width", 140), 140, 30, 600)
            if hasattr(t, "_base_col_widths"):
                t._base_col_widths[c_idx] = w_val
            t.setColumnWidth(c_idx, int(round(w_val * getattr(t, "zoom_factor", 1.0))))
            return

        if kind == "set_row_height":
            r_idx = max(0, _safe_int(act.get("row", 1), 1, 1, t.rowCount()) - 1)
            h_val = _safe_int(act.get("height", 35), 35, 20, 300)
            if hasattr(t, "_base_row_heights"):
                t._base_row_heights[r_idx] = h_val
            t.setRowHeight(r_idx, int(round(h_val * getattr(t, "zoom_factor", 1.0))))
            return

        if kind == "set_theme":
            th = str(act.get("theme", "pearl_day"))
            if th in ("royal_night", "pearl_day"):
                cfg = load_app_settings()
                cfg["theme"] = th
                save_app_settings(cfg)
                ed._on_settings_updated(cfg)
            return

        if kind == "set_rtl":
            rtl = bool(act.get("rtl", True))
            t.setLayoutDirection(Qt.LayoutDirection.RightToLeft if rtl else Qt.LayoutDirection.LeftToRight)
            return

        if kind == "call_editor_tool":
            m_name = str(act.get("method", "")).strip()
            if m_name in ("export_pdf", "export_word", "export_html_report", "export_pptx", "export_xlsx_fast") and m_name in _REGISTERED_TOOLS:
                args = act.get("args", {})
                direct = dict(args) if isinstance(args, dict) else {}
                direct.update({k:v for k,v in act.items() if k not in ("action", "method", "args")})
                direct["action"] = m_name
                _REGISTERED_TOOLS[m_name]["handler"](ed, direct)
                return
            try:
                from tools_registry import get_allowed_editor_methods
                allowed = get_allowed_editor_methods(ed.__class__)
            except ImportError:
                allowed = _FALLBACK_ALLOWED_METHODS
            if m_name in allowed:
                fn = getattr(ed, m_name, None)
                if callable(fn):
                    fn()
                    return
            raise ValueError(f"دالة غير متاحة أو غير مسموحة: {m_name}")

        if kind == "clear_all":
            ed.clear_all_selection() if rng_coords else ed.clear_entire_sheet()
            return

        if kind == "clear_formatting":
            ed.clear_formatting()
            return

        if kind in ("clear", "clear_content"):
            ed.clear_selection()
            return
        raise ValueError(f"الأمر غير مدعوم أو لم تتوفر شروط تنفيذه: {kind}")


# ==============================================================================
# القسم 5: ربط اللوحة وزر الذكاء في _title_bar_layout
# ==============================================================================

def _place_panel_in_editor(editor, ai_panel) -> None:
    splitter: QSplitter | None = getattr(editor, "main_splitter", None)
    if splitter is not None:
        if splitter.indexOf(ai_panel) == -1:
            splitter.addWidget(ai_panel)
        splitter.setStretchFactor(0, 3)
        splitter.setStretchFactor(1, 1)
        splitter.setSizes([960, 340])
        return

    root = editor.centralWidget()
    if root and isinstance(root.layout(), QHBoxLayout):
        outer_h: QHBoxLayout = root.layout()
        outer_h.removeWidget(ai_panel)
        outer_h.addWidget(ai_panel, 1)


def _insert_generated_image_into_sheet(editor, img_path: str) -> None:
    t = editor.current_table()
    if t and img_path:
        w = FloatingImageWidget(img_path, t.viewport())
        w.move(max(20, (t.viewport().width() - w.width()) // 2), max(20, (t.viewport().height() - w.height()) // 2))


def _attach_to_editor_instance(editor) -> None:
    if AIChatPanel is None:
        return
    try:
        root = editor.centralWidget()
        if not root or not isinstance(root.layout(), QHBoxLayout):
            return

        ai_panel = AIChatPanel(theme=editor.theme, lang=editor.lang, parent=root)
        ai_panel.setMinimumWidth(280)
        ai_panel.setMaximumWidth(520)
        ai_panel.context_provider = lambda: collect_sheet_context(editor)
        ai_panel.editor_cls = editor.__class__
        ai_panel.editor_ref = editor
        editor.ai_panel = ai_panel
        _place_panel_in_editor(editor, ai_panel)

        runner = SheetAutomationRunner(editor, ai_panel)
        editor._ai_runner = runner
        ai_panel.actions_requested.connect(runner.start_actions)
        ai_panel.stop_execution_requested.connect(runner.stop)
        ai_panel.insert_image_requested.connect(lambda p: _insert_generated_image_into_sheet(editor, p))
        def revert_snapshot(snap):
            try:
                restore_sheet_snapshot(editor, snap)
                ai_panel._last_snapshot = []
                ai_panel._append_bubble("assistant", "تم استرجاع خلايا وأبعاد الورقة الأصلية. شملت الاستعادة الخلفية والصور في الورقة الأصلية؛ لا تشمل الأوراق الأخرى.")
            except Exception as exc:
                ai_panel._append_bubble("error", str(exc))
        ai_panel.revert_snapshot_requested.connect(revert_snapshot)

        ar = (editor.lang == "ar")
        btn_ai = QPushButton("المساعد الذكي" if ar else "AI Assistant", editor)
        btn_ai.setCheckable(True)
        btn_ai.setChecked(True)
        btn_ai._icon_name = "ai_sparkle"
        btn_ai.clicked.connect(lambda checked: ai_panel.setVisible(checked))
        editor.btn_toggle_ai = btn_ai

        # وضع زر الذكاء في _title_bar_layout (الشريط الأخضر العلوي)
        title_lay = getattr(editor, "_title_bar_layout", None)
        if title_lay is not None:
            btn_ai.setProperty("class", "TitleBarBtn")
            btn_ai.setIcon(get_icon("ai_sparkle", color_override="#FFFFFF"))
            if hasattr(editor, "_title_buttons"):
                editor._title_buttons.append(btn_ai)
            insert_pos = max(0, title_lay.count() - 2)
            title_lay.insertWidget(insert_pos, btn_ai)
        else:
            btn_ai.setProperty("class", "RibbonBtn")
            btn_ai.setIcon(get_icon("ai_sparkle"))
            top_bar_container = editor.btn_file_menu.parentWidget()
            if top_bar_container and top_bar_container.layout():
                tab_row = top_bar_container.layout().itemAt(0).layout()
                if tab_row:
                    tab_row.insertWidget(max(0, tab_row.count() - 2), btn_ai)

        if hasattr(editor, "_command_registry"):
            editor._command_registry.append(("المساعد الذكي ai assistant chat", btn_ai.click))

        orig_update = editor._on_settings_updated

        def wrapped_settings_update(new_settings: dict) -> None:
            orig_update(new_settings)
            ai_panel.set_theme_and_language(editor.theme, editor.lang)
            btn_ai.setText("المساعد الذكي" if editor.lang == "ar" else "AI Assistant")

        editor._on_settings_updated = wrapped_settings_update

    except Exception as e:
        print(f"[تحذير ai_bridge]: تعذر ربط المساعد الذكي: {e}")


def _enable_image_catalog():
    from ai_chat_panel import AIChatPanel
    if getattr(AIChatPanel, "_image_catalog_enabled", False):
        return
    from excel_features import InteractiveImageFrame
    from excel_sheet_widget import load_sheet_pixmap
    if not getattr(InteractiveImageFrame, "_safe_image_decode", False):
        image_init = InteractiveImageFrame.__init__
        def safe_image_init(self, image_path, parent, opacity=1.0, angle=0.0):
            preview = load_sheet_pixmap(image_path) if image_path else None
            image_init(self, "", parent, opacity, angle)
            self.image_path = image_path
            if preview is not None:
                self.orig_pixmap = preview
        def safe_leave(self, event):
            from PySide6.QtWidgets import QApplication
            if not (QApplication.mouseButtons() & Qt.MouseButton.LeftButton):
                self._reset_interaction_state()
            super(InteractiveImageFrame, self).leaveEvent(event)
        InteractiveImageFrame.leaveEvent = safe_leave
        InteractiveImageFrame.__init__ = safe_image_init
        InteractiveImageFrame._safe_image_decode = True
    original = AIChatPanel._set_attached_image
    def remember(self, path):
        catalog = list(getattr(self, "_image_catalog", []))
        if path and os.path.isfile(path) and path not in catalog:
            catalog.append(path)
        self._image_catalog = catalog[-100:]
        original(self, path)
    AIChatPanel._set_attached_image = remember
    AIChatPanel._image_catalog_enabled = True


def enable_ai_assistant(editor_cls) -> None:
    """تفعيل المساعد الذكي تلقائياً على أي نافذة تنشأ من ExcelWorkbookWindow."""
    _enable_image_catalog()
    _register_application_feature_tools()
    if getattr(editor_cls, "_ai_bridge_attached", False):
        return
    editor_cls._ai_bridge_attached = True
    orig_init = editor_cls.__init__

    def wrapped_init(self, *args, **kwargs):
        orig_init(self, *args, **kwargs)
        _attach_to_editor_instance(self)

    editor_cls.__init__ = wrapped_init

# Installed feature access: trusted widget/command objects; no eval or arbitrary methods.
def _feature_context(editor):
    try:
        from tools_registry import application_feature_context
        return application_feature_context(editor)
    except Exception as error:
        import logging
        logging.getLogger(__name__).exception("Could not discover installed application features")
        return "\nتعذر تحديث قائمة الميزات المثبتة: " + str(error)


def _report_feature_result(editor, message):
    panel = getattr(editor,"ai_panel",None)
    if panel is not None:
        panel._append_bubble("assistant",message)


def _feature_information(editor, action):
    import json
    from tools_registry import discover_application_features
    features = discover_application_features(editor)
    query = str(action.get("search", "")).strip().casefold()
    fid = str(action.get("id", "")).strip()
    if query:
        features = [f for f in features if query in f["name"].casefold() or query in f["id"]]
    if fid:
        features = [f for f in features if f["id"]==fid]
    _report_feature_result(editor,"ميزات التطبيق المثبتة:\n" + json.dumps(features,ensure_ascii=False))


def _execute_application_feature(editor, action):
    import shiboken6
    from tools_registry import discover_application_features, _feature_sensitive
    from PySide6.QtWidgets import (QAbstractButton,QComboBox,QSlider,QSpinBox,QDoubleSpinBox,QLineEdit)
    discover_application_features(editor)
    fid = str(action.get("id",""))
    target = editor._ai_feature_targets.get(fid)
    if target is None:
        raise ValueError("هذه الميزة غير موجودة الآن؛ أعد طلب قائمة الميزات.")
    info, widget, callback = target["info"],target["widget"],target["callback"]
    if not info["enabled"]:
        raise ValueError("الميزة غير مفعّلة في الوضع الحالي أو حقلها خاص.")
    if widget is not None and not shiboken6.isValid(widget):
        raise ValueError("واجهة هذه الميزة أُغلقت؛ أعد طلب قائمة الميزات.")
    operation = str(action.get("operation","invoke"))
    # Unknown buttons/commands can open dialogs, launch external work, or delete data.
    # Ask before EVERY invocation except plain non-sensitive toggles and numeric/choice settings.
    confirm = info["confirmation"] or _feature_sensitive(info["name"])
    if confirm:
        answer = QMessageBox.question(editor, "تأكيد تشغيل ميزة",
            "يريد المساعد تشغيل أو ضبط: " + info["name"]
            + "\nقد تفتح نافذة إعدادات أو تغيّر بيانات. هل توافق؟",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.No)
        if answer != QMessageBox.StandardButton.Yes:
            raise ValueError("لم يُنفّذ الأمر؛ رفض المستخدم تشغيل الميزة.")
    if operation == "set":
        value = action.get("value")
        if isinstance(widget,QAbstractButton) and widget.isCheckable():
            if not isinstance(value,bool):
                raise ValueError("زر التبديل يتطلب true أو false")
            if widget.isChecked()!=value:
                widget.click()
        elif isinstance(widget,QComboBox):
            if isinstance(value,int) and not isinstance(value,bool):
                index=value
            else:
                index=widget.findText(str(value))
            if index>=0 and index<widget.count():
                widget.setCurrentIndex(index)
            elif widget.isEditable() and not isinstance(value,int):
                widget.setEditText(str(value))
                widget.lineEdit().editingFinished.emit()
            else:
                raise ValueError("الخيار غير موجود؛ استخدم الخيارات المعلنة للميزة")
        elif isinstance(widget,(QSlider,QSpinBox,QDoubleSpinBox)):
            if isinstance(value,bool):
                raise ValueError("قيمة عددية مطلوبة")
            number=float(value)
            if not math.isfinite(number) or not widget.minimum()<=number<=widget.maximum():
                raise ValueError("القيمة خارج الحدود المسموحة")
            if isinstance(widget,(QSlider,QSpinBox)) and number!=int(number):
                raise ValueError("هذه الميزة تتطلب عدداً صحيحاً")
            widget.setValue(number if isinstance(widget,QDoubleSpinBox) else int(number))
        elif isinstance(widget,QLineEdit):
            if widget.echoMode()!=QLineEdit.EchoMode.Normal or widget.isReadOnly():
                raise ValueError("لا يمكن تعديل حقل خاص أو للقراءة فقط")
            if not isinstance(value,str) or len(value)>10000:
                raise ValueError("قيمة الحقل النصي غير صالحة")
            widget.setText(value)
            widget.textEdited.emit(value)
            widget.editingFinished.emit()
        else:
            raise ValueError("هذه الميزة ليست إعداداً قابلاً للضبط؛ استخدم invoke")
        _report_feature_result(editor,"تم ضبط الميزة: " + info["name"])
    elif operation == "invoke":
        if isinstance(widget,QAbstractButton):
            widget.click()
        elif callable(callback):
            callback()
        elif widget is not None:
            widget.setFocus()
        else:
            raise ValueError("لا توجد واجهة تشغيل لهذه الميزة")
        _report_feature_result(editor,"تم استدعاء الميزة: " + info["name"]
            + "؛ إذا فُتحت نافذة إعدادات، أكملها داخل التطبيق. الاستدعاء لا يثبت اكتمال العملية.")
    else:
        raise ValueError("عملية غير معروفة")


def _execute_twin_radar(editor, action):
    from smart_cell_ux import _ensure_table_state, _toggle_radar
    table=editor.current_table()
    if table is None or not hasattr(table,"_twin_radar_filter"):
        raise ValueError("رادار التوأم غير مثبّت على الورقة الحالية")
    _ensure_table_state(table)
    enabled=action.get("enabled",getattr(table,"_twin_radar_enabled",True))
    if not isinstance(enabled,bool):
        raise ValueError("التفعيل يتطلب true أو false")
    _toggle_radar(editor,enabled)
    widgets=getattr(editor,"_smart_cell_ux_widgets",())
    if len(widgets)>1:
        widgets[1].setChecked(enabled)
    if enabled:
        row,col=max(0,table.currentRow()),max(0,table.currentColumn())
        query=action.get("query",table.get_raw_cell_text(row,col))
        table._twin_radar_filter._scan_twins(str(query)[:1000])
    references=[f"{col_index_to_letter(c)}{r+1}" for r,c in sorted(table._twin_radar_matches)]
    _report_feature_result(editor,("تم تفعيل" if enabled else "تم إيقاف")
        + " رادار التوأم / Twin Radar. الخلايا المشابهة في العمود الحالي: "
        + (", ".join(references) if references else "لا توجد نتائج؛ الفحص يحتاج نصاً من حرفين أو أكثر."))


def _register_application_feature_tools():
    register_ai_tool("feature_info","عرض/بحث كل الميزات المثبتة وحالتها ومفاتيح تشغيلها",
                     {"search":"اسم عربي أو إنجليزي اختياري","id":"معرّف اختياري"},_feature_information)
    register_ai_tool("application_feature","تشغيل/ضبط ميزة مثبّتة باستخدام معرّفها من السياق؛ العمليات الحساسة تحتاج تأكيد المستخدم",
                     {"id":"feature_id from context","operation":"invoke|set","value":"قيمة الضبط الاختيارية"},_execute_application_feature)
    register_ai_tool("twin_radar","رادار التوأم / رادار التكرار التوأم / Twin Radar: تشغيل وإيقاف وفحص تشابه نصوص العمود الحالي",
                     {"enabled":"true|false","query":"نص اختياري للفحص"},_execute_twin_radar)
    register_ai_tool("radar","اسم بديل لرادار التوأم",{"enabled":"true|false","query":"نص اختياري"},_execute_twin_radar)
    register_ai_tool("twin_radar_toggle","اسم بديل لتفعيل رادار التوأم",{"enabled":"true|false"},_execute_twin_radar)

