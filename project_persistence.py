"""
project_persistence.py
حفظ واسترجاع التنسيقات المتقدمة والأدوار الجديدة للخلايا والميزات الخاصة بالتطبيق
في ملف مرافق (.wxmeta.json) تلقائياً عند الحفظ والفتح بدون المساس بـ .xlsx القياسي.
يدعم الأدوار: ROLE_SPARKLINE .. ROLE_STEPPER + التدرجات + الخلفيات + الصور والأشكال العائمة
+ إعدادات الطباعة المتقدمة (الهوامش، الرأس والتذييل، تكرار العناوين، الملاءمة، الفواصل، وحماية المصنف).
"""

import base64
import functools
import hashlib
import json
import logging
import math
import os
import sys
import tempfile

from PySide6.QtCore import QPoint, QPointF, QRect, Qt
from PySide6.QtGui import QBrush, QColor, QGradient, QLinearGradient
from PySide6.QtWidgets import QAbstractItemView, QTableWidgetItem

from excel_features import (
    FloatingImageWidget,
    ROLE_CELL_STAMP,
    ROLE_FORMULA_LOCKED,
    ROLE_PRECISION,
    ROLE_NUMBER_FORMAT,
    ROLE_EXCEL_SOURCE,
    ROLE_SPARKLINE,
    ROLE_STEPPER,
    ROLE_UNIT_SPEC,
)


logger = logging.getLogger(__name__)

_META_VERSION = 3
_MAX_EMBED_IMAGE_BYTES = 4 * 1024 * 1024  # 4 MB حد أقصى لتضمين نسخة احتياطية من الصورة
_MAX_AUTO_EXPAND_ROWS = 50000
_MAX_AUTO_EXPAND_COLS = 1000

_EXTRA_CELL_ROLES = (
    ("sparkline", ROLE_SPARKLINE),
    ("unit_spec", ROLE_UNIT_SPEC),
    ("precision", ROLE_PRECISION),
    ("cell_stamp", ROLE_CELL_STAMP),
    ("formula_locked", ROLE_FORMULA_LOCKED),
    ("stepper", ROLE_STEPPER),
    ("number_format", ROLE_NUMBER_FORMAT),
    ("excel_source", ROLE_EXCEL_SOURCE),
)


def _meta_path(file_path: str) -> str:
    return f"{file_path}.wxmeta.json"


def _notify_user(editor, message: str) -> None:
    logger.warning(message)
    try:
        sb_fn = getattr(editor, "statusBar", None)
        if callable(sb_fn):
            sb = sb_fn()
            if sb is not None:
                sb.showMessage(message, 6000)
    except Exception:
        pass


def _as_int(val, default: int = 0, min_val: int | None = None, max_val: int | None = None) -> int:
    try:
        if isinstance(val, bool):
            raise TypeError("bool is not accepted as int")
        res = int(val)
    except (TypeError, ValueError):
        return default
    if min_val is not None and res < min_val:
        return min_val
    if max_val is not None and res > max_val:
        return max_val
    return res


def _as_float(val, default: float = 0.0, min_val: float | None = None, max_val: float | None = None) -> float:
    try:
        if isinstance(val, bool):
            raise TypeError("bool is not accepted as float")
        res = float(val)
        if not math.isfinite(res):
            return default
    except (TypeError, ValueError):
        return default
    if min_val is not None and res < min_val:
        return min_val
    if max_val is not None and res > max_val:
        return max_val
    return res


def _color_to_hex(color: QColor) -> str:
    if color.alpha() < 255:
        return color.name(QColor.NameFormat.HexArgb)
    return color.name(QColor.NameFormat.HexRgb)


def _json_safe(obj):
    if obj is None or isinstance(obj, (bool, int, float, str)):
        return obj
    if isinstance(obj, QColor):
        return _color_to_hex(obj) if obj.isValid() else None
    if isinstance(obj, QRect):
        return [obj.x(), obj.y(), obj.width(), obj.height()]
    if isinstance(obj, (QPoint, QPointF)):
        return [obj.x(), obj.y()]
    if isinstance(obj, dict):
        out = {}
        for k, v in obj.items():
            out[str(k)] = _json_safe(v)
        return out
    if isinstance(obj, (list, tuple, set)):
        return [_json_safe(item) for item in obj]
    return str(obj)


def _capture_image_ref(img_path: str, base_dir: str | None) -> dict | None:
    if not img_path or not os.path.exists(img_path):
        return None
    info: dict = {"path": img_path}
    if base_dir:
        try:
            info["rel_path"] = os.path.relpath(img_path, base_dir)
        except ValueError:
            pass
    try:
        size = os.path.getsize(img_path)
        if 0 < size <= _MAX_EMBED_IMAGE_BYTES:
            with open(img_path, "rb") as f:
                raw = f.read()
            ext = os.path.splitext(img_path)[1].lower() or ".png"
            info["ext"] = ext
            info["data_b64"] = base64.b64encode(raw).decode("ascii")
    except OSError:
        pass
    return info


def _resolve_image_path(info: dict, base_dir: str | None) -> str | None:
    if not isinstance(info, dict):
        return None

    direct_path = info.get("path")
    if isinstance(direct_path, str) and direct_path and os.path.exists(direct_path):
        return direct_path

    rel_path = info.get("rel_path")
    if isinstance(rel_path, str) and rel_path and base_dir:
        candidate = os.path.normpath(os.path.join(base_dir, rel_path))
        if os.path.exists(candidate):
            return candidate

    data_b64 = info.get("data_b64")
    if isinstance(data_b64, str) and data_b64 and len(data_b64) <= ((_MAX_EMBED_IMAGE_BYTES + 2) // 3) * 4:
        try:
            raw = base64.b64decode(data_b64, validate=True)
            ext = str(info.get("ext", ".png"))
            if not ext.startswith(".") or len(ext) > 10 or any(ch in ext for ch in ("/", "\\", "..")):
                ext = ".png"
            digest = hashlib.sha256(raw).hexdigest()[:24]
            cache_dir = os.path.join(tempfile.gettempdir(), "wxmeta_assets")
            os.makedirs(cache_dir, exist_ok=True)
            cached_path = os.path.join(cache_dir, f"{digest}{ext}")
            if not os.path.exists(cached_path):
                tmp_asset = f"{cached_path}.tmp.{os.getpid()}"
                with open(tmp_asset, "wb") as f:
                    f.write(raw)
                os.replace(tmp_asset, cached_path)
            return cached_path
        except (ValueError, OSError):
            pass

    return None


def _detect_gradient_dir(grad) -> int:
    try:
        fs = grad.finalStop()
        if fs.x() > 0.5 and fs.y() > 0.5:
            return 2
        if fs.y() > 0.5:
            return 1
    except Exception:
        pass
    return 0


def _extract_gradient_meta(r: int, c: int, grad) -> dict | None:
    stops = grad.stops()
    if len(stops) < 2:
        return None
    entry = {
        "r": r,
        "c": c,
        "c1": _color_to_hex(stops[0][1]),
        "c2": _color_to_hex(stops[-1][1]),
        "dir": _detect_gradient_dir(grad),
    }
    if len(stops) > 2 or any(col.alpha() < 255 for _, col in stops):
        entry["stops"] = [[float(pos), _color_to_hex(col)] for pos, col in stops]
    try:
        st = grad.start()
        fs = grad.finalStop()
        entry["start"] = [float(st.x()), float(st.y())]
        entry["stop"] = [float(fs.x()), float(fs.y())]
    except Exception:
        pass
    return entry


def _apply_gradient_meta(table, g: dict) -> None:
    if not isinstance(g, dict):
        return
    r = _as_int(g.get("r"), -1)
    c = _as_int(g.get("c"), -1)
    if r < 0 or c < 0 or r >= _MAX_AUTO_EXPAND_ROWS or c >= _MAX_AUTO_EXPAND_COLS:
        return
    if max(r + 1, table.rowCount()) * max(c + 1, table.columnCount()) > 1_000_000:
        return
    if r >= table.rowCount():
        table.setRowCount(r + 1)
    if c >= table.columnCount():
        table.setColumnCount(c + 1)

    start_pt = g.get("start")
    stop_pt = g.get("stop")
    if (
        isinstance(start_pt, list) and len(start_pt) == 2
        and isinstance(stop_pt, list) and len(stop_pt) == 2
    ):
        grad = QLinearGradient(
            _as_float(start_pt[0], 0.0),
            _as_float(start_pt[1], 0.0),
            _as_float(stop_pt[0], 1.0),
            _as_float(stop_pt[1], 0.0),
        )
    else:
        d = _as_int(g.get("dir"), 0)
        if d == 1:
            grad = QLinearGradient(0, 0, 0, 1)
        elif d == 2:
            grad = QLinearGradient(0, 0, 1, 1)
        else:
            grad = QLinearGradient(0, 0, 1, 0)

    grad.setCoordinateMode(QGradient.CoordinateMode.ObjectBoundingMode)

    stops_raw = g.get("stops")
    applied_stops = False
    if isinstance(stops_raw, list) and len(stops_raw) >= 2:
        valid_stops = []
        for s_item in stops_raw:
            if isinstance(s_item, list) and len(s_item) == 2:
                pos = _as_float(s_item[0], 0.0, 0.0, 1.0)
                col = QColor(str(s_item[1]))
                if col.isValid():
                    valid_stops.append((pos, col))
        if len(valid_stops) >= 2:
            for pos, col in valid_stops:
                grad.setColorAt(pos, col)
            applied_stops = True

    if not applied_stops:
        c1 = QColor(str(g.get("c1", "#107C41")))
        c2 = QColor(str(g.get("c2", "#F3D26B")))
        if not c1.isValid():
            c1 = QColor("#107C41")
        if not c2.isValid():
            c2 = QColor("#F3D26B")
        grad.setColorAt(0.0, c1)
        grad.setColorAt(1.0, c2)

    it = table.item(r, c)
    if it is None:
        it = QTableWidgetItem("")
        table.setItem(r, c, it)
    it.setBackground(QBrush(grad))


def _collect_sheet_meta(editor, idx: int, table, base_dir: str | None) -> dict | None:
    gradients = []
    cell_roles = []

    get_item = table.item
    no_brush = Qt.BrushStyle.NoBrush
    row_cnt = table.rowCount()
    col_cnt = table.columnCount()
    extra_roles = _EXTRA_CELL_ROLES

    for r in range(row_cnt):
        for c in range(col_cnt):
            it = get_item(r, c)
            if it is None:
                continue

            bg = it.background()
            if bg.style() != no_brush:
                grad = bg.gradient()
                if grad is not None:
                    g_meta = _extract_gradient_meta(r, c, grad)
                    if g_meta is not None:
                        gradients.append(g_meta)

            roles_payload = {}
            for key, role_id in extra_roles:
                val = it.data(role_id)
                if key == "formula_locked":
                    if val:
                        roles_payload[key] = True
                elif val is not None:
                    roles_payload[key] = val
            if roles_payload:
                cell_roles.append({"r": r, "c": c, "roles": roles_payload})

    tab_col_obj = editor.sheets_tabs.tabBar().tabTextColor(idx)
    tab_color = _color_to_hex(tab_col_obj) if tab_col_obj.isValid() else None

    bg_info = None
    bg_path = getattr(table, "bg_path", None)
    if isinstance(bg_path, str) and bg_path:
        img_ref = _capture_image_ref(bg_path, base_dir)
        if img_ref is not None:
            rect = getattr(table, "bg_rect", None)
            img_ref["opacity"] = _as_float(getattr(table, "bg_opacity", 0.25), 0.25, 0.0, 1.0)
            img_ref["angle"] = _as_float(getattr(table, "bg_angle", 0.0), 0.0)
            img_ref["rect"] = [rect.x(), rect.y(), rect.width(), rect.height()] if isinstance(rect, QRect) else None
            bg_info = img_ref

    floating_imgs = []
    viewport = table.viewport()
    for w in viewport.findChildren(FloatingImageWidget):
        ipath = getattr(w, "image_path", None)
        if isinstance(ipath, str) and ipath:
            img_ref = _capture_image_ref(ipath, base_dir)
            if img_ref is not None:
                img_ref["x"] = int(w.x())
                img_ref["y"] = int(w.y())
                img_ref["w"] = int(w.width())
                img_ref["h"] = int(w.height())
                img_ref["opacity"] = _as_float(getattr(w, "opacity_val", 1.0), 1.0, 0.0, 1.0)
                img_ref["angle"] = _as_float(getattr(w, "angle", 0.0), 0.0)
                floating_imgs.append(img_ref)

    floating_shapes = []
    try:
        from shapes_and_sparklines import FloatingShapeWidget
        for sw in viewport.findChildren(FloatingShapeWidget):
            floating_shapes.append({
                "kind": str(getattr(sw, "shape_kind", "rect")),
                "text": str(getattr(sw, "text", "")),
                "fill": str(getattr(sw, "fill_hex", "#107C41")),
                "border": str(getattr(sw, "border_hex", "#107C41")),
                "text_hex": str(getattr(sw, "text_hex", "#FFFFFF")),
                "angle": _as_float(getattr(sw, "angle", 0.0), 0.0),
                "extra": getattr(sw, "extra_data", ""),
                "group_id": getattr(sw, "group_id", None),
                "visible": not sw.isHidden(),
                "x": int(sw.x()),
                "y": int(sw.y()),
                "w": int(sw.width()),
                "h": int(sw.height()),
            })
    except ImportError:
        pass

    cond_rules = [dict(rule) for rule in getattr(table, "cond_rules", []) if isinstance(rule, dict)]
    frozen_rows = _as_int(getattr(table, "frozen_rows", 1 if getattr(table, "is_top_frozen", False) else 0), 0, 0)
    frozen_cols = _as_int(getattr(table, "frozen_cols", 0), 0, 0)
    frozen_row_idx = _as_int(getattr(table, "_frozen_row_idx", 0), 0, 0)
    is_frozen = bool(getattr(table, "is_top_frozen", False) or frozen_rows > 0 or frozen_cols > 0)
    is_locked = bool(getattr(table, "is_locked", False))
    editable_ranges = [
        [int(x) for x in rng]
        for rng in getattr(table, "editable_ranges", [])
        if isinstance(rng, (list, tuple)) and len(rng) == 4
    ]
    word_wrap = bool(table.wordWrap())

    col_unit_specs = {
        str(k): dict(v)
        for k, v in getattr(table, "_col_unit_specs", {}).items()
        if isinstance(v, dict)
    }
    visual_precision = getattr(table, "visual_precision", None)
    raw_cpa = getattr(table, "custom_print_area", None)
    custom_print_area = list(raw_cpa) if isinstance(raw_cpa, (list, tuple)) and len(raw_cpa) == 4 else None
    focus_tunnel = bool(getattr(table, "focus_tunnel_enabled", False))
    formula_frozen = bool(getattr(table, "formula_layer_frozen", False))
    show_formulas = bool(getattr(table, "show_formulas_mode", False))
    show_ruler = bool(getattr(table, "show_ruler", False))
    enter_dir = str(getattr(table, "enter_direction", "down"))
    pinned_cells = [
        [int(rc[0]), int(rc[1])]
        for rc in getattr(table, "_pinned_cells", [])
        if isinstance(rc, (list, tuple)) and len(rc) == 2
    ]

    print_gridlines = bool(getattr(table, "print_gridlines", True))
    print_headers = bool(getattr(table, "print_headers", False))
    print_margins_preset = str(getattr(table, "print_margins_preset", "normal"))
    print_header_text = str(getattr(table, "print_header_text", ""))
    print_footer_text = str(getattr(table, "print_footer_text", ""))
    print_scale_percent = _as_int(getattr(table, "print_scale_percent", 100), 100, 10, 400)
    print_fit_width = _as_int(getattr(table, "print_fit_width", 0), 0, 0)
    print_fit_height = _as_int(getattr(table, "print_fit_height", 0), 0, 0)
    print_titles_rows = _as_int(getattr(table, "print_titles_rows", 0), 0, 0)
    manual_row_breaks = sorted(
        _as_int(r, -1) for r in getattr(table, "manual_row_breaks", set()) if _as_int(r, -1) >= 0
    )
    manual_col_breaks = sorted(
        _as_int(c, -1) for c in getattr(table, "manual_col_breaks", set()) if _as_int(c, -1) >= 0
    )

    validation_rules = [{"r": int(r), "c": int(c), "rule": dict(rule)}
                        for (r, c), rule in getattr(table, "_validation_rules", {}).items()
                        if isinstance(rule, dict)]
    scenarios = list(getattr(table, "_scenarios", []))
    ink = []
    overlay = getattr(table, "_ink_overlay", None)
    if overlay is not None:
        for stroke in overlay.strokes:
            ink.append({"points": [[p.x(), p.y()] for p in stroke.get("points", [])],
                "color": stroke.get("color", "#107C41"), "width": stroke.get("width", 3),
                "alpha": stroke.get("alpha", 1), "converted": bool(stroke.get("shape"))})
    has_data = any([
        ink, getattr(table, "_accordion_groups", []),
        any(table.isRowHidden(r) for r in range(row_cnt)), any(table.isColumnHidden(c) for c in range(col_cnt)),
        getattr(table, "view_mode", "normal") != "normal",
        validation_rules, scenarios,
        gradients, cell_roles, cond_rules, tab_color, bg_info,
        floating_imgs, floating_shapes, is_frozen, is_locked, editable_ranges, word_wrap,
        col_unit_specs, visual_precision is not None, custom_print_area,
        focus_tunnel, formula_frozen, show_formulas, show_ruler, enter_dir != "down", pinned_cells,
        not print_gridlines, print_headers, print_margins_preset != "normal",
        print_header_text, print_footer_text, print_scale_percent != 100,
        print_fit_width > 0, print_fit_height > 0, print_titles_rows > 0,
        manual_row_breaks, manual_col_breaks,
    ])
    if not has_data:
        return None

    return {
        "accordion_groups": _json_safe(getattr(table, "_accordion_groups", [])),
        "hidden_rows": [r for r in range(row_cnt) if table.isRowHidden(r)],
        "hidden_cols": [c for c in range(col_cnt) if table.isColumnHidden(c)],
        "ink_hidden": bool(getattr(overlay, "ink_hidden", False)),
        "view_mode": getattr(table, "view_mode", "normal"),
        "audio_rhythm": bool(getattr(table, "_audio_rhythm_enabled", False)),
        "ink": ink,
        "index": idx,
        "name": editor.sheets_tabs.tabText(idx),
        "validation_rules": validation_rules,
        "scenarios": scenarios,
        "tab_color": tab_color,
        "cond_rules": cond_rules,
        "gradients": gradients,
        "cell_roles": cell_roles,
        "col_unit_specs": col_unit_specs,
        "visual_precision": visual_precision,
        "custom_print_area": custom_print_area,
        "print_gridlines": print_gridlines,
        "print_headers": print_headers,
        "print_margins_preset": print_margins_preset,
        "print_header_text": print_header_text,
        "print_footer_text": print_footer_text,
        "print_scale_percent": print_scale_percent,
        "print_fit_width": print_fit_width,
        "print_fit_height": print_fit_height,
        "print_titles_rows": print_titles_rows,
        "manual_row_breaks": manual_row_breaks,
        "manual_col_breaks": manual_col_breaks,
        "focus_tunnel_enabled": focus_tunnel,
        "formula_layer_frozen": formula_frozen,
        "show_formulas_mode": show_formulas,
        "show_ruler": show_ruler,
        "enter_direction": enter_dir,
        "pinned_cells": pinned_cells,
        "background": bg_info,
        "floating_images": floating_imgs,
        "floating_shapes": floating_shapes,
        "is_top_frozen": is_frozen,
        "frozen_rows": frozen_rows,
        "frozen_cols": frozen_cols,
        "frozen_row_idx": frozen_row_idx,
        "is_locked": is_locked,
        "lock_hash": str(getattr(table, "lock_hash", "")),
        "editable_ranges": editable_ranges,
        "word_wrap": word_wrap,
    }


def save_workbook_meta(editor, file_path: str) -> None:
    if not file_path:
        return
    mpath = _meta_path(file_path)
    base_dir = os.path.dirname(os.path.abspath(file_path))

    sheets_meta = []
    for idx in range(editor.sheets_tabs.count()):
        t = editor.sheets_tabs.widget(idx)
        if t is not None:
            s_meta = _collect_sheet_meta(editor, idx, t, base_dir)
            if s_meta is not None:
                sheets_meta.append(s_meta)

    raw_named = getattr(editor, "_named_ranges", {})
    named_ranges = dict(raw_named) if isinstance(raw_named, dict) else {}
    wb_locked = bool(getattr(editor, "_workbook_locked", False))
    wb_hash = str(getattr(editor, "_workbook_lock_hash", ""))
    raw_conns = getattr(editor, "_external_connections", [])
    ext_conns = list(raw_conns) if isinstance(raw_conns, (list, tuple)) else []
    raw_rels = getattr(editor, "_model_relationships", [])
    rels = list(raw_rels) if isinstance(raw_rels, (list, tuple)) else []

    if not sheets_meta and not named_ranges and not wb_locked and not ext_conns and not rels and not getattr(editor, "_custom_views", {}):
        if os.path.exists(mpath):
            try:
                os.remove(mpath)
            except OSError as exc:
                _notify_user(editor, f"تعذر حذف ملف البيانات المرافقة الفارغ: {exc}")
        return

    payload = _json_safe({
        "custom_views": _json_safe(getattr(editor, "_custom_views", {})),
        "version": _META_VERSION,
        "named_ranges": named_ranges,
        "workbook_locked": wb_locked,
        "workbook_lock_hash": wb_hash,
        "external_connections": ext_conns,
        "model_relationships": rels,
        "sheets": sheets_meta,
    })

    tmp = f"{mpath}.tmp.{os.getpid()}"
    try:
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(payload, f, ensure_ascii=False, indent=2)
        os.replace(tmp, mpath)
    except (OSError, TypeError, ValueError) as exc:
        _notify_user(editor, f"تعذر حفظ التنسيقات والميزات المتقدمة في الملف المرافق: {exc}")
        raise RuntimeError("تم حفظ الخلايا، لكن حفظ الميزات المرافقة لم يكتمل؛ احتفظ بالتطبيق مفتوحاً وأعد الحفظ.") from exc
    finally:
        if os.path.exists(tmp):
            try:
                os.remove(tmp)
            except OSError:
                pass


def _snapshot_editor_meta(editor) -> dict:
    btn = getattr(editor, "btn_add_sheet", None)
    return {
        "custom_views": dict(getattr(editor, "_custom_views", {})),
        "named_ranges": dict(getattr(editor, "_named_ranges", {})) if isinstance(getattr(editor, "_named_ranges", None), dict) else {},
        "workbook_locked": bool(getattr(editor, "_workbook_locked", False)),
        "workbook_lock_hash": str(getattr(editor, "_workbook_lock_hash", "")),
        "external_connections": list(getattr(editor, "_external_connections", [])) if isinstance(getattr(editor, "_external_connections", None), list) else [],
        "model_relationships": list(getattr(editor, "_model_relationships", [])) if isinstance(getattr(editor, "_model_relationships", None), list) else [],
        "btn_add_sheet_enabled": btn.isEnabled() if btn is not None and hasattr(btn, "isEnabled") else None,
    }


def _reset_editor_meta(editor) -> None:
    editor._custom_views = {}
    editor._named_ranges = {}
    editor._workbook_locked = False
    editor._workbook_lock_hash = ""
    editor._external_connections = []
    editor._model_relationships = []
    btn = getattr(editor, "btn_add_sheet", None)
    if btn is not None and hasattr(btn, "setEnabled"):
        btn.setEnabled(True)


def _restore_editor_meta(editor, snap: dict) -> None:
    editor._custom_views = dict(snap.get("custom_views", {}))
    editor._named_ranges = dict(snap.get("named_ranges", {}))
    editor._workbook_locked = bool(snap.get("workbook_locked", False))
    editor._workbook_lock_hash = str(snap.get("workbook_lock_hash", ""))
    editor._external_connections = list(snap.get("external_connections", []))
    editor._model_relationships = list(snap.get("model_relationships", []))
    btn = getattr(editor, "btn_add_sheet", None)
    enabled = snap.get("btn_add_sheet_enabled")
    if btn is not None and enabled is not None and hasattr(btn, "setEnabled"):
        btn.setEnabled(bool(enabled))


def _match_sheets_meta(editor, raw_sheets: list) -> list[tuple[int, dict]]:
    tabs = editor.sheets_tabs
    tab_count = tabs.count()
    tab_names = [tabs.tabText(i) for i in range(tab_count)]

    matched: list[tuple[int, dict]] = []
    used_tab_indices: set[int] = set()
    unmatched_entries: list[dict] = []

    for s_meta in raw_sheets:
        if not isinstance(s_meta, dict):
            continue
        s_name = s_meta.get("name")
        found_idx = None
        if isinstance(s_name, str) and s_name:
            for i, tname in enumerate(tab_names):
                if tname == s_name and i not in used_tab_indices:
                    found_idx = i
                    break
        if found_idx is not None:
            used_tab_indices.add(found_idx)
            matched.append((found_idx, s_meta))
        else:
            unmatched_entries.append(s_meta)

    if unmatched_entries and len(raw_sheets) == tab_count:
        for s_meta in unmatched_entries:
            cand_idx = _as_int(s_meta.get("index"), -1)
            if 0 <= cand_idx < tab_count and cand_idx not in used_tab_indices:
                used_tab_indices.add(cand_idx)
                matched.append((cand_idx, s_meta))

    return matched


def _trigger_sheet_recalc(editor, table) -> None:
    for method_name in ("recalculate_all", "recalculate_formulas", "recalculate"):
        fn = getattr(table, method_name, None)
        if callable(fn):
            try:
                fn()
                return
            except Exception:
                pass
    engine = getattr(table, "formula_engine", None)
    if engine is not None:
        for method_name in ("recalculate", "recalculate_all"):
            fn = getattr(engine, method_name, None)
            if callable(fn):
                try:
                    fn()
                    return
                except Exception:
                    pass
    for method_name in ("recalculate_all", "recalculate_formulas"):
        fn = getattr(editor, method_name, None)
        if callable(fn):
            try:
                fn()
                return
            except Exception:
                pass


def load_workbook_meta(editor, file_path: str) -> None:
    if not file_path:
        return
    mpath = _meta_path(file_path)
    if not os.path.exists(mpath):
        return

    try:
        if os.path.getsize(mpath) > 32 * 1024 * 1024:
            raise ValueError("الملف المرافق يتجاوز الحد الآمن (32 MB).")
        with open(mpath, "r", encoding="utf-8") as f:
            payload = json.load(f)
    except (OSError, ValueError, TypeError) as exc:
        _notify_user(editor, f"تعذر قراءة ملف التنسيقات المرافق: {exc}")
        return

    if not isinstance(payload, dict):
        return

    file_version = _as_int(payload.get("version"), 1)
    if file_version > _META_VERSION:
        _notify_user(
            editor,
            f"تنبيه: الملف المرافق محفوظ بإصدار أحدث (v{file_version})، قد لا يتم تحميل بعض الميزات الجديدة.",
        )

    base_dir = os.path.dirname(os.path.abspath(file_path))

    if isinstance(payload.get("custom_views"), dict):
        editor._custom_views = dict(payload["custom_views"])
    loaded_named = payload.get("named_ranges")
    if isinstance(loaded_named, dict) and loaded_named:
        existing_named = getattr(editor, "_named_ranges", None)
        if isinstance(existing_named, dict) and existing_named:
            merged = dict(existing_named)
            merged.update(loaded_named)
            editor._named_ranges = merged
        else:
            editor._named_ranges = dict(loaded_named)

    wb_locked = bool(payload.get("workbook_locked", False))
    editor._workbook_locked = wb_locked
    editor._workbook_lock_hash = str(payload.get("workbook_lock_hash", "")) if wb_locked else ""
    if hasattr(editor, "btn_add_sheet"):
        editor.btn_add_sheet.setEnabled(not wb_locked)

    if isinstance(payload.get("external_connections"), list):
        editor._external_connections = list(payload["external_connections"])
    if isinstance(payload.get("model_relationships"), list):
        editor._model_relationships = list(payload["model_relationships"])

    raw_sheets = payload.get("sheets")
    if not isinstance(raw_sheets, list):
        return

    matched_sheets = _match_sheets_meta(editor, raw_sheets)

    try:
        from shapes_and_sparklines import FloatingShapeWidget, _select_floating_obj
    except ImportError:
        FloatingShapeWidget = None
        _select_floating_obj = None

    prev_upd = getattr(editor, "_updating", False)
    editor._updating = True
    tables_to_recalc = []
    try:
        for target_idx, s_meta in matched_sheets:
            t = editor.sheets_tabs.widget(target_idx)
            if t is None:
                continue

            if hasattr(t, "formula_engine") and isinstance(getattr(editor, "_named_ranges", None), dict):
                try:
                    t.formula_engine.set_named_ranges(editor._named_ranges)
                    if editor._named_ranges:
                        tables_to_recalc.append(t)
                except Exception:
                    pass

            saved_validation = s_meta.get("validation_rules")
            if isinstance(saved_validation, list):
                t._validation_rules = {}
                for entry in saved_validation:
                    if not isinstance(entry, dict) or not isinstance(entry.get("rule"), dict):
                        continue
                    row, col = _as_int(entry.get("r"), -1), _as_int(entry.get("c"), -1)
                    if 0 <= row < t.rowCount() and 0 <= col < t.columnCount():
                        t._validation_rules[(row, col)] = dict(entry["rule"])
            if isinstance(s_meta.get("scenarios"), list):
                t._scenarios = [dict(entry) for entry in s_meta["scenarios"] if isinstance(entry, dict)]

            tab_col_val = s_meta.get("tab_color")
            if isinstance(tab_col_val, str) and tab_col_val:
                c = QColor(tab_col_val)
                if c.isValid():
                    editor.sheets_tabs.tabBar().setTabTextColor(target_idx, c)

            if isinstance(s_meta.get("cond_rules"), list):
                t.cond_rules = [dict(r) for r in s_meta["cond_rules"] if isinstance(r, dict)]
                if hasattr(t, "refresh_duplicates_cache"):
                    t.refresh_duplicates_cache()

            raw_grads = s_meta.get("gradients")
            if isinstance(raw_grads, list):
                for g in raw_grads:
                    _apply_gradient_meta(t, g)

            raw_ink = s_meta.get("ink", [])
            if isinstance(raw_ink, list):
                from draw_ink_overlay import _ensure_ink
                overlay = _ensure_ink(editor, t)
                overlay.strokes.clear()
                points_used = 0
                for stroke in raw_ink[:10000]:
                    if not isinstance(stroke, dict):
                        continue
                    points = []
                    for pair in stroke.get("points", [])[:20000]:
                        if isinstance(pair, list) and len(pair) == 2 and points_used < 200000:
                            x, y = _as_float(pair[0], 0, -100000, 100000), _as_float(pair[1], 0, -100000, 100000)
                            points.append(QPointF(x, y))
                            points_used += 1
                    if len(points) >= 2:
                        color = str(stroke.get("color", "#107C41"))
                        overlay.strokes.append({"points": points, "color": color if QColor(color).isValid() else "#107C41",
                            "width": _as_float(stroke.get("width"), 3, 1, 100), "alpha": _as_float(stroke.get("alpha"), 1, 0, 1), "shape": None})
                from draw_ink_overlay import _recognize_stroke_shape
                for saved, restored in zip(raw_ink, overlay.strokes):
                    if isinstance(saved, dict) and saved.get("converted"): restored["shape"] = _recognize_stroke_shape(restored["points"])
                overlay.canvas.update()

            for r in s_meta.get("hidden_rows", []):
                if isinstance(r, int) and 0 <= r < t.rowCount(): t.setRowHidden(r, True)
            for c in s_meta.get("hidden_cols", []):
                if isinstance(c, int) and 0 <= c < t.columnCount(): t.setColumnHidden(c, True)
            groups = s_meta.get("accordion_groups")
            if isinstance(groups, list): t._accordion_groups = [dict(g) for g in groups if isinstance(g, dict)]
            t._audio_rhythm_enabled = bool(s_meta.get("audio_rhythm", False))
            if s_meta.get("view_mode") in ("normal", "page_layout", "page_break"): t.view_mode = s_meta["view_mode"]
            if getattr(t, "_ink_overlay", None) is not None: t._ink_overlay.set_hidden(bool(s_meta.get("ink_hidden", False)))
            raw_roles = s_meta.get("cell_roles")
            if isinstance(raw_roles, list):
                for entry in raw_roles:
                    if not isinstance(entry, dict):
                        continue
                    r = _as_int(entry.get("r"), -1)
                    c = _as_int(entry.get("c"), -1)
                    roles_dict = entry.get("roles")
                    if (
                        r < 0 or c < 0
                        or r >= _MAX_AUTO_EXPAND_ROWS or c >= _MAX_AUTO_EXPAND_COLS
                        or not isinstance(roles_dict, dict)
                    ):
                        continue
                    if max(r + 1, t.rowCount()) * max(c + 1, t.columnCount()) > 1_000_000:
                        continue
                    if r >= t.rowCount():
                        t.setRowCount(r + 1)
                    if c >= t.columnCount():
                        t.setColumnCount(c + 1)
                    it = t.item(r, c)
                    if it is None:
                        it = QTableWidgetItem("")
                        t.setItem(r, c, it)
                    for key, role_id in _EXTRA_CELL_ROLES:
                        if key in roles_dict and roles_dict[key] is not None:
                            it.setData(role_id, roles_dict[key])

            raw_units = s_meta.get("col_unit_specs")
            if isinstance(raw_units, dict):
                parsed_units = {}
                for k, v in raw_units.items():
                    col_idx = _as_int(k, -1)
                    if col_idx >= 0 and isinstance(v, dict):
                        parsed_units[col_idx] = dict(v)
                t._col_unit_specs = parsed_units

            if "visual_precision" in s_meta:
                vp_val = s_meta.get("visual_precision")
                t.visual_precision = _as_int(vp_val, 2, 0, 15) if vp_val is not None else None

            cpa = s_meta.get("custom_print_area")
            if isinstance(cpa, list) and len(cpa) == 4:
                r1 = _as_int(cpa[0], -1)
                c1 = _as_int(cpa[1], -1)
                r2 = _as_int(cpa[2], -1)
                c2 = _as_int(cpa[3], -1)
                if min(r1, c1, r2, c2) >= 0:
                    t.custom_print_area = (r1, c1, r2, c2)

            if "print_gridlines" in s_meta:
                t.print_gridlines = bool(s_meta["print_gridlines"])
            if "print_headers" in s_meta:
                t.print_headers = bool(s_meta["print_headers"])
            if s_meta.get("print_margins_preset") in ("normal", "wide", "narrow"):
                t.print_margins_preset = s_meta["print_margins_preset"]
            if "print_header_text" in s_meta and s_meta["print_header_text"] is not None:
                t.print_header_text = str(s_meta["print_header_text"])
            if "print_footer_text" in s_meta and s_meta["print_footer_text"] is not None:
                t.print_footer_text = str(s_meta["print_footer_text"])
            if "print_scale_percent" in s_meta:
                t.print_scale_percent = _as_int(s_meta["print_scale_percent"], 100, 10, 400)
            if "print_fit_width" in s_meta:
                t.print_fit_width = _as_int(s_meta["print_fit_width"], 0, 0)
            if "print_fit_height" in s_meta:
                t.print_fit_height = _as_int(s_meta["print_fit_height"], 0, 0)
            if "print_titles_rows" in s_meta:
                t.print_titles_rows = _as_int(s_meta["print_titles_rows"], 0, 0)
            if isinstance(s_meta.get("manual_row_breaks"), list):
                t.manual_row_breaks = {
                    rb for rb in (_as_int(x, -1) for x in s_meta["manual_row_breaks"]) if rb >= 0
                }
            if isinstance(s_meta.get("manual_col_breaks"), list):
                t.manual_col_breaks = {
                    cb for cb in (_as_int(x, -1) for x in s_meta["manual_col_breaks"]) if cb >= 0
                }

            if "focus_tunnel_enabled" in s_meta:
                t.focus_tunnel_enabled = bool(s_meta["focus_tunnel_enabled"])
            if "formula_layer_frozen" in s_meta:
                t.formula_layer_frozen = bool(s_meta["formula_layer_frozen"])
            if "show_formulas_mode" in s_meta:
                t.show_formulas_mode = bool(s_meta["show_formulas_mode"])
            if "show_ruler" in s_meta:
                t.show_ruler = bool(s_meta["show_ruler"])
            if s_meta.get("enter_direction") in ("down", "left", "right"):
                t.enter_direction = s_meta["enter_direction"]

            pins = s_meta.get("pinned_cells")
            if isinstance(pins, list):
                parsed_pins = []
                for rc in pins:
                    if isinstance(rc, list) and len(rc) == 2:
                        pr, pc = _as_int(rc[0], -1), _as_int(rc[1], -1)
                        if pr >= 0 and pc >= 0:
                            parsed_pins.append((pr, pc))
                t._pinned_cells = parsed_pins

            if "word_wrap" in s_meta:
                t.setWordWrap(bool(s_meta["word_wrap"]))

            if s_meta.get("frozen_rows") or s_meta.get("frozen_cols") or s_meta.get("is_top_frozen"):
                fr = _as_int(s_meta.get("frozen_rows"), 1 if s_meta.get("is_top_frozen") else 0, 0)
                fc = _as_int(s_meta.get("frozen_cols"), 0, 0)
                fri = _as_int(s_meta.get("frozen_row_idx"), 0, 0)
                if hasattr(t, "set_freeze_panes"):
                    t.set_freeze_panes(fr, fc, fri)

            if "is_locked" in s_meta:
                if s_meta.get("is_locked"):
                    t.lock_hash = str(s_meta.get("lock_hash", ""))
                    t.is_locked = True
                    t.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
                else:
                    t.lock_hash = ""
                    t.is_locked = False

            er_list = s_meta.get("editable_ranges")
            if isinstance(er_list, list):
                parsed_er = []
                for x in er_list:
                    if isinstance(x, list) and len(x) == 4:
                        r1 = _as_int(x[0], -1)
                        c1 = _as_int(x[1], -1)
                        r2 = _as_int(x[2], -1)
                        c2 = _as_int(x[3], -1)
                        if min(r1, c1, r2, c2) >= 0:
                            parsed_er.append((r1, c1, r2, c2))
                t.editable_ranges = parsed_er

            bg = s_meta.get("background")
            if isinstance(bg, dict) and hasattr(t, "set_background_commit"):
                bg_resolved = _resolve_image_path(bg, base_dir)
                if bg_resolved:
                    rect_arr = bg.get("rect")
                    rect = None
                    if isinstance(rect_arr, list) and len(rect_arr) == 4:
                        rw = _as_int(rect_arr[2], 0, 1)
                        rh = _as_int(rect_arr[3], 0, 1)
                        if rw > 0 and rh > 0:
                            rect = QRect(
                                _as_int(rect_arr[0], 0),
                                _as_int(rect_arr[1], 0),
                                rw,
                                rh,
                            )
                    t.set_background_commit(
                        bg_resolved,
                        rect,
                        _as_float(bg.get("angle"), 0.0),
                        _as_float(bg.get("opacity"), 0.25, 0.0, 1.0),
                    )

            raw_imgs = s_meta.get("floating_images")
            if isinstance(raw_imgs, list):
                for img in raw_imgs:
                    if not isinstance(img, dict):
                        continue
                    ipath = _resolve_image_path(img, base_dir)
                    if not ipath:
                        continue
                    try:
                        w = FloatingImageWidget(ipath, t.viewport())
                        w.setGeometry(
                            _as_int(img.get("x"), 20),
                            _as_int(img.get("y"), 20),
                            _as_int(img.get("w"), 240, 70),
                            _as_int(img.get("h"), 190, 70),
                        )
                        w.opacity_val = _as_float(img.get("opacity"), 1.0, 0.0, 1.0)
                        w.angle = _as_float(img.get("angle"), 0.0)
                        w.show()
                        w.update()
                    except Exception as exc:
                        logger.warning("تعذر استرجاع صورة عائمة: %s", exc)

            raw_shapes = s_meta.get("floating_shapes")
            if FloatingShapeWidget is not None and isinstance(raw_shapes, list):
                for sh in raw_shapes:
                    if not isinstance(sh, dict):
                        continue
                    try:
                        raw_extra = sh.get("extra")
                        if raw_extra is None:
                            extra_val = ""
                        elif isinstance(raw_extra, str):
                            extra_val = raw_extra
                        else:
                            extra_val = json.dumps(raw_extra, ensure_ascii=False)

                        sw = FloatingShapeWidget(
                            str(sh.get("kind", "rect")),
                            t.viewport(),
                            text=str(sh.get("text") or ""),
                            fill_hex=str(sh.get("fill") or "#107C41"),
                            extra_data=extra_val,
                        )
                        sw.border_hex = str(sh.get("border") or "#107C41")
                        sw.text_hex = str(sh.get("text_hex") or "#FFFFFF")
                        sw.angle = _as_float(sh.get("angle"), 0.0)
                        sw.group_id = sh.get("group_id")
                        sw.selected = False
                        sw.setGeometry(
                            _as_int(sh.get("x"), 30),
                            _as_int(sh.get("y"), 30),
                            _as_int(sh.get("w"), 160, 44),
                            _as_int(sh.get("h"), 90, 44),
                        )
                        if _select_floating_obj is not None and hasattr(sw, "selected_signal"):
                            sw.selected_signal.connect(
                                lambda o, m, ed=editor: _select_floating_obj(ed, o, m)
                            )
                        sw.setVisible(bool(sh.get("visible", True)))
                        sw.update()
                    except Exception as exc:
                        logger.warning("تعذر استرجاع شكل عائم: %s", exc)

            t.viewport().update()
    finally:
        editor._updating = prev_upd

    for t in tables_to_recalc:
        _trigger_sheet_recalc(editor, t)


def enable_project_persistence(editor_cls) -> None:
    """ربط الحفظ والاسترجاع المتقدم بدون تعديل وسط ملفات المحرر."""
    if editor_cls is not None:
        editor_cls._persistence_attached = True

    import excel_editor_actions as actions_mod

    if getattr(actions_mod, "_wxmeta_wrapped", False):
        return
    actions_mod._wxmeta_wrapped = True

    orig_save_wb = actions_mod.save_workbook_to_path
    orig_open_wb = actions_mod.open_workbook_from_path

    @functools.wraps(orig_save_wb)
    def wrapped_save_wb(editor, path: str) -> str:
        saved_path = orig_save_wb(editor, path)
        if saved_path:
            save_workbook_meta(editor, saved_path)
        return saved_path

    @functools.wraps(orig_open_wb)
    def wrapped_open_wb(editor, path: str):
        snap = _snapshot_editor_meta(editor)
        _reset_editor_meta(editor)
        try:
            res = orig_open_wb(editor, path)
        except Exception:
            _restore_editor_meta(editor, snap)
            raise
        if res is False:
            _restore_editor_meta(editor, snap)
            return res
        load_workbook_meta(editor, path)
        return res

    actions_mod.save_workbook_to_path = wrapped_save_wb
    actions_mod.open_workbook_from_path = wrapped_open_wb

    # تحديث أي مراجع مستوردة مباشرة في وحدات أخرى تم تحميلها مسبقاً
    for mod_name, mod in list(sys.modules.items()):
        if mod is None or mod_name == __name__:
            continue
        try:
            mod_dict = vars(mod)
        except TypeError:
            continue
        if mod_dict.get("save_workbook_to_path") is orig_save_wb:
            mod_dict["save_workbook_to_path"] = wrapped_save_wb
        if mod_dict.get("open_workbook_from_path") is orig_open_wb:
            mod_dict["open_workbook_from_path"] = wrapped_open_wb