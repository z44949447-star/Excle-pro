"""
theme_icons.py
مسؤول عن:
1) توليد جميع أيقونات SVG في الذاكرة مباشرة + دعم لون مخصص لكل أيقونة.
2) توحيد الهوية البصرية القياسية لـ Excel (شريط العنوان #107c41، فواصل المجموعات #d1d5db،
   الحالات المعطلة ديناميكياً، والوضعين النهاري والليلي + قوالب النسق Themes).
3) إدارة مسارات بيانات المستخدم الآمنة (مع ترحيل تلقائي للإعدادات المحلية السابقة).
4) نافذة الإعدادات العامة (الشاشة، اللغة، وخيارات ورقة العمل).
"""

from __future__ import annotations

import json
import os
import re
import shutil
import sys
import uuid

from PySide6.QtCore import QByteArray, QSize, Qt, Signal
from PySide6.QtGui import QColor, QIcon, QPainter, QPixmap
from PySide6.QtWidgets import (
    QButtonGroup,
    QCheckBox,
    QDialog,
    QFrame,
    QHBoxLayout,
    QLabel,
    QPushButton,
    QRadioButton,
    QSpinBox,
    QVBoxLayout,
    QWidget,
)

from i18n import is_rtl, tr

try:
    from PySide6.QtSvg import QSvgRenderer
    HAS_QTSVG = True
except ImportError:
    HAS_QTSVG = False


def get_base_dir() -> str:
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


def get_user_data_dir() -> str:
    """مجلد بيانات المستخدم الدائم داخل النظام (مع الرجوع للمجلد المحلي عند الحاجة)."""
    base = get_base_dir()
    if os.name == "nt":
        root = os.environ.get("APPDATA") or os.path.expanduser("~")
        target = os.path.join(root, "SmartExcelPro")
    else:
        root = os.environ.get("XDG_CONFIG_HOME") or os.path.join(os.path.expanduser("~"), ".config")
        target = os.path.join(root, "SmartExcelPro")
    try:
        os.makedirs(target, exist_ok=True)
        return target
    except OSError:
        return base


def resolve_user_file(filename: str) -> str:
    """إرجاع مسار الملف في مجلد المستخدم مع نسخ النسخة المحلية تلقائياً في أول تشغيل."""
    safe_name = os.path.basename(filename)
    user_dir = get_user_data_dir()
    dst = os.path.join(user_dir, safe_name)
    src = os.path.join(get_base_dir(), safe_name)
    if not os.path.exists(dst) and os.path.exists(src) and os.path.abspath(src) != os.path.abspath(dst):
        try:
            shutil.copy2(src, dst)
        except OSError:
            return src
    return dst


SETTINGS_FILE = resolve_user_file("app_settings.json")
CUSTOM_ICONS_FILE = resolve_user_file("custom_icons.json")
CUSTOM_STYLES_FILE = resolve_user_file("custom_styles.json")
ICONS_DIR = os.path.join(get_base_dir(), "icons")

DEFAULT_SETTINGS = {
    "theme": "pearl_day",
    "language": "ar",
    "default_font_size": 11,
    "show_gridlines": True,
    "office_theme": "excel_emerald",
}

_VALID_THEMES = frozenset({"pearl_day", "royal_night"})
_VALID_LANGS = frozenset({"ar", "en"})
_HEX_COLOR_RE = re.compile(r"^#(?:[0-9A-Fa-f]{3}|[0-9A-Fa-f]{6}|[0-9A-Fa-f]{8})$")

OFFICE_COLOR_THEMES: dict[str, dict[str, str]] = {
    "excel_emerald": {
        "name_ar": "أوفيس الكلاسيكي (زمرد Excel)",
        "name_en": "Classic Office (Excel Emerald)",
        "primary": "#107C41",
        "primary_dark": "#0B5D30",
        "accent": "#22C55E",
        "soft": "#E5F3EC",
        "hdr_bg": "#107C41",
        "hdr_fg": "#FFFFFF",
        "row_alt": "#ECFDF5",
        "font": "Tahoma",
    },
    "corporate_blue": {
        "name_ar": "الأزرق المؤسسي",
        "name_en": "Corporate Blue",
        "primary": "#1E40AF",
        "primary_dark": "#1E3A8A",
        "accent": "#3B82F6",
        "soft": "#EFF6FF",
        "hdr_bg": "#1E3A8A",
        "hdr_fg": "#FFFFFF",
        "row_alt": "#EFF6FF",
        "font": "Segoe UI",
    },
    "royal_gold": {
        "name_ar": "الذهبي التنفيذي",
        "name_en": "Executive Gold",
        "primary": "#92400E",
        "primary_dark": "#78350F",
        "accent": "#F59E0B",
        "soft": "#FEF3C7",
        "hdr_bg": "#78350F",
        "hdr_fg": "#FEF3C7",
        "row_alt": "#FFFBEB",
        "font": "Cairo",
    },
    "crimson_finance": {
        "name_ar": "العنابي المالي",
        "name_en": "Crimson Finance",
        "primary": "#991B1B",
        "primary_dark": "#7F1D1D",
        "accent": "#EF4444",
        "soft": "#FEE2E2",
        "hdr_bg": "#7F1D1D",
        "hdr_fg": "#FFFFFF",
        "row_alt": "#FEF2F2",
        "font": "Tahoma",
    },
    "modern_violet": {
        "name_ar": "البنفسجي الحديث",
        "name_en": "Modern Violet",
        "primary": "#5B21B6",
        "primary_dark": "#4C1D95",
        "accent": "#8B5CF6",
        "soft": "#EDE9FE",
        "hdr_bg": "#4C1D95",
        "hdr_fg": "#FFFFFF",
        "row_alt": "#F5F3FF",
        "font": "Cairo",
    },
    "slate_minimal": {
        "name_ar": "الرمادي الهادئ",
        "name_en": "Quiet Slate",
        "primary": "#334155",
        "primary_dark": "#1E293B",
        "accent": "#64748B",
        "soft": "#E2E8F0",
        "hdr_bg": "#334155",
        "hdr_fg": "#F8FAFC",
        "row_alt": "#F8FAFC",
        "font": "Arial",
    },
}

_CURRENT_STROKE_COLOR = "#1E293B"
_ICON_CACHE: dict[tuple[str, str], QIcon] = {}
_CUSTOM_ICON_CACHE: dict[tuple[str, str, str], QIcon] = {}


def _sanitize_stroke_color(color: str | None, fallback: str = "#107C41") -> str:
    if not isinstance(color, str):
        return fallback
    c = color.strip()
    if _HEX_COLOR_RE.fullmatch(c):
        return c.upper()
    if QColor.isValidColorName(c):
        return QColor(c).name(QColor.NameFormat.HexRgb).upper()
    return fallback


def _sanitize_settings(raw: dict) -> dict:
    clean = DEFAULT_SETTINGS.copy()
    if not isinstance(raw, dict):
        return clean

    theme = str(raw.get("theme", clean["theme"])).strip()
    clean["theme"] = theme if theme in _VALID_THEMES else DEFAULT_SETTINGS["theme"]

    lang = str(raw.get("language", clean["language"])).strip()
    clean["language"] = lang if lang in _VALID_LANGS else DEFAULT_SETTINGS["language"]

    try:
        fs = int(raw.get("default_font_size", DEFAULT_SETTINGS["default_font_size"]))
        clean["default_font_size"] = max(8, min(28, fs))
    except (TypeError, ValueError):
        clean["default_font_size"] = DEFAULT_SETTINGS["default_font_size"]

    clean["show_gridlines"] = bool(raw.get("show_gridlines", DEFAULT_SETTINGS["show_gridlines"]))

    ot = str(raw.get("office_theme", DEFAULT_SETTINGS["office_theme"])).strip()
    clean["office_theme"] = ot if ot in OFFICE_COLOR_THEMES else DEFAULT_SETTINGS["office_theme"]
    return clean


def _safe_load_json(path: str, default):
    if not os.path.exists(path):
        return default
    try:
        with open(path, "r", encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError, TypeError):
        return default


def _safe_save_json(path: str, data) -> bool:
    tmp = f"{path}.{uuid.uuid4().hex[:6]}.tmp"
    try:
        parent_dir = os.path.dirname(path)
        if parent_dir:
            os.makedirs(parent_dir, exist_ok=True)
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
        os.replace(tmp, path)
        return True
    except OSError:
        if os.path.exists(tmp):
            try:
                os.remove(tmp)
            except OSError:
                pass
        return False


def load_app_settings() -> dict:
    data = _safe_load_json(SETTINGS_FILE, {})
    settings = _sanitize_settings(data if isinstance(data, dict) else {})
    # مزامنة لون الأيقونات الافتراضي مع السمة المحفوظة عند التحميل
    ensure_icons_created("#1E293B" if settings["theme"] == "pearl_day" else "#E2E8F0")
    return settings


def save_app_settings(settings: dict) -> bool:
    clean = _sanitize_settings(settings)
    ensure_icons_created("#1E293B" if clean["theme"] == "pearl_day" else "#E2E8F0")
    return _safe_save_json(SETTINGS_FILE, clean)


def get_active_office_theme(settings: dict | None = None) -> dict[str, str]:
    cfg = _sanitize_settings(settings) if isinstance(settings, dict) else load_app_settings()
    key = cfg.get("office_theme", "excel_emerald")
    return OFFICE_COLOR_THEMES.get(key, OFFICE_COLOR_THEMES["excel_emerald"])


def load_custom_icons_map() -> dict[str, str]:
    data = _safe_load_json(CUSTOM_ICONS_FILE, {})
    return data if isinstance(data, dict) else {}


def save_custom_icon_mapping(btn_key: str, image_path: str | None) -> bool:
    mapping = load_custom_icons_map()
    if image_path:
        mapping[btn_key] = image_path
    else:
        mapping.pop(btn_key, None)
    _CUSTOM_ICON_CACHE.clear()
    return _safe_save_json(CUSTOM_ICONS_FILE, mapping)


def load_custom_table_styles() -> list[dict]:
    data = _safe_load_json(CUSTOM_STYLES_FILE, [])
    return data if isinstance(data, list) else []


def save_custom_table_styles(styles: list[dict]) -> bool:
    return _safe_save_json(CUSTOM_STYLES_FILE, styles)


# ==============================================================================
# القسم 1: أيقونات SVG الاحترافية لكل أزرار التطبيق (تُنشأ في الذاكرة)
# ==============================================================================

_SVG_PATHS = {
    "file_menu": '<path d="M13 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V9z"/><polyline points="13 2 13 9 20 9"/>',
    "sidebar": '<rect x="3" y="3" width="18" height="18" rx="2"/><line x1="15" y1="3" x2="15" y2="21"/>',
    "chevron_up": '<polyline points="18 15 12 9 6 15"/>',
    "chevron_down": '<polyline points="6 9 12 15 18 9"/>',
    "zoom_in": '<circle cx="11" cy="11" r="8"/><line x1="21" y1="21" x2="16.65" y2="16.65"/><line x1="11" y1="8" x2="11" y2="14"/><line x1="8" y1="11" x2="14" y2="11"/>',
    "zoom_out": '<circle cx="11" cy="11" r="8"/><line x1="21" y1="21" x2="16.65" y2="16.65"/><line x1="8" y1="11" x2="14" y2="11"/>',
    "fx": '<path d="M18 4h-3a4 4 0 0 0-4 4v12"/><line x1="8" y1="12" x2="15" y2="12"/><line x1="16" y1="15" x2="21" y2="20"/><line x1="21" y1="15" x2="16" y2="20"/>',
    "home": '<path d="M3 9l9-7 9 7v11a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2z"/><polyline points="9 22 9 12 15 12 15 22"/>',
    "new_file": '<path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><polyline points="14 2 14 8 20 8"/><line x1="12" y1="18" x2="12" y2="12"/><line x1="9" y1="15" x2="15" y2="15"/>',
    "open": '<path d="M22 19a2 2 0 0 1-2 2H4a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h5l2 3h9a2 2 0 0 1 2 2z"/>',
    "save": '<path d="M19 21H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h11l5 5v11a2 2 0 0 1-2 2z"/><polyline points="17 21 17 13 7 13 7 21"/><polyline points="7 3 7 8 15 8"/>',
    "save_as": '<path d="M19 21H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h11l5 5v11a2 2 0 0 1-2 2z"/><circle cx="12" cy="14" r="3"/>',
    "print": '<polyline points="6 9 6 2 18 2 18 9"/><path d="M6 18H4a2 2 0 0 1-2-2v-5a2 2 0 0 1 2-2h16a2 2 0 0 1 2 2v5a2 2 0 0 1-2 2h-2"/><rect x="6" y="14" width="12" height="8"/>',
    "preview": '<path d="M1 12s4-8 11-8 11 8 11 8-4 8-11 8-11-8-11-8z"/><circle cx="12" cy="12" r="3"/>',
    "settings": '<circle cx="12" cy="12" r="3"/><path d="M19.4 15a1.65 1.65 0 0 0 .33 1.82l.06.06a2 2 0 0 1-2.83 2.83l-.06-.06a1.65 1.65 0 0 0-1.82-.33 1.65 1.65 0 0 0-1 1.51V21a2 2 0 0 1-4 0v-.09A1.65 1.65 0 0 0 9 19.4a1.65 1.65 0 0 0-1.82.33l-.06.06a2 2 0 0 1-2.83-2.83l.06-.06a1.65 1.65 0 0 0 .33-1.82 1.65 1.65 0 0 0-1.51-1H3a2 2 0 0 1 0-4h.09A1.65 1.65 0 0 0 4.6 9a1.65 1.65 0 0 0-.33-1.82l-.06-.06a2 2 0 0 1 2.83-2.83l.06.06a1.65 1.65 0 0 0 1.82.33H9a1.65 1.65 0 0 0 1-1.51V3a2 2 0 0 1 4 0v.09a1.65 1.65 0 0 0 1 1.51 1.65 1.65 0 0 0 1.82-.33l.06-.06a2 2 0 0 1 2.83 2.83l-.06.06a1.65 1.65 0 0 0-.33 1.82V9a1.65 1.65 0 0 0 1.51 1H21a2 2 0 0 1 0 4h-.09a1.65 1.65 0 0 0-1.51 1z"/>',
    "account": '<path d="M20 21v-2a4 4 0 0 0-4-4H8a4 4 0 0 0-4 4v2"/><circle cx="12" cy="7" r="4"/>',
    "cut": '<circle cx="6" cy="6" r="3"/><circle cx="6" cy="18" r="3"/><line x1="20" y1="4" x2="8.12" y2="15.88"/><line x1="14.47" y1="14.48" x2="20" y2="20"/><line x1="8.12" y1="8.12" x2="12" y2="12"/>',
    "copy": '<rect x="9" y="9" width="13" height="13" rx="2" ry="2"/><path d="M5 15H4a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2h9a2 2 0 0 1 2 2v1"/>',
    "paste": '<path d="M16 4h2a2 2 0 0 1 2 2v14a2 2 0 0 1-2 2H6a2 2 0 0 1-2-2V6a2 2 0 0 1 2-2h2"/><rect x="8" y="2" width="8" height="4" rx="1" ry="1"/>',
    "painter": '<path d="M18 3a3 3 0 0 0-3 3v3H6a2 2 0 0 0-2 2v2h16v-2a2 2 0 0 0-2-2h-1V6a3 3 0 0 0-3-3z"/><path d="M5 13v5a2 2 0 0 0 2 2h10a2 2 0 0 0 2-2v-5"/>',
    "undo": '<polyline points="9 14 4 9 9 4"/><path d="M20 20v-7a4 4 0 0 0-4-4H4"/>',
    "redo": '<polyline points="15 14 20 9 15 4"/><path d="M4 20v-7a4 4 0 0 1 4-4h12"/>',
    "font_plus": '<polyline points="4 19 9 5 14 19"/><line x1="6" y1="14" x2="12" y2="14"/><line x1="18" y1="7" x2="18" y2="13"/><line x1="15" y1="10" x2="21" y2="10"/>',
    "font_minus": '<polyline points="4 19 9 5 14 19"/><line x1="6" y1="14" x2="12" y2="14"/><line x1="15" y1="10" x2="21" y2="10"/>',
    "bold": '<path d="M6 4h8a4 4 0 0 1 4 4 4 4 0 0 1-4 4H6z"/><path d="M6 12h9a4 4 0 0 1 4 4 4 4 0 0 1-4 4H6z"/>',
    "italic": '<line x1="19" y1="4" x2="10" y2="4"/><line x1="14" y1="20" x2="5" y2="20"/><line x1="15" y1="4" x2="9" y2="20"/>',
    "underline": '<path d="M6 3v7a6 6 0 0 0 6 6 6 6 0 0 0 6-6V3"/><line x1="4" y1="21" x2="20" y2="21"/>',
    "strike": '<path d="M16 4H9a3 3 0 0 0-2.83 4"/><path d="M14 12a4 4 0 0 1 0 8H6"/><line x1="4" y1="12" x2="20" y2="12"/>',
    "borders": '<rect x="3" y="3" width="18" height="18" rx="2"/><line x1="3" y1="12" x2="21" y2="12"/><line x1="12" y1="3" x2="12" y2="21"/>',
    "fill_color": '<path d="M19 11l-8-8-8.6 8.6a2 2 0 0 0 0 2.8l5.2 5.2c.8.8 2 .8 2.8 0L19 11z"/><path d="M5 2l5 5"/>',
    "gradient": '<rect x="3" y="3" width="18" height="18" rx="3"/><line x1="3" y1="15" x2="15" y2="3"/><line x1="9" y1="21" x2="21" y2="9"/>',
    "autofill": '<path d="M12 3v14"/><polyline points="7 12 12 17 17 12"/><line x1="5" y1="21" x2="19" y2="21"/>',
    "text_color": '<polyline points="4 20 12 4 20 20"/><line x1="7" y1="14" x2="17" y2="14"/><line x1="4" y1="22" x2="20" y2="22"/>',
    "align_right": '<line x1="21" y1="10" x2="7" y2="10"/><line x1="21" y1="6" x2="3" y2="6"/><line x1="21" y1="14" x2="3" y2="14"/><line x1="21" y1="18" x2="7" y2="18"/>',
    "align_center": '<line x1="18" y1="10" x2="6" y2="10"/><line x1="21" y1="6" x2="3" y2="6"/><line x1="21" y1="14" x2="3" y2="14"/><line x1="18" y1="18" x2="6" y2="18"/>',
    "align_left": '<line x1="17" y1="10" x2="3" y2="10"/><line x1="21" y1="6" x2="3" y2="6"/><line x1="21" y1="14" x2="3" y2="14"/><line x1="17" y1="18" x2="3" y2="18"/>',
    "v_top": '<line x1="4" y1="4" x2="20" y2="4"/><polyline points="8 12 12 8 16 12"/><line x1="12" y1="8" x2="12" y2="20"/>',
    "v_mid": '<line x1="4" y1="12" x2="20" y2="12"/><polyline points="9 7 12 10 15 7"/><polyline points="9 17 12 14 15 17"/>',
    "v_bot": '<line x1="4" y1="20" x2="20" y2="20"/><polyline points="8 12 12 16 16 12"/><line x1="12" y1="4" x2="12" y2="16"/>',
    "merge": '<rect x="3" y="3" width="18" height="18" rx="2"/><path d="M9 12h6"/><polyline points="12 9 9 12 12 15"/>',
    "wrap": '<polyline points="17 10 21 10 21 6"/><path d="M3 6h14a4 4 0 0 1 0 8H7"/><polyline points="10 17 7 14 10 11"/>',
    "clear": '<path d="M20 20H7L3 16C2 15 2 13 3 12L13 2L22 11L13 20"/><line x1="6" y1="10" x2="14" y2="18"/>',
    "table_style": '<rect x="3" y="3" width="18" height="18" rx="2"/><path d="M3 9h18"/><path d="M3 15h18"/><path d="M9 9v12"/>',
    "currency": '<line x1="12" y1="2" x2="12" y2="22"/><path d="M17 5H9.5a3.5 3.5 0 0 0 0 7h5a3.5 3.5 0 0 1 0 7H6"/>',
    "percent": '<line x1="19" y1="5" x2="5" y2="19"/><circle cx="6.5" cy="6.5" r="2.5"/><circle cx="17.5" cy="17.5" r="2.5"/>',
    "comma": '<circle cx="12" cy="10" r="2"/><path d="M13 12c0 3-2 5-4 6"/>',
    "dec_plus": '<circle cx="7" cy="12" r="3"/><line x1="17" y1="8" x2="17" y2="16"/><line x1="13" y1="12" x2="21" y2="12"/>',
    "dec_minus": '<circle cx="7" cy="12" r="3"/><line x1="13" y1="12" x2="21" y2="12"/>',
    "cond_fmt": '<rect x="3" y="4" width="18" height="4" rx="1"/><rect x="3" y="10" width="12" height="4" rx="1"/><rect x="3" y="16" width="15" height="4" rx="1"/>',
    "bg_img": '<rect x="3" y="3" width="18" height="18" rx="2"/><circle cx="8.5" cy="8.5" r="1.5"/><polyline points="21 15 16 10 5 21"/>',
    "comment": '<path d="M21 15a2 2 0 0 1-2 2H7l-4 4V5a2 2 0 0 1 2-2h14a2 2 0 0 1 2 2z"/>',
    "link": '<path d="M10 13a5 5 0 0 0 7.54.54l3-3a5 5 0 0 0-7.07-7.07l-1.72 1.71"/><path d="M14 11a5 5 0 0 0-7.54-.54l-3 3a5 5 0 0 0 7.07 7.07l1.71-1.71"/>',
    "dropdown": '<rect x="3" y="5" width="18" height="14" rx="2"/><polyline points="8 11 12 15 16 11"/>',
    "date": '<rect x="3" y="4" width="18" height="18" rx="2"/><line x1="16" y1="2" x2="16" y2="6"/><line x1="8" y1="2" x2="8" y2="6"/><line x1="3" y1="10" x2="21" y2="10"/>',
    "add_row": '<rect x="3" y="3" width="18" height="12" rx="2"/><line x1="12" y1="18" x2="12" y2="22"/><line x1="10" y1="20" x2="14" y2="20"/>',
    "del_row": '<rect x="3" y="3" width="18" height="12" rx="2"/><line x1="9" y1="20" x2="15" y2="20"/>',
    "add_col": '<rect x="3" y="3" width="12" height="18" rx="2"/><line x1="18" y1="12" x2="22" y2="12"/><line x1="20" y1="10" x2="20" y2="14"/>',
    "del_col": '<rect x="3" y="3" width="12" height="18" rx="2"/><line x1="18" y1="12" x2="22" y2="12"/>',
    "sort_asc": '<path d="M11 5h10"/><path d="M11 9h7"/><path d="M11 13h4"/><path d="M3 17l3 3 3-3"/><path d="M6 18V4"/>',
    "sort_desc": '<path d="M11 5h4"/><path d="M11 9h7"/><path d="M11 13h10"/><path d="M3 7l3-3 3 3"/><path d="M6 4v14"/>',
    "filter": '<polygon points="22 3 2 3 10 12.46 10 19 14 21 14 12.46 22 3"/>',
    "clr_flt": '<polygon points="22 3 2 3 10 12.46 10 19 14 21 14 12.46 22 3"/><line x1="4" y1="20" x2="20" y2="4"/>',
    "dedup": '<path d="M16 3h5v5"/><line x1="4" y1="20" x2="21" y2="3"/><path d="M21 16v5h-5"/>',
    "split_col": '<rect x="3" y="4" width="7" height="16" rx="1"/><rect x="14" y="4" width="7" height="16" rx="1"/>',
    "search": '<circle cx="11" cy="11" r="8"/><line x1="21" y1="21" x2="16.65" y2="16.65"/>',
    "lock": '<rect x="3" y="11" width="18" height="11" rx="2"/><path d="M7 11V7a5 5 0 0 1 10 0v4"/>',
    "rtl": '<polyline points="17 2 21 6 17 10"/><path d="M3 6h18"/><polyline points="7 14 3 18 7 22"/><path d="M21 18H3"/>',
    "freeze": '<rect x="3" y="3" width="18" height="18" rx="2"/><line x1="3" y1="9" x2="21" y2="9"/>',
    "autofit": '<polyline points="15 3 21 3 21 9"/><polyline points="9 21 3 21 3 15"/><line x1="21" y1="3" x2="14" y2="10"/><line x1="3" y1="21" x2="10" y2="14"/>',
    "col_w": '<line x1="4" y1="12" x2="20" y2="12"/><polyline points="8 8 4 12 8 16"/><polyline points="16 8 20 12 16 16"/>',
    "row_h": '<line x1="12" y1="4" x2="12" y2="20"/><polyline points="8 8 12 4 16 8"/><polyline points="8 16 12 20 16 16"/>',
    "hide_rc": '<path d="M17.94 17.94A10.07 10.07 0 0 1 12 20c-7 0-11-8-11-8a18.45 18.45 0 0 1 5.06-5.94"/><line x1="1" y1="1" x2="23" y2="23"/>',
    "hdr_vis": '<rect x="3" y="3" width="18" height="18" rx="2"/><line x1="3" y1="8" x2="21" y2="8"/><line x1="8" y1="3" x2="8" y2="21"/>',
    "reset_tbl": '<polyline points="1 4 1 10 7 10"/><path d="M3.51 15a9 9 0 1 0 2.13-9.36L1 10"/>',
    "fullscreen": '<path d="M8 3H5a2 2 0 0 0-2 2v3m18 0V5a2 2 0 0 0-2-2h-3m0 18h3a2 2 0 0 0 2-2v-3M3 16v3a2 2 0 0 0 2 2h3"/>',
    "stats": '<line x1="18" y1="20" x2="18" y2="10"/><line x1="12" y1="20" x2="12" y2="4"/><line x1="6" y1="20" x2="6" y2="14"/>',
    "apply_fx": '<polyline points="20 6 9 17 4 12"/>',
    "cancel_fx": '<line x1="18" y1="6" x2="6" y2="18"/><line x1="6" y1="6" x2="18" y2="18"/>',

    # أيقونات الرسم والتدقيق والبيانات والميزات الذكية
    "draw_pen": '<path d="M12 19l7-7 3 3-7 7-3-3z"/><path d="M18 13l-1.5-7.5L2 2l3.5 14.5L13 18l5-5z"/><path d="M2 2l7.586 7.586"/>',
    "highlighter": '<path d="M9 11l-6 6v3h9l3-3"/><path d="M22 12l-4.6 4.6a2 2 0 0 1-2.8 0l-5.2-5.2a2 2 0 0 1 0-2.8L14 4"/>',
    "eraser": '<path d="M20 20H7L3 16c-.6-.6-.6-1.5 0-2.1l9.9-9.9c.6-.6 1.5-.6 2.1 0l6 6c.6.6.6 1.5 0 2.1L13 20"/>',
    "lasso": '<circle cx="12" cy="10" r="6" stroke-dasharray="3 2"/><path d="M12 16v4a2 2 0 0 0 4 0"/>',
    "ink_shape": '<polygon points="12 3 21 19 3 19"/>',
    "ink_replay": '<polygon points="5 3 19 12 5 21 5 3"/>',
    "sparkline": '<polyline points="3 17 8 11 13 14 21 5"/>',
    "slicer": '<rect x="3" y="4" width="18" height="16" rx="2"/><line x1="3" y1="10" x2="21" y2="10"/><line x1="7" y1="15" x2="17" y2="15"/>',
    "pivot": '<rect x="3" y="3" width="18" height="18" rx="2"/><path d="M3 9h18"/><path d="M9 3v18"/><polyline points="14 14 17 17 14 20"/>',
    "shapes": '<rect x="3" y="3" width="9" height="9" rx="1"/><circle cx="16.5" cy="16.5" r="4.5"/>',
    "textbox": '<rect x="3" y="5" width="18" height="14" rx="2"/><line x1="7" y1="9" x2="17" y2="9"/><line x1="12" y1="9" x2="12" y2="15"/>',
    "trace_prec": '<circle cx="6" cy="12" r="2"/><line x1="8" y1="12" x2="18" y2="12"/><polyline points="14 8 18 12 14 16"/>',
    "trace_dep": '<circle cx="18" cy="12" r="2"/><line x1="16" y1="12" x2="6" y2="12"/><polyline points="10 8 6 12 10 16"/>',
    "remove_arrows": '<line x1="4" y1="12" x2="20" y2="12"/><line x1="6" y1="6" x2="18" y2="18"/>',
    "eval_fx": '<circle cx="11" cy="11" r="7"/><path d="M9 11l2 2 4-4"/><line x1="21" y1="21" x2="16.65" y2="16.65"/>',
    "watch_win": '<rect x="2" y="4" width="20" height="16" rx="2"/><circle cx="12" cy="12" r="3"/>',
    "calc_now": '<rect x="4" y="2" width="16" height="20" rx="2"/><line x1="8" y1="6" x2="16" y2="6"/><line x1="8" y1="12" x2="16" y2="12"/><line x1="8" y1="16" x2="16" y2="16"/>',
    "flash_fill": '<polygon points="13 2 3 14 12 14 11 22 21 10 12 10 13 2"/>',
    "goal_seek": '<circle cx="12" cy="12" r="9"/><circle cx="12" cy="12" r="4"/><circle cx="12" cy="12" r="1"/>',
    "group_rows": '<line x1="5" y1="4" x2="5" y2="20"/><rect x="9" y="6" width="12" height="5" rx="1"/><rect x="9" y="13" width="12" height="5" rx="1"/>',
    "ungroup_rows": '<line x1="5" y1="6" x2="5" y2="18" stroke-dasharray="2 2"/><rect x="9" y="5" width="12" height="6" rx="1"/><rect x="9" y="13" width="12" height="6" rx="1"/>',
    "subtotal": '<line x1="4" y1="7" x2="20" y2="7"/><line x1="4" y1="12" x2="20" y2="12"/><line x1="4" y1="17" x2="20" y2="17" stroke-width="3"/>',
    "spell_check": '<path d="M5 17L9 5l4 12"/><line x1="6.5" y1="13" x2="11.5" y2="13"/><polyline points="14 16 17 19 22 13"/>',
    "translate": '<path d="M5 8l6 6"/><path d="M4 14l6-6 2-3"/><path d="M2 5h12"/><path d="M12 19l4-9 4 9"/><line x1="13.5" y1="16" x2="18.5" y2="16"/>',
    "macro_rec": '<circle cx="12" cy="12" r="7"/><circle cx="12" cy="12" r="3" fill="currentColor"/>',
    "macro_view": '<polyline points="16 18 22 12 16 6"/><polyline points="8 6 2 12 8 18"/>',
    "split_win": '<rect x="3" y="3" width="18" height="18" rx="2"/><line x1="12" y1="3" x2="12" y2="21"/><line x1="3" y1="12" x2="21" y2="12"/>',
    "view_normal": '<rect x="3" y="3" width="18" height="18" rx="2"/><line x1="3" y1="9" x2="21" y2="9"/><line x1="9" y1="3" x2="9" y2="21"/>',
    "view_page": '<path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><line x1="8" y1="13" x2="16" y2="13"/>',
    "view_break": '<rect x="3" y="3" width="18" height="18" rx="2" stroke-dasharray="3 2"/><line x1="12" y1="3" x2="12" y2="21" stroke-dasharray="3 2"/>',
    "ai_sparkle": '<path d="M12 2l2.4 7.6L22 12l-7.6 2.4L12 22l-2.4-7.6L2 12l7.6-2.4z"/>',
    "share": '<circle cx="18" cy="5" r="3"/><circle cx="6" cy="12" r="3"/><circle cx="18" cy="19" r="3"/><line x1="8.59" y1="13.51" x2="15.42" y2="17.49"/><line x1="15.41" y1="6.51" x2="8.59" y2="10.49"/>',
    "unit_swap": '<polyline points="17 1 21 5 17 9"/><path d="M3 11V9a4 4 0 0 1 4-4h14"/><polyline points="7 23 3 19 7 15"/><path d="M21 13v2a4 4 0 0 1-4 4H3"/>',
    "radar": '<circle cx="12" cy="12" r="9"/><circle cx="12" cy="12" r="5"/><circle cx="12" cy="12" r="1.5"/>',
    "pin": '<path d="M12 17v5"/><path d="M9 10.76a2 2 0 0 1-1.11 1.79l-1.78.9A2 2 0 0 0 5 15.24V16h14v-.76a2 2 0 0 0-1.11-1.79l-1.78-.9A2 2 0 0 1 15 10.76V6a1 1 0 0 1 1-1h1V3H7v2h1a1 1 0 0 1 1 1z"/>',
    "focus_tunnel": '<polygon points="3 7 12 3 21 7 17 21 7 21"/>',
    "trash": '<polyline points="3 6 5 6 21 6"/><path d="M19 6l-1 14a2 2 0 0 1-2 2H8a2 2 0 0 1-2-2L5 6"/><path d="M10 11v6"/><path d="M14 11v6"/>',
    "stamp": '<circle cx="12" cy="12" r="9"/><polyline points="12 7 12 12 15 14"/>',
    "audio": '<polygon points="11 5 6 9 2 9 2 15 6 15 11 19 11 5"/><path d="M15.54 8.46a5 5 0 0 1 0 7.07"/><path d="M19.07 4.93a10 10 0 0 1 0 14.14"/>',
    "minimap": '<rect x="3" y="3" width="18" height="18" rx="2"/><rect x="6" y="6" width="5" height="5"/><rect x="13" y="11" width="5" height="7"/>',
    "flow_arrow": '<polyline points="9 10 4 15 9 20"/><path d="M20 4v7a4 4 0 0 1-4 4H4"/>',
    "layers": '<polygon points="12 2 2 7 12 12 22 7 12 2"/><polyline points="2 17 12 22 22 17"/><polyline points="2 12 12 17 22 12"/>',

    # الأيقونات الجديدة لاستكمال كافة مواصفات وثيقة UI/UX
    "nav_first": '<line x1="6" y1="6" x2="6" y2="18"/><polyline points="17 6 11 12 17 18"/>',
    "nav_prev": '<polyline points="15 6 9 12 15 18"/>',
    "nav_next": '<polyline points="9 6 15 12 9 18"/>',
    "nav_last": '<line x1="18" y1="6" x2="18" y2="18"/><polyline points="7 6 13 12 7 18"/>',
    "screenshot": '<path d="M23 19a2 2 0 0 1-2 2H3a2 2 0 0 1-2-2V8a2 2 0 0 1 2-2h4l2-3h6l2 3h4a2 2 0 0 1 2 2z"/><circle cx="12" cy="13" r="4"/>',
    "icons_3d": '<path d="M12 2l8 4.5v9L12 20l-8-4.5v-9L12 2z"/><polyline points="12 11 20 6.5"/><line x1="12" y1="11" x2="12" y2="20"/><polyline points="12 11 4 6.5"/>',
    "smartart": '<rect x="9" y="3" width="6" height="4" rx="1"/><rect x="3" y="15" width="6" height="4" rx="1"/><rect x="15" y="15" width="6" height="4" rx="1"/><path d="M12 7v4"/><path d="M6 15v-4h12v4"/>',
    "addin": '<path d="M19 11h-2V7a2 2 0 0 0-2-2h-4V3a2 2 0 0 0-4 0v2H5a2 2 0 0 0-2 2v4h2a2 2 0 0 1 0 4H3v4a2 2 0 0 0 2 2h4v-2a2 2 0 0 1 4 0v2h4a2 2 0 0 0 2-2v-4h2a2 2 0 0 0 0-4z"/>',
    "timeline": '<rect x="3" y="5" width="18" height="14" rx="2"/><line x1="6" y1="12" x2="18" y2="12"/><circle cx="9" cy="12" r="2"/><circle cx="15" cy="12" r="2"/>',
    "header_footer": '<rect x="4" y="3" width="16" height="18" rx="2"/><line x1="7" y1="7" x2="17" y2="7"/><line x1="7" y1="17" x2="17" y2="17"/>',
    "symbol": '<path d="M6 19h4l-2-4a6 6 0 1 1 8 0l-2 4h4"/>',
    "theme_palette": '<circle cx="12" cy="12" r="9"/><circle cx="9" cy="9" r="1.5"/><circle cx="15" cy="9" r="1.5"/><circle cx="8" cy="14" r="1.5"/><circle cx="15" cy="15" r="2"/>',
    "margins": '<rect x="3" y="3" width="18" height="18" rx="2"/><rect x="7" y="7" width="10" height="10" stroke-dasharray="2 2"/>',
    "page_break": '<path d="M4 7V4h16v3"/><path d="M4 17v3h16v-3"/><line x1="3" y1="12" x2="21" y2="12" stroke-dasharray="3 2"/>',
    "print_titles": '<rect x="3" y="3" width="18" height="18" rx="2"/><rect x="3" y="3" width="18" height="5"/><line x1="8" y1="13" x2="16" y2="13"/>',
    "scale_fit": '<polyline points="4 9 4 4 9 4"/><polyline points="20 15 20 20 15 20"/><line x1="4" y1="4" x2="10" y2="10"/><line x1="20" y1="20" x2="14" y2="14"/>',
    "web_data": '<circle cx="12" cy="12" r="9"/><line x1="3" y1="12" x2="21" y2="12"/><path d="M12 3a14 14 0 0 1 0 18"/><path d="M12 3a14 14 0 0 0 0 18"/>',
    "refresh_all": '<polyline points="23 4 23 10 17 10"/><polyline points="1 20 1 14 7 14"/><path d="M3.51 9a9 9 0 0 1 14.85-3.36L23 10"/><path d="M20.49 15a9 9 0 0 1-14.85 3.36L1 14"/>',
    "forecast": '<polyline points="3 17 9 12 13 14 17 8"/><polyline points="17 8 21 5" stroke-dasharray="2 2"/><circle cx="21" cy="5" r="1.5"/>',
    "consolidate": '<rect x="3" y="4" width="6" height="6" rx="1"/><rect x="3" y="14" width="6" height="6" rx="1"/><rect x="15" y="9" width="6" height="6" rx="1"/><path d="M9 7h3v10H9"/><line x1="12" y1="12" x2="15" y2="12"/>',
    "relations": '<rect x="3" y="4" width="7" height="6" rx="1"/><rect x="14" y="14" width="7" height="6" rx="1"/><path d="M10 7h4v10"/>',
    "thesaurus": '<path d="M4 19.5A2.5 2.5 0 0 1 6.5 17H20"/><path d="M6.5 2H20v20H6.5A2.5 2.5 0 0 1 4 19.5v-15A2.5 2.5 0 0 1 6.5 2z"/><line x1="9" y1="8" x2="16" y2="8"/><line x1="9" y1="12" x2="14" y2="12"/>',
    "accessibility": '<circle cx="12" cy="5" r="2"/><path d="M5 9h14"/><path d="M12 9v6"/><path d="M9 21l3-6 3 6"/>',
    "protect_book": '<rect x="4" y="3" width="16" height="18" rx="2"/><rect x="8" y="11" width="8" height="6" rx="1"/><path d="M10 11V9a2 2 0 0 1 4 0v2"/>',
    "ruler": '<rect x="3" y="7" width="18" height="10" rx="1"/><line x1="7" y1="7" x2="7" y2="11"/><line x1="11" y1="7" x2="11" y2="13"/><line x1="15" y1="7" x2="15" y2="11"/><line x1="19" y1="7" x2="19" y2="12"/>',
    "zoom_selection": '<rect x="4" y="4" width="10" height="10" rx="1"/><circle cx="16" cy="16" r="5"/><line x1="16" y1="14" x2="16" y2="18"/><line x1="14" y1="16" x2="18" y2="16"/>',
    "new_window": '<rect x="3" y="5" width="14" height="14" rx="2"/><path d="M9 3h10a2 2 0 0 1 2 2v10"/>',
    "arrange_win": '<rect x="3" y="3" width="8" height="8" rx="1"/><rect x="13" y="3" width="8" height="8" rx="1"/><rect x="3" y="13" width="8" height="8" rx="1"/><rect x="13" y="13" width="8" height="8" rx="1"/>',
    "side_by_side": '<rect x="3" y="4" width="8" height="16" rx="1"/><rect x="13" y="4" width="8" height="16" rx="1"/>',
    "group_shapes": '<rect x="4" y="4" width="7" height="7" rx="1"/><rect x="13" y="13" width="7" height="7" rx="1"/><rect x="2" y="2" width="20" height="20" rx="2" stroke-dasharray="3 2"/>',
    "calc_sheet": '<rect x="4" y="2" width="16" height="20" rx="2"/><polyline points="9 13 11 15 15 11"/><line x1="8" y1="6" x2="16" y2="6"/>',
}


def ensure_icons_created(stroke_color: str = "#107C41") -> None:
    global _CURRENT_STROKE_COLOR
    clean_color = _sanitize_stroke_color(stroke_color, "#107C41")
    if _CURRENT_STROKE_COLOR != clean_color:
        _CURRENT_STROKE_COLOR = clean_color
        _ICON_CACHE.clear()


def _render_svg_file(path: str, stroke: str | None = None) -> QIcon:
    if not HAS_QTSVG or not os.path.exists(path):
        return QIcon(path) if os.path.exists(path) else QIcon()
    try:
        with open(path, "r", encoding="utf-8") as f:
            svg_text = f.read()
        if stroke:
            svg_text = svg_text.replace("currentColor", stroke)
        renderer = QSvgRenderer(QByteArray(svg_text.encode("utf-8")))
        if renderer.isValid():
            pixmap = QPixmap(QSize(24, 24))
            pixmap.fill(Qt.GlobalColor.transparent)
            painter = QPainter(pixmap)
            renderer.render(painter)
            painter.end()
            return QIcon(pixmap)
    except OSError:
        pass
    return QIcon(path)


def _tint_pixmap(pix: QPixmap, color_hex: str) -> QPixmap:
    tinted = QPixmap(pix.size())
    tinted.fill(Qt.GlobalColor.transparent)
    painter = QPainter(tinted)
    painter.drawPixmap(0, 0, pix)
    painter.setCompositionMode(QPainter.CompositionMode.CompositionMode_SourceIn)
    painter.fillRect(tinted.rect(), QColor(color_hex))
    painter.end()
    return tinted


def get_icon(name: str, custom_key: str | None = None, color_override: str | None = None) -> QIcon:
    stroke = _sanitize_stroke_color(color_override, _CURRENT_STROKE_COLOR)

    if custom_key:
        custom_path = load_custom_icons_map().get(custom_key)
        if custom_path and os.path.exists(custom_path):
            tint_key = color_override or ""
            c_key = (custom_key, custom_path, tint_key)
            cached_c = _CUSTOM_ICON_CACHE.get(c_key)
            if cached_c is not None:
                return cached_c
            if custom_path.lower().endswith(".svg"):
                icon = _render_svg_file(custom_path, stroke if color_override else None)
                if not icon.isNull():
                    _CUSTOM_ICON_CACHE[c_key] = icon
                    return icon
            pix = QPixmap(custom_path)
            if not pix.isNull():
                scaled = pix.scaled(28, 28, Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation)
                if color_override:
                    scaled = _tint_pixmap(scaled, stroke)
                icon = QIcon(scaled)
                _CUSTOM_ICON_CACHE[c_key] = icon
                return icon

    if not name:
        return QIcon()

    cache_key = (name, stroke)
    cached = _ICON_CACHE.get(cache_key)
    if cached is not None:
        return cached

    body = _SVG_PATHS.get(name)
    if body and HAS_QTSVG:
        svg_content = (
            f'<svg xmlns="http://www.w3.org/2000/svg" width="24" height="24" '
            f'viewBox="0 0 24 24" fill="none" stroke="{stroke}" '
            f'stroke-width="2" stroke-linecap="round" stroke-linejoin="round">'
            f'{body}</svg>'
        )
        renderer = QSvgRenderer(QByteArray(svg_content.encode("utf-8")))
        if renderer.isValid():
            pixmap = QPixmap(QSize(24, 24))
            pixmap.fill(Qt.GlobalColor.transparent)
            painter = QPainter(pixmap)
            renderer.render(painter)
            painter.end()
            icon = QIcon(pixmap)
            _ICON_CACHE[cache_key] = icon
            return icon

    path = os.path.join(ICONS_DIR, f"{name}.svg")
    if os.path.exists(path):
        icon = _render_svg_file(path, stroke)
        if not icon.isNull():
            _ICON_CACHE[cache_key] = icon
        return icon
    return QIcon()


# ==============================================================================
# القسم 2: تنسيق النوافذ والمحرر والجدول (هوية Excel القياسية + ليلي ونهاري)
# ==============================================================================

def get_dialog_stylesheet(theme_name: str = "pearl_day") -> str:
    if theme_name == "pearl_day":
        return """
        QDialog, QColorDialog { background-color: #FFFFFF; color: #1E293B; font-size: 12px; }
        QLabel, QRadioButton, QCheckBox { color: #1E293B; background: transparent; border: none; }
        QFrame.SectionBox {
            background-color: #F8FAFC; border: 1px solid #D1D5DB; border-radius: 8px;
        }
        QLineEdit, QSpinBox, QComboBox, QTextEdit, QListWidget {
            background-color: #FFFFFF; color: #0F172A;
            border: 1px solid #107C41; border-radius: 6px; padding: 5px 8px;
        }
        QComboBox QAbstractItemView {
            background-color: #FFFFFF; color: #0F172A;
            selection-background-color: #107C41; selection-color: #FFFFFF;
            border: 1px solid #107C41; outline: none;
        }
        QPushButton {
            background-color: #107C41; color: #FFFFFF;
            border: 1px solid #0B5D30; border-radius: 6px; padding: 6px 12px; font-weight: bold;
        }
        QPushButton:hover { background-color: #0D6B38; }
        QPushButton:disabled { background-color: #E2E8F0; color: #94A3B8; border-color: #CBD5E1; }
        QPushButton.DangerBtn { background-color: #DC2626; color: #FFFFFF; border: 1px solid #991B1B; }
        QPushButton.DangerBtn:hover { background-color: #B91C1C; }
        QScrollArea { background-color: #F8FAFC; border: 1px solid #CBD5E1; border-radius: 8px; }
        """

    return """
    QDialog, QColorDialog { background-color: #101A18; color: #FFFFFF; font-size: 12px; }
    QLabel, QRadioButton, QCheckBox { color: #FFFFFF; background: transparent; border: none; }
    QFrame.SectionBox {
        background-color: #162622; border: 1px solid rgba(229, 193, 88, 0.35); border-radius: 8px;
    }
    QLineEdit, QSpinBox, QComboBox, QTextEdit, QListWidget {
        background-color: #0B1412; color: #FFFFFF;
        border: 1px solid #22C55E; border-radius: 6px; padding: 5px 8px;
    }
    QComboBox QAbstractItemView {
        background-color: #13221E; color: #FFFFFF;
        selection-background-color: #107C41; selection-color: #FFFFFF;
        border: 1px solid #22C55E; outline: none;
    }
    QPushButton {
        background-color: #107C41; color: #FFFFFF;
        border: 1px solid #22C55E; border-radius: 6px; padding: 6px 12px; font-weight: bold;
    }
    QPushButton:hover { background-color: #059669; }
    QPushButton:disabled { background-color: #1F2937; color: #64748B; border-color: #374151; }
    QPushButton.DangerBtn { background-color: #991B1B; color: #FFFFFF; border: 1px solid #F87171; }
    QPushButton.DangerBtn:hover { background-color: #B91C1C; }
    QScrollArea { background-color: #131F1C; border: 1px solid rgba(229, 193, 88, 0.25); border-radius: 8px; }
    """


def build_editor_stylesheet(theme_name: str, office_theme: dict[str, str] | None = None) -> str:
    """التنسيق القياسي الاحترافي (Title Bar #107c41 + Ribbon مقسّم بـ #d1d5db + حالات معطلة)."""
    ot = office_theme or get_active_office_theme()
    primary = ot.get("primary", "#107C41")
    primary_dark = ot.get("primary_dark", "#0B5D30")
    accent = ot.get("accent", "#22C55E")
    soft = ot.get("soft", "#E5F3EC")

    if theme_name == "pearl_day":
        ensure_icons_created("#1E293B")
        return f"""
        QMainWindow, QWidget#WorkspaceRoot {{
            background-color: #F3F4F6;
            color: #1E293B;
        }}
        QFrame#ExcelTitleBar {{
            background-color: {primary};
            border: none;
            color: #FFFFFF;
        }}
        QPushButton.TitleBarBtn {{
            background-color: transparent;
            color: #FFFFFF;
            border: 1px solid transparent;
            border-radius: 4px;
            padding: 3px 7px;
            font-weight: bold;
            font-size: 11px;
        }}
        QPushButton.TitleBarBtn:hover {{ background-color: rgba(255, 255, 255, 0.16); }}
        QPushButton.TitleBarBtn:checked {{ background-color: rgba(255, 255, 255, 0.25); border-color: rgba(255,255,255,0.45); }}
        QPushButton.TitleBarBtn:disabled {{ color: rgba(255, 255, 255, 0.42); }}
        QPushButton.TitleCloseBtn:hover {{ background-color: #DC2626; }}
        QLineEdit#GlobalSearchBox {{
            background-color: rgba(255, 255, 255, 0.18);
            color: #FFFFFF;
            border: 1px solid rgba(255, 255, 255, 0.32);
            border-radius: 5px;
            padding: 3px 10px;
            font-size: 11px;
        }}
        QLineEdit#GlobalSearchBox:focus {{
            background-color: #FFFFFF;
            color: #0F172A;
        }}
        QLabel#TitleDocBadge {{ color: #FFFFFF; font-weight: bold; font-size: 12px; }}
        QLabel#TitleUserBadge {{ color: #DCFCE7; font-size: 11px; font-weight: bold; }}

        QFrame#RightEmeraldDock {{
            background-color: #F8FAFC;
            border-left: 1px solid #D1D5DB;
            border-right: 1px solid #D1D5DB;
        }}
        QFrame#TopBlendedBar {{
            background-color: #FFFFFF;
            border-bottom: 1px solid #D1D5DB;
        }}
        QFrame#FormulaContainer {{
            background-color: #FFFFFF;
            border-bottom: 1px solid #D1D5DB;
        }}
        QScrollArea#RibbonScrollArea, QWidget#RibbonScrollContent {{
            background-color: #FAFAFA;
            border: none;
        }}
        QFrame#RibbonGroupBox {{
            background-color: transparent;
            border: none;
        }}
        QFrame#RibbonGroupDivider {{
            background-color: #D1D5DB;
            max-width: 1px;
            min-width: 1px;
            margin: 4px 3px;
        }}
        QLabel.RibbonGroupLabel {{
            color: #6B7280;
            font-size: 10px;
            background: transparent;
            border: none;
            padding-top: 1px;
        }}
        QFrame#SheetCard {{
            background-color: #FFFFFF;
            border: none;
        }}
        QSplitter::handle {{
            background-color: #D1D5DB;
            width: 4px;
        }}
        QSplitter::handle:hover {{ background-color: {primary}; }}
        QTabWidget::pane {{ border: none; background: #FFFFFF; }}
        QTabBar::tab {{
            background: #EAECEF; color: #374151; padding: 5px 14px;
            margin-left: 2px; border-top: 1px solid #D1D5DB; font-weight: bold; font-size: 11px;
        }}
        QTabBar::tab:selected {{ background: #FFFFFF; color: {primary}; border-bottom: 2.5px solid {primary}; }}
        QPushButton#FileTabBtn {{
            background-color: {primary}; color: #FFFFFF;
            border: none; border-radius: 4px;
            padding: 4px 14px; font-weight: bold; font-size: 11px;
        }}
        QPushButton#FileTabBtn:hover {{ background-color: {primary_dark}; }}
        QToolButton, QPushButton.RibbonBtn {{
            background-color: transparent;
            color: #1F2937; border: 1px solid transparent;
            border-radius: 4px; padding: 3px 6px; font-weight: 600; font-size: 11px;
        }}
        QToolButton:hover, QPushButton.RibbonBtn:hover {{
            background-color: {soft}; border: 1px solid {accent}; color: {primary_dark};
        }}
        QPushButton.RibbonBtn:checked {{
            background-color: {soft}; color: {primary}; border: 1px solid {primary};
        }}
        QPushButton.RibbonBtn:disabled {{
            color: #9CA3AF; background-color: transparent; border-color: transparent;
        }}
        QPushButton.TabPill {{
            background-color: transparent; color: #374151; border: none;
            border-bottom: 2.5px solid transparent;
            padding: 5px 10px; font-weight: bold; font-size: 11px;
        }}
        QPushButton.TabPill:hover {{ background-color: #F3F4F6; color: {primary}; }}
        QPushButton.TabPill[active="true"] {{
            color: {primary}; border-bottom: 2.5px solid {primary}; background-color: #FAFAFA;
        }}
        QLineEdit, QComboBox, QSpinBox {{
            background-color: #FFFFFF; color: #0F172A;
            border: 1px solid #D1D5DB; border-radius: 4px; padding: 3px 6px;
        }}
        QLineEdit:focus, QComboBox:focus {{ border: 1px solid {primary}; }}
        QComboBox QAbstractItemView {{
            background-color: #FFFFFF; color: #0F172A;
            selection-background-color: {primary}; selection-color: #FFFFFF;
            border: 1px solid {primary}; outline: none;
        }}
        QMenu {{
            background-color: #FFFFFF; color: #1E293B;
            border: 1px solid #D1D5DB; border-radius: 6px; padding: 4px;
        }}
        QMenu::item {{ padding: 6px 18px; border-radius: 4px; }}
        QMenu::item:selected {{ background-color: {soft}; color: {primary}; }}
        QLabel#CellRefLabel {{
            background-color: #FFFFFF; color: #1E293B;
            border: 1px solid #D1D5DB;
            border-radius: 4px; font-weight: bold; padding: 3px 6px;
        }}
        QPushButton.ZoomMiniBtn, QPushButton.ViewModeBtn, QPushButton.SheetNavBtn {{
            background-color: transparent; color: #374151; border: 1px solid transparent;
            border-radius: 4px; padding: 1px 6px; font-weight: bold; font-size: 11px;
        }}
        QPushButton.ZoomMiniBtn:hover, QPushButton.ViewModeBtn:hover, QPushButton.SheetNavBtn:hover {{ background-color: #E5E7EB; }}
        QPushButton.ViewModeBtn:checked {{ background-color: {soft}; color: {primary}; border-color: {primary}; }}
        QStatusBar {{
            background-color: #F3F4F6; color: #374151;
            border-top: 1px solid #D1D5DB; font-weight: 600; font-size: 11px;
        }}
        QScrollBar:horizontal, QScrollBar:vertical {{
            background: #F3F4F6; height: 9px; width: 9px;
        }}
        QScrollBar::handle:horizontal, QScrollBar::handle:vertical {{
            background: #CBD5E1; border-radius: 4px; min-width: 24px; min-height: 24px;
        }}
        QScrollBar::handle:hover {{ background: {primary}; }}
        QScrollBar::add-line, QScrollBar::sub-line {{ width: 0px; height: 0px; }}
        """

    ensure_icons_created("#E2E8F0")
    return f"""
    QMainWindow, QWidget#WorkspaceRoot {{
        background-color: #0E1113;
        color: #FFFFFF;
    }}
    QFrame#ExcelTitleBar {{
        background-color: {primary_dark};
        border-bottom: 1px solid {primary};
        color: #FFFFFF;
    }}
    QPushButton.TitleBarBtn {{
        background-color: transparent; color: #FFFFFF;
        border: 1px solid transparent; border-radius: 4px; padding: 3px 7px; font-weight: bold; font-size: 11px;
    }}
    QPushButton.TitleBarBtn:hover {{ background-color: rgba(255, 255, 255, 0.16); }}
    QPushButton.TitleBarBtn:checked {{ background-color: rgba(255, 255, 255, 0.25); border-color: #6EE7B7; }}
    QPushButton.TitleBarBtn:disabled {{ color: rgba(255, 255, 255, 0.38); }}
    QPushButton.TitleCloseBtn:hover {{ background-color: #DC2626; }}
    QLineEdit#GlobalSearchBox {{
        background-color: rgba(0, 0, 0, 0.25); color: #FFFFFF;
        border: 1px solid rgba(255, 255, 255, 0.25); border-radius: 5px; padding: 3px 10px; font-size: 11px;
    }}
    QLabel#TitleDocBadge {{ color: #FFFFFF; font-weight: bold; font-size: 12px; }}
    QLabel#TitleUserBadge {{ color: #A7F3D0; font-size: 11px; font-weight: bold; }}

    QFrame#RightEmeraldDock {{
        background: qlineargradient(x1:0, y1:0, x2:0, y2:1, stop:0 #0B3025, stop:1 #061813);
        border: 1px solid rgba(229, 193, 88, 0.28);
        border-radius: 10px;
    }}
    QFrame#TopBlendedBar, QFrame#FormulaContainer {{
        background-color: #161B1E;
        border-bottom: 1px solid #2B333A;
    }}
    QScrollArea#RibbonScrollArea, QWidget#RibbonScrollContent {{
        background-color: #1A2024; border: none;
    }}
    QFrame#RibbonGroupBox {{ background: transparent; border: none; }}
    QFrame#RibbonGroupDivider {{
        background-color: #2E373F;
        max-width: 1px; min-width: 1px; margin: 4px 3px;
    }}
    QLabel.RibbonGroupLabel {{ color: #9CA3AF; font-size: 10px; background: transparent; border: none; }}
    QFrame#SheetCard {{ background-color: #202326; border: none; }}
    QSplitter::handle {{ background-color: #2B333A; width: 4px; }}
    QSplitter::handle:hover {{ background-color: {accent}; }}
    QTabWidget::pane {{ border: none; background: transparent; }}
    QTabBar::tab {{
        background: #17191C; color: #CBD5E1; padding: 5px 14px;
        margin-left: 2px; border-top-left-radius: 4px; border-top-right-radius: 4px; font-weight: bold;
    }}
    QTabBar::tab:selected {{ background: #282C30; color: #FFFFFF; border-bottom: 2.5px solid {accent}; }}
    QPushButton#FileTabBtn {{
        background-color: {primary}; color: #FFFFFF; border: none; border-radius: 4px;
        padding: 4px 14px; font-weight: bold; font-size: 11px;
    }}
    QPushButton#FileTabBtn:hover {{ background-color: {primary_dark}; }}
    QToolButton, QPushButton.RibbonBtn {{
        background-color: transparent; color: #E2E8F0; border: 1px solid transparent;
        border-radius: 4px; padding: 3px 6px; font-weight: 600; font-size: 11px;
    }}
    QToolButton:hover, QPushButton.RibbonBtn:hover {{
        background-color: rgba(34, 197, 94, 0.16); border: 1px solid {accent}; color: #FFFFFF;
    }}
    QPushButton.RibbonBtn:checked {{
        background-color: {primary}; color: #FFFFFF; border: 1px solid {accent};
    }}
    QPushButton.RibbonBtn:disabled {{ color: #4B5563; background: transparent; border-color: transparent; }}
    QPushButton.TabPill {{
        background-color: transparent; color: #CBD5E1; border: none;
        border-bottom: 2.5px solid transparent; padding: 5px 10px; font-weight: bold; font-size: 11px;
    }}
    QPushButton.TabPill:hover {{ background-color: rgba(255, 255, 255, 0.06); }}
    QPushButton.TabPill[active="true"] {{
        color: #4ADE80; border-bottom: 2.5px solid {accent}; background-color: #1A2024;
    }}
    QLineEdit, QComboBox, QSpinBox {{
        background-color: #121518; color: #FFFFFF;
        border: 1px solid #303841; border-radius: 4px; padding: 3px 6px;
    }}
    QComboBox QAbstractItemView {{
        background-color: #141E1C; color: #FFFFFF;
        selection-background-color: {primary}; selection-color: #FFFFFF;
        border: 1px solid {accent}; outline: none;
    }}
    QMenu {{
        background-color: #141E1C; color: #FFFFFF;
        border: 1px solid {accent}; border-radius: 6px; padding: 4px;
    }}
    QMenu::item {{ padding: 6px 18px; border-radius: 4px; }}
    QMenu::item:selected {{ background-color: {primary}; color: #FFFFFF; }}
    QLabel#CellRefLabel {{
        background-color: #20252A; color: #FFFFFF;
        border: 1px solid #363E47; border-radius: 4px; font-weight: bold; padding: 3px 6px;
    }}
    QPushButton.ZoomMiniBtn, QPushButton.ViewModeBtn, QPushButton.SheetNavBtn {{
        background-color: transparent; color: #CBD5E1; border: 1px solid transparent;
        border-radius: 4px; padding: 1px 6px; font-weight: bold; font-size: 11px;
    }}
    QPushButton.ZoomMiniBtn:hover, QPushButton.ViewModeBtn:hover, QPushButton.SheetNavBtn:hover {{ background-color: #283036; }}
    QPushButton.ViewModeBtn:checked {{ background-color: {primary}; color: #FFFFFF; }}
    QStatusBar {{ background-color: #101315; color: #E2E8F0; border-top: 1px solid #2B333A; font-weight: 600; }}
    QScrollBar:horizontal, QScrollBar:vertical {{ background: #14181B; height: 9px; width: 9px; }}
    QScrollBar::handle:horizontal, QScrollBar::handle:vertical {{ background: #363E47; border-radius: 4px; min-width: 24px; min-height: 24px; }}
    QScrollBar::handle:hover {{ background: {accent}; }}
    QScrollBar::add-line, QScrollBar::sub-line {{ width: 0px; height: 0px; }}
    """


def get_excel_table_stylesheet(theme_name: str = "pearl_day") -> str:
    if theme_name == "pearl_day":
        return """
        QTableWidget, QTableView {
            background-color: transparent; color: #0F172A;
            gridline-color: #E2E8F0;
            selection-background-color: rgba(16, 124, 65, 0.12);
            selection-color: #0F172A; border: none;
        }
        QHeaderView::section {
            background-color: #F3F4F6; color: #374151;
            font-weight: bold; border: 1px solid #D1D5DB; padding: 4px;
        }
        QHeaderView::section:checked {
            background-color: #D3F0E0; color: #107C41;
            border-bottom: 2px solid #107C41;
        }
        QTableCornerButton::section { background-color: #F3F4F6; border: 1px solid #D1D5DB; }
        """

    return """
    QTableWidget, QTableView {
        background-color: transparent; color: #FFFFFF;
        gridline-color: #30363D;
        selection-background-color: rgba(34, 197, 94, 0.15);
        selection-color: #FFFFFF; border: none;
    }
    QHeaderView::section {
        background-color: #1B1E21; color: #D1D5DB;
        font-weight: bold; border: 1px solid #30363D; padding: 4px;
    }
    QHeaderView::section:checked {
        background-color: #14442A; color: #4ADE80;
        border-bottom: 2px solid #22C55E;
    }
    QTableCornerButton::section { background-color: #1B1E21; border: 1px solid #30363D; }
    """


# ==============================================================================
# القسم 3: نافذة الإعدادات
# ==============================================================================

class SettingsDialog(QDialog):
    settings_updated = Signal(dict)

    def __init__(self, parent: QWidget | None = None):
        super().__init__(parent)
        self.settings = load_app_settings()
        lang = self.settings.get("language", "ar")
        theme = self.settings.get("theme", "pearl_day")

        self.setFixedSize(480, 460)
        self._build_ui(lang, theme)

    def _build_ui(self, lang: str, theme: str) -> None:
        self.setWindowTitle(tr("settings_title", lang))
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft if is_rtl(lang) else Qt.LayoutDirection.LeftToRight)
        self.setStyleSheet(get_dialog_stylesheet(theme))

        old_layout = self.layout()
        if old_layout is not None:
            while old_layout.count():
                item = old_layout.takeAt(0)
                if item.widget():
                    item.widget().deleteLater()
            QWidget().setLayout(old_layout)

        layout = QVBoxLayout(self)
        layout.setSpacing(12)
        layout.setContentsMargins(18, 18, 18, 18)

        self.lbl_title = QLabel(tr("settings_header", lang), self)
        title_col = "#107C41" if theme == "pearl_day" else "#4ADE80"
        self.lbl_title.setStyleSheet(f"font-size: 16px; font-weight: bold; color: {title_col};")
        layout.addWidget(self.lbl_title)

        display_box = QFrame(self)
        display_box.setProperty("class", "SectionBox")
        d_layout = QVBoxLayout(display_box)
        self.lbl_sec_d = QLabel(tr("sec_display", lang), display_box)
        self.lbl_sec_d.setStyleSheet("font-weight: bold;")
        d_layout.addWidget(self.lbl_sec_d)

        self.radio_night = QRadioButton(tr("theme_night", lang), display_box)
        self.radio_day = QRadioButton(tr("theme_day", lang), display_box)
        self.theme_group = QButtonGroup(self)
        self.theme_group.addButton(self.radio_night)
        self.theme_group.addButton(self.radio_day)
        if theme == "pearl_day":
            self.radio_day.setChecked(True)
        else:
            self.radio_night.setChecked(True)
        self.radio_night.toggled.connect(self._on_live_preview)
        self.radio_day.toggled.connect(self._on_live_preview)
        d_layout.addWidget(self.radio_night)
        d_layout.addWidget(self.radio_day)
        layout.addWidget(display_box)

        lang_box = QFrame(self)
        lang_box.setProperty("class", "SectionBox")
        l_layout = QVBoxLayout(lang_box)
        self.lbl_sec_l = QLabel(tr("sec_lang", lang), lang_box)
        self.lbl_sec_l.setStyleSheet("font-weight: bold;")
        l_layout.addWidget(self.lbl_sec_l)

        self.radio_ar = QRadioButton(tr("lang_ar", lang), lang_box)
        self.radio_en = QRadioButton(tr("lang_en", lang), lang_box)
        self.lang_group = QButtonGroup(self)
        self.lang_group.addButton(self.radio_ar)
        self.lang_group.addButton(self.radio_en)
        if lang == "en":
            self.radio_en.setChecked(True)
        else:
            self.radio_ar.setChecked(True)
        self.radio_ar.toggled.connect(self._on_live_preview)
        self.radio_en.toggled.connect(self._on_live_preview)
        l_layout.addWidget(self.radio_ar)
        l_layout.addWidget(self.radio_en)
        layout.addWidget(lang_box)

        sheet_box = QFrame(self)
        sheet_box.setProperty("class", "SectionBox")
        s_layout = QVBoxLayout(sheet_box)
        self.lbl_sec_s = QLabel(tr("sec_sheet", lang), sheet_box)
        self.lbl_sec_s.setStyleSheet("font-weight: bold;")
        s_layout.addWidget(self.lbl_sec_s)

        row_font = QHBoxLayout()
        row_font.addWidget(QLabel(tr("default_font_sz", lang), sheet_box))
        self.spin_font = QSpinBox(sheet_box)
        self.spin_font.setRange(8, 28)
        self.spin_font.setValue(int(self.settings.get("default_font_size", 11)))
        row_font.addWidget(self.spin_font)
        s_layout.addLayout(row_font)

        self.chk_grid = QCheckBox(tr("show_grid_open", lang), sheet_box)
        self.chk_grid.setChecked(bool(self.settings.get("show_gridlines", True)))
        s_layout.addWidget(self.chk_grid)
        layout.addWidget(sheet_box)

        btn_row = QHBoxLayout()
        btn_row.addStretch()
        btn_save = QPushButton(tr("btn_save_apply", lang), self)
        btn_save.clicked.connect(self._save_and_close)
        btn_row.addWidget(btn_save)
        layout.addLayout(btn_row)

    def _on_live_preview(self) -> None:
        new_theme = "pearl_day" if self.radio_day.isChecked() else "royal_night"
        new_lang = "en" if self.radio_en.isChecked() else "ar"
        self.settings["default_font_size"] = self.spin_font.value()
        self.settings["show_gridlines"] = self.chk_grid.isChecked()
        self.settings["theme"] = new_theme
        self.settings["language"] = new_lang
        self._build_ui(new_lang, new_theme)

    def _save_and_close(self) -> None:
        self.settings["theme"] = "pearl_day" if self.radio_day.isChecked() else "royal_night"
        self.settings["language"] = "en" if self.radio_en.isChecked() else "ar"
        self.settings["default_font_size"] = self.spin_font.value()
        self.settings["show_gridlines"] = self.chk_grid.isChecked()
        self.settings = _sanitize_settings(self.settings)
        save_app_settings(self.settings)
        self.settings_updated.emit(self.settings)
        self.accept()
