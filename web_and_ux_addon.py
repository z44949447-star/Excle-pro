"""
web_and_ux_addon.py
ملف توافق (Compatibility Layer) خفيف بعد إعادة الهيكلة والتنظيف:
- تم دمج التجميد الحقيقي والتنقل السريع بالكامل داخل excel_sheet_widget.py.
- تم دمج البحث عبر الإنترنت (🌐) مباشرة داخل ai_worker.py و ai_chat_panel.py.
- تم تحديث عداد الدوال (57) مباشرة داخل excel_editor.py.
"""

from __future__ import annotations

import logging
import warnings
from typing import Any, Callable

logger = logging.getLogger(__name__)

_fetch_web_snippets: Callable[[str, int], str]

try:
    from ai_worker import _fetch_web_snippets as _worker_fetch_web_snippets

    _fetch_web_snippets = _worker_fetch_web_snippets
except ModuleNotFoundError as exc:
    if exc.name != "ai_worker":
        raise
    logger.warning(
        "تعذر استيراد 'ai_worker' داخل ملف التوافق web_and_ux_addon.py؛ سيتم استخدام بديل فارغ."
    )

    def _fetch_web_snippets(query: str, max_results: int = 5) -> str:
        return ""


def fetch_web_snippets(query: str, max_results: int = 5) -> str:
    """واجهة توافق عامة لجلب مقتطفات البحث عبر الإنترنت."""
    return _fetch_web_snippets(query=query, max_results=max_results)


def enable_web_and_ux_addon(editor_cls: Any) -> bool:
    """
    دالة توافق خفيفة للإبقاء على عمل الاستدعاءات القديمة دون تكرار المزايا المدمجة.
    تُرجع True عند التفعيل لأول مرة، و False إذا كانت مفعّلة مسبقًا أو كان الكائن غير صالح.
    """
    if editor_cls is None:
        logger.warning("تم تمرير قيمة None إلى enable_web_and_ux_addon.")
        return False

    warnings.warn(
        "enable_web_and_ux_addon أصبحت دالة توافق فقط؛ المزايا مدمجة مسبقًا في المحرر.",
        DeprecationWarning,
        stacklevel=2,
    )

    if getattr(editor_cls, "_web_ux_attached", False):
        return False

    editor_cls._web_ux_attached = True
    return True


__all__ = [
    "fetch_web_snippets",
    "_fetch_web_snippets",
    "enable_web_and_ux_addon",
]
