"""
ai_pro_addon.py
ملف توافق خفيف (Compatibility Shim):
تم دمج جميع ميزاته مباشرة في ai_bridge.py و ai_chat_panel.py و excel_features.py و tools_registry.py،
ويُبقي هذا الملف على واجهات الاستيراد السابقة لضمان التوافق التام دون أي تكرار.
"""

from __future__ import annotations

from ai_bridge import (
    ai_tool,
    collect_sheet_context as enhanced_collect_sheet_context,
    get_registered_tools,
    register_ai_tool,
)

try:
    from ai_chat_panel import ChatBubbleWidget as ProChatBubbleWidget
except ImportError:
    ProChatBubbleWidget = None


def enable_ai_pro_addon(editor_cls) -> None:
    """دالة توافق خفيفة (الميزات مدمجة مسبقاً في المحرر وجسر الذكاء)."""
    if editor_cls is not None and not getattr(editor_cls, "_ai_pro_addon_attached", False):
        from ai_bridge import enable_ai_assistant
        enable_ai_assistant(editor_cls)
        editor_cls._ai_pro_addon_attached = True


__all__ = [
    "ai_tool",
    "register_ai_tool",
    "get_registered_tools",
    "enhanced_collect_sheet_context",
    "ProChatBubbleWidget",
    "enable_ai_pro_addon",
]