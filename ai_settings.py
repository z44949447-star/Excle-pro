"""
ai_settings.py
مسؤول عن:
1) حفظ مفاتيح API مشفرة في خزينة النظام (keyring) لكل مزود بشكل مستقل.
2) دعم المزودين المتعددين (Gemini, OpenAI, Anthropic, Mistral, Groq, DeepSeek, OpenRouter, Custom/Local).
3) حفظ إعدادات المزود والموديل ورابط Base URL في مجلد بيانات المستخدم عبر resolve_user_file().
4) حفظ وإدارة سجل المحادثات السابقة في ai_chats_history.json (حفظ، استرجاع، حذف) مع دعم الصور المتعددة.
5) فحص قدرات المزود والمفتاح وجلب الموديلات المتاحة تلقائياً في الخلفية.
"""

import datetime
from decimal import Decimal, InvalidOperation
import json
import os
import urllib.error
import urllib.request
from urllib.parse import urlsplit
import uuid

from PySide6.QtCore import QThread, Qt, Signal
from PySide6.QtWidgets import (
    QCheckBox,
    QComboBox,
    QDialog,
    QFormLayout,
    QFrame,
    QHBoxLayout,
    QInputDialog,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMessageBox,
    QPushButton,
    QVBoxLayout,
    QWidget,
)

from i18n import is_rtl
from net_retry import HttpStatusError, is_retryable, is_transient_error, retry_call
from theme_icons import get_dialog_stylesheet, load_app_settings, resolve_user_file
from web_search_service import get_brave_key, set_brave_key

try:
    import keyring
    HAS_KEYRING = True
except ImportError:
    HAS_KEYRING = False

try:
    import requests
    HAS_REQUESTS = True
except ImportError:
    HAS_REQUESTS = False


# ==============================================================================
# القسم 1: المسارات الآمنة وثوابت المزودين والروابط والموديلات
# ==============================================================================

MODEL_CATALOG = {}


def model_price_label(model):
    """Classify only explicit usage prices, not model names or subscriptions."""
    if not isinstance(model, dict):
        return "Unknown"
    pricing = model.get("pricing")
    if not isinstance(pricing, dict):
        return "Unknown"
    values = []
    missing_core = False
    for key in ("prompt", "completion", "request", "image", "web_search", "internal_reasoning"):
        value = pricing.get(key)
        if value is None:
            missing_core = missing_core or key in ("prompt", "completion")
            continue
        try:
            number = Decimal(str(value))
        except (InvalidOperation, ValueError, TypeError):
            return "Unknown"
        if not number.is_finite() or number < 0:
            return "Unknown"
        values.append(number)
    if any(value > 0 for value in values):
        return "Paid"
    if missing_core or not values:
        return "Unknown"
    return "Free"


def model_display_name(provider, model_id, price_label=None):
    info = MODEL_CATALOG.get(provider, {}).get(model_id, {})
    label = price_label if price_label in ("Free", "Paid", "Unknown") else model_price_label(info)
    return f"{model_id}  [{label}]"


KEYRING_SERVICE = "MyExcelApp_AI_Assistant"
AI_CONFIG_FILE = resolve_user_file("ai_config.json")
AI_CHATS_FILE = resolve_user_file("ai_chats_history.json")

PROVIDERS = [
    ("gemini", "Google Gemini"),
    ("openai", "OpenAI"),
    ("anthropic", "Anthropic (Claude)"),
    ("mistral", "Mistral AI"),
    ("groq", "Groq"),
    ("deepseek", "DeepSeek"),
    ("openrouter", "OpenRouter"),
    ("custom", "Custom / Local (LM Studio / Ollama)"),
]

PROVIDER_BASE_URLS = {
    "openai": "https://api.openai.com/v1",
    "mistral": "https://api.mistral.ai/v1",
    "groq": "https://api.groq.com/openai/v1",
    "deepseek": "https://api.deepseek.com/v1",
    "openrouter": "https://openrouter.ai/api/v1",
}

DEFAULT_MODELS = {
    "gemini": [
        "gemini-2.5-flash",
        "gemini-2.5-pro",
        "gemini-2.5-flash-lite",
        "gemini-3-flash-preview",
        "gemini-3.1-pro-preview",
    ],
    "openai": [
        "gpt-4o",
        "gpt-4o-mini",
        "gpt-4.1",
        "o3-mini",
    ],
    "anthropic": [
        "claude-sonnet-4-20250514",
        "claude-3-7-sonnet-latest",
        "claude-3-5-haiku-latest",
    ],
    "mistral": [
        "mistral-large-latest",
        "mistral-medium-latest",
        "mistral-small-latest",
        "pixtral-large-latest",
        "codestral-latest",
    ],
    "groq": [
        "llama-3.3-70b-versatile",
        "meta-llama/llama-4-scout-17b-16e-instruct",
        "qwen/qwen3-32b",
    ],
    "deepseek": [
        "deepseek-chat",
        "deepseek-reasoner",
    ],
    "openrouter": [
        "google/gemini-2.5-flash",
        "openai/gpt-4o",
        "anthropic/claude-sonnet-4",
    ],
    "custom": [
        "local-model",
        "qwen2.5-7b-instruct",
        "llama-3.1-8b-instruct",
    ],
}

KEY_PREFIX_HINTS = {
    "gemini": "AIza...",
    "openai": "sk-...",
    "anthropic": "sk-ant-...",
    "mistral": "mstrl_...",
    "groq": "gsk_...",
    "deepseek": "sk-...",
    "openrouter": "sk-or-...",
    "custom": "اختياري للخوادم المحلية",
}

DEFAULT_AI_CONFIG = {
    "provider": "gemini",
    "models": {p: ms[0] for p, ms in DEFAULT_MODELS.items()},
    "custom_base_url": "http://localhost:1234/v1",
    "custom_vision_enabled": False,
    "thinking_mode": "normal",
    "execution_mode": "ai_and_tools",
    "model_price_overrides": {},
}


def _safe_load_json(path: str, default):
    if not os.path.exists(path):
        return default
    try:
        with open(path, "r", encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError, TypeError):
        return default


def _safe_save_json(path: str, data) -> bool:
    tmp = path + ".tmp"
    try:
        os.makedirs(os.path.dirname(path), exist_ok=True)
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


def _is_valid_http_url(url: str) -> bool:
    """تحقق صارم من رابط http/https: بروتوكول، مضيف، ولا مسافات أو بيانات دخول."""
    if not isinstance(url, str):
        return False
    raw = url.strip()
    if not raw or len(raw) > 2048 or any(ord(c) <= 32 or ord(c) == 127 for c in raw):
        return False
    try:
        parts = urlsplit(raw)
        if parts.scheme.lower() not in ("http", "https"):
            return False
        if not parts.hostname or parts.username is not None or parts.password is not None:
            return False
        _ = parts.port  # يرفع ValueError إذا كان المنفذ غير صالح
        return True
    except ValueError:
        return False


def validate_api_key(provider_id: str, api_key: str) -> tuple[bool, str]:
    """تحقق من مفتاح API قبل الحفظ: طول معقول، بلا مسافات داخلية، وبادئة تطابق المزود."""
    key = (api_key or "").strip()
    if not key:
        return True, ""
    if len(key) > 512:
        return False, "مفتاح API طويل جداً (الحد 512 حرفاً)."
    if any(ord(c) <= 32 or ord(c) == 127 for c in key):
        return False, "مفتاح API يحتوي مسافات أو رموزاً غير صالحة."
    if provider_id != "custom":
        guessed = guess_provider_from_key(key)
        if guessed and guessed != provider_id:
            p_name = next((lbl for pid, lbl in PROVIDERS if pid == guessed), guessed)
            return False, (
                f"هذا المفتاح يخص ({p_name}) وليس مزوداً آخر. اختر المزود الصحيح من القائمة أولاً."
            )
    return True, ""


def validate_model_id(model_id: str) -> tuple[bool, str]:
    """تحقق من معرّف النموذج: غير فارغ، بلا مسافات أو رموز تحكم، وضمن الحد."""
    mid = (model_id or "").strip()
    if not mid:
        return False, "يرجى كتابة اسم الموديل."
    if len(mid) > 200:
        return False, "اسم الموديل طويل جداً (الحد 200 حرف)."
    if any(ord(c) <= 32 or ord(c) == 127 for c in mid):
        return False, "اسم الموديل لا يجب أن يحتوي مسافات أو رموز تحكم."
    return True, ""


def guess_provider_from_key(api_key: str) -> str | None:
    """تمييز نوع المزود من بادئة مفتاح API لمنع إدخال المفتاح في المكان الخطأ."""
    k = (api_key or "").strip()
    if not k:
        return None
    if k.startswith("AIza"):
        return "gemini"
    if k.startswith("mstrl_"):
        return "mistral"
    if k.startswith("sk-ant-"):
        return "anthropic"
    if k.startswith("gsk_"):
        return "groq"
    if k.startswith("sk-or-"):
        return "openrouter"
    if k.startswith("sk-proj-"):
        return "openai"
    return None


def get_provider_base_url(provider_id: str, custom_base_url: str = "") -> str:
    """إرجاع رابط الـ API المناسب للمزود المختار."""
    if provider_id in PROVIDER_BASE_URLS:
        return PROVIDER_BASE_URLS[provider_id]
    if provider_id == "custom":
        cleaned = (custom_base_url or "").strip()
        return cleaned if _is_valid_http_url(cleaned) else DEFAULT_AI_CONFIG["custom_base_url"]
    return ""


# ==============================================================================
# القسم 2: إعدادات الذكاء الاصطناعي ومفاتيح keyring
# ==============================================================================

def load_ai_config() -> dict:
    cfg = {
        "provider": DEFAULT_AI_CONFIG["provider"],
        "models": dict(DEFAULT_AI_CONFIG["models"]),
        "custom_base_url": DEFAULT_AI_CONFIG["custom_base_url"],
        "custom_vision_enabled": False,
        "thinking_mode": "normal",
        "execution_mode": "ai_and_tools",
        "model_price_overrides": {},
    }
    data = _safe_load_json(AI_CONFIG_FILE, {})
    if isinstance(data, dict):
        if data.get("provider") in DEFAULT_MODELS:
            cfg["provider"] = data["provider"]
        if isinstance(data.get("models"), dict):
            for k, v in data["models"].items():
                if isinstance(v, str) and v.strip():
                    cfg["models"][k] = v.strip()

        overrides = data.get("model_price_overrides")
        if isinstance(overrides, dict):
            for provider, entries in overrides.items():
                if isinstance(provider, str) and isinstance(entries, dict):
                    cfg["model_price_overrides"][provider] = {
                        mid: tier for mid, tier in entries.items()
                        if isinstance(mid, str) and mid.strip() and tier in ("Free", "Paid")
                    }

        raw_url = data.get("custom_base_url")
        if isinstance(raw_url, str) and _is_valid_http_url(raw_url):
            cfg["custom_base_url"] = raw_url.strip()

        cfg["custom_vision_enabled"] = bool(data.get("custom_vision_enabled", False))
        if data.get("thinking_mode") in ("normal", "thinking"):
            cfg["thinking_mode"] = data["thinking_mode"]
        if data.get("execution_mode") in ("ai_only", "ai_and_tools", "tools_only"):
            cfg["execution_mode"] = data["execution_mode"]
    return cfg


def save_ai_config(cfg: dict) -> bool:
    return _safe_save_json(AI_CONFIG_FILE, cfg)


def get_api_key(provider_id: str) -> str:
    if not HAS_KEYRING:
        return ""
    try:
        val = keyring.get_password(KEYRING_SERVICE, f"api_key_{provider_id}")
        return val.strip() if val else ""
    except Exception:
        return ""


def set_api_key(provider_id: str, api_key: str) -> tuple[bool, str]:
    if not HAS_KEYRING:
        return False, "مكتبة keyring غير مثبتة (شغّل: pip install keyring)."
    try:
        account = f"api_key_{provider_id}"
        cleaned = api_key.strip()
        if cleaned:
            keyring.set_password(KEYRING_SERVICE, account, cleaned)
        else:
            try:
                keyring.delete_password(KEYRING_SERVICE, account)
            except Exception:
                pass
        return True, ""
    except Exception as e:
        return False, str(e)


# ==============================================================================
# القسم 3: إدارة سجل المحادثات السابقة (حفظ، تحميل، حذف)
# ==============================================================================

def load_all_chats() -> list[dict]:
    data = _safe_load_json(AI_CHATS_FILE, [])
    return data if isinstance(data, list) else []


def save_chat_session(chat_id: str | None, messages: list[dict]) -> str:
    if not messages:
        return chat_id or ""
    chats = load_all_chats()
    cid = chat_id or uuid.uuid4().hex[:10]

    first_user = next((m.get("content", "") for m in messages if m.get("role") == "user"), "")
    title = (first_user.replace("\n", " ").strip()[:42] or "محادثة جديدة")
    now_str = datetime.datetime.now().strftime("%Y-%m-%d %H:%M")

    clean_msgs = []
    for m in messages:
        raw_imgs = m.get("image_paths")
        img_paths = [p for p in raw_imgs if isinstance(p, str) and p] if isinstance(raw_imgs, list) else []
        primary_img = m.get("image_path", "") or (img_paths[0] if img_paths else "")
        if primary_img and primary_img not in img_paths:
            img_paths.insert(0, primary_img)

        clean_msgs.append({
            "role": m.get("role", "user"),
            "content": m.get("content", ""),
            "image_path": primary_img,
            "image_paths": img_paths,
        })

    new_entry = {"id": cid, "title": title, "updated_at": now_str, "messages": clean_msgs}
    chats = [c for c in chats if c.get("id") != cid]
    chats.insert(0, new_entry)
    _safe_save_json(AI_CHATS_FILE, chats[:50])
    return cid


def delete_chat_session(chat_id: str) -> None:
    chats = [c for c in load_all_chats() if c.get("id") != chat_id]
    _safe_save_json(AI_CHATS_FILE, chats)


def clear_all_chats() -> None:
    _safe_save_json(AI_CHATS_FILE, [])


# ==============================================================================
# القسم 4: فحص قدرات المزود والمفتاح وجلب الموديلات
# ==============================================================================

def detect_capabilities(provider: str, model: str, api_key: str, custom_vision: bool = False, lang: str = "ar") -> dict:
    ar = (lang == "ar")
    m_low = model.lower()

    if provider != "custom" and not api_key.strip():
        reason = "أدخل مفتاح API في الإعدادات (⚙️) لتفعيل هذه الميزة." if ar else "Enter an API Key in Settings (⚙️) to enable."
        return {
            "vision": False,
            "image_gen": False,
            "thinking_toggle": True,
            "vision_reason": reason,
            "image_gen_reason": reason,
        }

    if provider in ("gemini", "openai"):
        return {
            "vision": True,
            "image_gen": True,
            "thinking_toggle": True,
            "vision_reason": "",
            "image_gen_reason": "",
        }

    if provider == "anthropic":
        return {
            "vision": True,
            "image_gen": False,
            "thinking_toggle": True,
            "vision_reason": "",
            "image_gen_reason": "مزود Anthropic لا يدعم إنشاء الصور." if ar else "Anthropic does not support image generation.",
        }

    if provider == "mistral":
        supports_vis = any(h in m_low for h in ("pixtral", "mistral-small-3", "mistral-medium-3", "mistral-large-3", "vision"))
        return {
            "vision": supports_vis,
            "image_gen": False,
            "thinking_toggle": True,
            "vision_reason": "" if supports_vis else (
                "اختر موديل pixtral-large-latest في Mistral لدعم قراءة الصور." if ar else "Select a Pixtral/vision Mistral model for images."
            ),
            "image_gen_reason": "توليد الصور متاح عبر Gemini و OpenAI فقط." if ar else "Image generation is only available on Gemini/OpenAI.",
        }

    if provider in ("groq", "deepseek", "openrouter"):
        vision_hints = ("vision", "vl", "llama-4", "gemini", "gpt-4o", "gpt-4.1", "gpt-5", "gpt-6", "claude", "pixtral")
        supports_vis = (provider == "openrouter") or any(h in m_low for h in vision_hints)
        return {
            "vision": supports_vis,
            "image_gen": False,
            "thinking_toggle": True,
            "vision_reason": "" if supports_vis else ("الموديل الحالي نصي فقط." if ar else "Current model is text-only."),
            "image_gen_reason": "توليد الصور متاح عبر Gemini و OpenAI فقط." if ar else "Image generation is only available on Gemini/OpenAI.",
        }

    vision_hints = ("vl", "vision", "llava", "pixtral", "multimodal", "gemma-3", "gemma-4", "internvl", "minicpm")
    supports_vis = custom_vision or any(h in m_low for h in vision_hints)
    return {
        "vision": supports_vis,
        "image_gen": False,
        "thinking_toggle": True,
        "vision_reason": "" if supports_vis else (
            "الموديل المحلي الحالي نصي فقط (فعّل خيار Vision في الإعدادات إذا كان يدعم الصور)."
            if ar else "Current local model is text-only (enable Vision in AI Settings if supported)."
        ),
        "image_gen_reason": "إنشاء الصور غير متاح للخوادم النصية المحلية." if ar else "Image generation is unavailable for local text servers.",
    }


def fetch_provider_models(provider: str, api_key: str, base_url: str) -> tuple[bool, list[str], str]:
    try:
        if provider == "gemini":
            if not api_key:
                return False, [], "أدخل مفتاح Gemini أولاً."
            url = "https://generativelanguage.googleapis.com/v1beta/models"
            catalog = {}
            page_token = ""
            seen_tokens = set()
            while True:
                page_url = url
                if page_token:
                    from urllib.parse import urlencode
                    page_url += "?" + urlencode({"pageToken": page_token})
                data = _http_get_json(page_url, {"x-goog-api-key": api_key})
                items = data.get("models", [])
                if not isinstance(items, list):
                    raise ValueError("Invalid Gemini models response")
                for model in items:
                    if not isinstance(model, dict):
                        continue
                    name = model.get("name")
                    if isinstance(name, str) and name and "generateContent" in (model.get("supportedGenerationMethods") or []):
                        mid = name.removeprefix("models/")
                        catalog[mid] = dict(model)
                page_token = data.get("nextPageToken") or ""
                if not page_token:
                    break
                if not isinstance(page_token, str) or page_token in seen_tokens:
                    raise ValueError("Invalid Gemini pagination token")
                seen_tokens.add(page_token)
            MODEL_CATALOG[provider] = catalog
            return True, sorted(catalog), ""

        if provider == "anthropic":
            return True, list(DEFAULT_MODELS["anthropic"]), ""
        if provider == "goose":
            return True, ["goose-default"], ""

        if provider in PROVIDER_BASE_URLS:
            if not api_key:
                return False, [], f"أدخل مفتاح {provider} أولاً."
            url = f"{PROVIDER_BASE_URLS[provider]}/models"
            if provider == "openrouter":
                url += "?output_modalities=all"
            data = _http_get_json(url, {"Authorization": f"Bearer {api_key}"})
            items = data.get("data", [])
            if not isinstance(items, list):
                return False, [], "استجابة قائمة النماذج غير صالحة."
            catalog = {str(m["id"]): dict(m) for m in items
                       if isinstance(m, dict) and isinstance(m.get("id"), str) and m["id"]}
            MODEL_CATALOG[provider] = catalog
            models = list(catalog)
            if provider == "openai":
                models = sorted([m for m in models if "gpt" in m or m.startswith("o")])
            else:
                models = sorted(set(models))
            return True, models, ""

        if provider == "custom":
            b = base_url.strip().rstrip("/")
            if not _is_valid_http_url(b):
                return False, [], "رابط Base URL غير صالح (يجب أن يبدأ بـ http:// أو https://)."
            url = f"{b}/models" if b.endswith("/v1") else f"{b}/v1/models"
            headers = {"Authorization": f"Bearer {api_key}"} if api_key else {}
            data = _http_get_json(url, headers)
            items = data.get("data", [])
            if not isinstance(items, list):
                raise ValueError("Invalid custom models response")
            if not items and isinstance(data.get("models"), list):
                items = data["models"]
            catalog = {}
            for model in items:
                if isinstance(model, dict):
                    mid = model.get("id") or model.get("name")
                    if isinstance(mid, str) and mid:
                        catalog[mid] = dict(model)
            MODEL_CATALOG[provider] = catalog
            return True, sorted(catalog), ""

    except Exception as e:
        return False, [], str(e)
    return False, [], "Unknown provider"


def _http_get_json(url: str, headers: dict) -> dict:
    def _attempt() -> dict:
        if HAS_REQUESTS:
            with requests.get(url, headers=headers, timeout=(10, 30)) as resp:
                if resp.status_code >= 400:
                    raise HttpStatusError(resp.status_code, resp.text[:500])
                try:
                    data = resp.json()
                except ValueError as exc:
                    raise ValueError("Invalid JSON from provider") from exc
        else:
            req = urllib.request.Request(url, headers=headers, method="GET")
            try:
                with urllib.request.urlopen(req, timeout=30) as r:
                    data = json.loads(r.read().decode("utf-8", errors="replace"))
            except urllib.error.HTTPError as exc:
                raise HttpStatusError(exc.code, "") from exc
        if not isinstance(data, dict):
            raise ValueError("Invalid models response")
        return data

    def _retryable(exc: BaseException) -> bool:
        return is_transient_error(exc) or (isinstance(exc, HttpStatusError) and is_retryable(exc))

    return retry_call(_attempt, attempts=3, retry_if=_retryable)


class _FetchModelsWorker(QThread):
    fetched = Signal(bool, list, str)

    def __init__(self, provider: str, api_key: str, base_url: str, parent=None):
        super().__init__(None)
        from runtime_safety import retain_worker
        retain_worker(self)
        self.provider = provider
        self.api_key = api_key
        self.base_url = base_url

    def run(self) -> None:
        ok, models, err = fetch_provider_models(self.provider, self.api_key, self.base_url)
        self.fetched.emit(ok, models, err)


# ==============================================================================
# القسم 5: نافذة إعدادات الذكاء الاصطناعي (AISettingsDialog)
# ==============================================================================

class AISettingsDialog(QDialog):
    ai_settings_saved = Signal(dict)

    def __init__(self, parent: QWidget | None = None):
        super().__init__(parent)
        app_cfg = load_app_settings()
        self.theme = app_cfg.get("theme", "pearl_day")
        self.lang = app_cfg.get("language", "ar")
        self.ai_cfg = load_ai_config()
        self._fetch_worker: _FetchModelsWorker | None = None
        self._fetch_provider = None
        self._fetch_workers = set()
        self._had_saved_key = False
        self._provider_models = {}

        self.setWindowTitle("إعدادات المساعد الذكي (AI)" if self.lang == "ar" else "AI Assistant Settings")
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft if is_rtl(self.lang) else Qt.LayoutDirection.LeftToRight)
        self.setMinimumSize(540, 445)
        self.resize(720, 780)
        self.setStyleSheet(get_dialog_stylesheet(self.theme))

        self._build_ui()
        self._load_provider_fields(self.ai_cfg.get("provider", "gemini"))

    def _build_ui(self) -> None:
        ar = (self.lang == "ar")
        layout = QVBoxLayout(self)
        layout.setSpacing(12)
        layout.setContentsMargins(18, 18, 18, 18)

        title = QLabel("🤖 إعدادات المزودين ومفاتيح API" if ar else "🤖 AI Providers & API Keys", self)
        title_col = "#107C41" if self.theme == "pearl_day" else "#4ADE80"
        title.setStyleSheet(f"font-size: 15px; font-weight: bold; color: {title_col};")
        layout.addWidget(title)

        box = QFrame(self)
        box.setProperty("class", "SectionBox")
        form = QFormLayout(box)
        form.setSpacing(10)

        self.combo_provider = QComboBox(box)
        for pid, label in PROVIDERS:
            self.combo_provider.addItem(label, pid)
        cur_p = self.ai_cfg.get("provider", "gemini")
        p_idx = next((i for i, (pid, _) in enumerate(PROVIDERS) if pid == cur_p), 0)
        self.combo_provider.setCurrentIndex(p_idx)
        self.combo_provider.currentIndexChanged.connect(self._on_provider_changed)

        model_row = QHBoxLayout()
        self.combo_model = QComboBox(box)
        self.combo_model.setEditable(True)
        self.combo_model.setInsertPolicy(QComboBox.InsertPolicy.NoInsert)
        self.combo_model.setMaxVisibleItems(16)
        # Search has its own editor and visible results. The selected model is
        # never used as a search query, and opening the combo cannot swallow it.
        self.combo_model.setCompleter(None)
        self.combo_model.setToolTip(
            "النموذج المختار؛ يمكنك إدخال معرّف نموذج يدوياً. استخدم حقل البحث أعلاه للبحث."
            if ar else "Selected model; you may enter a model ID manually. Search using the field above.")
        self.txt_model_search = QLineEdit(box)
        self.txt_model_search.setClearButtonEnabled(True)
        self.txt_model_search.setPlaceholderText(
            "ابحث باسم النموذج أو جزء منه..." if ar else "Search by model name or part of it...")
        self.txt_model_search.textChanged.connect(self._apply_model_filters)
        self.txt_model_search.returnPressed.connect(self._activate_first_model_result)
        search_row = QHBoxLayout()
        self.combo_model_price = QComboBox(box)
        for label, tier in (("الكل" if ar else "All", "All"),
                            ("مجاني" if ar else "Free", "Free"),
                            ("مدفوع" if ar else "Paid", "Paid"),
                            ("غير معروف" if ar else "Unknown", "Unknown")):
            self.combo_model_price.addItem(label, tier)
        self.combo_model_price.currentIndexChanged.connect(self._apply_model_filters)
        self.combo_model_price.setToolTip(
            "تصنيف تكلفة الاستخدام، وليس الاشتراك. غياب بيانات السعر لا يعني أن النموذج مجاني."
            if ar else "Usage-cost classification, not subscription tier. Missing prices do not mean free usage.")
        search_row.addWidget(self.txt_model_search, 1)
        search_row.addWidget(self.combo_model_price)

        self.list_model_results = QListWidget(box)
        self.list_model_results.setMinimumHeight(120)
        self.list_model_results.setMaximumHeight(170)
        self.list_model_results.itemClicked.connect(self._choose_model_result)
        self.list_model_results.itemActivated.connect(self._choose_model_result)
        self.lbl_model_results = QLabel(box)
        self.lbl_model_results.setWordWrap(True)
        self.btn_fetch = QPushButton("🔄 جلب" if ar else "🔄 Fetch", box)
        self.btn_fetch.setAutoDefault(False)
        self.btn_fetch.setToolTip("جلب الموديلات المتاحة تلقائياً من المزود" if ar else "Fetch available models")
        self.btn_fetch.clicked.connect(self._fetch_models_clicked)
        model_row.addWidget(self.combo_model, 1)
        model_row.addWidget(self.btn_fetch)
        self.btn_model_price = QPushButton("تصنيف النموذج" if ar else "Classify model", box)
        self.btn_model_price.setAutoDefault(False)
        self.btn_model_price.setToolTip(
            "تصنيف يدوي حسب حسابك؛ يظهر بعلامة *. يُحفظ عند حفظ الإعدادات."
            if ar else "Manual account-specific classification, marked *. Saved when settings are saved.")
        self.btn_model_price.clicked.connect(self._classify_selected_model)
        model_row.addWidget(self.btn_model_price)

        key_row = QHBoxLayout()
        self.txt_api_key = QLineEdit(box)
        self.txt_api_key.setEchoMode(QLineEdit.EchoMode.Password)
        self.txt_api_key.textChanged.connect(self._on_key_text_changed)
        self.btn_toggle_key = QPushButton("👁️", box)
        self.btn_toggle_key.setAutoDefault(False)
        self.btn_toggle_key.setFixedWidth(40)
        self.btn_toggle_key.setCheckable(True)
        self.btn_toggle_key.clicked.connect(self._toggle_key_visibility)
        key_row.addWidget(self.txt_api_key, 1)
        key_row.addWidget(self.btn_toggle_key)

        self.lbl_key_status = QLabel("", box)
        self.lbl_key_status.setWordWrap(True)

        self.lbl_base_url = QLabel("رابط الخادم (Base URL):" if ar else "Base URL:", box)
        self.txt_base_url = QLineEdit(box)
        self.txt_base_url.setPlaceholderText("http://localhost:1234/v1")
        self.txt_base_url.setText(self.ai_cfg.get("custom_base_url", "http://localhost:1234/v1"))

        self.chk_custom_vision = QCheckBox(
            "هذا الموديل المحلي يدعم قراءة الصور (Vision)" if ar else "This local model supports Vision (Images)", box
        )
        self.chk_custom_vision.setChecked(bool(self.ai_cfg.get("custom_vision_enabled", False)))

        form.addRow("المزود:" if ar else "Provider:", self.combo_provider)
        form.addRow("البحث والتصنيف:" if ar else "Search and price:", search_row)
        form.addRow("نتائج البحث:" if ar else "Search results:", self.list_model_results)
        form.addRow("", self.lbl_model_results)
        pricing_note = QLabel(
            "الأسعار حسب بيانات المزوّد؛ إن لم يرسل أسعاراً يظهر «غير معروف». يمكنك تصنيف النموذج يدوياً حسب حسابك (*). المجاني قد يخضع لحدود استخدام."
            if ar else "Prices use provider metadata; missing prices are Unknown. You may classify a model for your account manually (*). Free usage may have limits.", box)
        pricing_note.setWordWrap(True)
        form.addRow("", pricing_note)
        form.addRow("النموذج المختار:" if ar else "Selected model:", model_row)
        form.addRow("مفتاح API:" if ar else "API Key:", key_row)
        form.addRow("", self.lbl_key_status)
        form.addRow(self.lbl_base_url, self.txt_base_url)
        form.addRow("", self.chk_custom_vision)
        layout.addWidget(box)

        # إعدادات بحث الويب الاختيارية (DuckDuckGo يعمل دون مفتاح؛ Brave اختياري).
        search_box = QFrame(self)
        search_box.setProperty("class", "SectionBox")
        search_form = QFormLayout(search_box)
        search_form.setSpacing(10)
        self.txt_brave_key = QLineEdit(search_box)
        self.txt_brave_key.setEchoMode(QLineEdit.EchoMode.Password)
        self.txt_brave_key.setClearButtonEnabled(True)
        self.txt_brave_key.setPlaceholderText(
            "اختياري — مفتاح Brave Search (bc-...)" if ar else "Optional — Brave Search key (bc-...)"
        )
        self.txt_brave_key.setText(get_brave_key(use_env=False))
        search_form.addRow("بحث الويب — Brave:" if ar else "Web search — Brave:", self.txt_brave_key)
        search_note = QLabel(
            "البحث يعمل افتراضياً عبر DuckDuckGo دون مفتاح. أضف مفتاح Brave هنا لتحسين النتائج (يُحفظ مشفراً في Keyring)."
            if ar else "Search uses DuckDuckGo by default without a key. Add a Brave key here for better results (stored encrypted in Keyring).",
            search_box,
        )
        search_note.setWordWrap(True)
        search_form.addRow("", search_note)
        layout.addWidget(search_box)

        if not HAS_KEYRING:
            warn_lbl = QLabel("⚠️ مكتبة keyring غير مثبتة! شغّل: pip install keyring" if ar else "⚠️ Run: pip install keyring", self)
            warn_lbl.setStyleSheet("color: #EF4444; font-weight: bold;")
            layout.addWidget(warn_lbl)
        else:
            sec_note = QLabel(
                "🔒 يُحفظ كل مفتاح مشفراً بشكل مستقل حسب نوع المزود في Keyring."
                if ar else "🔒 Each provider's API Key is encrypted separately in Keyring.",
                self,
            )
            sec_note.setWordWrap(True)
            layout.addWidget(sec_note)

        layout.addStretch()

        btns = QHBoxLayout()
        btns.addStretch()
        btn_cancel = QPushButton("إلغاء" if ar else "Cancel", self)
        btn_cancel.setAutoDefault(False)
        btn_cancel.setProperty("class", "DangerBtn")
        btn_cancel.clicked.connect(self.reject)
        btn_save = QPushButton("حفظ الإعدادات ✓" if ar else "Save Settings ✓", self)
        btn_save.setAutoDefault(False)
        btn_save.clicked.connect(self._save_and_close)
        btns.addWidget(btn_cancel)
        btns.addWidget(btn_save)
        layout.addLayout(btns)

    def _toggle_key_visibility(self, checked: bool) -> None:
        self.txt_api_key.setEchoMode(QLineEdit.EchoMode.Normal if checked else QLineEdit.EchoMode.Password)

    def _on_provider_changed(self) -> None:
        self._load_provider_fields(self.combo_provider.currentData())

    def _on_key_text_changed(self, text: str) -> None:
        ar = (self.lang == "ar")
        pid = self.combo_provider.currentData()
        guessed = guess_provider_from_key(text)
        if guessed and guessed != pid:
            p_name = next((lbl for i_id, lbl in PROVIDERS if i_id == guessed), guessed)
            self.lbl_key_status.setStyleSheet("color: #F59E0B; font-weight: bold; font-size: 11px;")
            self.lbl_key_status.setText(
                f"⚠️ هذا المفتاح يخص ({p_name})! اختره من قائمة «المزود» بالأعلى."
                if ar else f"⚠️ This key looks like ({p_name})! Switch Provider above."
            )
            return

        hint = KEY_PREFIX_HINTS.get(pid, "")
        if text.strip():
            self.lbl_key_status.setStyleSheet("color: #10B981; font-size: 11px;")
            self.lbl_key_status.setText(f"✅ تم إدخال مفتاح لـ {pid}" if ar else f"✅ Key entered for {pid}")
        else:
            self.lbl_key_status.setStyleSheet("color: #94A3B8; font-size: 11px;")
            self.lbl_key_status.setText(
                f"صيغة المفتاح المتوقعة: {hint}" if (ar and hint) else (f"Expected key format: {hint}" if hint else "")
            )

    def _load_provider_fields(self, pid: str) -> None:
        ar = (self.lang == "ar")
        # Keep fetched catalogs when switching providers within this dialog.
        models = self._provider_models.setdefault(pid, list(DEFAULT_MODELS.get(pid, [])))
        saved_m = self.ai_cfg.get("models", {}).get(pid, "")
        selected = saved_m or (models[0] if models else "")
        self.txt_model_search.blockSignals(True)
        self.txt_model_search.clear()
        self.txt_model_search.blockSignals(False)
        self.combo_model_price.blockSignals(True)
        self.combo_model_price.setCurrentIndex(0)
        self.combo_model_price.blockSignals(False)
        self._apply_model_filters(selected_model=selected)

        saved_key = get_api_key(pid)
        self._had_saved_key = bool(saved_key)
        self.txt_api_key.setText(saved_key)
        self._on_key_text_changed(saved_key)

        is_custom = (pid == "custom")
        self.lbl_base_url.setVisible(is_custom)
        self.txt_base_url.setVisible(is_custom)
        self.chk_custom_vision.setVisible(is_custom)

        hint = KEY_PREFIX_HINTS.get(pid, "")
        self.txt_api_key.setPlaceholderText(
            ("اختياري للخوادم المحلية" if ar else "Optional for local servers") if is_custom
            else (f"أدخل مفتاح API ({hint})..." if ar else f"Enter API Key ({hint})...")
        )

    def _fetch_models_clicked(self) -> None:
        if self._fetch_worker is not None and self._fetch_worker.isRunning():
            return
        ar = (self.lang == "ar")
        pid = self.combo_provider.currentData()
        self.btn_fetch.setEnabled(False)
        self.btn_fetch.setText("⏳..." if ar else "⏳...")

        worker = _FetchModelsWorker(pid, self.txt_api_key.text().strip(), self.txt_base_url.text().strip(), self)
        self._fetch_worker = worker
        self._fetch_provider = pid
        self._fetch_workers.add(worker)
        worker.fetched.connect(self._on_models_fetched)
        worker.finished.connect(self._fetch_finished)
        worker.start()

    def _on_models_fetched(self, ok: bool, models: list, err: str) -> None:
        worker = self.sender()
        if worker is not self._fetch_worker:
            return
        ar = self.lang == "ar"
        self.btn_fetch.setEnabled(True)
        self.btn_fetch.setText("🔄 جلب" if ar else "🔄 Fetch")
        if self._fetch_provider != self.combo_provider.currentData():
            return  # A result for the previous provider must not overwrite this provider.
        if not ok:
            QMessageBox.warning(self, "تنبيه" if ar else "Notice", str(err))
            return
        current = self._selected_model_id()
        provider = self.combo_provider.currentData()
        self._provider_models[provider] = list(dict.fromkeys(
            mid for mid in models if isinstance(mid, str) and mid.strip()))
        self._apply_model_filters(selected_model=current)
        self.lbl_key_status.setText(
            (f"تم جلب {len(models)} نموذجاً. استخدم حقل البحث المستقل أعلاه."
             if ar else f"Fetched {len(models)} models. Use the separate search field above.")
            if models else ("لا توجد نماذج في استجابة المزود." if ar else "Provider returned no models."))

    def _apply_model_filters(self, *args, selected_model=None):
        provider = self.combo_provider.currentData()
        models = self._provider_models.get(provider, [])
        query = self.txt_model_search.text().strip().casefold()
        current = self._selected_model_id() if selected_model is None else selected_model
        tier = self.combo_model_price.currentData()
        visible = [mid for mid in models
                   if (query in mid.casefold() or query in self._model_label(provider, mid).casefold())
                   and (tier == "All" or self._model_tier(provider, mid) == tier)]
        self.combo_model.hidePopup()
        self.combo_model.blockSignals(True)
        self.list_model_results.blockSignals(True)
        try:
            self.combo_model.clear()
            self.list_model_results.clear()
            for mid in visible:
                label = self._model_label(provider, mid)
                self.combo_model.addItem(label, mid)
                item = QListWidgetItem(label)
                item.setData(Qt.ItemDataRole.UserRole, mid)
                self.list_model_results.addItem(item)
            index = self.combo_model.findData(current)
            if index >= 0:
                self.combo_model.setCurrentIndex(index)
            else:
                # Filtering never silently replaces the user's selected model.
                self.combo_model.setCurrentIndex(-1)
                self.combo_model.setEditText(current or "")
            for i in range(self.list_model_results.count()):
                item = self.list_model_results.item(i)
                if item.data(Qt.ItemDataRole.UserRole) == current:
                    self.list_model_results.setCurrentItem(item)
                    break
        finally:
            self.combo_model.blockSignals(False)
            self.list_model_results.blockSignals(False)
        ar = self.lang == "ar"
        counts = {label: sum(self._model_tier(provider, mid) == label for mid in models)
                  for label in ("Free", "Paid", "Unknown")}
        summary = (f"مجاني: {counts['Free']} | مدفوع: {counts['Paid']} | غير معروف: {counts['Unknown']}"
                   if ar else f"Free: {counts['Free']} | Paid: {counts['Paid']} | Unknown: {counts['Unknown']}")
        if not visible:
            message = ("لا توجد نتائج مطابقة. امسح البحث أو غيّر الفلتر."
                       if ar else "No matching results. Clear the search or change the filter.") if models else (
                "قائمة النماذج فارغة. اضغط «جلب» بعد ضبط إعدادات المزوّد، أو أدخل المعرّف يدوياً."
                if ar else "The model list is empty. Fetch models after configuring the provider, or enter an ID manually.")
            self.lbl_model_results.setText(message + "\n" + summary)
        else:
            self.lbl_model_results.setText(
                (f"{len(visible)} نتيجة من {len(models)} نموذجاً. انقر نتيجة لاختيارها."
                 if ar else f"{len(visible)} results of {len(models)} models. Click a result to select it.")
                + "\n" + summary)

    def _model_tier(self, provider, mid):
        entries = self.ai_cfg.get("model_price_overrides", {}).get(provider, {})
        override = entries.get(mid)
        if override in ("Free", "Paid"):
            return override
        return model_price_label(MODEL_CATALOG.get(provider, {}).get(mid, {}))

    def _model_label(self, provider, mid):
        label = model_display_name(provider, mid, self._model_tier(provider, mid))
        if mid in self.ai_cfg.get("model_price_overrides", {}).get(provider, {}):
            label += " *"
        return label

    def _classify_selected_model(self):
        ar = self.lang == "ar"
        mid = self._selected_model_id()
        if not mid:
            QMessageBox.information(self, "تصنيف النموذج" if ar else "Classify model",
                                    "اختر نموذجاً أو أدخل معرّفه أولاً." if ar else "Select a model or enter its ID first.")
            return
        choices = ["تلقائي حسب بيانات المزوّد" if ar else "Automatic from provider metadata",
                   "مجاني — تصنيف يدوي" if ar else "Free — manual classification",
                   "مدفوع — تصنيف يدوي" if ar else "Paid — manual classification"]
        provider = self.combo_provider.currentData()
        override = self.ai_cfg.get("model_price_overrides", {}).get(provider, {}).get(mid)
        current = {"Free": 1, "Paid": 2}.get(override, 0)
        choice, ok = QInputDialog.getItem(
            self, "تصنيف النموذج" if ar else "Classify model",
            (f"{mid}\nتصنيف خاص بحسابك، وليس تأكيداً لسعر المزوّد. يُحفظ عند حفظ الإعدادات."
             if ar else f"{mid}\nAccount-specific label, not a verified provider price. Saved with settings."),
            choices, current, False)
        if ok:
            selected = choices.index(choice)
            self._set_model_price_override(provider, mid, {1: "Free", 2: "Paid"}.get(selected))

    def _set_model_price_override(self, provider, mid, tier):
        entries = self.ai_cfg.setdefault("model_price_overrides", {}).setdefault(provider, {})
        if tier in ("Free", "Paid"):
            entries[mid] = tier
        else:
            entries.pop(mid, None)
        # Manually entered model IDs can also be classified and searched.
        models = self._provider_models.setdefault(provider, [])
        if mid not in models:
            models.append(mid)
        self._apply_model_filters(selected_model=mid)

    def _activate_first_model_result(self):
        item = self.list_model_results.currentItem()
        if item is None and self.list_model_results.count():
            item = self.list_model_results.item(0)
        if item is not None:
            self.list_model_results.setCurrentItem(item)
            self._choose_model_result(item)
            self.list_model_results.setFocus()

    def _choose_model_result(self, item):
        mid = item.data(Qt.ItemDataRole.UserRole)
        index = self.combo_model.findData(mid)
        if index >= 0:
            self.combo_model.setCurrentIndex(index)
        else:
            self.combo_model.setEditText(str(mid or ""))

    def _fetch_finished(self):
        worker = self.sender()
        self._fetch_workers.discard(worker)
        if worker is self._fetch_worker:
            self._fetch_worker = None
        if worker is not None:
            worker.deleteLater()

    def _selected_model_id(self):
        text = self.combo_model.currentText().strip()
        index = self.combo_model.currentIndex()
        if index >= 0 and text == self.combo_model.itemText(index):
            return str(self.combo_model.itemData(index) or text)
        if text.endswith(" *"):
            text = text[:-2].rstrip()
        for label in ("  [Free]", "  [Paid]", "  [Unknown]"):
            if text.endswith(label):
                return text[:-len(label)].strip()
        return text

    def _save_and_close(self) -> None:
        ar = (self.lang == "ar")
        pid = self.combo_provider.currentData()
        model = self._selected_model_id()
        api_key = self.txt_api_key.text().strip()
        base_url = self.txt_base_url.text().strip()

        ok_model, model_err = validate_model_id(model)
        if not ok_model:
            QMessageBox.warning(self, "تنبيه" if ar else "Warning", model_err)
            return

        ok_key, key_err = validate_api_key(pid, api_key)
        if not ok_key:
            QMessageBox.warning(self, "تنبيه" if ar else "Warning", key_err)
            return

        if pid == "custom" and not _is_valid_http_url(base_url):
            QMessageBox.warning(
                self,
                "تنبيه" if ar else "Warning",
                "خانة Base URL مخصصة لرابط الخادم (مثل http://localhost:1234/v1) وليس لمفتاح API."
                if ar else "Base URL must be a valid http:// or https:// server URL.",
            )
            return

        if not api_key and self._had_saved_key:
            ans = QMessageBox.question(
                self,
                "تأكيد حذف المفتاح" if ar else "Confirm Key Removal",
                "حقل مفتاح API فارغ حالياً. هل تريد حذف المفتاح المحفوظ لهذا المزود؟"
                if ar else "The API Key field is empty. Do you want to delete the saved key for this provider?",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                QMessageBox.StandardButton.No,
            )
            if ans != QMessageBox.StandardButton.Yes:
                return

        if api_key or HAS_KEYRING:
            ok, err = set_api_key(pid, api_key)
            if not ok:
                QMessageBox.warning(self, "Keyring", err)
                return

        brave_key = self.txt_brave_key.text().strip() if hasattr(self, "txt_brave_key") else ""
        saved_brave = get_brave_key(use_env=False)
        if brave_key or saved_brave:
            if not HAS_KEYRING:
                if brave_key:
                    QMessageBox.warning(self, "Keyring", "مكتبة keyring غير مثبتة؛ لم يُحفظ مفتاح Brave.")
                    return
            else:
                ok_b, err_b = set_brave_key(brave_key)
                if not ok_b:
                    QMessageBox.warning(self, "Keyring", err_b)
                    return

        self.ai_cfg["provider"] = pid
        self.ai_cfg.setdefault("models", {})[pid] = model
        if pid == "custom":
            self.ai_cfg["custom_base_url"] = base_url
            self.ai_cfg["custom_vision_enabled"] = self.chk_custom_vision.isChecked()
        save_ai_config(self.ai_cfg)
        self.ai_settings_saved.emit(self.ai_cfg)
        self.accept()

    def done(self, result):
        for worker in list(self._fetch_workers):
            try:
                worker.fetched.disconnect(self._on_models_fetched)
                worker.finished.disconnect(self._fetch_finished)
            except (RuntimeError, TypeError):
                pass
            worker.finished.connect(worker.deleteLater)
        self._fetch_workers.clear()
        self._fetch_worker = None
        super().done(result)

    def closeEvent(self, event) -> None:
        # Unparented retained workers finish naturally; never terminate a live QThread.
        for worker in list(self._fetch_workers):
            try:
                worker.fetched.disconnect(self._on_models_fetched)
                worker.finished.disconnect(self._fetch_finished)
            except (RuntimeError, TypeError):
                pass
            worker.finished.connect(worker.deleteLater)
        self._fetch_workers.clear()
        super().closeEvent(event)


try:
    from goose_bridge import enable_goose_in_settings
    enable_goose_in_settings(globals())
except ImportError:
    pass
try:
    from gemini_fallback_addon import enable_gemini_fallback_settings
    enable_gemini_fallback_settings(globals())
except ImportError:
    pass
