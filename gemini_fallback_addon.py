"""
gemini_fallback_addon.py
إضافة مستقلة للتبديل التلقائي بين نماذج Gemini وتدوير المفاتيح الاحتياطية:
1) سلسلة النماذج الاحتياطية عند انتهاء الحصة (HTTP 429 / RESOURCE_EXHAUSTED).
2) تدوير مفاتيح API الاحتياطية المحفوظة بأمان في keyring.
3) إعادة المحاولة مرتين فقط لأخطاء الخادم والشبكة المؤقتة (500 / 502 / 503 / 504 / Timeout).
4) التبديل للمفتاح الاحتياطي التالي عند أخطاء المفتاح/الصلاحيات (401 / 403 / API_KEY_INVALID)، والتوقف عند أخطاء الطلب (400).
5) عرض إشعار خفيف في الواجهة باسم النموذج الفعلي (used_model).
"""

from __future__ import annotations

import copy
import json
import socket
import time
import urllib.error
from typing import Any

from PySide6.QtCore import QTimer, Qt
from PySide6.QtWidgets import (
    QCheckBox,
    QDialog,
    QFormLayout,
    QHBoxLayout,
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
from theme_icons import get_dialog_stylesheet, load_app_settings

try:
    import keyring
    HAS_KEYRING = True
except ImportError:
    HAS_KEYRING = False


KEYRING_SERVICE = "MyExcelApp_AI_Assistant"
BACKUP_KEYS_ACCOUNT = "api_key_gemini_backups"

DEFAULT_GEMINI_MODEL = "gemini-flash-lite-latest"
GEMINI_FALLBACK_CHAIN: list[str] = [
    "gemini-flash-lite-latest",
    "gemma-4-31b-it",
    "gemini-flash-latest",
    "gemma-4-26b-a4b-it",
]

MAX_TRANSIENT_RETRIES = 2  # عدد مرات إعادة المحاولة لأخطاء الشبكة / 503
TRANSIENT_RETRY_DELAYS = (0.8, 1.6)


# ==============================================================================
# القسم 1: إدارة المفاتيح الاحتياطية في Keyring + تصنيف الأخطاء
# ==============================================================================

def get_backup_gemini_keys() -> list[str]:
    """جلب قائمة مفاتيح Gemini الاحتياطية المشفرة من keyring."""
    if not HAS_KEYRING:
        return []
    try:
        raw = keyring.get_password(KEYRING_SERVICE, BACKUP_KEYS_ACCOUNT)
        if not raw:
            return []
        data = json.loads(raw)
        if isinstance(data, list):
            return [str(k).strip() for k in data if str(k).strip()]
    except Exception:
        pass
    return []


def set_backup_gemini_keys(keys: list[str]) -> tuple[bool, str]:
    """حفظ قائمة مفاتيح Gemini الاحتياطية في keyring بدون تكرار."""
    if not HAS_KEYRING:
        return False, "مكتبة keyring غير مثبتة (شغّل: pip install keyring)."
    cleaned: list[str] = []
    seen: set[str] = set()
    for k in keys:
        s = str(k).strip()
        if s and s not in seen:
            seen.add(s)
            cleaned.append(s)
    try:
        if cleaned:
            keyring.set_password(KEYRING_SERVICE, BACKUP_KEYS_ACCOUNT, json.dumps(cleaned))
        else:
            try:
                keyring.delete_password(KEYRING_SERVICE, BACKUP_KEYS_ACCOUNT)
            except Exception:
                pass
        return True, ""
    except Exception as e:
        return False, str(e)


def get_all_gemini_keys(primary_key: str = "") -> list[str]:
    """إرجاع قائمة مرتبة بكل المفاتيح: [المفتاح الأساسي] + [المفاتيح الاحتياطية]."""
    first = (primary_key or "").strip()
    if not first:
        try:
            from ai_settings import get_api_key
            first = (get_api_key("gemini") or "").strip()
        except Exception:
            first = ""
    backups = get_backup_gemini_keys()
    result: list[str] = []
    seen: set[str] = set()
    for k in [first] + backups:
        if k and k not in seen:
            seen.add(k)
            result.append(k)
    return result


def build_model_candidates(selected_model: str) -> list[str]:
    """بناء سلسلة النماذج بدءاً من المختار حالياً ثم القائمة الاحتياطية بدون تكرار."""
    primary = (selected_model or "").strip() or DEFAULT_GEMINI_MODEL
    candidates: list[str] = [primary]
    for fb in GEMINI_FALLBACK_CHAIN:
        if fb not in candidates:
            candidates.append(fb)
    return candidates


def _is_quota_error(code: int | None, body: str) -> bool:
    """التحقق مما إذا كان الخطأ بسبب انتهاء الحصة المجانية أو حد الطلبات."""
    if code == 429:
        return True
    low = (body or "").lower()
    return any(
        token in low
        for token in (
            "resource_exhausted",
            "quota exceeded",
            "exceeded your current quota",
            "rate limit",
            "too many requests",
        )
    )


def _is_transient_http_error(code: int | None) -> bool:
    """أخطاء الخادم المؤقتة التي تستحق إعادة المحاولة على نفس النموذج."""
    return code in (500, 502, 503, 504)


def _is_key_auth_error(code: int | None, body: str) -> bool:
    """أخطاء صلاحية أو صحة مفتاح API التي يمكن حلها بتجربة مفتاح احتياطي آخر."""
    if code in (401, 403):
        return True
    low = (body or "").lower()
    if code == 400 and any(
        token in low
        for token in (
            "api_key_invalid",
            "api key not valid",
            "api_key_service_blocked",
            "api key expired",
            "permission_denied",
            "unauthenticated",
        )
    ):
        return True
    return False


def _is_bad_request_error(code: int | None) -> bool:
    """أخطاء الطلب الخاطئ (غير المرتبطة بصحة المفتاح)."""
    return code == 400


def _adapt_payload_for_gemma(payload: dict[str, Any]) -> dict[str, Any]:
    """
    نماذج Gemma على Gemini API قد ترفض system_instruction أو tools.
    ننقل تعليمات النظام إلى أول رسالة مستخدم ونزيل tools لضمان عملها بسلاسة.
    """
    adapted = copy.deepcopy(payload)
    adapted.pop("tools", None)

    sys_inst = adapted.pop("system_instruction", None)
    sys_texts: list[str] = []
    if isinstance(sys_inst, dict):
        for p in sys_inst.get("parts", []):
            if isinstance(p, dict) and p.get("text"):
                sys_texts.append(str(p["text"]).strip())

    if sys_texts:
        sys_block = "[System Instructions]\n" + "\n".join(sys_texts) + "\n\n"
        contents = adapted.setdefault("contents", [])
        injected = False
        for msg in contents:
            if isinstance(msg, dict) and msg.get("role") == "user":
                parts = msg.setdefault("parts", [])
                for p in parts:
                    if isinstance(p, dict) and "text" in p:
                        p["text"] = sys_block + str(p["text"])
                        injected = True
                        break
                if not injected:
                    parts.insert(0, {"text": sys_block})
                    injected = True
                break
        if not injected:
            contents.insert(0, {"role": "user", "parts": [{"text": sys_block}]})

    return adapted


# ==============================================================================
# القسم 2: ربط المنطق بمحرك الذكاء (AIChatWorker)
# ==============================================================================

def enable_gemini_fallback_worker(worker_cls: type) -> None:
    """تفعيل التبديل التلقائي وتدوير المفاتيح داخل AIChatWorker مع الحفاظ على التوافق."""
    if getattr(worker_cls, "_gemini_fallback_patched", False):
        return
    worker_cls._gemini_fallback_patched = True

    orig_init = worker_cls.__init__
    orig_raw_post = worker_cls._raw_post_json
    orig_fallback = worker_cls._call_gemini_with_fallback

    def wrapped_init(self, *args, **kwargs) -> None:
        orig_init(self, *args, **kwargs)
        self.used_model: str = getattr(self, "model", DEFAULT_GEMINI_MODEL)
        self.used_key_index: int = 1
        self.fallback_occurred: bool = False
        self.fallback_notice: str = ""

        # إذا كان المفتاح الأساسي فارغاً في Gemini وتوجد مفاتيح احتياطية، نأخذ الأول تلقائياً
        if getattr(self, "provider", "") == "gemini" and not getattr(self, "api_key", ""):
            keys = get_all_gemini_keys("")
            if keys:
                self.api_key = keys[0]

    def wrapped_raw_post(self, url: str, payload: dict, headers: dict[str, str], timeout: int = 60) -> dict:
        low_url = url.lower()
        if "/models/gemma" in low_url and ":generatecontent" in low_url:
            payload = _adapt_payload_for_gemma(payload)
        return orig_raw_post(self, url, payload, headers, timeout=timeout)

    def _sleep_cancelable(worker_self, seconds: float) -> bool:
        end_time = time.monotonic() + max(0.0, seconds)
        while True:
            if getattr(worker_self, "_cancelled", False):
                return False
            remaining = end_time - time.monotonic()
            if remaining <= 0:
                return True
            time.sleep(min(0.1, remaining))

    def _is_network_exc(exc: Exception) -> bool:
        if isinstance(exc, (urllib.error.URLError, socket.timeout, TimeoutError, ConnectionError)):
            return True
        try:
            import requests
            if isinstance(exc, requests.exceptions.RequestException) and not isinstance(exc, requests.exceptions.HTTPError):
                return True
        except ImportError:
            pass
        return False

    def _extract_http_details(exc: Exception, aw_mod: Any) -> tuple[Exception, int | None, str]:
        code: int | None = getattr(exc, "code", None)
        body = ""

        if isinstance(exc, urllib.error.HTTPError):
            try:
                body = exc.read().decode("utf-8", errors="ignore")
            except Exception:
                body = ""
            if not body:
                body = str(exc)
            exc = aw_mod._CustomHttpError(exc.code, body)
            code = exc.code
            return exc, code, body

        if hasattr(exc, "body"):
            body = str(getattr(exc, "body", "") or "")

        resp = getattr(exc, "response", None)
        if resp is not None:
            if code is None:
                code = getattr(resp, "status_code", None)
            if not body:
                body = str(getattr(resp, "text", "") or "")

        return exc, code, body

    def wrapped_call_gemini_with_fallback(self, system_prompt: str) -> str:
        from ai_settings import load_ai_config
        import ai_worker as aw_mod

        cfg = load_ai_config() or {}
        fallback_enabled = bool(cfg.get("gemini_fallback_enabled", True))
        rotation_enabled = bool(cfg.get("gemini_key_rotation_enabled", True))

        initial_model = (getattr(self, "model", "") or "").strip() or DEFAULT_GEMINI_MODEL
        initial_key = (getattr(self, "api_key", "") or "").strip()
        self.used_model = initial_model
        self.used_key_index = 1
        self.fallback_occurred = False
        self.fallback_notice = ""

        if not fallback_enabled and not rotation_enabled:
            return orig_fallback(self, system_prompt)

        keys_pool = get_all_gemini_keys(initial_key) if rotation_enabled else ([initial_key] if initial_key else [])
        if not keys_pool:
            ar = (getattr(self, "lang", "ar") == "ar")
            raise ValueError("لم يتم إدخال مفتاح API لـ Gemini." if ar else "No Gemini API key provided.")

        models_chain = build_model_candidates(initial_model) if fallback_enabled else [initial_model]
        last_err: Exception | None = None

        try:
            for key_idx, current_key in enumerate(keys_pool, start=1):
                if getattr(self, "_cancelled", False):
                    return ""
                self.api_key = current_key
                tried_models: set[str] = set()
                key_failed = False

                for model_name in models_chain:
                    if getattr(self, "_cancelled", False):
                        return ""
                    if model_name in tried_models:
                        continue
                    tried_models.add(model_name)

                    use_thinking_cfg = True
                    transient_attempt = 0

                    while True:
                        if getattr(self, "_cancelled", False):
                            return ""
                        try:
                            reply = self._call_gemini_single(
                                model_name,
                                system_prompt,
                                use_thinking_cfg=use_thinking_cfg,
                            )
                            self.used_model = model_name
                            self.used_key_index = key_idx
                            model_switched = (model_name != initial_model)
                            key_switched = (key_idx > 1)
                            self.fallback_occurred = model_switched or key_switched

                            if self.fallback_occurred:
                                ar = (getattr(self, "lang", "ar") == "ar")
                                if key_switched and model_switched:
                                    self.fallback_notice = (
                                        f"🔑 تم التحويل تلقائياً إلى المفتاح الاحتياطي #{key_idx} والنموذج {model_name} بسبب اكتمال الحصة"
                                        if ar else f"🔑 Switched to backup key #{key_idx} & {model_name} due to quota limit"
                                    )
                                elif key_switched:
                                    self.fallback_notice = (
                                        f"🔑 تم التحويل تلقائياً إلى المفتاح الاحتياطي #{key_idx} ({model_name}) بسبب خطأ أو اكتمال حصة المفتاح السابق"
                                        if ar else f"🔑 Switched to backup key #{key_idx} ({model_name}) due to previous key limit/error"
                                    )
                                else:
                                    self.fallback_notice = (
                                        f"⚡ تم التحويل تلقائياً إلى {model_name} بسبب اكتمال حصة النموذج السابق"
                                        if ar else f"⚡ Automatically switched to {model_name} due to quota limit"
                                    )
                            else:
                                self.fallback_notice = ""
                            return reply

                        except Exception as exc:
                            exc, code, body = _extract_http_details(exc, aw_mod)

                            # 1) أخطاء التفكير في 400 -> أعد المحاولة بدون thinkingConfig مرة واحدة
                            if code == 400 and use_thinking_cfg and "thinking" in body.lower():
                                use_thinking_cfg = False
                                continue

                            # 2) خطأ الحصة (429 / RESOURCE_EXHAUSTED / Quota exceeded) -> انتقل للنموذج التالي فوراً
                            if _is_quota_error(code, body):
                                last_err = exc
                                break

                            # 3) نموذج غير موجود (404) -> جرّب النموذج التالي في السلسلة
                            if code == 404:
                                last_err = exc
                                break

                            # 4) أخطاء صحة المفتاح أو الصلاحيات -> انتقل للمفتاح الاحتياطي التالي إن وجد
                            if _is_key_auth_error(code, body):
                                last_err = exc
                                key_failed = True
                                break

                            # 5) أخطاء الطلب الخاطئ (400) -> توقف فوراً
                            if _is_bad_request_error(code):
                                raise exc

                            # 6) أخطاء الخادم المؤقتة (500/502/503/504) أو انقطاع الشبكة/المهلة -> أعد المحاولة مرتين فقط
                            if _is_transient_http_error(code) or (code is None and _is_network_exc(exc)):
                                if transient_attempt < MAX_TRANSIENT_RETRIES:
                                    delay = TRANSIENT_RETRY_DELAYS[transient_attempt]
                                    transient_attempt += 1
                                    if not _sleep_cancelable(self, delay):
                                        return ""
                                    continue
                                raise exc

                            raise exc

                    if key_failed:
                        break
        except Exception:
            self.api_key = initial_key
            raise

        self.api_key = initial_key
        if last_err is not None:
            raise last_err
        ar = (getattr(self, "lang", "ar") == "ar")
        raise ValueError("فشلت جميع محاولات الاتصال بـ Gemini." if ar else "All Gemini connection attempts failed.")

    worker_cls.__init__ = wrapped_init
    worker_cls._raw_post_json = wrapped_raw_post
    worker_cls._call_gemini_with_fallback = wrapped_call_gemini_with_fallback


# ==============================================================================
# القسم 3: نافذة إدارة المفاتيح الاحتياطية + ربطها بـ AISettingsDialog
# ==============================================================================

class BackupKeysDialog(QDialog):
    """نافذة احترافية مستقلة لإضافة/حذف/ترتيب مفاتيح Gemini الاحتياطية."""

    def __init__(self, primary_key: str = "", parent: QWidget | None = None):
        super().__init__(parent)
        app_cfg = load_app_settings() or {}
        self.theme = app_cfg.get("theme", "pearl_day")
        self.lang = app_cfg.get("language", "ar")
        self.primary_key = primary_key.strip()
        self.keys: list[str] = get_backup_gemini_keys()
        self._reveal = False

        ar = (self.lang == "ar")
        self.setWindowTitle("🔑 إدارة مفاتيح Gemini الاحتياطية" if ar else "🔑 Backup Gemini API Keys")
        self.setLayoutDirection(
            Qt.LayoutDirection.RightToLeft if is_rtl(self.lang) else Qt.LayoutDirection.LeftToRight
        )
        self.resize(470, 340)
        self.setStyleSheet(get_dialog_stylesheet(self.theme))
        self._build_ui()
        self._reload_list()

    def _build_ui(self) -> None:
        ar = (self.lang == "ar")
        v = QVBoxLayout(self)
        v.setSpacing(10)
        v.setContentsMargins(16, 16, 16, 16)

        info = QLabel(
            "عند انتهاء الحصة على كل النماذج بالمفتاح الأساسي أو تعذره، سينتقل التطبيق تلقائياً للمفاتيح التالية:"
            if ar else "If quota runs out on all models or the primary key fails, backup keys are rotated in order:",
            self,
        )
        info.setWordWrap(True)
        v.addWidget(info)

        add_row = QHBoxLayout()
        self.txt_new_key = QLineEdit(self)
        self.txt_new_key.setEchoMode(QLineEdit.EchoMode.Password)
        self.txt_new_key.setPlaceholderText(
            "أدخل مفتاح Gemini احتياطي (AIza...)..." if ar else "Enter backup key (AIza...)..."
        )
        self.txt_new_key.returnPressed.connect(self._add_key)

        b_eye = QPushButton("👁️", self)
        b_eye.setFixedWidth(36)
        b_eye.setCheckable(True)
        b_eye.setAutoDefault(False)
        b_eye.toggled.connect(self._toggle_eye)

        b_add = QPushButton("➕ إضافة" if ar else "➕ Add", self)
        b_add.setAutoDefault(False)
        b_add.clicked.connect(self._add_key)

        add_row.addWidget(self.txt_new_key, 1)
        add_row.addWidget(b_eye)
        add_row.addWidget(b_add)
        v.addLayout(add_row)

        self.list_w = QListWidget(self)
        v.addWidget(self.list_w, 1)

        ctrl_row = QHBoxLayout()
        b_up = QPushButton("⬆️", self)
        b_up.setFixedWidth(40)
        b_up.setAutoDefault(False)
        b_up.setToolTip("أعلى" if ar else "Move Up")
        b_up.clicked.connect(lambda: self._move(-1))

        b_down = QPushButton("⬇️", self)
        b_down.setFixedWidth(40)
        b_down.setAutoDefault(False)
        b_down.setToolTip("أسفل" if ar else "Move Down")
        b_down.clicked.connect(lambda: self._move(1))

        b_del = QPushButton("🗑️ حذف المحدد" if ar else "🗑️ Remove", self)
        b_del.setAutoDefault(False)
        b_del.setProperty("class", "DangerBtn")
        b_del.clicked.connect(self._remove_selected)

        b_cancel = QPushButton("إلغاء" if ar else "Cancel", self)
        b_cancel.setAutoDefault(False)
        b_cancel.clicked.connect(self.reject)

        b_save = QPushButton("حفظ ✓" if ar else "Save ✓", self)
        b_save.setAutoDefault(False)
        b_save.clicked.connect(self._save_and_close)

        ctrl_row.addWidget(b_up)
        ctrl_row.addWidget(b_down)
        ctrl_row.addWidget(b_del)
        ctrl_row.addStretch()
        ctrl_row.addWidget(b_cancel)
        ctrl_row.addWidget(b_save)
        v.addLayout(ctrl_row)

    def _toggle_eye(self, checked: bool) -> None:
        self._reveal = checked
        self.txt_new_key.setEchoMode(QLineEdit.EchoMode.Normal if checked else QLineEdit.EchoMode.Password)
        self._reload_list()

    def _mask_key(self, key: str) -> str:
        if self._reveal or len(key) <= 10:
            return key
        return f"{key[:6]}{'•' * 8}{key[-4:]}"

    def _reload_list(self) -> None:
        self.list_w.clear()
        for idx, k in enumerate(self.keys, start=1):
            item = QListWidgetItem(f"#{idx}  {self._mask_key(k)}")
            item.setData(Qt.ItemDataRole.UserRole, k)
            self.list_w.addItem(item)

    def _add_key(self) -> None:
        ar = (self.lang == "ar")
        k = self.txt_new_key.text().strip()
        if not k:
            return
        if (self.primary_key and k == self.primary_key) or k in self.keys:
            QMessageBox.information(
                self,
                "تنبيه" if ar else "Info",
                "هذا المفتاح مضاف مسبقاً." if ar else "Key already exists.",
            )
            return
        self.keys.append(k)
        self.txt_new_key.clear()
        self._reload_list()

    def _remove_selected(self) -> None:
        row = self.list_w.currentRow()
        if 0 <= row < len(self.keys):
            self.keys.pop(row)
            self._reload_list()

    def _move(self, delta: int) -> None:
        row = self.list_w.currentRow()
        target = row + delta
        if 0 <= row < len(self.keys) and 0 <= target < len(self.keys):
            self.keys[row], self.keys[target] = self.keys[target], self.keys[row]
            self._reload_list()
            self.list_w.setCurrentRow(target)

    def _save_and_close(self) -> None:
        ok, err = set_backup_gemini_keys(self.keys)
        if not ok:
            QMessageBox.warning(self, "Keyring", err)
            return
        self.accept()


def enable_gemini_fallback_settings(ns: dict[str, Any]) -> None:
    """توسيع ai_settings.py لإضافة النماذج وخيارات التفعيل والمفاتيح الاحتياطية."""
    if ns.get("_gemini_fallback_settings_patched"):
        return
    ns["_gemini_fallback_settings_patched"] = True

    # 1) إضافة نماذج السلسلة لقائمة Gemini الافتراضية
    default_models = ns.get("DEFAULT_MODELS")
    if isinstance(default_models, dict):
        cur_list = list(default_models.get("gemini", []))
        merged = list(GEMINI_FALLBACK_CHAIN)
        for m in cur_list:
            if m not in merged:
                merged.append(m)
        default_models["gemini"] = merged

    # 2) توسيع load_ai_config لحفظ وقراءة خيار التفعيل وتدوير المفاتيح
    orig_load = ns["load_ai_config"]
    safe_load_json = ns["_safe_load_json"]
    cfg_file = ns["AI_CONFIG_FILE"]

    def wrapped_load_ai_config() -> dict:
        cfg = orig_load()
        raw = safe_load_json(cfg_file, {})
        if isinstance(raw, dict):
            cfg["gemini_fallback_enabled"] = bool(raw.get("gemini_fallback_enabled", True))
            cfg["gemini_key_rotation_enabled"] = bool(raw.get("gemini_key_rotation_enabled", True))
        else:
            cfg["gemini_fallback_enabled"] = True
            cfg["gemini_key_rotation_enabled"] = True
        return cfg

    ns["load_ai_config"] = wrapped_load_ai_config

    # 3) توسيع AISettingsDialog بإضافة خيارات التبديل والمفاتيح الاحتياطية
    dlg_cls = ns["AISettingsDialog"]
    if not getattr(dlg_cls, "_gemini_fallback_dlg_patched", False):
        dlg_cls._gemini_fallback_dlg_patched = True
        orig_init = dlg_cls.__init__
        orig_load_fields = dlg_cls._load_provider_fields
        orig_save = dlg_cls._save_and_close

        def _find_form_layout(dlg: QDialog) -> QFormLayout | None:
            forms = dlg.findChildren(QFormLayout)
            return forms[0] if forms else None

        def wrapped_dlg_init(self, *args, **kwargs) -> None:
            orig_init(self, *args, **kwargs)
            ar = (self.lang == "ar")

            self.setMinimumSize(max(self.minimumWidth(), 540), max(self.minimumHeight(), 520))
            self.setMaximumSize(16777215, 16777215)
            self.resize(max(self.width(), 540), max(self.height(), 520))

            form = _find_form_layout(self)
            parent_box = form.parentWidget() if form and form.parentWidget() else self

            self.chk_gemini_fallback = QCheckBox(
                "🔄 التبديل التلقائي للنماذج عند انتهاء الحصة (Model Fallback)"
                if ar else "🔄 Auto-switch Gemini models on quota limit (Fallback)",
                parent_box,
            )
            self.chk_gemini_fallback.setChecked(bool(self.ai_cfg.get("gemini_fallback_enabled", True)))

            rot_row = QHBoxLayout()
            self.chk_key_rotation = QCheckBox(
                "تدوير المفاتيح الاحتياطية" if ar else "Rotate Backup Keys",
                parent_box,
            )
            self.chk_key_rotation.setChecked(bool(self.ai_cfg.get("gemini_key_rotation_enabled", True)))

            self.btn_backup_keys = QPushButton(parent_box)
            self.btn_backup_keys.setAutoDefault(False)
            self.btn_backup_keys.clicked.connect(lambda: _open_backups(self))
            rot_row.addWidget(self.chk_key_rotation)
            rot_row.addWidget(self.btn_backup_keys)

            if isinstance(form, QFormLayout):
                form.addRow("", self.chk_gemini_fallback)
                form.addRow("", rot_row)
            elif self.layout() is not None:
                self.layout().addWidget(self.chk_gemini_fallback)
                self.layout().addLayout(rot_row)

            combo = getattr(self, "combo_provider", None)
            current_pid = combo.currentData() if combo is not None else "gemini"
            _sync_gemini_controls(self, current_pid)

        def _refresh_backup_btn_text(dlg) -> None:
            ar = (dlg.lang == "ar")
            cnt = len(get_backup_gemini_keys())
            dlg.btn_backup_keys.setText(
                f"🔑 المفاتيح الاحتياطية ({cnt})" if ar else f"🔑 Backup Keys ({cnt})"
            )

        def _open_backups(dlg) -> None:
            key_edit = getattr(dlg, "txt_api_key", None)
            primary = key_edit.text() if key_edit is not None else ""
            sub = BackupKeysDialog(primary, dlg)
            sub.exec()
            _refresh_backup_btn_text(dlg)

        def _sync_gemini_controls(dlg, pid: str) -> None:
            is_gem = (pid == "gemini")
            if hasattr(dlg, "chk_gemini_fallback"):
                dlg.chk_gemini_fallback.setVisible(is_gem)
                dlg.chk_key_rotation.setVisible(is_gem)
                dlg.btn_backup_keys.setVisible(is_gem)
                if is_gem:
                    _refresh_backup_btn_text(dlg)

        def wrapped_load_fields(self, pid: str) -> None:
            orig_load_fields(self, pid)
            _sync_gemini_controls(self, pid)

        def wrapped_save_and_close(self) -> None:
            if hasattr(self, "chk_gemini_fallback"):
                self.ai_cfg["gemini_fallback_enabled"] = self.chk_gemini_fallback.isChecked()
            if hasattr(self, "chk_key_rotation"):
                self.ai_cfg["gemini_key_rotation_enabled"] = self.chk_key_rotation.isChecked()
            orig_save(self)

        dlg_cls.__init__ = wrapped_dlg_init
        dlg_cls._load_provider_fields = wrapped_load_fields
        dlg_cls._save_and_close = wrapped_save_and_close


# ==============================================================================
# القسم 4: عرض إشعار النموذج الفعلي في الواجهة (AIChatPanel + StatusBar)
# ==============================================================================

def enable_gemini_fallback_ui(panel_cls: type) -> None:
    """إظهار إشعار خفيف في الواجهة وشريط الحالة عند حدوث تحويل تلقائي للنموذج."""
    if getattr(panel_cls, "_gemini_fallback_ui_patched", False):
        return
    panel_cls._gemini_fallback_ui_patched = True

    orig_init = panel_cls.__init__
    orig_start_worker = panel_cls._start_chat_worker
    orig_on_reply = panel_cls._on_reply_ready
    orig_set_theme = panel_cls.set_theme_and_language

    def _style_notice_label(lbl: QLabel, theme: str) -> None:
        if theme == "pearl_day":
            lbl.setStyleSheet(
                "background-color: #FEF3C7; color: #92400E; border: 1px solid #F59E0B; "
                "border-radius: 8px; padding: 4px 8px; font-size: 11px; font-weight: bold;"
            )
        else:
            lbl.setStyleSheet(
                "background-color: #29200A; color: #FDE68A; border: 1px solid #D97706; "
                "border-radius: 8px; padding: 4px 8px; font-size: 11px; font-weight: bold;"
            )

    def wrapped_panel_init(self, *args, **kwargs) -> None:
        orig_init(self, *args, **kwargs)
        lbl = QLabel("", self)
        lbl.setWordWrap(True)
        lbl.hide()
        _style_notice_label(lbl, getattr(self, "theme", "pearl_day"))
        self._lbl_fallback_notice = lbl

        timer = QTimer(self)
        timer.setSingleShot(True)
        timer.timeout.connect(lbl.hide)
        self._fallback_notice_timer = timer

        if self.layout() is not None:
            try:
                self.layout().insertWidget(max(0, self.layout().count() - 1), lbl)
            except Exception:
                pass

    def wrapped_start_worker(self, prompt_for_ai: str, img_path: str | None, file_path: str | None = None) -> None:
        if hasattr(self, "_fallback_notice_timer"):
            self._fallback_notice_timer.stop()
        if hasattr(self, "_lbl_fallback_notice"):
            self._lbl_fallback_notice.hide()
        orig_start_worker(self, prompt_for_ai, img_path, file_path)

    def wrapped_on_reply(self, raw_reply: str) -> None:
        wk = self.sender() or getattr(self, "_worker", None)
        provider = getattr(wk, "provider", "") if wk is not None else ""
        notice = getattr(wk, "fallback_notice", "") if wk is not None else ""
        used_model = getattr(wk, "used_model", "") if wk is not None else ""

        orig_on_reply(self, raw_reply)

        if notice and hasattr(self, "_lbl_fallback_notice"):
            self._lbl_fallback_notice.setText(notice)
            self._lbl_fallback_notice.show()
            if hasattr(self, "_fallback_notice_timer"):
                self._fallback_notice_timer.start(12000)

        ed = getattr(self, "editor_ref", None)
        status_lbl = getattr(ed, "status_info_label", None) if ed is not None else None
        if status_lbl is not None and provider == "gemini":
            if notice:
                status_lbl.setText(notice)
            elif used_model:
                status_lbl.setText(f"Gemini: {used_model}")

    def wrapped_set_theme(self, theme: str, lang: str) -> None:
        orig_set_theme(self, theme, lang)
        if hasattr(self, "_lbl_fallback_notice"):
            _style_notice_label(self._lbl_fallback_notice, theme)

    panel_cls.__init__ = wrapped_panel_init
    panel_cls._start_chat_worker = wrapped_start_worker
    panel_cls._on_reply_ready = wrapped_on_reply
    panel_cls.set_theme_and_language = wrapped_set_theme