"""
net_retry.py
إعادة محاولة موحدة لأخطاء الشبكة العابرة (انقطاع مؤقت، مهلة، 5xx/408/429).

- لا تعتمد على Qt ولا على مكتبات خارجية (تستخدم requests فقط إذا كانت مثبتة).
- تدعم الإلغاء أثناء الانتظار حتى لا تتجمد الواجهة عند إيقاف الطلب.
- الأخطاء غير العابرة (401, 403, 404, 400) لا تُعاد محاولتها أبداً.
"""

from __future__ import annotations

import errno
import random
import socket
import time
import urllib.error

RETRYABLE_HTTP = frozenset({408, 425, 429, 500, 502, 503, 504})
DEFAULT_ATTEMPTS = 3
DEFAULT_BASE_DELAY = 0.8
DEFAULT_MAX_DELAY = 8.0

_TRANSIENT_ERRNOS = frozenset({
    errno.ECONNRESET,
    errno.ECONNABORTED,
    errno.ETIMEDOUT,
    errno.EPIPE,
    errno.ENETUNREACH,
    errno.EHOSTUNREACH,
})


class HttpStatusError(Exception):
    """خطأ HTTP يحمل رمز الحالة حتى يمكن تحديد قابلية إعادة المحاولة."""

    def __init__(self, code: int, body: str = ""):
        self.code = int(code)
        self.body = str(body or "")
        super().__init__(f"HTTP {self.code}")


def backoff_delay(attempt: int, base: float = DEFAULT_BASE_DELAY, cap: float = DEFAULT_MAX_DELAY) -> float:
    """تأخير تصاعدي مع اهتزاز عشوائي بسيط: 0.8s ثم 1.6s ثم 3.2s ..."""
    raw = min(cap, base * (2 ** max(0, int(attempt))))
    return raw * (0.75 + random.random() * 0.5)


def is_transient_error(exc: BaseException) -> bool:
    """هل الخطأ عابر (يستحق إعادة المحاولة)؟"""
    if isinstance(exc, urllib.error.HTTPError):
        return False  # رمز الحالة يقرره is_retryable
    if isinstance(exc, (socket.timeout, TimeoutError, ConnectionError, urllib.error.URLError)):
        return True
    if isinstance(exc, OSError) and getattr(exc, "errno", None) in _TRANSIENT_ERRNOS:
        return True
    try:
        import requests
        if isinstance(exc, (
            requests.exceptions.Timeout,
            requests.exceptions.ConnectionError,
            requests.exceptions.ChunkedEncodingError,
        )):
            return True
    except ImportError:
        pass
    # بعض عملاء HTTP يرفعون أخطاء بأسماء مشابهة دون أن يكونوا من requests.
    name = type(exc).__name__.lower()
    return any(token in name for token in ("timeout", "connectionerror", "connecterror", "readerror"))


def is_retryable(exc: BaseException) -> bool:
    """خطأ شبكي عابر أو حالة HTTP قابلة لإعادة المحاولة."""
    if isinstance(exc, HttpStatusError):
        return exc.code in RETRYABLE_HTTP
    code = getattr(exc, "code", None)
    if isinstance(code, int) and code in RETRYABLE_HTTP:
        return True
    return is_transient_error(exc)


def sleep_cancellable(seconds: float, cancelled=None, step: float = 0.15) -> bool:
    """انتظار قابل للإلغاء. ترجع False إذا طُلب الإلغاء أثناء الانتظار."""
    deadline = time.monotonic() + max(0.0, seconds)
    while True:
        if cancelled is not None and cancelled():
            return False
        remaining = deadline - time.monotonic()
        if remaining <= 0:
            return True
        time.sleep(min(step, remaining))


def retry_call(
    func,
    *,
    attempts: int = DEFAULT_ATTEMPTS,
    base_delay: float = DEFAULT_BASE_DELAY,
    max_delay: float = DEFAULT_MAX_DELAY,
    cancelled=None,
    on_retry=None,
    retry_if=None,
):
    """
    تنفيذ func مع إعادة المحاولة عند الخطأ العابر.

    - func: دالة بلا وسائط تُرجع النتيجة أو ترفع استثناء.
    - cancelled: دالة ترجع True عند طلب الإلغاء (اختيارية).
    - on_retry: دالة (attempt_index, error, delay) اختيارية للتسجيل.
    - retry_if: دالة (error) لتحديد قابلية إعادة المحاولة بدل القاعدة الافتراضية.
    """
    predicate = retry_if or is_retryable
    total = max(1, int(attempts))
    for attempt in range(total):
        try:
            return func()
        except Exception as exc:
            last = attempt >= total - 1
            if last or (cancelled is not None and cancelled()) or not predicate(exc):
                raise
            delay = backoff_delay(attempt, base_delay, max_delay)
            if on_retry is not None:
                try:
                    on_retry(attempt, exc, delay)
                except Exception:
                    pass
            if not sleep_cancellable(delay, cancelled):
                raise
