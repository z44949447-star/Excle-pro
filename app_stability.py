"""
app_stability.py
نظام الاستقرار والتشخيص الذاتي المركزي للتطبيق (نسخة مطورة شاملة)
يُثبّت مرة واحدة في الملف الرئيسي (main.py) ويراقب كامل التطبيق تلقائيًا.

المميزات الرئيسية:
1. فصل السجلات إلى مسارين مستقلين تمامًا:
   - سجل الأخطاء الحرجة (critical_errors.log)
   - سجل الأداء والتحسينات (performance_improvements.log)
2. تدوير تلقائي لحجم الملفات (RotatingFileHandler) لمنع تضخمها.
3. التفعيل الفعلي لـ qInstallMessageHandler و threading.excepthook و sys.excepthook.
4. كاشف تجمد الواجهة الرسومية (UI Freeze Watchdog) في خيط مستقل.
5. مراقب الذاكرة الفعلي (RAM بالميجابايت) وعدد الكائنات مع تنظيف ذكي.
6. فحص ذاتي تلقائي للبيئة والصلاحيات عند بدء التشغيل.
7. منع إغراق السجل بالأخطاء المتكررة (Error Deduplication).
8. أدوات ربط مرنة لوضعها في منتصف أي ملف أو دالة (@track_performance, measure_block, safe_step).
9. دوال قراءة جاهزة لعرض السجلين في قائمتين منفصلتين داخل واجهة PySide6.
"""

import sys
import os
import time
import logging
import traceback
import threading
import gc
from collections import deque
from contextlib import contextmanager
from functools import wraps
from logging.handlers import RotatingFileHandler
from datetime import datetime

from PySide6.QtWidgets import QMessageBox, QApplication
from PySide6.QtCore import QTimer, QObject, Signal, qInstallMessageHandler, QtMsgType

# محاولة استيراد psutil لقياس الرام بدقة (اختياري - يعمل النظام بدونه أيضًا)
try:
    import psutil
    HAS_PSUTIL = True
except ImportError:
    HAS_PSUTIL = False


class StabilityManager(QObject):
    """مدير الاستقرار والأداء المركزي"""

    # إشارات لتحديث الواجهة الرسومية مباشرة عند تسجيل حدث جديد
    critical_logged = Signal(str)
    improvement_logged = Signal(str)

    def __init__(
        self,
        app_name: str = "MyAIEmployeeApp",
        slow_threshold_ms: float = 800.0,
        freeze_threshold_sec: float = 2.0,
        memory_warning_mb: float = 600.0,
    ):
        super().__init__()
        self.app_name = app_name
        self.slow_threshold_ms = slow_threshold_ms
        self.freeze_threshold_sec = freeze_threshold_sec
        self.memory_warning_mb = memory_warning_mb

        # مجلد السجلات
        self.log_dir = os.path.join(os.path.expanduser("~"), f".{self.app_name}", "logs")
        os.makedirs(self.log_dir, exist_ok=True)

        self.critical_log_path = os.path.join(self.log_dir, "critical_errors.log")
        self.improvement_log_path = os.path.join(self.log_dir, "performance_improvements.log")

        # ذاكرة مؤقتة داخل التطبيق لسرعة العرض في القائمتين
        self._critical_buffer = deque(maxlen=500)
        self._improvement_buffer = deque(maxlen=500)

        # منع تكرار نفس الخطأ المتطابق خلال فترة قصيرة
        self._recent_signatures = {}
        self._dedup_window_sec = 30.0
        self._lock = threading.Lock()

        # متغيرات مراقبة تجمد الواجهة
        self._last_ui_heartbeat = time.monotonic()
        self._watchdog_running = False
        self._heartbeat_timer = None
        self._memory_timer = None

        # تهيئة الأنظمة
        self._setup_dual_loggers()
        self._setup_all_exception_hooks()
        self._run_startup_self_diagnostics()
        self._start_monitors()

    # ========================================================================
    # 1. إعداد السجلين المنفصلين (الأخطاء الحرجة + الأداء والتحسينات)
    # ========================================================================

    def _setup_dual_loggers(self):
        """إعداد مسجلين مستقلين تمامًا مع تدوير تلقائي للملفات"""
        formatter = logging.Formatter(
            "%(asctime)s | %(levelname)s | %(filename)s:%(lineno)d | %(message)s",
            datefmt="%Y-%m-%d %H:%M:%S",
        )

        # --- المسجل الأول: الأخطاء الحرجة فقط ---
        self.critical_logger = logging.getLogger(f"{self.app_name}.critical")
        self.critical_logger.setLevel(logging.ERROR)
        self.critical_logger.propagate = False
        if not self.critical_logger.handlers:
            crit_file = RotatingFileHandler(
                self.critical_log_path, maxBytes=3 * 1024 * 1024, backupCount=3, encoding="utf-8"
            )
            crit_file.setFormatter(formatter)
            console = logging.StreamHandler()
            console.setFormatter(formatter)
            self.critical_logger.addHandler(crit_file)
            self.critical_logger.addHandler(console)

        # --- المسجل الثاني: الأداء والتحسينات والاكتشافات التلقائية ---
        self.improvement_logger = logging.getLogger(f"{self.app_name}.improvements")
        self.improvement_logger.setLevel(logging.INFO)
        self.improvement_logger.propagate = False
        if not self.improvement_logger.handlers:
            imp_file = RotatingFileHandler(
                self.improvement_log_path, maxBytes=3 * 1024 * 1024, backupCount=3, encoding="utf-8"
            )
            imp_file.setFormatter(formatter)
            self.improvement_logger.addHandler(imp_file)

        self.log_improvement(f"تم بدء تشغيل نظام المراقبة الذاتي للتطبيق ({self.app_name}).")

    # ========================================================================
    # 2. مصائد الأخطاء الشاملة (Main Thread + Background Threads + Qt)
    # ========================================================================

    def _setup_all_exception_hooks(self):
        """ربط جميع مصادر الأخطاء غير المتوقعة في بايثون و PyQt"""

        # أ) أخطاء الخيط الرئيسي
        def handle_main_exception(exc_type, exc_value, exc_traceback):
            if issubclass(exc_type, KeyboardInterrupt):
                sys.__excepthook__(exc_type, exc_value, exc_traceback)
                return

            tb_text = "".join(traceback.format_exception(exc_type, exc_value, exc_traceback))
            self.log_critical(
                title=f"خطأ حرج غير متوقع ({exc_type.__name__})",
                details=str(exc_value),
                traceback_text=tb_text,
                show_popup=True,
            )

        sys.excepthook = handle_main_exception

        # ب) أخطاء الخيوط الخلفية (مهم جدًا لمهام الذكاء الاصطناعي والعمليات الخلفية)
        def handle_thread_exception(args):
            if issubclass(args.exc_type, SystemExit):
                return
            tb_text = "".join(
                traceback.format_exception(args.exc_type, args.exc_value, args.exc_traceback)
            )
            thread_name = args.thread.name if args.thread else "UnknownThread"
            self.log_critical(
                title=f"فشل في خيط خلفي [{thread_name}] ({args.exc_type.__name__})",
                details=str(args.exc_value),
                traceback_text=tb_text,
                show_popup=False,
            )

        threading.excepthook = handle_thread_exception

        # ج) رسائل وتحذيرات PyQt الداخلية
        def handle_qt_message(msg_type, context, message):
            loc = f"{context.file}:{context.line}" if context and context.file else "QtInternal"
            if msg_type in (QtMsgType.QtCriticalMsg, QtMsgType.QtFatalMsg):
                self.log_critical(
                    title="خطأ داخلي في واجهة Qt",
                    details=f"{message} ({loc})",
                    show_popup=False,
                )
            elif msg_type == QtMsgType.QtWarningMsg:
                self.log_improvement(
                    f"[تحذير واجهة Qt] {message} | المصدر: {loc} | التوصية: مراجعة ربط الإشارات أو خصائص العنصر."
                )

        qInstallMessageHandler(handle_qt_message)

    # ========================================================================
    # 3. الاكتشاف الذاتي التلقائي عند بدء التشغيل
    # ========================================================================

    def _run_startup_self_diagnostics(self):
        """فحص تلقائي للبيئة والصلاحيات والمكتبات دون تدخل بشري"""
        try:
            # فحص صلاحية الكتابة في مجلد البيانات
            test_file = os.path.join(self.log_dir, ".write_test")
            with open(test_file, "w", encoding="utf-8") as f:
                f.write("ok")
            os.remove(test_file)
        except Exception as e:
            self.log_critical(
                title="مشكلة في صلاحيات الكتابة على القرص",
                details=str(e),
                show_popup=False,
            )

        # تنبيه إذا كانت مكتبة psutil غير مثبتة
        if not HAS_PSUTIL:
            self.log_improvement(
                "[تحسين البيئة] مكتبة psutil غير مثبتة؛ يتم قياس الذاكرة بعدد الكائنات فقط. "
                "التوصية: تثبيت psutil لقياس استهلاك الرام الفعلي بالميجابايت بدقة."
            )

    # ========================================================================
    # 4. مراقبة تجمد الواجهة والذاكرة تلقائيًا أثناء التشغيل
    # ========================================================================

    def _start_monitors(self):
        """تشغيل مؤقت نبض الواجهة ومراقب الذاكرة"""
        app = QApplication.instance()
        if app is not None:
            # نبض الخيط الرئيسي كل 500 مللي ثانية
            self._heartbeat_timer = QTimer()
            self._heartbeat_timer.timeout.connect(self._update_ui_heartbeat)
            self._heartbeat_timer.start(500)

            # فحص الذاكرة كل دقيقتين
            self._memory_timer = QTimer()
            self._memory_timer.timeout.connect(self._check_memory_health)
            self._memory_timer.start(120_000)

        # خيط مستقل يراقب هل توقف نبض الواجهة (UI Freeze)
        self._watchdog_running = True
        watchdog_thread = threading.Thread(
            target=self._ui_freeze_watchdog_loop, name="UI_Freeze_Watchdog", daemon=True
        )
        watchdog_thread.start()

    def _update_ui_heartbeat(self):
        self._last_ui_heartbeat = time.monotonic()

    def _ui_freeze_watchdog_loop(self):
        """يكتشف تجمد الواجهة تلقائيًا حتى لو لم يُغلق التطبيق"""
        already_reported = False
        while self._watchdog_running:
            time.sleep(0.5)
            if QApplication.instance() is None:
                continue

            delay = time.monotonic() - self._last_ui_heartbeat
            if delay > self.freeze_threshold_sec:
                if not already_reported:
                    already_reported = True
                    self.log_improvement(
                        f"[تجمد مؤقت للواجهة] توقفت الواجهة عن الاستجابة لمدة {delay:.2f} ثانية. "
                        f"التوصية: نقل العمليات الثقيلة أو طلبات الذكاء الاصطناعي إلى خيط خلفي (QThread)."
                    )
            else:
                already_reported = False

    def _check_memory_health(self):
        """فحص استهلاك الرام وعدد الكائنات وتنظيف غير المستخدم"""
        try:
            obj_count = len(gc.get_objects())
            ram_mb = None

            if HAS_PSUTIL:
                process = psutil.Process(os.getpid())
                ram_mb = process.memory_info().rss / (1024 * 1024)

            if ram_mb is not None and ram_mb > self.memory_warning_mb:
                collected = gc.collect()
                self.log_improvement(
                    f"[استهلاك ذاكرة مرتفع] الذاكرة المستخدمة {ram_mb:.1f} MB (الحد {self.memory_warning_mb} MB). "
                    f"تم تحرير {collected} كائن. التوصية: مراجعة البيانات المخزنة مؤقتًا أو إغلاق الجداول غير المستخدمة."
                )
            elif obj_count > 60_000:
                collected = gc.collect()
                self.log_improvement(
                    f"[تضخم كائنات الذاكرة] عدد الكائنات وصل إلى {obj_count}. "
                    f"تم تنظيف {collected} كائن تلقائيًا. التوصية: التأكد من استدعاء deleteLater() للنوافذ المغلقة."
                )
        except Exception as e:
            self.critical_logger.error(f"فشل فحص الذاكرة: {e}")

    # ========================================================================
    # 5. دوال التسجيل الذكية (مع منع التكرار المزعج)
    # ========================================================================

    def _is_duplicate(self, signature: str) -> bool:
        now = time.monotonic()
        with self._lock:
            last_time = self._recent_signatures.get(signature)
            if last_time and (now - last_time) < self._dedup_window_sec:
                return True
            if len(self._recent_signatures) >= 2000:
                self._recent_signatures = {key: value for key, value in self._recent_signatures.items() if now - value < self._dedup_window_sec}
                if len(self._recent_signatures) >= 2000:
                    self._recent_signatures.pop(next(iter(self._recent_signatures)))
            self._recent_signatures[signature] = now
            return False

    def log_critical(
        self,
        title: str,
        details: str = "",
        traceback_text: str = "",
        show_popup: bool = False,
    ):
        """تسجيل في قائمة (الأخطاء الحرجة) فقط"""
        sig = f"CRIT:{title}:{details}"
        if self._is_duplicate(sig):
            return

        timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        full_entry = f"[{timestamp}] {title}"
        if details:
            full_entry += f" | التفاصيل: {details}"
        if traceback_text:
            full_entry += f"\n{traceback_text.strip()}"

        self.critical_logger.error(full_entry)
        self._critical_buffer.append(full_entry)
        self.critical_logged.emit(full_entry)

        if show_popup:
            self._show_friendly_popup(title, details)

    def log_improvement(self, message: str):
        """تسجيل في قائمة (الأداء والتحسينات) فقط"""
        sig = f"IMP:{message[:80]}"
        if self._is_duplicate(sig):
            return

        timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        full_entry = f"[{timestamp}] {message}"

        self.improvement_logger.info(full_entry)
        self._improvement_buffer.append(full_entry)
        self.improvement_logged.emit(full_entry)

    def _show_friendly_popup(self, title: str, details: str):
        """عرض نافذة واضحة للمستخدم دون إغلاق التطبيق قسرًا"""
        if "Memory" in details or "memory" in details:
            user_msg = "نفدت الذاكرة المتاحة. يُرجى إغلاق بعض النوافذ أو تقليل حجم البيانات المفتوحة."
        elif "Permission" in details or "denied" in details:
            user_msg = "لا توجد صلاحية للوصول إلى الملف. تأكد من أنه غير مفتوح في برنامج آخر."
        elif "FileNotFound" in details:
            user_msg = "الملف المطلوب غير موجود أو تم تغيير مساره."
        else:
            user_msg = "حدث خطأ غير متوقع، لكن تم احتواؤه وتسجيله في قائمة الأخطاء الحرجة."

        try:
            app = QApplication.instance()
            if app and threading.current_thread() is threading.main_thread():
                msg_box = QMessageBox()
                msg_box.setIcon(QMessageBox.Icon.Critical)
                msg_box.setWindowTitle(title)
                msg_box.setText(user_msg)
                if details:
                    msg_box.setDetailedText(details)
                msg_box.exec()
        except Exception:
            pass

    # ========================================================================
    # 6. دوال جلب السجلات للواجهة (زر الأخطاء الحرجة / زر التحسينات)
    # ========================================================================

    def get_critical_logs(self, limit: int = 200) -> list[str]:
        """إرجاع قائمة الأخطاء الحرجة فقط لعرضها عند الضغط على زر الأخطاء الحرجة"""
        if self._critical_buffer:
            return list(self._critical_buffer)[-limit:]
        return self._read_tail(self.critical_log_path, limit)

    def get_improvement_logs(self, limit: int = 200) -> list[str]:
        """إرجاع قائمة الأداء والتحسينات فقط لعرضها عند الضغط على زر التحسينات"""
        if self._improvement_buffer:
            return list(self._improvement_buffer)[-limit:]
        return self._read_tail(self.improvement_log_path, limit)

    def clear_critical_logs(self):
        """مسح سجل الأخطاء الحرجة"""
        self._critical_buffer.clear()
        open(self.critical_log_path, "w", encoding="utf-8").close()

    def clear_improvement_logs(self):
        """مسح سجل الأداء والتحسينات"""
        self._improvement_buffer.clear()
        open(self.improvement_log_path, "w", encoding="utf-8").close()

    @staticmethod
    def _read_tail(path: str, limit: int) -> list[str]:
        if not os.path.exists(path):
            return []
        try:
            with open(path, "r", encoding="utf-8") as f:
                return [line.rstrip("\n") for line in f.readlines()[-limit:]]
        except Exception:
            return []


# ============================================================================
# أدوات الربط السريع في أي ملف (بداية الملف أو منتصف أي دالة)
# ============================================================================

_stability_manager: StabilityManager | None = None


def install_stability_hooks(
    app_name: str = "MyAIEmployeeApp",
    slow_threshold_ms: float = 800.0,
    freeze_threshold_sec: float = 2.0,
    memory_warning_mb: float = 600.0,
) -> StabilityManager:
    """تُستدعى مرة واحدة في main.py لبدء المراقبة الشاملة"""
    global _stability_manager
    if _stability_manager is None:
        _stability_manager = StabilityManager(
            app_name=app_name,
            slow_threshold_ms=slow_threshold_ms,
            freeze_threshold_sec=freeze_threshold_sec,
            memory_warning_mb=memory_warning_mb,
        )
    return _stability_manager


def get_stability() -> StabilityManager:
    """الحصول على مدير الاستقرار في أي ملف من ملفات المشروع"""
    if _stability_manager is None:
        return install_stability_hooks()
    return _stability_manager


def track_performance(threshold_ms: float | None = None, tip: str = ""):
    """
    مزخرف (Decorator) يوضع فوق أي دالة في أي ملف لاكتشاف البطء تلقائيًا:
        @track_performance(threshold_ms=500, tip="حاول تقليل عدد الحلقات")
        def heavy_function():
            ...
    """
    def decorator(func):
        @wraps(func)
        def wrapper(*args, **kwargs):
            mgr = get_stability()
            limit = threshold_ms if threshold_ms is not None else mgr.slow_threshold_ms
            start = time.perf_counter()
            try:
                return func(*args, **kwargs)
            finally:
                elapsed_ms = (time.perf_counter() - start) * 1000
                if elapsed_ms > limit:
                    advice = f" | التوصية: {tip}" if tip else ""
                    mgr.log_improvement(
                        f"[بطء في دالة] '{func.__qualname__}' استغرقت {elapsed_ms:.1f} ms "
                        f"(الحد المسموح {limit:.0f} ms){advice}"
                    )
        return wrapper
    return decorator


@contextmanager
def measure_block(step_name: str, threshold_ms: float | None = None, tip: str = ""):
    """
    يُستخدم في منتصف أي ملف لقياس جزء محدد من الكود دون تعديل هيكله:
        with measure_block("تحليل رد الذكاء الاصطناعي", threshold_ms=1000):
            ...
    """
    mgr = get_stability()
    limit = threshold_ms if threshold_ms is not None else mgr.slow_threshold_ms
    start = time.perf_counter()
    try:
        yield
    finally:
        elapsed_ms = (time.perf_counter() - start) * 1000
        if elapsed_ms > limit:
            advice = f" | التوصية: {tip}" if tip else ""
            mgr.log_improvement(
                f"[بطء في خطوة] '{step_name}' استغرقت {elapsed_ms:.1f} ms "
                f"(الحد المسموح {limit:.0f} ms){advice}"
            )


@contextmanager
def safe_step(step_name: str, is_critical: bool = True, show_popup: bool = False):
    """
    يُستخدم في منتصف أي ملف لحماية خطوة حساسة من إسقاط التطبيق وتسجيلها في القائمة المناسبة:
        with safe_step("حفظ بيانات العميل", is_critical=True):
            ...
    """
    mgr = get_stability()
    try:
        yield
    except Exception as exc:
        tb_text = traceback.format_exc()
        if is_critical:
            mgr.log_critical(
                title=f"فشل في خطوة: {step_name}",
                details=str(exc),
                traceback_text=tb_text,
                show_popup=show_popup,
            )
        else:
            mgr.log_improvement(
                f"[تعثر غير حرج في '{step_name}'] {exc} | التوصية: إضافة معالجة بديلة لهذه الحالة."
            )


if __name__ == "__main__":
    app = QApplication(sys.argv)
    stability = install_stability_hooks("TestAIEmployee", slow_threshold_ms=100)

    # 1. اختبار قياس خطوة بطيئة في منتصف الكود
    with measure_block("تجهيز البيانات", threshold_ms=50, tip="استخدم التخزين المؤقت"):
        time.sleep(0.08)

    # 2. اختبار خطوة محمية تسجل في الأخطاء الحرجة دون إغلاق البرنامج
    with safe_step("الاتصال بخدمة خارجية", is_critical=True):
        _ = 10 / 0

    print("=== قائمة الأخطاء الحرجة ===")
    for item in stability.get_critical_logs():
        print(item)

    print("\n=== قائمة الأداء والتحسينات ===")
    for item in stability.get_improvement_logs():
        print(item)
