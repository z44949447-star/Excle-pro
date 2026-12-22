"""
goose_bridge.py
إضافة Goose الاختيارية والمرنة (تعمل كميزة إضافية للذكاء الكبير أو كمزود مستقل):
1) فحص توفر أداة Goose + ربطها تلقائياً بمفتاح ونموذج الذكاء الكبير في التطبيق.
2) قائمة كاملة بتطبيقات الجهاز (برامج سطح المكتب + قائمة ابدأ + متجر ويندوز) مع زر تفعيل دائم وخيارات لكل تطبيق.
3) درع الأمان (Danger Guard) + إذن تشغيل عام للجلسة فقط + طلب إذن فوري عند استهداف تطبيق غير مفعّل.
4) مشغّل بث حي غير حاجز (بدون تجمد أو ضياع إشعار المهلة) مع إيقاع بصري واضح وزر إيقاف فوري.
5) دوال ربط مرنة بملفي ai_settings.py و ai_worker.py.
"""

from __future__ import annotations

import json
import os
import queue
import re
import shutil
import subprocess
import threading
import time
from typing import Any

from PySide6.QtCore import QObject, Qt, QThread, Signal, Slot
from PySide6.QtWidgets import (
    QAbstractItemView,
    QApplication,
    QComboBox,
    QDialog,
    QFileDialog,
    QFormLayout,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QMenu,
    QMessageBox,
    QPushButton,
    QTableWidget,
    QTableWidgetItem,
    QTextEdit,
    QVBoxLayout,
    QWidget,
)

from i18n import is_rtl
from theme_icons import get_base_dir, get_dialog_stylesheet, load_app_settings


LEGACY_GOOSE_PERMS_FILE = os.path.join(get_base_dir(), "goose_permissions.json")
GOOSE_APPS_FILE = os.path.join(get_base_dir(), "goose_app_permissions.json")

_STATE_LOCK = threading.RLock()
_SESSION_ALLOW_GOOSE = False  # إذن عام للجلسة الحالية فقط (في الذاكرة)
_DISCOVERED_APPS_CACHE: list[dict[str, Any]] | None = None

_DANGER_PATTERNS = [
    (
        r"(?:\brm\s+-[a-z]*[rf]|\brm\s+/|\bunlink\b|\bdel\s+(?:/[a-z]|[\"']?[a-z]:)|\berase\s+|\brmdir\b|\brd\s+/[sq])",
        "أمر حذف ملفات أو مجلدات خطير",
    ),
    (
        r"\b(?:remove-item|clear-content|format-volume|clear-disk|diskpart|bcdedit|net\s+user|net\s+localgroup|takeown)\b",
        "أمر نظام أو صلاحيات حساس",
    ),
    (
        r"\b(?:format\s+[a-z]:|cipher\s+/w|shutdown|restart-computer|stop-computer|reg\s+(?:delete|add)|taskkill\s+/f|stop-process\s+-force)\b",
        "أمر تعديل أو إيقاف أو تهيئة خطير",
    ),
    (
        r"(?:\b(?:curl|wget|irm|invoke-webrequest|invoke-restmethod)\b[^|\n]*\|\s*(?:sh|bash|iex|invoke-expression)|\b(?:iex|invoke-expression)\s*\()",
        "تنفيذ أوامر مباشرة من الإنترنت",
    ),
    (
        r"\b(?:os\.remove|os\.unlink|shutil\.rmtree|pathlib\.[^\n]*\.unlink)\b",
        "حذف ملفات برمجياً",
    ),
    (
        r"(?:حذف\s+(?:ملف|ملفات|مجلد|الكل)|امسح\s+(?:ملف|ملفات|مجلد)|فرمتة|إغلاق\s+الجهاز|إعادة\s+تشغيل\s+الجهاز|إيقاف\s+التشغيل|تعديل\s+الريجستري)",
        "طلب حذف أو تعديل حساس على النظام",
    ),
]

_APP_ALIASES: dict[str, tuple[str, ...]] = {
    "chrome.exe": ("chrome", "google chrome", "كروم", "جوجل كروم", "قوقل كروم"),
    "msedge.exe": ("edge", "microsoft edge", "إيدج", "ايدج"),
    "firefox.exe": ("firefox", "فايرفوكس"),
    "winword.exe": ("word", "ms word", "microsoft word", "وورد"),
    "excel.exe": ("excel", "ms excel", "microsoft excel", "اكسل", "إكسل"),
    "powerpnt.exe": ("powerpoint", "باوربوينت"),
    "notepad.exe": ("notepad", "المفكرة"),
    "calc.exe": ("calculator", "calc", "الحاسبة", "آلة حاسبة", "الة حاسبة"),
    "mspaint.exe": ("paint", "mspaint", "الرسام"),
    "explorer.exe": ("file explorer", "explorer", "مستكشف الملفات"),
    "cmd.exe": ("command prompt", "cmd", "موجه الأوامر"),
    "powershell.exe": ("powershell", "باورشل"),
    "code.exe": ("vs code", "vscode", "visual studio code", "فيجوال ستوديو كود"),
    "whatsapp.exe": ("whatsapp", "واتساب", "واتس اب"),
    "telegram.exe": ("telegram", "تيليجرام", "تليجرام"),
    "vlc.exe": ("vlc", "في إل سي"),
    "spotify.exe": ("spotify", "سبوتيفاي"),
}

_SKIP_APP_KEYWORDS = (
    "uninstall",
    "إلغاء تثبيت",
    "readme",
    "release notes",
    "help",
    "website",
    "documentation",
    "update",
    "redistributable",
)


def is_goose_available() -> bool:
    """التحقق من وجود أداة Goose مثبتة في النظام."""
    return shutil.which("goose") is not None


def reset_goose_permissions() -> None:
    """تصفير إذن الجلسة الحالية (مع تنظيف ملف الإذن العام القديم إن وجد)."""
    global _SESSION_ALLOW_GOOSE
    with _STATE_LOCK:
        _SESSION_ALLOW_GOOSE = False
        if os.path.exists(LEGACY_GOOSE_PERMS_FILE):
            try:
                os.remove(LEGACY_GOOSE_PERMS_FILE)
            except OSError:
                pass


def check_task_danger(task: str) -> tuple[bool, str]:
    """درع الأمان: فحص المهمة أو الأمر قبل التنفيذ."""
    low = (task or "").lower()
    for pattern, reason in _DANGER_PATTERNS:
        if re.search(pattern, low, re.IGNORECASE):
            return True, reason
    return False, ""


# ==============================================================================
# القسم 1: اكتشاف تطبيقات الجهاز وحفظ أذوناتها بشكل دائم (نظام Gemini)
# ==============================================================================

def _load_saved_app_prefs() -> dict[str, dict[str, Any]]:
    with _STATE_LOCK:
        if not os.path.exists(GOOSE_APPS_FILE):
            return {}
        try:
            with open(GOOSE_APPS_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
            apps = data.get("apps", {}) if isinstance(data, dict) else {}
            return apps if isinstance(apps, dict) else {}
        except Exception:
            return {}


def _save_app_prefs(apps_map: dict[str, dict[str, Any]]) -> None:
    with _STATE_LOCK:
        tmp = GOOSE_APPS_FILE + ".tmp"
        try:
            with open(tmp, "w", encoding="utf-8") as f:
                json.dump({"apps": apps_map}, f, ensure_ascii=False, indent=2)
            os.replace(tmp, GOOSE_APPS_FILE)
        except OSError:
            if os.path.exists(tmp):
                try:
                    os.remove(tmp)
                except OSError:
                    pass


def _clean_exe_path(raw: str) -> str:
    s = (raw or "").strip()
    if not s:
        return ""
    if s.startswith('"') and '"' in s[1:]:
        s = s[1:s.index('"', 1)]
    elif "," in s:
        s = s.split(",", 1)[0].strip()
    s = os.path.expandvars(s).strip().strip('"')
    if ".exe" in s.lower():
        idx = s.lower().index(".exe") + 4
        candidate = s[:idx].strip()
        if os.path.isfile(candidate):
            return candidate
    return s if os.path.isfile(s) else ""


def _should_skip_app_name(name: str) -> bool:
    low = (name or "").strip().lower()
    if len(low) < 2:
        return True
    return any(tok in low for tok in _SKIP_APP_KEYWORDS)


def _scan_windows_apps() -> list[dict[str, Any]]:
    entries: list[dict[str, Any]] = []

    # 1) أدوات ويندوز الأساسية
    win_dir = os.environ.get("WINDIR", r"C:\Windows")
    sys32 = os.path.join(win_dir, "System32")
    core_apps = [
        ("Notepad (المفكرة)", os.path.join(sys32, "notepad.exe"), "System"),
        ("Calculator (الحاسبة)", os.path.join(sys32, "calc.exe"), "System"),
        ("Paint (الرسام)", os.path.join(sys32, "mspaint.exe"), "System"),
        ("File Explorer", os.path.join(win_dir, "explorer.exe"), "System"),
        ("Command Prompt (CMD)", os.path.join(sys32, "cmd.exe"), "System"),
        ("Windows PowerShell", os.path.join(sys32, "WindowsPowerShell", "v1.0", "powershell.exe"), "System"),
    ]
    for name, path, src in core_apps:
        if os.path.isfile(path):
            entries.append({"name": name, "path": path, "exe": os.path.basename(path).lower(), "app_id": "", "source": src})

    # 2) السجل (App Paths + Uninstall)
    try:
        import winreg

        for root in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
            try:
                with winreg.OpenKey(root, r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths") as key:
                    count = winreg.QueryInfoKey(key)[0]
                    for i in range(count):
                        sub_name = winreg.EnumKey(key, i)
                        try:
                            with winreg.OpenKey(key, sub_name) as sub:
                                val, _ = winreg.QueryValueEx(sub, "")
                                path = _clean_exe_path(str(val))
                                if path:
                                    stem = os.path.splitext(sub_name)[0]
                                    entries.append({
                                        "name": stem,
                                        "path": path,
                                        "exe": os.path.basename(path).lower(),
                                        "app_id": "",
                                        "source": "Registry",
                                    })
                        except OSError:
                            continue
            except OSError:
                pass

        uninstall_paths = (
            (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall"),
            (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall"),
            (winreg.HKEY_CURRENT_USER, r"SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall"),
        )
        for root, reg_path in uninstall_paths:
            try:
                with winreg.OpenKey(root, reg_path) as key:
                    count = winreg.QueryInfoKey(key)[0]
                    for i in range(count):
                        sub_name = winreg.EnumKey(key, i)
                        try:
                            with winreg.OpenKey(key, sub_name) as sub:
                                try:
                                    sys_comp, _ = winreg.QueryValueEx(sub, "SystemComponent")
                                    if sys_comp == 1:
                                        continue
                                except OSError:
                                    pass
                                try:
                                    winreg.QueryValueEx(sub, "ParentKeyName")
                                    continue
                                except OSError:
                                    pass
                                try:
                                    disp_name, _ = winreg.QueryValueEx(sub, "DisplayName")
                                except OSError:
                                    continue
                                disp_name = str(disp_name).strip()
                                if _should_skip_app_name(disp_name) or re.search(r"\bKB\d{5,}\b", disp_name):
                                    continue

                                exe_path = ""
                                try:
                                    icon_val, _ = winreg.QueryValueEx(sub, "DisplayIcon")
                                    exe_path = _clean_exe_path(str(icon_val))
                                except OSError:
                                    pass

                                if not exe_path:
                                    try:
                                        inst_loc, _ = winreg.QueryValueEx(sub, "InstallLocation")
                                        inst_loc = str(inst_loc).strip().strip('"')
                                        if inst_loc and os.path.isdir(inst_loc):
                                            for fn in os.listdir(inst_loc):
                                                if fn.lower().endswith(".exe") and "unins" not in fn.lower():
                                                    exe_path = os.path.join(inst_loc, fn)
                                                    break
                                    except OSError:
                                        pass

                                if exe_path:
                                    entries.append({
                                        "name": disp_name,
                                        "path": exe_path,
                                        "exe": os.path.basename(exe_path).lower(),
                                        "app_id": "",
                                        "source": "Installed",
                                    })
                        except OSError:
                            continue
            except OSError:
                pass
    except ImportError:
        pass

    # 3) اختصارات قائمة ابدأ (.lnk) + تطبيقات متجر ويندوز (Get-StartApps)
    ps_script = (
        "$ErrorActionPreference='SilentlyContinue';"
        "$out=@();"
        "$sh=New-Object -ComObject WScript.Shell;"
        "$dirs=@(\"$env:ProgramData\\Microsoft\\Windows\\Start Menu\\Programs\",\"$env:APPDATA\\Microsoft\\Windows\\Start Menu\\Programs\");"
        "foreach($d in $dirs){if(Test-Path $d){Get-ChildItem -Path $d -Filter '*.lnk' -Recurse|ForEach-Object{"
        "try{$sc=$sh.CreateShortcut($_.FullName);if($sc.TargetPath -and $sc.TargetPath.ToLower().EndsWith('.exe')){"
        "$out+=[PSCustomObject]@{Name=$_.BaseName;Path=$sc.TargetPath;AppID=''}}}catch{}}}};"
        "if(Get-Command Get-StartApps -ErrorAction SilentlyContinue){"
        "Get-StartApps|ForEach-Object{$out+=[PSCustomObject]@{Name=$_.Name;Path='';AppID=$_.AppID}}};"
        "$out|ConvertTo-Json -Compress"
    )
    try:
        flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
        res = subprocess.run(
            ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-Command", ps_script],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=12,
            creationflags=flags,
        )
        raw_out = (res.stdout or "").strip()
        if raw_out:
            parsed = json.loads(raw_out)
            if isinstance(parsed, dict):
                parsed = [parsed]
            if isinstance(parsed, list):
                for item in parsed:
                    if not isinstance(item, dict):
                        continue
                    nm = str(item.get("Name") or "").strip()
                    pth = str(item.get("Path") or "").strip()
                    aid = str(item.get("AppID") or "").strip()
                    if not nm or _should_skip_app_name(nm):
                        continue
                    if pth and os.path.isfile(pth):
                        entries.append({
                            "name": nm,
                            "path": pth,
                            "exe": os.path.basename(pth).lower(),
                            "app_id": aid,
                            "source": "StartMenu",
                        })
                    elif aid:
                        entries.append({
                            "name": nm,
                            "path": "",
                            "exe": "",
                            "app_id": aid,
                            "source": "Store/App",
                        })
    except Exception:
        pass

    return entries


def _scan_posix_apps() -> list[dict[str, Any]]:
    entries: list[dict[str, Any]] = []
    # macOS
    for app_dir in ("/Applications", os.path.expanduser("~/Applications")):
        if os.path.isdir(app_dir):
            try:
                for fn in os.listdir(app_dir):
                    if fn.endswith(".app"):
                        entries.append({
                            "name": fn[:-4],
                            "path": os.path.join(app_dir, fn),
                            "exe": fn[:-4].lower(),
                            "app_id": "",
                            "source": "Applications",
                        })
            except OSError:
                pass
    # Linux .desktop
    for desk_dir in ("/usr/share/applications", os.path.expanduser("~/.local/share/applications")):
        if os.path.isdir(desk_dir):
            try:
                for fn in os.listdir(desk_dir):
                    if not fn.endswith(".desktop"):
                        continue
                    full = os.path.join(desk_dir, fn)
                    nm, exe_cmd = "", ""
                    try:
                        with open(full, "r", encoding="utf-8", errors="ignore") as f:
                            for line in f:
                                if line.startswith("Name=") and not nm:
                                    nm = line.split("=", 1)[1].strip()
                                elif line.startswith("Exec=") and not exe_cmd:
                                    exe_cmd = line.split("=", 1)[1].strip().split()[0]
                    except OSError:
                        continue
                    if nm and exe_cmd and not _should_skip_app_name(nm):
                        entries.append({
                            "name": nm,
                            "path": exe_cmd,
                            "exe": os.path.basename(exe_cmd).lower(),
                            "app_id": "",
                            "source": "Desktop",
                        })
            except OSError:
                pass
    return entries


def discover_installed_apps(force_refresh: bool = False) -> list[dict[str, Any]]:
    """جلب ودمج جميع التطبيقات المثبتة مع حالات التفعيل المحفوظة."""
    global _DISCOVERED_APPS_CACHE
    with _STATE_LOCK:
        if _DISCOVERED_APPS_CACHE is not None and not force_refresh:
            saved = _load_saved_app_prefs()
            return _merge_apps_with_prefs(_DISCOVERED_APPS_CACHE, saved)

    raw_entries = _scan_windows_apps() if os.name == "nt" else _scan_posix_apps()
    dedup: dict[str, dict[str, Any]] = {}
    name_to_id: dict[str, str] = {}

    for ent in raw_entries:
        name = str(ent.get("name") or "").strip()
        path = str(ent.get("path") or "").strip()
        exe = str(ent.get("exe") or "").strip().lower()
        app_id = str(ent.get("app_id") or "").strip()
        source = str(ent.get("source") or "App")
        if not name:
            continue

        norm_name = re.sub(r"\s+", " ", name).strip().lower()
        if exe and path:
            uid = f"exe:{exe}:{path.lower()}"
            # دمج التكرار لنفس المسار التنفيذي أو نفس الاسم إذا وُجد مسار حقيقي
            existing_uid = next(
                (k for k, v in dedup.items() if v.get("path", "").lower() == path.lower()),
                None,
            )
            if existing_uid:
                if len(name) > len(dedup[existing_uid]["name"]) and not re.match(r"^[a-z0-9_.-]+$", name.lower()):
                    dedup[existing_uid]["name"] = name
                if app_id and not dedup[existing_uid]["app_id"]:
                    dedup[existing_uid]["app_id"] = app_id
                continue
        elif app_id:
            if norm_name in name_to_id:
                target = dedup[name_to_id[norm_name]]
                if not target.get("app_id"):
                    target["app_id"] = app_id
                continue
            uid = f"uwp:{app_id.lower()}"
        else:
            uid = f"name:{norm_name}"

        rec = {
            "id": uid,
            "name": name,
            "exe": exe,
            "path": path,
            "app_id": app_id,
            "source": source,
            "custom": False,
        }
        dedup[uid] = rec
        name_to_id.setdefault(norm_name, uid)

    discovered_list = sorted(dedup.values(), key=lambda x: x["name"].lower())
    with _STATE_LOCK:
        _DISCOVERED_APPS_CACHE = discovered_list
        saved = _load_saved_app_prefs()
        return _merge_apps_with_prefs(discovered_list, saved)


def _merge_apps_with_prefs(
    discovered: list[dict[str, Any]],
    saved: dict[str, dict[str, Any]],
) -> list[dict[str, Any]]:
    merged: dict[str, dict[str, Any]] = {}
    for item in discovered:
        uid = item["id"]
        pref = saved.get(uid, {})
        merged[uid] = {
            **item,
            "enabled": bool(pref.get("enabled", False)),
            "mode": pref.get("mode", "full") if pref.get("mode") in ("open_only", "full") else "full",
            "ask_mode": pref.get("ask_mode", "auto") if pref.get("ask_mode") in ("auto", "always_ask") else "auto",
        }
    # إضافة التطبيقات المضافة يدوياً من المستخدم
    for uid, pref in saved.items():
        if uid not in merged and isinstance(pref, dict) and pref.get("custom"):
            merged[uid] = {
                "id": uid,
                "name": str(pref.get("name") or uid),
                "exe": str(pref.get("exe") or "").lower(),
                "path": str(pref.get("path") or ""),
                "app_id": str(pref.get("app_id") or ""),
                "source": "Custom",
                "custom": True,
                "enabled": bool(pref.get("enabled", False)),
                "mode": pref.get("mode", "full") if pref.get("mode") in ("open_only", "full") else "full",
                "ask_mode": pref.get("ask_mode", "auto") if pref.get("ask_mode") in ("auto", "always_ask") else "auto",
            }
    return sorted(merged.values(), key=lambda x: (not x["enabled"], x["name"].lower()))


def get_all_managed_apps(scan_if_empty: bool = True) -> list[dict[str, Any]]:
    """إرجاع قائمة التطبيقات المتاحة مع حالاتها المحفوظة."""
    with _STATE_LOCK:
        cache = _DISCOVERED_APPS_CACHE
    if cache is not None:
        return _merge_apps_with_prefs(cache, _load_saved_app_prefs())
    if scan_if_empty:
        return discover_installed_apps(force_refresh=False)
    return _merge_apps_with_prefs([], _load_saved_app_prefs())


def save_single_app_pref(app_info: dict[str, Any]) -> None:
    uid = str(app_info.get("id") or "").strip()
    if not uid:
        return
    with _STATE_LOCK:
        saved = _load_saved_app_prefs()
        saved[uid] = {
            "name": str(app_info.get("name") or ""),
            "exe": str(app_info.get("exe") or "").lower(),
            "path": str(app_info.get("path") or ""),
            "app_id": str(app_info.get("app_id") or ""),
            "custom": bool(app_info.get("custom", False)),
            "enabled": bool(app_info.get("enabled", False)),
            "mode": app_info.get("mode", "full"),
            "ask_mode": app_info.get("ask_mode", "auto"),
        }
        _save_app_prefs(saved)


def remove_custom_app_pref(uid: str) -> None:
    with _STATE_LOCK:
        saved = _load_saved_app_prefs()
        if uid in saved:
            saved.pop(uid, None)
            _save_app_prefs(saved)


def set_apps_enabled_bulk(app_ids: list[str], enabled: bool, apps_lookup: dict[str, dict[str, Any]]) -> None:
    with _STATE_LOCK:
        saved = _load_saved_app_prefs()
        for uid in app_ids:
            info = apps_lookup.get(uid)
            if not info:
                continue
            saved[uid] = {
                "name": str(info.get("name") or ""),
                "exe": str(info.get("exe") or "").lower(),
                "path": str(info.get("path") or ""),
                "app_id": str(info.get("app_id") or ""),
                "custom": bool(info.get("custom", False)),
                "enabled": bool(enabled),
                "mode": info.get("mode", "full"),
                "ask_mode": info.get("ask_mode", "auto"),
            }
        _save_app_prefs(saved)


def _launch_app_entry(app_info: dict[str, Any]) -> tuple[bool, str]:
    path = str(app_info.get("path") or "").strip()
    app_id = str(app_info.get("app_id") or "").strip()
    try:
        if os.name == "nt":
            if path and os.path.isfile(path):
                os.startfile(path)
                return True, ""
            if app_id:
                subprocess.Popen(["explorer.exe", f"shell:AppsFolder\\{app_id}"])
                return True, ""
        else:
            if path:
                opener = "open" if shutil.which("open") else "xdg-open"
                subprocess.Popen([opener, path])
                return True, ""
        return False, "مسار التطبيق غير صالح."
    except Exception as exc:
        return False, str(exc)


def find_mentioned_apps(task: str) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    """
    فحص النص لاكتشاف التطبيقات المذكورة وتصنيفها إلى:
    (التطبيقات المسموح بها، التطبيقات غير المفعّلة أو التي تتطلب استئذاناً).
    """
    txt = (task or "").strip()
    if not txt:
        return [], []
    low = txt.lower()

    apps = get_all_managed_apps(scan_if_empty=True)
    approved: list[dict[str, Any]] = []
    unapproved: list[dict[str, Any]] = []
    seen_ids: set[str] = set()

    for app in apps:
        uid = app["id"]
        if uid in seen_ids:
            continue

        exe = str(app.get("exe") or "").lower()
        name = str(app.get("name") or "").strip()
        stem = os.path.splitext(exe)[0] if exe else ""

        matched = False
        if exe and re.search(rf"(?<![a-z0-9_]){re.escape(exe)}(?![a-z0-9_])", low):
            matched = True
        elif exe in _APP_ALIASES:
            for alias in _APP_ALIASES[exe]:
                if re.search(rf"(?<![\w]){re.escape(alias.lower())}(?![\w])", low):
                    matched = True
                    break

        if not matched:
            clean_name = re.sub(r"\s*\([^)]*\)\s*", " ", name).strip().lower()
            candidates = [clean_name]
            if stem and len(stem) >= 4:
                candidates.append(stem)
            for tok in candidates:
                if len(tok) >= 3 and re.search(rf"(?<![\w]){re.escape(tok)}(?![\w])", low):
                    matched = True
                    break

        if matched:
            seen_ids.add(uid)
            if app.get("enabled") and app.get("ask_mode") != "always_ask":
                approved.append(app)
            else:
                unapproved.append(app)

    return approved, unapproved


def _check_stream_for_blocked_app(text: str) -> dict[str, Any] | None:
    """التحقق لحظياً من أن Goose لم يحاول استدعاء ملف تنفيذي لتطبيق غير مفعّل."""
    low = (text or "").lower()
    if ".exe" not in low and "appsfolder\\" not in low:
        return None
    apps = get_all_managed_apps(scan_if_empty=False)
    for app in apps:
        if app.get("enabled"):
            continue
        exe = str(app.get("exe") or "").lower()
        app_id = str(app.get("app_id") or "").lower()
        if exe and re.search(rf"(?<![a-z0-9_]){re.escape(exe)}(?![a-z0-9_])", low):
            return app
        if app_id and app_id in low:
            return app
    return None


def build_goose_system_prompt(base_hint: str = "", extra_allowed_apps: list[dict[str, Any]] | None = None) -> str:
    """بناء تعليمات النظام لـ Goose متضمنة قائمة التطبيقات المفعّلة ومساراتها."""
    apps = get_all_managed_apps(scan_if_empty=True)
    allowed_map: dict[str, dict[str, Any]] = {a["id"]: a for a in apps if a.get("enabled")}
    if extra_allowed_apps:
        for a in extra_allowed_apps:
            allowed_map[a["id"]] = a

    lines: list[str] = []
    if base_hint.strip():
        lines.append(base_hint.strip())

    lines.append("\n[App Access Policy]")
    if allowed_map:
        lines.append(
            "You are authorized to open and interact ONLY with the following user-enabled applications:"
        )
        for app in list(allowed_map.values())[:60]:
            target = app.get("path") or (f"shell:AppsFolder\\{app['app_id']}" if app.get("app_id") else app["name"])
            mode_note = "OPEN ONLY (do not alter files/settings)" if app.get("mode") == "open_only" else "FULL ACCESS"
            lines.append(f"- {app['name']} -> {target} [{mode_note}]")
        lines.append(
            "Do NOT launch or access any disabled/unlisted application. If the user asks for an unlisted/disabled app, explain that permission must be enabled first."
        )
    else:
        lines.append(
            "No device applications are permanently enabled. Do NOT launch external desktop/store apps unless explicitly approved in this single request."
        )

    return "\n".join(lines).strip()


# ==============================================================================
# القسم 2: ربط Goose بالذكاء الاصطناعي الأصلي (الكبير) في التطبيق
# ==============================================================================

def _build_goose_env() -> dict[str, str]:
    """تمرير مزوّد ونموذج ومفتاح الذكاء الكبير المحفوظين في الإعدادات إلى Goose تلقائياً."""
    env = os.environ.copy()
    try:
        from ai_settings import get_api_key, load_ai_config
        cfg = load_ai_config() or {}
        selected_provider = str(cfg.get("provider") or "").strip().lower()
        models_cfg = cfg.get("models") if isinstance(cfg.get("models"), dict) else {}

        provider_map = {
            "gemini": ("google", "GOOGLE_API_KEY"),
            "openai": ("openai", "OPENAI_API_KEY"),
            "anthropic": ("anthropic", "ANTHROPIC_API_KEY"),
            "claude": ("anthropic", "ANTHROPIC_API_KEY"),
            "openrouter": ("openrouter", "OPENROUTER_API_KEY"),
            "groq": ("groq", "GROQ_API_KEY"),
        }

        chosen_app_provider = ""
        chosen_key = ""

        # إذا كان المزود المختار ليس Goose (أي الذكاء الكبير يطلب Goose كأداة مساعدة)، نستخدم نفس المزود
        if selected_provider in provider_map:
            key = (get_api_key(selected_provider) or "").strip()
            if selected_provider == "gemini" and not key:
                try:
                    import gemini_fallback_addon as gfa
                    keys = gfa.get_all_gemini_keys("")
                    key = keys[0] if keys else ""
                except Exception:
                    pass
            if key:
                chosen_app_provider, chosen_key = selected_provider, key
        elif selected_provider == "ollama":
            env["GOOSE_PROVIDER"] = "ollama"
            ol_model = str(models_cfg.get("ollama") or "").strip()
            if ol_model:
                env["GOOSE_MODEL"] = ol_model
            return env

        # إذا كان Goose هو المزود المباشر، نبحث عن أول مفتاح ذكاء كبير متوفر في التطبيق ليعمل تلقائياً
        if not chosen_app_provider:
            for cand in ("gemini", "openai", "anthropic", "openrouter", "groq"):
                key = (get_api_key(cand) or "").strip()
                if cand == "gemini" and not key:
                    try:
                        import gemini_fallback_addon as gfa
                        keys = gfa.get_all_gemini_keys("")
                        key = keys[0] if keys else ""
                    except Exception:
                        pass
                if key:
                    chosen_app_provider, chosen_key = cand, key
                    break

        if chosen_app_provider and chosen_key:
            goose_prov, env_key_name = provider_map[chosen_app_provider]
            env["GOOSE_PROVIDER"] = goose_prov
            env[env_key_name] = chosen_key
            model_val = str(models_cfg.get(chosen_app_provider) or "").strip()
            if model_val and model_val != "goose-default":
                env["GOOSE_MODEL"] = model_val
    except Exception:
        pass
    return env


# ==============================================================================
# القسم 3: نافذة إدارة تطبيقات الجهاز + نافذة الأذونات (آمنة مع الخيوط)
# ==============================================================================

class _AppScanWorker(QThread):
    scan_finished = Signal(list)

    def __init__(self, force_refresh: bool = False, parent=None):
        super().__init__(parent)
        from runtime_safety import retain_worker
        retain_worker(self)
        self.force_refresh = force_refresh

    def run(self) -> None:
        apps = discover_installed_apps(force_refresh=self.force_refresh)
        self.scan_finished.emit(apps)


class GooseAppsDialog(QDialog):
    """نافذة عرض كل تطبيقات الجهاز مع زر تفعيل دائم وخيارات لكل تطبيق (مثل نظام Gemini)."""

    def __init__(self, parent: QWidget | None = None):
        super().__init__(parent)
        cfg = load_app_settings() or {}
        self.theme = cfg.get("theme", "royal_night")
        self.lang = cfg.get("language", "ar")
        ar = (self.lang == "ar")

        self.setWindowTitle("📱 أذونات تطبيقات الجهاز (Goose)" if ar else "📱 Device App Permissions (Goose)")
        self.setLayoutDirection(
            Qt.LayoutDirection.RightToLeft if is_rtl(self.lang) else Qt.LayoutDirection.LeftToRight
        )
        self.resize(780, 560)
        self.setMinimumSize(640, 440)
        self.setStyleSheet(get_dialog_stylesheet(self.theme))

        self._apps: list[dict[str, Any]] = []
        self._apps_by_id: dict[str, dict[str, Any]] = {}
        self._scan_worker: _AppScanWorker | None = None
        self._build_ui()
        self._start_scan(force_refresh=False)

    def _build_ui(self) -> None:
        ar = (self.lang == "ar")
        v = QVBoxLayout(self)
        v.setSpacing(10)
        v.setContentsMargins(16, 16, 16, 16)

        hdr = QLabel(
            "فعّل التطبيقات التي تسمح لـ Goose بالوصول إليها (تبقى مفعّلة دائماً ويمكنك إغلاقها في أي وقت). "
            "التطبيقات غير المفعّلة سيطلب Goose إذنك قبل لمسها."
            if ar else
            "Toggle the apps Goose is allowed to access (saved persistently and can be turned off anytime). "
            "Disabled apps will prompt for permission before access.",
            self,
        )
        hdr.setWordWrap(True)
        hdr.setStyleSheet("font-weight: bold; font-size: 12px;")
        v.addWidget(hdr)

        top_bar = QHBoxLayout()
        self.txt_search = QLineEdit(self)
        self.txt_search.setPlaceholderText("🔍 ابحث باسم التطبيق أو ملف التشغيل (.exe)..." if ar else "🔍 Search app or .exe...")
        self.txt_search.textChanged.connect(self._apply_filter)

        self.combo_filter = QComboBox(self)
        self.combo_filter.addItem("كل التطبيقات" if ar else "All Apps", "all")
        self.combo_filter.addItem("المفعّلة فقط ✅" if ar else "Enabled Only ✅", "enabled")
        self.combo_filter.addItem("غير المفعّلة ⛔" if ar else "Disabled Only ⛔", "disabled")
        self.combo_filter.currentIndexChanged.connect(self._apply_filter)

        self.btn_refresh = QPushButton("🔄 تحديث" if ar else "🔄 Refresh", self)
        self.btn_refresh.setAutoDefault(False)
        self.btn_refresh.clicked.connect(lambda: self._start_scan(force_refresh=True))

        self.btn_add_custom = QPushButton("➕ إضافة تطبيق" if ar else "➕ Add App", self)
        self.btn_add_custom.setAutoDefault(False)
        self.btn_add_custom.clicked.connect(self._add_custom_app)

        top_bar.addWidget(self.txt_search, 2)
        top_bar.addWidget(self.combo_filter, 1)
        top_bar.addWidget(self.btn_refresh)
        top_bar.addWidget(self.btn_add_custom)
        v.addLayout(top_bar)

        self.lbl_status = QLabel("⏳ جاري فحص التطبيقات المثبتة على جهازك..." if ar else "⏳ Scanning installed apps...", self)
        self.lbl_status.setStyleSheet("font-size: 11px; color: #94A3B8;")
        v.addWidget(self.lbl_status)

        self.table = QTableWidget(0, 4, self)
        self.table.setHorizontalHeaderLabels(
            ["الحالة / التفعيل", "التطبيق", "خيارات التطبيق", "المسار / المعرّف"]
            if ar else
            ["Access Toggle", "Application", "App Options", "Path / AppID"]
        )
        self.table.verticalHeader().setVisible(False)
        self.table.verticalHeader().setDefaultSectionSize(34)
        self.table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.table.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        self.table.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        self.table.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeMode.Stretch)
        self.table.horizontalHeader().setSectionResizeMode(2, QHeaderView.ResizeMode.ResizeToContents)
        self.table.horizontalHeader().setSectionResizeMode(3, QHeaderView.ResizeMode.Stretch)

        if self.theme == "pearl_day":
            self.table.setStyleSheet(
                "QTableWidget { background-color: #FFFFFF; color: #0F172A; gridline-color: #CBD5E1; border: 1px solid #107C41; border-radius: 8px; }"
                "QHeaderView::section { background-color: #F1F5F9; color: #107C41; font-weight: bold; padding: 6px; border: 1px solid #CBD5E1; }"
            )
        else:
            self.table.setStyleSheet(
                "QTableWidget { background-color: #141E1C; color: #F8FAFC; gridline-color: #2A3B36; border: 1px solid #22C55E; border-radius: 8px; }"
                "QHeaderView::section { background-color: #0B1412; color: #4ADE80; font-weight: bold; padding: 6px; border: 1px solid #2A3B36; }"
            )
        v.addWidget(self.table, 1)

        bottom = QHBoxLayout()
        btn_enable_all = QPushButton("✅ تفعيل الكل" if ar else "✅ Enable All", self)
        btn_enable_all.setAutoDefault(False)
        btn_enable_all.clicked.connect(lambda: self._bulk_toggle(True))

        btn_disable_all = QPushButton("⛔ تعطيل الكل" if ar else "⛔ Disable All", self)
        btn_disable_all.setAutoDefault(False)
        btn_disable_all.setProperty("class", "DangerBtn")
        btn_disable_all.clicked.connect(lambda: self._bulk_toggle(False))

        btn_done = QPushButton("تم ✓" if ar else "Done ✓", self)
        btn_done.setAutoDefault(False)
        btn_done.clicked.connect(self.accept)

        bottom.addWidget(btn_enable_all)
        bottom.addWidget(btn_disable_all)
        bottom.addStretch()
        bottom.addWidget(btn_done)
        v.addLayout(bottom)

    def _start_scan(self, force_refresh: bool) -> None:
        ar = (self.lang == "ar")
        if self._scan_worker is not None and self._scan_worker.isRunning():
            return
        self.btn_refresh.setEnabled(False)
        self.lbl_status.setText("⏳ جاري فحص التطبيقات المثبتة على جهازك..." if ar else "⏳ Scanning installed apps...")
        wk = _AppScanWorker(force_refresh=force_refresh, parent=self)
        wk.scan_finished.connect(self._on_scan_finished)
        wk.finished.connect(wk.deleteLater)
        self._scan_worker = wk
        wk.start()

    def _on_scan_finished(self, apps: list[dict[str, Any]]) -> None:
        self.btn_refresh.setEnabled(True)
        self._apps = apps
        self._apps_by_id = {a["id"]: a for a in apps}
        self._populate_table()
        self._apply_filter()

    def _style_toggle_btn(self, btn: QPushButton, enabled: bool) -> None:
        ar = (self.lang == "ar")
        btn.setChecked(enabled)
        btn.setText("✅ مفعّل" if (ar and enabled) else ("✅ Enabled" if enabled else ("⛔ معطّل" if ar else "⛔ Disabled")))
        if enabled:
            btn.setStyleSheet(
                "QPushButton { background-color: #166534; color: #ECFDF5; border: 1px solid #22C55E; "
                "border-radius: 6px; padding: 4px 10px; font-weight: bold; min-width: 86px; }"
            )
        else:
            btn.setStyleSheet(
                "QPushButton { background-color: #334155; color: #E2E8F0; border: 1px solid #475569; "
                "border-radius: 6px; padding: 4px 10px; min-width: 86px; }"
            )

    def _populate_table(self) -> None:
        ar = (self.lang == "ar")
        self.table.setRowCount(len(self._apps))
        for row, app in enumerate(self._apps):
            uid = app["id"]
            enabled = bool(app.get("enabled", False))

            btn_toggle = QPushButton(self)
            btn_toggle.setCheckable(True)
            btn_toggle.setAutoDefault(False)
            self._style_toggle_btn(btn_toggle, enabled)
            btn_toggle.toggled.connect(lambda chk, app_id=uid, b=btn_toggle: self._on_toggle_app(app_id, chk, b))
            self.table.setCellWidget(row, 0, btn_toggle)

            icon_prefix = "🧩 " if app.get("custom") else ("🪟 " if app.get("app_id") and not app.get("path") else "🖥️ ")
            mode_tag = (" [فتح فقط]" if ar else " [Open Only]") if app.get("mode") == "open_only" else ""
            ask_tag = (" [اسأل كل مرة]" if ar else " [Ask Always]") if app.get("ask_mode") == "always_ask" else ""

            it_name = QTableWidgetItem(f"{icon_prefix}{app['name']}{mode_tag}{ask_tag}")
            it_name.setData(Qt.ItemDataRole.UserRole, uid)
            self.table.setItem(row, 1, it_name)

            btn_opts = QPushButton("⚙️ خيارات" if ar else "⚙️ Options", self)
            btn_opts.setAutoDefault(False)
            btn_opts.clicked.connect(lambda _chk=False, app_id=uid, b=btn_opts: self._open_app_options(app_id, b))
            self.table.setCellWidget(row, 2, btn_opts)

            loc = app.get("path") or app.get("app_id") or app.get("exe") or ""
            it_loc = QTableWidgetItem(loc)
            it_loc.setToolTip(loc)
            self.table.setItem(row, 3, it_loc)

        self._update_status_label()

    def _update_status_label(self) -> None:
        ar = (self.lang == "ar")
        total = len(self._apps)
        en_cnt = sum(1 for a in self._apps if a.get("enabled"))
        self.lbl_status.setText(
            f"📊 المفعّلة: {en_cnt} من أصل {total} تطبيق"
            if ar else
            f"📊 Enabled: {en_cnt} of {total} applications"
        )

    def _on_toggle_app(self, uid: str, checked: bool, btn: QPushButton) -> None:
        app = self._apps_by_id.get(uid)
        if not app:
            return
        app["enabled"] = bool(checked)
        self._style_toggle_btn(btn, bool(checked))
        save_single_app_pref(app)
        self._update_status_label()
        self._apply_filter()

    def _open_app_options(self, uid: str, anchor_btn: QPushButton) -> None:
        ar = (self.lang == "ar")
        app = self._apps_by_id.get(uid)
        if not app:
            return

        menu = QMenu(self)
        act_full = menu.addAction(("✓ " if app.get("mode") == "full" else "") + ("وصول وتحكم كامل" if ar else "Full Access"))
        act_open = menu.addAction(("✓ " if app.get("mode") == "open_only" else "") + ("فتح التطبيق فقط (آمن)" if ar else "Open Only (Safe)"))
        menu.addSeparator()
        act_auto = menu.addAction(("✓ " if app.get("ask_mode") == "auto" else "") + ("حسب زر التفعيل" if ar else "Follow Toggle"))
        act_ask = menu.addAction(("✓ " if app.get("ask_mode") == "always_ask" else "") + ("السؤال في كل مرة" if ar else "Always Ask"))
        menu.addSeparator()
        act_test = menu.addAction("🚀 تجربة فتح التطبيق" if ar else "🚀 Test Launch")
        act_copy = menu.addAction("📋 نسخ المسار" if ar else "📋 Copy Path")
        act_del = None
        if app.get("custom"):
            menu.addSeparator()
            act_del = menu.addAction("🗑️ حذف من القائمة" if ar else "🗑️ Remove")

        chosen = menu.exec(anchor_btn.mapToGlobal(anchor_btn.rect().bottomLeft()))
        if not chosen:
            return

        if chosen == act_full:
            app["mode"] = "full"
            save_single_app_pref(app)
            self._populate_table()
            self._apply_filter()
        elif chosen == act_open:
            app["mode"] = "open_only"
            save_single_app_pref(app)
            self._populate_table()
            self._apply_filter()
        elif chosen == act_auto:
            app["ask_mode"] = "auto"
            save_single_app_pref(app)
            self._populate_table()
            self._apply_filter()
        elif chosen == act_ask:
            app["ask_mode"] = "always_ask"
            save_single_app_pref(app)
            self._populate_table()
            self._apply_filter()
        elif chosen == act_test:
            ok, err = _launch_app_entry(app)
            if not ok:
                QMessageBox.warning(self, "Goose", err)
        elif chosen == act_copy:
            cb = QApplication.clipboard()
            if cb is not None:
                cb.setText(app.get("path") or app.get("app_id") or "")
        elif act_del is not None and chosen == act_del:
            remove_custom_app_pref(uid)
            self._apps = [a for a in self._apps if a["id"] != uid]
            self._apps_by_id.pop(uid, None)
            self._populate_table()
            self._apply_filter()

    def _add_custom_app(self) -> None:
        ar = (self.lang == "ar")
        filt = "Executables (*.exe);;All Files (*)" if os.name == "nt" else "All Files (*)"
        path, _ = QFileDialog.getOpenFileName(
            self,
            "اختر ملف التطبيق" if ar else "Select Application",
            "",
            filt,
        )
        if not path:
            return
        exe = os.path.basename(path).lower()
        name = os.path.splitext(os.path.basename(path))[0]
        uid = f"exe:{exe}:{path.lower()}"
        app_info = {
            "id": uid,
            "name": name,
            "exe": exe,
            "path": path,
            "app_id": "",
            "source": "Custom",
            "custom": True,
            "enabled": True,
            "mode": "full",
            "ask_mode": "auto",
        }
        save_single_app_pref(app_info)
        self._apps = [a for a in self._apps if a["id"] != uid]
        self._apps.insert(0, app_info)
        self._apps_by_id[uid] = app_info
        self._populate_table()
        self._apply_filter()

    def _bulk_toggle(self, enabled: bool) -> None:
        visible_ids = [
            self.table.item(r, 1).data(Qt.ItemDataRole.UserRole)
            for r in range(self.table.rowCount())
            if not self.table.isRowHidden(r) and self.table.item(r, 1)
        ]
        if not visible_ids:
            return
        set_apps_enabled_bulk(visible_ids, enabled, self._apps_by_id)
        for uid in visible_ids:
            if uid in self._apps_by_id:
                self._apps_by_id[uid]["enabled"] = enabled
        self._populate_table()
        self._apply_filter()

    def _apply_filter(self) -> None:
        q = self.txt_search.text().strip().lower()
        mode = self.combo_filter.currentData()
        for row in range(self.table.rowCount()):
            it_name = self.table.item(row, 1)
            it_loc = self.table.item(row, 3)
            if not it_name:
                continue
            uid = it_name.data(Qt.ItemDataRole.UserRole)
            app = self._apps_by_id.get(uid, {})
            enabled = bool(app.get("enabled", False))

            mode_ok = (mode == "all") or (mode == "enabled" and enabled) or (mode == "disabled" and not enabled)
            txt_ok = (
                (not q)
                or (q in it_name.text().lower())
                or (it_loc is not None and q in it_loc.text().lower())
            )
            self.table.setRowHidden(row, not (mode_ok and txt_ok))


def open_goose_apps_dialog(parent: QWidget | None = None) -> None:
    dlg = GooseAppsDialog(parent)
    dlg.exec()


class GoosePermissionDialog(QDialog):
    """نافذة طلب الإذن قبل أن ينفذ Goose أي مهمة أو يصل لتطبيق غير مفعّل."""

    def __init__(
        self,
        task: str,
        is_dangerous: bool = False,
        danger_reason: str = "",
        unapproved_apps: list[dict[str, Any]] | None = None,
        parent: QWidget | None = None,
    ):
        super().__init__(parent)
        cfg = load_app_settings() or {}
        self.theme = cfg.get("theme", "royal_night")
        self.lang = cfg.get("language", "ar")
        ar = (self.lang == "ar")
        self.decision = "deny"
        self.unapproved_apps = unapproved_apps or []

        self.setWindowTitle("🛡️ إذن تشغيل Goose" if ar else "🛡️ Goose Execution Permission")
        self.setLayoutDirection(
            Qt.LayoutDirection.RightToLeft if is_rtl(self.lang) else Qt.LayoutDirection.LeftToRight
        )
        self.setMinimumSize(510, 340 if (is_dangerous or self.unapproved_apps) else 290)
        self.resize(530, 370 if (is_dangerous or self.unapproved_apps) else 310)
        self.setStyleSheet(get_dialog_stylesheet(self.theme))

        layout = QVBoxLayout(self)
        layout.setSpacing(10)
        layout.setContentsMargins(16, 16, 16, 16)

        title_lbl = QLabel(
            "🪿 يطلب المساعد الذكي تشغيل أداة Goose لتنفيذ هذه المهمة على جهازك:"
            if ar else "🪿 The AI Assistant requests permission to run Goose on your system:",
            self,
        )
        title_lbl.setWordWrap(True)
        title_lbl.setStyleSheet("font-weight: bold; font-size: 13px;")
        layout.addWidget(title_lbl)

        if self.unapproved_apps:
            names = "، ".join(a["name"] for a in self.unapproved_apps)
            app_lbl = QLabel(
                f"📱 التطبيقات غير المفعّلة المطلوبة: {names}"
                if ar else f"📱 Disabled apps requested: {names}",
                self,
            )
            app_lbl.setWordWrap(True)
            app_lbl.setStyleSheet(
                "background-color: #1E3A5F; color: #E0F2FE; border: 1px solid #38BDF8; "
                "border-radius: 8px; padding: 7px; font-weight: bold;"
            )
            layout.addWidget(app_lbl)

        if is_dangerous:
            warn_lbl = QLabel(
                f"⚠️ تحذير أمان: {danger_reason} — راجع المهمة جيداً قبل الموافقة!"
                if ar else f"⚠️ Security Alert: {danger_reason} — Review carefully!",
                self,
            )
            warn_lbl.setWordWrap(True)
            warn_lbl.setStyleSheet(
                "background-color: #7F1D1D; color: #FEE2E2; border: 1px solid #EF4444; "
                "border-radius: 8px; padding: 7px; font-weight: bold;"
            )
            layout.addWidget(warn_lbl)

        task_box = QTextEdit(self)
        task_box.setReadOnly(True)
        task_box.setPlainText(task.strip())
        task_box.setMaximumHeight(110)
        layout.addWidget(task_box)

        btns = QHBoxLayout()
        btns.setSpacing(8)

        if self.unapproved_apps and not is_dangerous:
            b_enable = QPushButton("✅ تفعيل التطبيق والسماح" if ar else "✅ Enable App & Allow", self)
            b_enable.setAutoDefault(False)
            b_enable.clicked.connect(lambda: self._choose("enable_apps"))
            btns.addWidget(b_enable)
        else:
            b_session = QPushButton("✅ السماح طوال الجلسة" if ar else "✅ Allow for Session", self)
            b_session.setAutoDefault(False)
            b_session.setEnabled(not is_dangerous)
            b_session.clicked.connect(lambda: self._choose("session"))
            btns.addWidget(b_session)

        b_once = QPushButton("☑️ هذه المرة فقط" if ar else "☑️ Allow Once", self)
        b_once.setAutoDefault(False)
        b_once.clicked.connect(lambda: self._choose("once"))

        b_apps = QPushButton("📱 التطبيقات" if ar else "📱 Apps", self)
        b_apps.setAutoDefault(False)
        b_apps.clicked.connect(lambda: open_goose_apps_dialog(self))

        b_deny = QPushButton("⛔ عدم السماح" if ar else "⛔ Deny", self)
        b_deny.setAutoDefault(False)
        b_deny.setProperty("class", "DangerBtn")
        b_deny.clicked.connect(lambda: self._choose("deny"))

        btns.addWidget(b_once)
        btns.addWidget(b_apps)
        btns.addWidget(b_deny)
        layout.addLayout(btns)

    def _choose(self, decision: str) -> None:
        global _SESSION_ALLOW_GOOSE
        self.decision = decision
        if decision == "session":
            with _STATE_LOCK:
                _SESSION_ALLOW_GOOSE = True
            self.accept()
        elif decision == "enable_apps":
            for app in self.unapproved_apps:
                app["enabled"] = True
                save_single_app_pref(app)
            with _STATE_LOCK:
                _SESSION_ALLOW_GOOSE = True
            self.accept()
        elif decision == "once":
            self.accept()
        else:
            self.reject()


class _MainThreadPrompter(QObject):
    """جسر آمن لعرض نافذة الأذونات على الخيط الرئيسي للواجهة عندما يُستدعى من خيط خلفي."""

    ask_signal = Signal(str, bool, str, object, object)

    def __init__(self) -> None:
        super().__init__(None)
        self.ask_signal.connect(self._on_ask, Qt.ConnectionType.BlockingQueuedConnection)

    @Slot(str, bool, str, object, object)
    def _on_ask(
        self,
        task: str,
        is_danger: bool,
        reason: str,
        unapproved: list[dict[str, Any]],
        result_box: dict[str, Any],
    ) -> None:
        parent = QApplication.activeWindow()
        dlg = GoosePermissionDialog(task, is_danger, reason, unapproved, parent)
        result_box["ok"] = (dlg.exec() == QDialog.DialogCode.Accepted)


_PROMPTER: _MainThreadPrompter | None = None


def _get_main_prompter() -> _MainThreadPrompter | None:
    global _PROMPTER
    app = QApplication.instance()
    if app is None:
        return None
    with _STATE_LOCK:
        if _PROMPTER is None:
            p = _MainThreadPrompter()
            if p.thread() != app.thread():
                p.moveToThread(app.thread())
            _PROMPTER = p
        return _PROMPTER


def request_goose_permission(task: str, parent: QWidget | None = None) -> bool:
    """التحقق الآمن من الإذن (الجلسة + قائمة التطبيقات + درع الأمان) من أي خيط."""
    is_danger, reason = check_task_danger(task)
    _approved, unapproved = find_mentioned_apps(task)

    with _STATE_LOCK:
        session_ok = _SESSION_ALLOW_GOOSE

    if session_ok and not is_danger and not unapproved:
        return True

    app = QApplication.instance()
    if app is None:
        return False

    if QThread.currentThread() == app.thread():
        dlg = GoosePermissionDialog(task, is_danger, reason, unapproved, parent or QApplication.activeWindow())
        return dlg.exec() == QDialog.DialogCode.Accepted

    prompter = _get_main_prompter()
    if prompter is None:
        return False
    box: dict[str, Any] = {"ok": False}
    prompter.ask_signal.emit(task, is_danger, reason, unapproved, box)
    return bool(box.get("ok"))


# ==============================================================================
# القسم 4: مشغّل Goose بالبث الحي غير الحاجز وإيقاع بصري مريح للعين
# ==============================================================================

def _kill_process_safely(proc: subprocess.Popen | None) -> None:
    if proc is None:
        return
    try:
        if proc.poll() is None:
            proc.terminate()
            try:
                proc.wait(timeout=1.5)
            except subprocess.TimeoutExpired:
                proc.kill()
                proc.wait(timeout=1.5)
    except Exception:
        pass


class GooseTaskWorker(QThread):
    """يشغّل أداة Goose CLI بقراءة غير حاجزة، ويبث الخطوات حياً بإيقاع بصري جذاب مع دعم الإيقاف."""

    step_progress = Signal(str)
    task_finished = Signal(str)
    task_failed = Signal(str)

    STEP_PACING_MS = 210
    FAST_PACING_MS = 55
    TIMEOUT_SEC = 180

    def __init__(self, task: str, system_hint: str = "", lang: str = "ar", parent=None):
        super().__init__(parent)
        from runtime_safety import retain_worker
        retain_worker(self)
        self.task = task.strip()
        self.system_hint = system_hint.strip()
        self.lang = lang
        self._cancelled = False
        self._proc: subprocess.Popen | None = None

    def cancel(self) -> None:
        self._cancelled = True
        _kill_process_safely(self._proc)

    def _parse_stream_line(self, line: str) -> tuple[str | None, str | None, str]:
        """استخراج خطوة العرض، النص النهائي، ونص فحص الأوامر."""
        s = line.strip()
        if not s:
            return None, None, ""
        ar = (self.lang == "ar")
        try:
            obj = json.loads(s)
            if isinstance(obj, dict):
                ev_type = str(obj.get("type", "")).lower()
                tool_name = (
                    obj.get("tool")
                    or obj.get("tool_name")
                    or (obj.get("name") if "tool" in ev_type else None)
                )
                if tool_name:
                    step_txt = f"🔧 Goose ينفّذ: {tool_name}" if ar else f"🔧 Goose tool: {tool_name}"
                    return step_txt, None, s

                msg = obj.get("message")
                if isinstance(msg, dict):
                    content = msg.get("content")
                    if isinstance(content, list):
                        texts = [p.get("text", "") for p in content if isinstance(p, dict) and p.get("text")]
                        joined = "\n".join(texts).strip()
                        if joined:
                            return (f"💭 {joined[:70]}..." if len(joined) > 70 else f"💭 {joined}"), joined, s
                    elif isinstance(content, str) and content.strip():
                        return (f"💭 {content[:70]}..." if len(content) > 70 else f"💭 {content}"), content, s

                for k in ("text", "content", "output", "result"):
                    val = obj.get(k)
                    if isinstance(val, str) and val.strip():
                        return (f"🪿 {val[:70]}..." if len(val) > 70 else f"🪿 {val}"), val, s
                return None, None, s
        except Exception:
            pass

        return (f"🪿 {s[:80]}"), s, s

    def run(self) -> None:
        ar = (self.lang == "ar")
        try:
            if not is_goose_available():
                self.task_failed.emit(
                    "🪿 أداة Goose غير مثبتة على هذا الجهاز أو غير مضافة إلى PATH."
                    if ar else "🪿 Goose CLI is not installed or not in PATH."
                )
                return

            approved_apps, _ = find_mentioned_apps(self.task)
            full_sys = build_goose_system_prompt(self.system_hint, extra_allowed_apps=approved_apps)
            cmd = ["goose", "run", "--no-session", "--output-format", "stream-json"]
            if full_sys:
                cmd.extend(["--system", full_sys])
            cmd.extend(["-t", self.task])

            flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
            self._proc = subprocess.Popen(
                cmd,
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                text=True,
                encoding="utf-8",
                errors="replace",
                env=_build_goose_env(),
                creationflags=flags,
            )

            ev_queue: queue.Queue[tuple[str, str | None]] = queue.Queue()

            def _reader(stream, tag: str) -> None:
                try:
                    if stream is not None:
                        for ln in stream:
                            ev_queue.put((tag, ln))
                finally:
                    ev_queue.put((f"{tag}_eof", None))

            t_out = threading.Thread(target=_reader, args=(self._proc.stdout, "out"), daemon=True)
            t_err = threading.Thread(target=_reader, args=(self._proc.stderr, "err"), daemon=True)
            t_out.start()
            t_err.start()

            collected_texts: list[str] = []
            stderr_lines: list[str] = []
            pending_steps: list[str] = []
            out_done = False
            err_done = False
            start_ts = time.monotonic()
            last_emit_ts = 0.0

            while not (out_done and err_done):
                if self._cancelled:
                    _kill_process_safely(self._proc)
                    return

                if time.monotonic() - start_ts > self.TIMEOUT_SEC:
                    _kill_process_safely(self._proc)
                    self.task_failed.emit("⏱️ انتهت مهلة تنفيذ Goose." if ar else "⏱️ Goose timed out.")
                    return

                try:
                    tag, line = ev_queue.get(timeout=0.08)
                    if tag == "out_eof":
                        out_done = True
                    elif tag == "err_eof":
                        err_done = True
                    elif tag == "err" and line is not None:
                        stderr_lines.append(line)
                    elif tag == "out" and line is not None:
                        step_msg, text_chunk, raw_inspect = self._parse_stream_line(line)
                        blocked_app = _check_stream_for_blocked_app(raw_inspect)
                        if blocked_app is not None:
                            _kill_process_safely(self._proc)
                            self.task_failed.emit(
                                f"🛡️ تم إيقاف المهمة: حاول Goose الوصول إلى تطبيق غير مفعّل ({blocked_app['name']}). فعّله أولاً من قائمة التطبيقات."
                                if ar else
                                f"🛡️ Blocked: Goose attempted to access disabled app ({blocked_app['name']})."
                            )
                            return

                        is_danger, reason = check_task_danger(raw_inspect)
                        if is_danger and "tool" in raw_inspect.lower():
                            _kill_process_safely(self._proc)
                            self.task_failed.emit(
                                f"🛡️ تم إيقاف المهمة لحمايتك ({reason})."
                                if ar else f"🛡️ Task stopped by Danger Guard ({reason})."
                            )
                            return

                        if text_chunk:
                            collected_texts.append(text_chunk)
                        if step_msg:
                            pending_steps.append(step_msg)
                except queue.Empty:
                    pass

                # بث خطوة واحدة بإيقاع بصري متزن دون تعطيل القراءة
                if pending_steps:
                    pacing_sec = (self.FAST_PACING_MS if len(pending_steps) > 10 else self.STEP_PACING_MS) / 1000.0
                    now = time.monotonic()
                    if now - last_emit_ts >= pacing_sec:
                        self.step_progress.emit(pending_steps.pop(0))
                        last_emit_ts = now

            # عرض أي خطوات متبقية بإيقاع أنيق وسريع عند الكثرة بعد انتهاء التنفيذ الفعلي
            while pending_steps:
                if self._cancelled:
                    return
                self.step_progress.emit(pending_steps.pop(0))
                delay = self.FAST_PACING_MS if len(pending_steps) > 8 else self.STEP_PACING_MS
                self.msleep(delay)

            if self._cancelled:
                return

            rc = self._proc.wait(timeout=5)
            stderr_txt = "".join(stderr_lines).strip()
            final_text = "\n".join(collected_texts).strip()

            if rc != 0 and not final_text:
                self.task_failed.emit(
                    f"🪿 فشل Goose ({rc}):\n{stderr_txt[:260]}"
                    if ar else f"🪿 Goose failed ({rc}):\n{stderr_txt[:260]}"
                )
                return

            self.task_finished.emit(final_text or ("تم تنفيذ مهمة Goose بنجاح." if ar else "Goose completed."))

        except Exception as e:
            if not self._cancelled:
                self.task_failed.emit(f"🪿 خطأ أثناء تشغيل Goose:\n{e}" if ar else f"🪿 Goose error:\n{e}")
        finally:
            _kill_process_safely(self._proc)
            self._proc = None


def run_goose_blocking(
    task: str,
    system_hint: str = "",
    lang: str = "ar",
    cancel_check=None,
    timeout_sec: int = 180,
) -> str:
    """تشغيل Goose بشكل آمن ومتزامن داخل AIChatWorker (بقراءة غير حاجزة ومهلة زمنية وأذونات)."""
    ar = (lang == "ar")
    if not is_goose_available():
        raise ValueError("أداة Goose غير مثبتة على الجهاز." if ar else "Goose CLI is not installed.")

    if not request_goose_permission(task):
        raise ValueError("تم رفض إذن تشغيل Goose لهذه المهمة." if ar else "Goose permission denied by user.")

    approved_apps, _ = find_mentioned_apps(task)
    full_sys = build_goose_system_prompt(system_hint, extra_allowed_apps=approved_apps)
    cmd = ["goose", "run", "--no-session", "--output-format", "text"]
    if full_sys:
        cmd.extend(["--system", full_sys])
    cmd.extend(["-t", task])

    flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
    proc = subprocess.Popen(
        cmd,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        text=True,
        encoding="utf-8",
        errors="replace",
        env=_build_goose_env(),
        creationflags=flags,
    )

    out_parts: list[str] = []
    err_parts: list[str] = []

    def _drain(stream, bucket: list[str]) -> None:
        try:
            if stream is not None:
                bucket.append(stream.read())
        except Exception:
            pass

    t_out = threading.Thread(target=_drain, args=(proc.stdout, out_parts), daemon=True)
    t_err = threading.Thread(target=_drain, args=(proc.stderr, err_parts), daemon=True)
    t_out.start()
    t_err.start()

    start_ts = time.monotonic()
    try:
        while proc.poll() is None:
            if callable(cancel_check) and cancel_check():
                _kill_process_safely(proc)
                return ""
            if time.monotonic() - start_ts > timeout_sec:
                _kill_process_safely(proc)
                raise TimeoutError("⏱️ انتهت مهلة تنفيذ Goose." if ar else "⏱️ Goose timed out.")
            time.sleep(0.1)

        t_out.join(timeout=2)
        t_err.join(timeout=2)
        out = "".join(out_parts).strip()
        err = "".join(err_parts).strip()

        if proc.returncode != 0 and not out:
            raise ValueError(err or f"Goose exited with {proc.returncode}")
        return out
    finally:
        _kill_process_safely(proc)


# ==============================================================================
# القسم 5: دوال الربط المرن في نهاية ai_settings.py و ai_worker.py
# ==============================================================================

def enable_goose_in_settings(ns: dict[str, Any]) -> None:
    """تسجيل Goose كمزود اختياري وإضافة زر أذونات تطبيقات الجهاز داخل ai_settings.py."""
    providers = ns.get("PROVIDERS")
    default_models = ns.get("DEFAULT_MODELS")
    if isinstance(providers, list) and not any(p[0] == "goose" for p in providers):
        providers.append(("goose", "Goose AI Agent (Optional Local CLI)"))
    if isinstance(default_models, dict):
        default_models.setdefault("goose", ["goose-default"])

    orig_detect = ns.get("detect_capabilities")
    if callable(orig_detect) and not getattr(orig_detect, "_goose_wrapped", False):
        def wrapped_detect(provider: str, model: str, api_key: str, custom_vision: bool = False, lang: str = "ar") -> dict:
            if provider == "goose":
                ar = (lang == "ar")
                ok = is_goose_available()
                reason = "" if ok else ("أداة Goose غير مثبتة على الجهاز." if ar else "Goose CLI is not installed.")
                return {
                    "vision": False,
                    "image_gen": False,
                    "thinking_toggle": True,
                    "vision_reason": reason or ("اختر Gemini/OpenAI لتحليل الصور." if ar else "Use Gemini/OpenAI for Vision."),
                    "image_gen_reason": reason or ("توليد الصور متاح عبر Gemini/OpenAI." if ar else "Use Gemini/OpenAI for Images."),
                }
            return orig_detect(provider, model, api_key, custom_vision, lang)
        wrapped_detect._goose_wrapped = True
        ns["detect_capabilities"] = wrapped_detect

    dlg_cls = ns.get("AISettingsDialog")
    if dlg_cls is not None and not getattr(dlg_cls, "_goose_apps_dlg_patched", False):
        dlg_cls._goose_apps_dlg_patched = True
        orig_init = dlg_cls.__init__

        def wrapped_dlg_init(self, *args, **kwargs) -> None:
            orig_init(self, *args, **kwargs)
            ar = (getattr(self, "lang", "ar") == "ar")
            self.btn_goose_apps = QPushButton(
                "📱 أذونات تطبيقات الجهاز (Goose)" if ar else "📱 Device App Permissions (Goose)",
                self,
            )
            self.btn_goose_apps.setAutoDefault(False)
            self.btn_goose_apps.clicked.connect(lambda: open_goose_apps_dialog(self))

            forms = self.findChildren(QFormLayout)
            if forms:
                forms[0].addRow("", self.btn_goose_apps)
            elif self.layout() is not None:
                self.layout().addWidget(self.btn_goose_apps)

        dlg_cls.__init__ = wrapped_dlg_init


def enable_goose_in_worker(worker_cls: type) -> None:
    """ربط Goose بداخل AIChatWorker عند اختياره كمزود مباشر."""
    if getattr(worker_cls, "_goose_wrapped", False):
        return
    worker_cls._goose_wrapped = True
    orig_run = worker_cls.run

    def wrapped_run(self) -> None:
        if getattr(self, "provider", "") == "goose":
            try:
                if getattr(self, "web_search_enabled", False):
                    # Do not pass untrusted web results to the system-capable agent.
                    self._prepare_shared_web_search()
                    if not self._cancelled:
                        self.reply_ready.emit("وضع البحث يعرض حالة البحث والمصادر دون تشغيل أدوات Goose." if self.lang == "ar"
                                              else "Search mode displays search status and sources without running Goose tools.")
                    return
                from ai_worker import _build_automation_system_prompt
                sys_p = _build_automation_system_prompt(self.lang, self.sheet_context)
                last_msg = self.history[-1]["content"] if self.history else ""
                reply = run_goose_blocking(last_msg, sys_p, self.lang, lambda: getattr(self, "_cancelled", False))
                if not getattr(self, "_cancelled", False):
                    if not reply.strip():
                        raise ValueError("أرجع Goose رداً فارغاً." if self.lang == "ar" else "Empty response from Goose.")
                    self.reply_ready.emit(reply.strip())
            except Exception as e:
                if not getattr(self, "_cancelled", False):
                    self.error_occurred.emit(str(e))
            return
        orig_run(self)

    worker_cls.run = wrapped_run
