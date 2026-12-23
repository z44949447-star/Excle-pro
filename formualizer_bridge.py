"""
formualizer_bridge.py
المحرك المساعد لحساب المعادلات عبر مكتبة Formualizer (مفتوحة المصدر).

- يبقى formulas_engine.py هو المحرك الأساسي للتطبيق.
- هذا الملف يضيف محركاً ثانياً أقوى في دوال Excel الحديثة (XLOOKUP, SUMIFS, PMT ...).
- يترجم أسماء الدوال العربية والأسماء المخصصة إلى أسماء Excel الإنجليزية.
- عند فشل Formualizer أو عدم توفره أو ظهور #NAME? يرجع تلقائياً لمحرك التطبيق.
- لا يعتمد على Qt عند الاستيراد، ويمكن اختباره بدون واجهة.

الاستخدام:
    from formualizer_bridge import evaluate_formula_on_editor
    result = evaluate_formula_on_editor(editor, "=SUM(A1:A10)", cell="D1")
"""

from __future__ import annotations

import datetime
import json
import re
from typing import Any

try:  # المكتبة اختيارية؛ التطبيق يعمل بدونها.
    import formualizer as _fz
except Exception:  # pragma: no cover - يعتمد على البيئة
    _fz = None

MAX_FORMULA_LEN = 2000
MAX_SCAN_ROWS = 3000
MAX_SCAN_COLS = 120
MAX_CELLS = 60000
MAX_NAMED_RANGE_EXPANSIONS = 200
MAX_CELL_CHARS = 300

# دوال خاصة بالتطبيق لا يعرفها Formualizer؛ نستخدم لها محرك التطبيق مباشرة.
APP_ONLY_FUNCTIONS = frozenset({
    "MINUS", "MULTIPLY", "DIVIDE",
    "LOOKUP_WHERE", "SUMIFS_SMART", "COUNTIFS_SMART", "GROUP_SUMMARY",
    "TEXT_PART", "TEXT_BEFORE", "TEXT_AFTER", "CLEAN_TEXT",
    "LOAN_PAYMENT", "DATE_DIFF_SMART",
})

_ERROR_KIND_TO_CODE = {
    "div": "#DIV/0!",
    "value": "#VALUE!",
    "ref": "#REF!",
    "name": "#NAME?",
    "num": "#NUM!",
    "na": "#N/A",
    "n/a": "#N/A",
    "spill": "#SPILL!",
    "null": "#NULL!",
    "calc": "#CALC!",
    "circ": "#REF!",
    "error": "#ERROR!",
}

_NUM_RE = re.compile(r"^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$")
_FUNC_CALL_RE = re.compile(r"(?<![\w\u0600-\u06FF.])([A-Za-z_][A-Za-z0-9_.]*)\s*\(")
_STRING_LITERAL_RE = re.compile(r'("(?:""|[^"])*"|\'(?:\'\'|[^\'])*\'!?)')
_SINGLE_CELL_RE = re.compile(r"^\$?([A-Za-z]{1,3})\$?([1-9][0-9]{0,6})$")


def is_available() -> bool:
    """هل مكتبة Formualizer مثبتة وتعمل؟"""
    return _fz is not None


def release_info() -> dict:
    """معلومات المحرك المساعد للتشخيص."""
    return {
        "available": is_available(),
        "version": getattr(_fz, "__version__", "") if _fz is not None else "",
    }


# ==============================================================================
# ترجمة أسماء الدوال العربية والمخصصة
# ==============================================================================

_alias_cache: dict[str, Any] = {"signature": None, "map": {}, "pattern": None}


def _arabic_aliases() -> dict[str, str]:
    """أسماء الدوال العربية والمخصصة -> اسم Excel الإنجليزي."""
    try:
        import formulas_engine as fe
    except Exception:
        return {}
    aliases: dict[str, str] = {}
    for spec in getattr(fe, "FUNCTION_SPECS", []):
        fid = str(spec.get("id", "")).strip().upper()
        ar = str(spec.get("ar", "")).strip()
        if not fid or not ar:
            continue
        aliases[ar] = fid
        aliases[ar.replace(" ", "_")] = fid
        aliases[ar.replace("_", " ")] = fid
    aliases["أضف أيام"] = "EDATE"
    aliases["أضف_أيام"] = "EDATE"
    try:
        for fid, cname in (fe.load_custom_functions() or {}).items():
            cname = str(cname).strip()
            if cname:
                aliases[cname] = str(fid).strip().upper()
    except Exception:
        pass
    return aliases


def _alias_pattern() -> tuple[dict[str, str], re.Pattern | None]:
    import os
    try:
        import formulas_engine as fe
        custom_file = getattr(fe, "CUSTOM_FUNCTIONS_FILE", "")
        sig = (getattr(fe, "FUNCTION_SPECS", None).__len__() if hasattr(getattr(fe, "FUNCTION_SPECS", None), "__len__") else 0,
               os.path.getmtime(custom_file) if custom_file and os.path.exists(custom_file) else 0)
    except Exception:
        sig = 0
    if _alias_cache["signature"] == sig and _alias_cache["pattern"] is not None:
        return _alias_cache["map"], _alias_cache["pattern"]
    aliases = _arabic_aliases()
    # نستبعد الأسماء اللاتينية المطابقة لاسم الدالة نفسها حتى لا نغير شيئاً بلا داعٍ.
    keys = [k for k in aliases if k and (k != aliases[k])]
    keys.sort(key=len, reverse=True)
    pattern = None
    if keys:
        body = "|".join(re.escape(k) for k in keys)
        pattern = re.compile(r"(?<![\w\u0600-\u06FF])(?:" + body + r")\s*(?=\()", re.IGNORECASE)
    _alias_cache.update(signature=sig, map=aliases, pattern=pattern)
    return aliases, pattern


def translate_formula(formula: str) -> str:
    """تحويل أسماء الدوال العربية/المخصصة داخل الصيغة إلى أسماء Excel مع تجاهل النصوص."""
    text = str(formula or "").strip()
    if not text:
        return ""
    if not text.startswith("="):
        text = "=" + text
    aliases, pattern = _alias_pattern()
    if pattern is None:
        return text
    parts = _STRING_LITERAL_RE.split(text)
    for i in range(0, len(parts), 2):
        def _repl(m: re.Match) -> str:
            token = m.group(0).strip()
            return aliases.get(token) or aliases.get(token.upper()) or token
        parts[i] = pattern.sub(_repl, parts[i])
    return "".join(parts)


def _function_names(formula: str) -> list[str]:
    """أسماء الدوال المستخدمة في الصيغة (خارج النصوص)."""
    names: list[str] = []
    for seg in _STRING_LITERAL_RE.split(str(formula or ""))[::2]:
        for m in _FUNC_CALL_RE.finditer(seg):
            name = m.group(1).upper()
            if name not in names:
                names.append(name)
    return names


def app_only_functions(formula: str) -> list[str]:
    """أسماء الدوال الخاصة بالتطبيق الموجودة في الصيغة."""
    return [n for n in _function_names(formula) if n in APP_ONLY_FUNCTIONS]


# ==============================================================================
# تحويل القيم
# ==============================================================================

def _coerce_cell_value(raw: str) -> Any:
    """تحويل نص الخلية إلى قيمة مناسبة لـ Formualizer."""
    s = str(raw or "").strip()
    if s == "":
        return None
    if _NUM_RE.match(s):
        try:
            if re.match(r"^[+-]?\d+$", s):
                return int(s)
            return float(s)
        except (ValueError, OverflowError):
            return s
    upper = s.upper()
    if upper == "TRUE":
        return True
    if upper == "FALSE":
        return False
    return s


def _format_value(val: Any) -> tuple[bool, str, str]:
    """ترجع (نجاح؟، النص المنسق، رمز الخطأ)."""
    if isinstance(val, dict) and str(val.get("type", "")).lower() == "error":
        kind = str(val.get("kind", "")).strip().lower()
        return False, _ERROR_KIND_TO_CODE.get(kind, "#ERROR!"), _ERROR_KIND_TO_CODE.get(kind, "#ERROR!")
    kind_attr = getattr(val, "kind", None)
    if kind_attr is not None and not isinstance(val, (str, bytes)):
        code = _ERROR_KIND_TO_CODE.get(str(kind_attr).strip().lower(), "#ERROR!")
        return False, code, code
    try:
        from formulas_engine import _format_result
        text = _format_result(val)
    except Exception:
        if val is None:
            text = ""
        elif isinstance(val, bool):
            text = "TRUE" if val else "FALSE"
        elif isinstance(val, (int, float)):
            f = float(val)
            text = str(int(f)) if f.is_integer() else format(f, ".15g")
        elif isinstance(val, datetime.datetime):
            text = val.strftime("%Y-%m-%d %H:%M")
        elif isinstance(val, datetime.date):
            text = val.strftime("%Y-%m-%d")
        else:
            text = str(val)
    return True, text, ""


# ==============================================================================
# بناء المصنف المؤقت من ورقة التطبيق
# ==============================================================================

def _table_sheets(editor) -> list[tuple[str, Any]]:
    """قائمة (اسم الورقة، جدولها) من المحرر."""
    tabs = getattr(editor, "sheets_tabs", None)
    sheets: list[tuple[str, Any]] = []
    if tabs is not None and hasattr(tabs, "widget"):
        try:
            for i in range(int(tabs.count())):
                w = tabs.widget(i)
                if w is not None:
                    name = str(tabs.tabText(i)).strip() or f"Sheet{i + 1}"
                    sheets.append((name, w))
        except Exception:
            sheets = []
    if not sheets:
        cur = editor.current_table() if hasattr(editor, "current_table") else None
        if cur is not None:
            sheets.append(("Sheet1", cur))
    return sheets


def _cell_raw(table, r: int, c: int) -> str:
    try:
        if hasattr(table, "get_raw_cell_text"):
            return str(table.get_raw_cell_text(r, c) or "")
        it = table.item(r, c)
        return str(it.text() if it is not None else "")
    except Exception:
        return ""


def _expand_named(formula: str, named: dict[str, str] | None) -> str:
    if not named:
        return formula
    try:
        from formulas_engine import _expand_named_ranges_in_expr
        body = formula[1:] if formula.startswith("=") else formula
        # نطوي عدد التوسعات حتى لا تفسد الصيغ الكبيرة.
        count = 0
        for name in sorted(named.keys(), key=len, reverse=True):
            if str(name) and str(name) in body:
                count += 1
        if count > MAX_NAMED_RANGE_EXPANSIONS:
            return formula
        expanded = _expand_named_ranges_in_expr(body, named)
        return "=" + expanded
    except Exception:
        return formula


def _build_workbook(sheets: list[tuple[str, Any]], named: dict[str, str] | None, notes: list[str]):
    """بناء مصنف Formualizer مؤقتاً من أوراق التطبيق. يرجع (workbook, bounds)."""
    wb = _fz.Workbook()
    bounds: dict[str, tuple[int, int]] = {}
    seen_names: set[str] = set()
    for idx, (name, table) in enumerate(sheets):
        sheet_name = name[:31] or f"Sheet{idx + 1}"
        base = sheet_name
        k = 2
        while sheet_name.lower() in seen_names:
            suffix = f" ({k})"
            sheet_name = base[:31 - len(suffix)] + suffix
            k += 1
        seen_names.add(sheet_name.lower())
        handle = wb.sheet(sheet_name)
        try:
            n_rows = min(int(table.rowCount()), MAX_SCAN_ROWS)
            n_cols = min(int(table.columnCount()), MAX_SCAN_COLS)
        except Exception:
            n_rows = n_cols = 0
        if int(getattr(table, "rowCount", lambda: 0)() or 0) > MAX_SCAN_ROWS or int(getattr(table, "columnCount", lambda: 0)() or 0) > MAX_SCAN_COLS:
            notes.append(f"تم فحص أول {n_rows} صف و{n_cols} عمود فقط من الورقة «{sheet_name}».")
        used_r = used_c = -1
        scanned = 0
        for r in range(n_rows):
            for c in range(n_cols):
                scanned += 1
                if scanned > MAX_CELLS:
                    break
                it = table.item(r, c)
                if it is None:
                    continue
                raw = _cell_raw(table, r, c)
                if raw.strip() == "":
                    continue
                # الخلية المعروضة قد تكون نتيجة معادلة؛ نتجاهل النتيجة ونأخذ الصيغة الأصلية.
                if raw.startswith("="):
                    f_text = _expand_named(raw, named)
                    f_text = translate_formula(f_text)
                    try:
                        handle.set_formula(r + 1, c + 1, f_text)
                        used_r, used_c = max(used_r, r), max(used_c, c)
                    except Exception:
                        notes.append(f"تعذر تحميل معادلة في {sheet_name}!{r + 1},{c + 1}.")
                else:
                    val = _coerce_cell_value(raw)
                    if val is not None:
                        try:
                            handle.set_value(r + 1, c + 1, val)
                            used_r, used_c = max(used_r, r), max(used_c, c)
                        except Exception:
                            pass
            if scanned > MAX_CELLS:
                notes.append("تم الوصول إلى الحد الأقصى لخلايا الفحص؛ قد تكون بعض الخلايا البعيدة غير محمّلة.")
                break
        bounds[sheet_name] = (used_r, used_c)
    return wb, bounds


def _free_cell(sheet_name: str, table, bounds: tuple[int, int], formula: str) -> tuple[int, int]:
    """اختيار خلية فارغة بعيدة عن البيانات لوضع الصيغة فيها."""
    used_r, used_c = bounds
    try:
        n_rows, n_cols = int(table.rowCount()), int(table.columnCount())
    except Exception:
        n_rows = n_cols = 0
    candidates = [
        (0, max(used_c + 2, 3)),
        (max(used_r + 2, 2), 0),
        (max(used_r + 2, 2), max(used_c + 2, 3)),
        (0, max(n_cols - 1, 0)),
    ]
    for r, c in candidates:
        if n_rows and r >= n_rows or n_cols and c >= n_cols:
            continue
        if table.item(r, c) is None:
            return r, c
    return max(used_r + 2, 2), max(used_c + 2, 3)


def _parse_single_cell(cell: Any) -> tuple[int, int] | None:
    if not isinstance(cell, str):
        return None
    m = _SINGLE_CELL_RE.match(cell.strip())
    if not m:
        return None
    letters, digits = m.group(1).upper(), int(m.group(2))
    col = 0
    for ch in letters:
        col = col * 26 + (ord(ch) - 64)
    return digits - 1, col - 1


def _evaluate_with_formualizer(editor, formula: str, cell: Any, notes: list[str]) -> dict:
    sheets = _table_sheets(editor)
    if not sheets:
        return {"ok": False, "engine": "formualizer", "result": "", "error": "#REF!",
                "translated": "", "notes": notes + ["لا توجد ورقة نشطة."]}
    named = getattr(editor, "_named_ranges", None)
    wb, bounds = _build_workbook(sheets, named if isinstance(named, dict) else None, notes)
    active_table = editor.current_table() if hasattr(editor, "current_table") else sheets[0][1]
    wb_names = list(wb.sheet_names) if not callable(wb.sheet_names) else list(wb.sheet_names())
    active_name = None
    for idx, (name, table) in enumerate(sheets):
        if table is active_table and idx < len(wb_names):
            active_name = wb_names[idx]
            break
    if active_name is None:
        active_name = wb_names[0] if wb_names else "Sheet1"

    expanded = _expand_named(formula, named if isinstance(named, dict) else None)
    translated = translate_formula(expanded)
    given = _parse_single_cell(cell) if cell else None
    if given is not None:
        r, c = given
        if active_table.item(r, c) is not None:
            notes.append("الخلية المطلوبة غير فارغة؛ حُسبت الصيغة في موضع فارغ بدل تعديل بياناتك.")
            r, c = _free_cell(active_name, active_table, bounds.get(active_name, (-1, -1)), translated)
    else:
        r, c = _free_cell(active_name, active_table, bounds.get(active_name, (-1, -1)), translated)
    handle = wb.sheet(active_name)
    try:
        handle.set_formula(r + 1, c + 1, translated)
    except Exception as exc:
        return {"ok": False, "engine": "formualizer", "result": "", "error": "#ERROR!",
                "translated": translated, "notes": notes + [f"تعذر تحليل الصيغة في Formualizer: {exc}"]}
    try:
        raw_val = wb.evaluate_cell(active_name, r + 1, c + 1)
    except Exception as exc:
        return {"ok": False, "engine": "formualizer", "result": "", "error": "#ERROR!",
                "translated": translated, "notes": notes + [f"فشل الحساب في Formualizer: {exc}"]}
    ok, text, err = _format_value(raw_val)
    return {
        "ok": ok,
        "engine": "formualizer",
        "result": text,
        "error": err,
        "translated": translated,
        "cell": f"{_col_letters(c)}{r + 1}",
        "notes": notes,
    }


def _col_letters(idx: int) -> str:
    res = ""
    n = int(idx) + 1
    while n > 0:
        n, rem = divmod(n - 1, 26)
        res = chr(65 + rem) + res
    return res or "A"


def _evaluate_with_app_engine(editor, formula: str, cell: Any, notes: list[str]) -> dict:
    table = editor.current_table() if hasattr(editor, "current_table") else None
    if table is None:
        return {"ok": False, "engine": "app", "result": "", "error": "#REF!",
                "translated": "", "notes": notes + ["لا توجد ورقة نشطة."]}
    engine = getattr(table, "formula_engine", None)
    if engine is None:
        return {"ok": False, "engine": "app", "result": "", "error": "#ERROR!",
                "translated": "", "notes": notes + ["محرك معادلات التطبيق غير متاح."]}
    r, c = _parse_single_cell(cell) if cell else (0, 0)
    try:
        ok, val = engine.evaluate_expression(formula, r or 0, c or 0)
    except Exception as exc:
        return {"ok": False, "engine": "app", "result": "", "error": "#ERROR!",
                "translated": "", "notes": notes + [f"فشل محرك التطبيق: {exc}"]}
    err = "" if ok else str(val or "#ERROR!")
    return {
        "ok": bool(ok),
        "engine": "app",
        "result": str(val or "") if ok else "",
        "error": err,
        "translated": "",
        "notes": notes,
    }


# ==============================================================================
# الواجهة العامة
# ==============================================================================

def evaluate_formula_on_editor(editor, formula: str, cell: str | None = None, engine: str = "auto") -> dict:
    """
    حساب صيغة على بيانات المحرر الحالية.

    engine:
      - "auto" (الافتراضي): Formualizer أولاً، ثم محرك التطبيق عند الحاجة.
      - "formualizer": Formualizer فقط.
      - "app": محرك التطبيق فقط.
    ترجع قاموساً: ok, engine, result, error, translated, notes.
    """
    original = str(formula or "").strip()
    notes: list[str] = []
    mode = str(engine or "auto").strip().lower()
    if mode not in ("auto", "formualizer", "app"):
        mode = "auto"
    if not original:
        return {"ok": False, "engine": "none", "formula": "", "result": "",
                "error": "#ERROR!", "translated": "", "notes": ["الصيغة فارغة."]}
    if len(original) > MAX_FORMULA_LEN:
        return {"ok": False, "engine": "none", "formula": original[:100], "result": "",
                "error": "#ERROR!", "translated": "", "notes": [f"الصيغة أطول من الحد ({MAX_FORMULA_LEN} حرف)."]}
    if not original.startswith("="):
        original = "=" + original
    if len(original.lstrip("=")) == 0:
        return {"ok": False, "engine": "none", "formula": original, "result": "",
                "error": "#ERROR!", "translated": "", "notes": ["الصيغة فارغة."]}

    translated_preview = translate_formula(_expand_named(original, getattr(editor, "_named_ranges", None)
                                                         if isinstance(getattr(editor, "_named_ranges", None), dict) else None))
    app_only = app_only_functions(translated_preview)

    def _finish(res: dict) -> dict:
        res.setdefault("formula", original)
        res.setdefault("translated", translated_preview)
        res.setdefault("notes", [])
        res["mode"] = mode
        return res

    if mode == "app":
        return _finish(_evaluate_with_app_engine(editor, original, cell, notes))

    if not is_available():
        if mode == "formualizer":
            return _finish({"ok": False, "engine": "formualizer", "result": "", "error": "#NAME?",
                            "notes": notes + ["مكتبة Formualizer غير مثبتة."]})
        notes.append("Formualizer غير متوفرة؛ استُخدم محرك التطبيق.")
        return _finish(_evaluate_with_app_engine(editor, original, cell, notes))

    if app_only:
        if mode == "formualizer":
            return _finish({"ok": False, "engine": "formualizer", "result": "", "error": "#NAME?",
                            "notes": notes + ["الصيغة تستخدم دوالاً خاصة بالتطبيق: " + ", ".join(app_only)]})
        notes.append("الصيغة تستخدم دوالاً خاصة بالتطبيق؛ استُخدم محرك التطبيق: " + ", ".join(app_only))
        return _finish(_evaluate_with_app_engine(editor, original, cell, notes))

    res = _evaluate_with_formualizer(editor, original, cell, notes)
    if res.get("ok"):
        return _finish(res)
    err = str(res.get("error") or "")
    # الأخطاء الحقيقية مثل #DIV/0! و#N/A هي نتيجة حساب صحيحة، لا سبباً للرجوع.
    if mode == "formualizer" or err not in ("#NAME?", "#ERROR?", "#ERROR!"):
        return _finish(res)
    # فشل Formualizer (دالة أو اسم غير مدعوم) -> رجوع تلقائي لمحرك التطبيق.
    fb_notes = list(res.get("notes") or [])
    fb_notes.append(f"Formualizer أرجع {err or 'خطأ'}؛ جرّب محرك التطبيق.")
    fb = _evaluate_with_app_engine(editor, original, cell, fb_notes)
    fb["formualizer_error"] = res.get("error", "")
    if fb.get("ok"):
        fb["notes"] = fb_notes + ["نجح الحساب بمحرك التطبيق."]
    return _finish(fb)


def evaluate_formula_payload(editor, action: dict) -> str:
    """تنفيذ أداة الذكاء الاصطناعي evaluate_formula_advanced وإرجاع JSON."""
    formula = str(action.get("formula") or "")
    cell = action.get("cell")
    engine = str(action.get("engine") or "auto")
    result = evaluate_formula_on_editor(editor, formula, cell if isinstance(cell, str) else None, engine)
    return json.dumps(result, ensure_ascii=False, separators=(",", ":"))


# ==============================================================================
# تدقيق معادلات الورقة (مقارنة المعروض بنتيجة المحرك المتقدم)
# ==============================================================================

MAX_VERIFY_CELLS = 500
MAX_VERIFY_LIST = 50


def _parse_range(cell: Any) -> tuple[int, int, int, int] | None:
    if not isinstance(cell, str) or not cell.strip():
        return None
    parts = cell.strip().replace("$", "").upper().split(":")
    if len(parts) > 2:
        return None
    p1 = _parse_single_cell(parts[0])
    p2 = _parse_single_cell(parts[1]) if len(parts) == 2 else p1
    if p1 is None or p2 is None:
        return None
    return min(p1[0], p2[0]), min(p1[1], p2[1]), max(p1[0], p2[0]), max(p1[1], p2[1])


def _values_match(a: str, b: str) -> bool:
    sa, sb = str(a or "").strip(), str(b or "").strip()
    if sa == sb:
        return True
    try:
        fa, fb = float(sa), float(sb)
        return abs(fa - fb) <= 1e-9 * max(1.0, abs(fa), abs(fb))
    except (ValueError, OverflowError):
        return sa.casefold() == sb.casefold()


def verify_formulas(editor, cell_range: str | None = None) -> dict:
    """
    تدقيق معادلات الورقة النشطة: نحسب كل معادلة بالمحرك المتقدم ونقارنها بالقيمة المعروضة.
    لا يعدّل أي شيء. يرجع تقريراً مختصراً بالأخطاء والاختلافات والدوال غير المدعومة.
    """
    if not is_available():
        return {"ok": False, "error": "محرك Formualizer غير مثبت."}
    sheets = _table_sheets(editor)
    table = editor.current_table() if hasattr(editor, "current_table") else None
    if not sheets or table is None:
        return {"ok": False, "error": "لا توجد ورقة نشطة."}
    notes: list[str] = []
    wb, _bounds = _build_workbook(sheets, getattr(editor, "_named_ranges", None)
                                  if isinstance(getattr(editor, "_named_ranges", None), dict) else None, notes)
    wb_names = list(wb.sheet_names) if not callable(wb.sheet_names) else list(wb.sheet_names())
    sheet_name = None
    for idx, (_n, tbl) in enumerate(sheets):
        if tbl is table and idx < len(wb_names):
            sheet_name = wb_names[idx]
            break
    if sheet_name is None:
        return {"ok": False, "error": "تعذر تحديد الورقة النشطة."}
    rng = _parse_range(cell_range) if cell_range else None
    if rng is None:
        n_rows = min(int(table.rowCount()), MAX_SCAN_ROWS)
        n_cols = min(int(table.columnCount()), MAX_SCAN_COLS)
        r1, c1, r2, c2 = 0, 0, max(0, n_rows - 1), max(0, n_cols - 1)
    else:
        r1, c1, r2, c2 = rng
        r2 = min(r2, max(0, int(table.rowCount()) - 1))
        c2 = min(c2, max(0, int(table.columnCount()) - 1))
    checked = matched = mismatched = engine_errors = unsupported = 0
    truncated = False
    mismatch_list: list[dict] = []
    error_list: list[dict] = []
    unsupported_list: list[dict] = []
    named = getattr(editor, "_named_ranges", None)
    named = named if isinstance(named, dict) else None
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            it = table.item(r, c)
            if it is None:
                continue
            raw = _cell_raw(table, r, c)
            if not raw.lstrip().startswith("="):
                continue
            if checked >= MAX_VERIFY_CELLS:
                truncated = True
                break
            displayed = ""
            try:
                displayed = str(it.text())
            except Exception:
                pass
            translated = translate_formula(_expand_named(raw, named))
            app_only = app_only_functions(translated)
            if app_only:
                unsupported += 1
                if len(unsupported_list) < MAX_VERIFY_LIST:
                    unsupported_list.append({"cell": f"{_col_letters(c)}{r + 1}", "formula": raw[:MAX_FORMULA_LEN],
                                             "functions": app_only})
                continue
            checked += 1
            try:
                raw_val = wb.evaluate_cell(sheet_name, r + 1, c + 1)
                ok_v, text, err = _format_value(raw_val)
            except Exception as exc:
                ok_v, text, err = False, "", f"#ERROR! ({exc})"
            coord = f"{_col_letters(c)}{r + 1}"
            if not ok_v:
                engine_errors += 1
                if len(error_list) < MAX_VERIFY_LIST:
                    error_list.append({"cell": coord, "formula": raw[:MAX_FORMULA_LEN], "advanced": err, "displayed": displayed[:MAX_CELL_CHARS]})
                continue
            if _values_match(displayed, text):
                matched += 1
            else:
                mismatched += 1
                if len(mismatch_list) < MAX_VERIFY_LIST:
                    mismatch_list.append({"cell": coord, "formula": raw[:MAX_FORMULA_LEN],
                                          "displayed": displayed[:MAX_CELL_CHARS], "advanced": text[:MAX_CELL_CHARS]})
        if truncated:
            break
    payload = {
        "ok": True,
        "sheet": sheet_name,
        "range": cell_range or "whole_sheet",
        "checked": checked,
        "matched": matched,
        "mismatched": mismatched,
        "engine_errors": engine_errors,
        "unsupported": unsupported,
        "truncated": truncated,
        "mismatches": mismatch_list,
        "errors": error_list,
        "unsupported_formulas": unsupported_list,
    }
    if notes:
        payload["notes"] = notes
    return payload


def verify_formulas_payload(editor, action: dict) -> str:
    """تنفيذ أداة الذكاء الاصطناعي verify_formulas وإرجاع JSON."""
    cell = action.get("cell")
    result = verify_formulas(editor, cell if isinstance(cell, str) else None)
    return json.dumps(result, ensure_ascii=False, separators=(",", ":"))


# ==============================================================================
# القيم المخزنة عند الحفظ (cached values)
# ==============================================================================

def apply_cached_values_to_xlsx(path: str, *, max_formulas: int = 20000) -> dict:
    """
    حساب القيم المخزنة لملف xlsx بعد حفظه عبر openpyxl.
    يحافظ على الصيغ كما هي ويضيـف القيم المحسوبة للدوال القياسية فقط.
    لا يرفع استثناء: عند أي فشل يبقى الملف المحفوظ كما هو.
    """
    if not is_available():
        return {"applied": False, "reason": "unavailable"}
    tmp = ""
    try:
        import os
        target = os.fspath(path)
        if not str(target).lower().endswith(".xlsx") or not os.path.exists(target):
            return {"applied": False, "reason": "not_xlsx"}
        tmp = f"{target}.cached.xlsx"
        res = _fz.recalculate_file(target, output=tmp, limits={"maxFormulaCells": int(max_formulas)})
        if os.path.exists(tmp) and os.path.getsize(tmp) > 0:
            os.replace(tmp, target)
            info = res if isinstance(res, dict) else {}
            return {
                "applied": True,
                "status": str(info.get("status", "")),
                "evaluated": int(info.get("evaluated", 0) or 0),
                "errors": int(info.get("errors", 0) or 0),
                "unknown_functions": info.get("unknown_functions", []) or [],
            }
        return {"applied": False, "reason": "no_output"}
    except Exception as exc:
        return {"applied": False, "reason": str(exc)}
    finally:
        if tmp:
            try:
                import os
                if os.path.exists(tmp):
                    os.remove(tmp)
            except Exception:
                pass
