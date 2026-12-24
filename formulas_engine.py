"""
formulas_engine.py
محرك المعادلات الشامل (مكتبة الـ 57 دالة: 44 أساسية + 10 متقدمة + XLOOKUP, INDEX, MATCH):
- يدعم الأسماء العربية، الإنجليزية، والأسماء المخصصة من custom_functions.json.
- التخزين المؤقت الذكي (Cache) + شجرة الاعتماديات (Dependency Graph) + الحساب الجزئي السريع.
- تشخيص الأخطاء بالعربية + الانسكاب الذكي (Smart Spill) + تدقيق الصيغ (Precedents / Dependents / Evaluate).
- محرك حساب تعابير فوري لشريط المسودة الحسابية وأدوات الاستهداف (Goal Seek).
"""

import datetime
from decimal import Decimal, ROUND_HALF_UP, ROUND_UP, localcontext
import json
import math
import os
import re
import statistics
from collections import deque
from typing import Any, Callable

from theme_icons import get_base_dir

CUSTOM_FUNCTIONS_FILE = os.path.join(get_base_dir(), "custom_functions.json")

# ==============================================================================
# القسم 1: تعريف مكتبة الـ 57 دالة
# ==============================================================================

FUNCTION_SPECS: list[dict[str, str]] = [
    {"id": "SUM", "ar": "جمع", "cat_ar": "الرياضيات", "cat_en": "Math", "args": "A1:A10", "desc_ar": "جمع الأرقام في نطاق أو قيم", "desc_en": "Sum numbers"},
    {"id": "MINUS", "ar": "اطرح", "cat_ar": "الرياضيات", "cat_en": "Math", "args": "A1, B1", "desc_ar": "طرح الرقم الثاني من الأول", "desc_en": "Subtract two numbers"},
    {"id": "MULTIPLY", "ar": "اضرب", "cat_ar": "الرياضيات", "cat_en": "Math", "args": "A1, B1", "desc_ar": "ضرب الأرقام ببعضها", "desc_en": "Multiply numbers"},
    {"id": "DIVIDE", "ar": "اقسم", "cat_ar": "الرياضيات", "cat_en": "Math", "args": "A1, B1", "desc_ar": "قسمة الرقم الأول على الثاني", "desc_en": "Divide two numbers"},
    {"id": "MOD", "ar": "باقي القسمة", "cat_ar": "الرياضيات", "cat_en": "Math", "args": "10, 3", "desc_ar": "باقي قسمة رقم على آخر", "desc_en": "Remainder of division"},
    {"id": "POWER", "ar": "أس", "cat_ar": "الرياضيات", "cat_en": "Math", "args": "2, 3", "desc_ar": "رفع رقم إلى أس معين", "desc_en": "Raise to power"},
    {"id": "SQRT", "ar": "جذر", "cat_ar": "الرياضيات", "cat_en": "Math", "args": "16", "desc_ar": "الجذر التربيعي للرقم", "desc_en": "Square root"},
    {"id": "ABS", "ar": "مطلق", "cat_ar": "الرياضيات", "cat_en": "Math", "args": "-5", "desc_ar": "القيمة المطلقة بدون إشارة", "desc_en": "Absolute value"},
    {"id": "ROUND", "ar": "تقريب", "cat_ar": "الرياضيات", "cat_en": "Math", "args": "3.1415, 2", "desc_ar": "تقريب رقم لأقرب عدد خانات", "desc_en": "Round to digits"},

    {"id": "AVERAGE", "ar": "متوسط", "cat_ar": "الإحصاء", "cat_en": "Statistics", "args": "A1:A10", "desc_ar": "المتوسط الحسابي للأرقام", "desc_en": "Average of numbers"},
    {"id": "COUNT", "ar": "عدد", "cat_ar": "الإحصاء", "cat_en": "Statistics", "args": "A1:A10", "desc_ar": "عد الخلايا التي تحتوي أرقاماً", "desc_en": "Count numeric cells"},
    {"id": "COUNTA", "ar": "عد_غير_فارغ", "cat_ar": "الإحصاء", "cat_en": "Statistics", "args": "A1:A10", "desc_ar": "عد الخلايا غير الفارغة", "desc_en": "Count non-empty cells"},
    {"id": "MAX", "ar": "أكبر", "cat_ar": "الإحصاء", "cat_en": "Statistics", "args": "A1:A10", "desc_ar": "إيجاد أكبر قيمة رقمية", "desc_en": "Maximum value"},
    {"id": "MIN", "ar": "أصغر", "cat_ar": "الإحصاء", "cat_en": "Statistics", "args": "A1:A10", "desc_ar": "إيجاد أصغر قيمة رقمية", "desc_en": "Minimum value"},
    {"id": "MEDIAN", "ar": "وسيط", "cat_ar": "الإحصاء", "cat_en": "Statistics", "args": "A1:A10", "desc_ar": "الوسيط الإحصائي للقيم", "desc_en": "Median value"},
    {"id": "COUNTIF", "ar": "عدد المطابق", "cat_ar": "الإحصاء", "cat_en": "Statistics", "args": "A1:A10, \">50\"", "desc_ar": "عد الخلايا المطابقة لشرط", "desc_en": "Count matching condition"},

    {"id": "CONCATENATE", "ar": "دمج نص", "cat_ar": "النصوص", "cat_en": "Text", "args": "A1, \" \", B1", "desc_ar": "دمج عدة نصوص في نص واحد", "desc_en": "Join text strings"},
    {"id": "LEN", "ar": "طول النص", "cat_ar": "النصوص", "cat_en": "Text", "args": "A1", "desc_ar": "حساب عدد الأحرف في النص", "desc_en": "Length of text"},
    {"id": "VALUE", "ar": "قيمة", "cat_ar": "النصوص", "cat_en": "Text", "args": "A1", "desc_ar": "تحويل النص إلى رقم", "desc_en": "Convert text to number"},
    {"id": "RIGHT", "ar": "استخرج يمين", "cat_ar": "النصوص", "cat_en": "Text", "args": "A1, 3", "desc_ar": "استخراج أحرف من نهاية النص", "desc_en": "Right characters"},
    {"id": "LEFT", "ar": "استخرج يسار", "cat_ar": "النصوص", "cat_en": "Text", "args": "A1, 3", "desc_ar": "استخراج أحرف من بداية النص", "desc_en": "Left characters"},
    {"id": "MID", "ar": "استخرج وسط", "cat_ar": "النصوص", "cat_en": "Text", "args": "A1, 2, 4", "desc_ar": "استخراج جزء من وسط النص", "desc_en": "Middle characters"},
    {"id": "UPPER", "ar": "حروف كبيرة", "cat_ar": "النصوص", "cat_en": "Text", "args": "A1", "desc_ar": "تحويل النص الإنجليزي لكبير", "desc_en": "Uppercase text"},
    {"id": "LOWER", "ar": "حروف صغيرة", "cat_ar": "النصوص", "cat_en": "Text", "args": "A1", "desc_ar": "تحويل النص الإنجليزي لصغير", "desc_en": "Lowercase text"},
    {"id": "TRIM", "ar": "احذف مسافات", "cat_ar": "النصوص", "cat_en": "Text", "args": "A1", "desc_ar": "حذف المسافات الزائدة", "desc_en": "Remove extra spaces"},

    {"id": "FIND", "ar": "ابحث عن نص", "cat_ar": "البحث المتقدم", "cat_en": "Lookup & Text", "args": "\"نص\", A1", "desc_ar": "إيجاد موقع نص داخل نص آخر", "desc_en": "Find substring position"},
    {"id": "SUBSTITUTE", "ar": "استبدل نص", "cat_ar": "البحث المتقدم", "cat_en": "Lookup & Text", "args": "A1, \"قديم\", \"جديد\"", "desc_ar": "استبدال كلمة بأخرى في النص", "desc_en": "Replace text"},
    {"id": "VLOOKUP", "ar": "ابحث عمودي", "cat_ar": "البحث المتقدم", "cat_en": "Lookup & Text", "args": "E1, A1:C10, 2, FALSE", "desc_ar": "البحث في العمود الأول وإرجاع قيمة", "desc_en": "Vertical lookup"},
    {"id": "XLOOKUP", "ar": "بحث شامل", "cat_ar": "البحث المتقدم", "cat_en": "Lookup & Text", "args": "E1, A2:A10, C2:C10, \"غير موجود\"", "desc_ar": "بحث مرن في أي نطاق أفقي أو عمودي وإرجاع النتيجة المقابلة", "desc_en": "Modern flexible lookup"},
    {"id": "INDEX", "ar": "فهرس", "cat_ar": "البحث المتقدم", "cat_en": "Lookup & Text", "args": "A1:C10, 2, 3", "desc_ar": "إرجاع قيمة خلية حسب رقم الصف والعمود داخل النطاق", "desc_en": "Value at row and column in range"},
    {"id": "MATCH", "ar": "مطابقة", "cat_ar": "البحث المتقدم", "cat_en": "Lookup & Text", "args": "E1, A1:A10, 0", "desc_ar": "إرجاع الترتيب الرقمي لموقع قيمة داخل نطاق", "desc_en": "Position of item in range"},

    {"id": "TODAY", "ar": "اليوم", "cat_ar": "التواريخ", "cat_en": "Date & Time", "args": "", "desc_ar": "تاريخ اليوم الحالي", "desc_en": "Current date"},
    {"id": "NOW", "ar": "الآن", "cat_ar": "التواريخ", "cat_en": "Date & Time", "args": "", "desc_ar": "التاريخ والوقت الحالي", "desc_en": "Current date and time"},
    {"id": "YEAR", "ar": "السنة", "cat_ar": "التواريخ", "cat_en": "Date & Time", "args": "A1", "desc_ar": "استخراج السنة من التاريخ", "desc_en": "Extract year"},
    {"id": "MONTH", "ar": "الشهر", "cat_ar": "التواريخ", "cat_en": "Date & Time", "args": "A1", "desc_ar": "استخراج الشهر من التاريخ", "desc_en": "Extract month"},
    {"id": "DAY", "ar": "اليوم من الشهر", "cat_ar": "التواريخ", "cat_en": "Date & Time", "args": "A1", "desc_ar": "استخراج اليوم من التاريخ", "desc_en": "Extract day"},
    {"id": "DAYS", "ar": "أيام بين تاريخين", "cat_ar": "التواريخ", "cat_en": "Date & Time", "args": "B1, A1", "desc_ar": "عدد الأيام بين تاريخين", "desc_en": "Days between two dates"},

    {"id": "IF", "ar": "إذا", "cat_ar": "المنطقية", "cat_en": "Logical", "args": "A1>=50, \"ناجح\", \"راسب\"", "desc_ar": "تنفيذ نتيجة حسب تحقق شرط", "desc_en": "Conditional check"},
    {"id": "AND", "ar": "و", "cat_ar": "المنطقية", "cat_en": "Logical", "args": "A1>0, B1>0", "desc_ar": "صحيح إذا تحققت كل الشروط", "desc_en": "All conditions true"},
    {"id": "OR", "ar": "أو", "cat_ar": "المنطقية", "cat_en": "Logical", "args": "A1>0, B1>0", "desc_ar": "صحيح إذا تحقق شرط واحد", "desc_en": "Any condition true"},
    {"id": "NOT", "ar": "ليس", "cat_ar": "المنطقية", "cat_en": "Logical", "args": "A1>0", "desc_ar": "عكس القيمة المنطقية", "desc_en": "Reverse logical value"},
    {"id": "IFERROR", "ar": "إذا خطأ", "cat_ar": "المنطقية", "cat_en": "Logical", "args": "A1/B1, 0", "desc_ar": "قيمة بديلة عند حدوث خطأ", "desc_en": "Fallback on error"},

    {"id": "ROW", "ar": "رقم الصف", "cat_ar": "المراجع والمالية", "cat_en": "Ref & Financial", "args": "A1", "desc_ar": "رقم صف الخلية", "desc_en": "Row number"},
    {"id": "COLUMN", "ar": "رقم العمود", "cat_ar": "المراجع والمالية", "cat_en": "Ref & Financial", "args": "A1", "desc_ar": "رقم عمود الخلية", "desc_en": "Column number"},
    {"id": "HLOOKUP", "ar": "ابحث أفقي", "cat_ar": "المراجع والمالية", "cat_en": "Ref & Financial", "args": "E1, A1:F3, 2, FALSE", "desc_ar": "البحث في الصف الأول وإرجاع قيمة", "desc_en": "Horizontal lookup"},
    {"id": "PMT", "ar": "القسط الشهري", "cat_ar": "المراجع والمالية", "cat_en": "Ref & Financial", "args": "0.05/12, 12, 10000", "desc_ar": "حساب القسط الدوري للقرض", "desc_en": "Periodic loan payment"},
    {"id": "IPMT", "ar": "الفائدة", "cat_ar": "المراجع والمالية", "cat_en": "Ref & Financial", "args": "0.05/12, 1, 12, 10000", "desc_ar": "حساب جزء الفائدة لفترة محددة", "desc_en": "Interest payment for period"},
    {"id": "EDATE", "ar": "أضف أشهر", "cat_ar": "المراجع والمالية", "cat_en": "Ref & Financial", "args": "A1, 3", "desc_ar": "إضافة أشهر إلى تاريخ محدد", "desc_en": "Add months to date"},
    {"id": "ROUNDUP", "ar": "تقريب لأعلى", "cat_ar": "المراجع والمالية", "cat_en": "Ref & Financial", "args": "3.141, 2", "desc_ar": "تقريب الرقم للأعلى دائماً", "desc_en": "Round number up"},

    {"id": "LOOKUP_WHERE", "ar": "ابحث_بشروط", "cat_ar": "متقدمة مبسطة", "cat_en": "Smart Pro", "args": "A2:D20, 2, \"المحاسبة\", 4", "desc_ar": "بحث ذكي في أي عمود بالجدول وإرجاع قيمة عمود آخر", "desc_en": "Smart conditional lookup across columns"},
    {"id": "SUMIFS_SMART", "ar": "اجمع_بشروط", "cat_ar": "متقدمة مبسطة", "cat_en": "Smart Pro", "args": "D2:D20, B2:B20, \"المبيعات\", C2:C20, \">500\"", "desc_ar": "جمع الأرقام التي تحقق شرطاً أو عدة شروط", "desc_en": "Sum values matching multiple conditions"},
    {"id": "COUNTIFS_SMART", "ar": "عد_بشروط", "cat_ar": "متقدمة مبسطة", "cat_en": "Smart Pro", "args": "B2:B20, \"المبيعات\", C2:C20, \">=5\"", "desc_ar": "عد الصفوف التي تحقق شرطاً أو عدة شروط", "desc_en": "Count rows matching multiple conditions"},
    {"id": "GROUP_SUMMARY", "ar": "تجميع_جدول", "cat_ar": "متقدمة مبسطة", "cat_en": "Smart Pro", "args": "A2:D20, 2, 4, \"SUM\"", "desc_ar": "تجميع وتلخيص الجدول حسب عمود مع انسكاب النتائج تلقائياً", "desc_en": "Group and summarize table with smart spill"},
    {"id": "TEXT_PART", "ar": "جزء_نص", "cat_ar": "متقدمة مبسطة", "cat_en": "Smart Pro", "args": "A1, \" \", 1", "desc_ar": "استخراج كلمة أو جزء محدد من النص حسب الفاصل", "desc_en": "Extract Nth part of text by delimiter"},
    {"id": "TEXT_BEFORE", "ar": "قبل_نص", "cat_ar": "متقدمة مبسطة", "cat_en": "Smart Pro", "args": "A1, \"-\"", "desc_ar": "استخراج النص الذي يسبق فاصلاً معيناً", "desc_en": "Get text before delimiter"},
    {"id": "TEXT_AFTER", "ar": "بعد_نص", "cat_ar": "متقدمة مبسطة", "cat_en": "Smart Pro", "args": "A1, \"-\"", "desc_ar": "استخراج النص الذي يلي فاصلاً معيناً", "desc_en": "Get text after delimiter"},
    {"id": "CLEAN_TEXT", "ar": "نظف_نص", "cat_ar": "متقدمة مبسطة", "cat_en": "Smart Pro", "args": "A1", "desc_ar": "تنظيف النص من الرموز المخفية والمسافات الزائدة", "desc_en": "Clean control chars and extra spaces"},
    {"id": "LOAN_PAYMENT", "ar": "قسط_واضح", "cat_ar": "متقدمة مبسطة", "cat_en": "Smart Pro", "args": "10000, 5, 12", "desc_ar": "حساب القسط الشهري بوضوح (المبلغ، الفائدة السنوية %، الأشهر)", "desc_en": "Easy monthly loan payment (principal, annual %, months)"},
    {"id": "DATE_DIFF_SMART", "ar": "فرق_تاريخ", "cat_ar": "متقدمة مبسطة", "cat_en": "Smart Pro", "args": "A1, B1, \"d\"", "desc_ar": "الفرق بين تاريخين بالأيام (d) أو الأشهر (m) أو السنوات (y)", "desc_en": "Difference between dates in d/m/y"},
]

_EXCEL_ERROR_CODES = (
    "#DIV/0!", "#VALUE!", "#REF!", "#NAME?",
    "#NUM!", "#N/A", "#SPILL!", "#ERROR!",
    "#NULL!", "#CALC!",
)


def col_index_to_letter(col_idx: int) -> str:
    result = ""
    n = col_idx + 1
    while n > 0:
        n, remainder = divmod(n - 1, 26)
        result = chr(65 + remainder) + result
    return result


def letter_to_col_index(letters: str) -> int:
    col = 0
    for ch in letters.upper():
        col = col * 26 + (ord(ch) - 64)
    return col - 1


def load_custom_functions() -> dict[str, str]:
    if not os.path.exists(CUSTOM_FUNCTIONS_FILE):
        return {}
    try:
        with open(CUSTOM_FUNCTIONS_FILE, "r", encoding="utf-8") as f:
            data = json.load(f)
        if isinstance(data, dict):
            return {str(k).upper(): str(v).strip() for k, v in data.items() if str(v).strip()}
    except (OSError, ValueError, TypeError):
        pass
    return {}


def save_custom_functions(mapping: dict[str, str]) -> bool:
    clean = {str(k).upper(): str(v).strip() for k, v in mapping.items() if str(v).strip()}
    tmp = CUSTOM_FUNCTIONS_FILE + ".tmp"
    try:
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(clean, f, ensure_ascii=False, indent=2)
        os.replace(tmp, CUSTOM_FUNCTIONS_FILE)
        return True
    except OSError:
        if os.path.exists(tmp):
            try:
                os.remove(tmp)
            except OSError:
                pass
        return False


def get_active_function_names(lang: str = "ar") -> list[dict[str, str]]:
    custom = load_custom_functions()
    res = []
    for sp in FUNCTION_SPECS:
        fid = sp["id"]
        c_name = custom.get(fid, "")
        preferred = c_name or (sp["ar"] if lang == "ar" else fid)
        res.append({
            "id": fid,
            "ar": sp["ar"],
            "custom": c_name,
            "preferred": preferred,
            "args": sp["args"],
        })
    return res


def _build_alias_map() -> dict[str, str]:
    aliases: dict[str, str] = {}
    for sp in FUNCTION_SPECS:
        fid = sp["id"].upper()
        ar_name = sp["ar"].strip()
        aliases[fid] = fid
        aliases[ar_name] = fid
        aliases[ar_name.replace(" ", "_")] = fid
        aliases[ar_name.replace("_", " ")] = fid
    aliases["CONCAT"] = "CONCATENATE"
    aliases["أضف أيام"] = "EDATE"
    aliases["أضف_أيام"] = "EDATE"
    for fid, cname in load_custom_functions().items():
        if cname:
            aliases[cname.upper()] = fid
            aliases[cname] = fid
    return aliases


# ==============================================================================
# القسم 2: الأخطاء المشخصة بالعربية + هياكل النطاق والانسكاب
# ==============================================================================

_ERROR_DIAGNOSTICS = {
    "#DIV/0!": ("لا يمكن القسمة على صفر.", "تأكد أن المقام لا يساوي 0 أو استخدم =إذا_خطأ(..., 0)."),
    "#VALUE!": ("نوع القيمة غير مناسب (مثلاً نص داخل عملية حسابية).", "تأكد أن الخلايا تحتوي أرقاماً صالحة بدون حروف."),
    "#REF!": ("مرجع خلية أو ورقة غير موجود أو يوجد مرجع دائري.", "تحقق من أسماء الخلايا والأوراق وتجنب إشارة الخلية لنفسها."),
    "#NAME?": ("اسم دالة أو نطاق غير معروف.", "تحقق من كتابة اسم الدالة بشكل صحيح أو استخدم الإكمال التلقائي."),
    "#NUM!": ("قيمة رقمية غير صالحة رياضياً (مثل جذر رقم سالب).", "راجع الأرقام المدخلة وتأكد أنها ضمن النطاق الرياضي الصحيح."),
    "#N/A": ("لم يتم العثور على القيمة المطلوبة أثناء البحث.", "تأكد من وجود القيمة المطابقة في عمود أو صف البحث."),
    "#SPILL!": ("توجد خلايا ممتلئة تعيق انسكاب نتائج الدالة.", "أفرغ الخلايا المجاورة أسفل ويمين/يسار الخلية."),
    "#ERROR!": ("صيغة المعادلة غير مكتملة أو تحتوي أقواساً ناقصة.", "تأكد من إغلاق الأقواس ووضع الفواصل بين المعاملات."),
}


class _MissingArgType:
    pass


_MISSING = _MissingArgType()


class _FormulaEvalError(Exception):
    def __init__(self, code: str = "#ERROR!", reason_ar: str = "", hint_ar: str = ""):
        self.code = code
        def_r, def_h = _ERROR_DIAGNOSTICS.get(code, _ERROR_DIAGNOSTICS["#ERROR!"])
        self.reason_ar = reason_ar or def_r
        self.hint_ar = hint_ar or def_h
        super().__init__(f"{code}: {self.reason_ar}")


class _CellRange:
    def __init__(self, r1: int, c1: int, r2: int, c2: int, sheet_name: str | None = None):
        self.r1 = min(r1, r2)
        self.c1 = min(c1, c2)
        self.r2 = max(r1, r2)
        self.c2 = max(c1, c2)
        self.sheet_name = sheet_name


class _SpillGrid:
    """يمثل مصفوفة نتائج ثنائية الأبعاد للانسكاب الذكي عبر عدة خلايا."""
    def __init__(self, rows: list[list[Any]]):
        self.rows = rows


def _to_float(val: Any) -> float:
    if isinstance(val, _MissingArgType):
        return 0.0
    if isinstance(val, bool):
        return 1.0 if val else 0.0
    if isinstance(val, (int, float)):
        v = float(val)
        if not math.isfinite(v):
            raise _FormulaEvalError("#NUM!")
        return v
    s = str(val or "").strip()
    for tok in (",", "ر.س", "SAR", "USD", "$", "€", "£"):
        s = s.replace(tok, "")
    s = s.strip()
    if s.endswith("%"):
        try:
            v = float(s[:-1].strip()) / 100.0
            if not math.isfinite(v):
                raise _FormulaEvalError("#NUM!")
            return v
        except ValueError:
            raise _FormulaEvalError("#VALUE!")
    if not s:
        return 0.0
    try:
        num = float(s)
        if not math.isfinite(num):
            raise _FormulaEvalError("#NUM!")
        return num
    except ValueError:
        raise _FormulaEvalError("#VALUE!", f"القيمة «{s[:20]}» نصية ولا يمكن حسابها كرقم.")


def _to_bool(val: Any) -> bool:
    if isinstance(val, _MissingArgType):
        return False
    if isinstance(val, bool):
        return val
    if isinstance(val, (int, float)):
        return val != 0
    s = str(val or "").strip().upper()
    if s in ("TRUE", "صحيح", "نعم", "1"):
        return True
    if s in ("FALSE", "خطأ", "لا", "0", ""):
        return False
    try:
        return float(s) != 0
    except ValueError:
        raise _FormulaEvalError("#VALUE!")


def _parse_date(val: Any) -> datetime.date:
    if isinstance(val, _MissingArgType):
        raise _FormulaEvalError("#VALUE!", "التاريخ مفقود.")
    if isinstance(val, datetime.datetime):
        return val.date()
    if isinstance(val, datetime.date):
        return val
    s = str(val or "").strip()
    head = s.split(" ")[0].split("T")[0]
    for candidate in (s, head):
        for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%d-%m-%Y", "%d/%m/%Y", "%Y-%m-%d %H:%M:%S"):
            try:
                return datetime.datetime.strptime(candidate, fmt).date()
            except ValueError:
                pass
    raise _FormulaEvalError("#VALUE!", f"التاريخ «{s[:20]}» غير مفهوم؛ استخدم صيغة YYYY-MM-DD.")


def _format_num(num: float) -> str:
    if math.isnan(num) or math.isinf(num):
        return "#NUM!"
    if num.is_integer():
        return str(int(num))
    # Preserve small values and Excel's 15 significant decimal digits.
    # Fixed eight-decimal rounding can turn a valid nonzero result into zero.
    return format(num, ".15g")


def _format_result(val: Any) -> str:
    if isinstance(val, _MissingArgType):
        return ""
    if isinstance(val, bool):
        return "TRUE" if val else "FALSE"
    if isinstance(val, (int, float)):
        return _format_num(float(val))
    if isinstance(val, datetime.datetime):
        return val.strftime("%Y-%m-%d %H:%M")
    if isinstance(val, datetime.date):
        return val.strftime("%Y-%m-%d")
    if val is None:
        return ""
    return str(val)


def _wildcard_match(pattern: str, text: str) -> bool:
    parts = []
    i = 0
    while i < len(pattern):
        ch = pattern[i]
        if ch == "*":
            parts.append(".*")
        elif ch == "?":
            parts.append(".")
        else:
            parts.append(re.escape(ch))
        i += 1
    rx = "^" + "".join(parts) + "$"
    return re.match(rx, text, re.IGNORECASE | re.DOTALL) is not None


def _strip_outer_parens(expr: str) -> str:
    s = expr.strip()
    while len(s) >= 2 and s[0] == "(" and s[-1] == ")":
        depth = 0
        in_q: str | None = None
        wraps_all = True
        i = 0
        while i < len(s):
            ch = s[i]
            if in_q:
                if ch == in_q:
                    if i + 1 < len(s) and s[i + 1] == in_q:
                        i += 2
                        continue
                    in_q = None
            else:
                if ch in ('"', "'"):
                    in_q = ch
                elif ch == "(":
                    depth += 1
                elif ch == ")":
                    depth -= 1
                    if depth == 0 and i < len(s) - 1:
                        wraps_all = False
                        break
            i += 1
        if wraps_all and depth == 0:
            s = s[1:-1].strip()
        else:
            break
    return s


def _expand_named_ranges_in_expr(expr: str, named_map: dict[str, str]) -> str:
    if not named_map or not expr:
        return expr
    parts = re.split(r'("(?:""|[^"])*"|\'(?:\'\'|[^\'])*\')', expr)
    sorted_names = sorted(named_map.keys(), key=len, reverse=True)
    for i in range(0, len(parts), 2):
        seg = parts[i]
        for n_name in sorted_names:
            ref = named_map[n_name]
            pattern = r"(?<![\w\u0600-\u06FF])" + re.escape(n_name) + r"(?![\w\u0600-\u06FF\(])"
            seg = re.sub(pattern, ref, seg)
        parts[i] = seg
    return "".join(parts)


# ==============================================================================
# القسم 3: محرك تحليل وحساب المعادلات + Cache + Dependency Graph + Auditing
# ==============================================================================

_CELL_REF_RE = re.compile(r"^\$?([A-Za-z]+)\$?(\d+)$")
_RANGE_REF_RE = re.compile(r"^\$?([A-Za-z]+)\$?(\d+)\s*:\s*\$?([A-Za-z]+)\$?(\d+)$")
_SHEET_CELL_REF_RE = re.compile(r"^(?:'((?:''|[^'])+)'|\"((?:\"\"|[^\"])+)\"|([^!'\"\s][^!'\"]*))!\$?([A-Za-z]+)\$?(\d+)$")
_SHEET_RANGE_REF_RE = re.compile(
    r"^(?:'((?:''|[^'])+)'|\"((?:\"\"|[^\"])+)\"|([^!'\"\s][^!'\"]*))!\$?([A-Za-z]+)\$?(\d+)\s*:\s*(?:(?:'(?:''|[^'])+'|\"(?:\"\"|[^\"])+\"|[^!'\"]+)!)?\$?([A-Za-z]+)\$?(\d+)$"
)
_INLINE_SHEET_REF_RE = re.compile(
    r"(?:'(?:''|[^'])+'|\"(?:\"\"|[^\"])+\"|[A-Za-z0-9_\u0600-\u06FF]+)!\$?[A-Za-z]{1,3}\$?\d+(?:\s*:\s*(?:(?:'(?:''|[^'])+'|\"(?:\"\"|[^\"])+\"|[A-Za-z0-9_\u0600-\u06FF]+)!)?\$?[A-Za-z]{1,3}\$?\d+)?"
)
_INLINE_RANGE_RE = re.compile(r"(?<![A-Za-z0-9_!])\$?([A-Za-z]{1,3})\$?(\d+)\s*:\s*\$?([A-Za-z]{1,3})\$?(\d+)(?![A-Za-z0-9_])")
_INLINE_CELL_RE = re.compile(r"(?<![A-Za-z0-9_!])\$?([A-Za-z]{1,3})\$?(\d+)(?![A-Za-z0-9_:])")


class FormulaEngine:
    """محرك حساب المعادلات للخلايا مع Cache ذكي وشجرة اعتماديات وانسكاب تلقائي وتدقيق."""

    def __init__(
        self,
        get_raw_value_fn: Callable[[int, int], str],
        sheet_lookup_fn: Callable[[str, int, int], str] | None = None,
    ):
        self.get_raw_value = get_raw_value_fn
        self.sheet_lookup = sheet_lookup_fn
        self._aliases = _build_alias_map()
        self._visiting: set[tuple[int, int]] = set()
        self.auto_calc: bool = True
        self._named_ranges_ref: dict[str, str] | None = None

        self._cache: dict[tuple[int, int], dict] = {}
        self._deps_graph: dict[tuple[int, int], set[tuple[int, int]]] = {}
        self._rev_deps: dict[tuple[int, int], set[tuple[int, int]]] = {}
        self._cross_deps: dict[tuple[int, int], set[tuple[str, int, int]]] = {}
        self._cross_rev_deps: dict[tuple[str, int, int], set[tuple[int, int]]] = {}
        self._pending_cross_changes: set[tuple[int, int]] = set()
        self._cross_refresh_queued = False
        self.last_errors: dict[tuple[int, int], dict[str, str]] = {}
        self._spill_targets: dict[tuple[int, int], set[tuple[int, int]]] = {}
        self._eval_stack: list[dict] = []

    def set_sheet_lookup(self, fn: Callable[[str, int, int], str] | None) -> None:
        self.sheet_lookup = fn

    def set_named_ranges(self, named_map: dict[str, str] | None) -> None:
        self._named_ranges_ref = named_map

    def reload_aliases(self) -> None:
        self._aliases = _build_alias_map()
        self.clear_cache()

    def clear_cache(self) -> None:
        self._cache.clear()
        self._deps_graph.clear()
        self._rev_deps.clear()
        self._cross_deps.clear()
        self._cross_rev_deps.clear()

    def invalidate_cell(self, row: int, col: int) -> None:
        queue = deque([(row, col)])
        visited: set[tuple[int, int]] = set()
        while queue:
            rc = queue.popleft()
            if rc in visited:
                continue
            visited.add(rc)
            self._cache.pop(rc, None)
            for dep in self._rev_deps.get(rc, ()):
                if dep not in visited:
                    queue.append(dep)
        self._queue_cross_sheet_refresh(row, col)

    def _workbook_tabs(self):
        # The editor gives each sheet its bound workbook lookup callback.
        return getattr(getattr(self.sheet_lookup, "__self__", None), "sheets_tabs", None)

    def _queue_cross_sheet_refresh(self, row: int, col: int) -> None:
        if self._cross_refresh_queued:
            self._pending_cross_changes.add((row, col))
            return
        tabs = self._workbook_tabs()
        if tabs is None or tabs.count() < 2:
            return
        from PySide6.QtCore import QTimer

        self._pending_cross_changes.add((row, col))
        self._cross_refresh_queued = True
        # Wait until the editor has finished the current edit or batch.
        QTimer.singleShot(0, tabs, self._refresh_cross_sheet_dependents)

    def _refresh_cross_sheet_dependents(self) -> None:
        changes, self._pending_cross_changes = self._pending_cross_changes, set()
        self._cross_refresh_queued = False
        tabs = self._workbook_tabs()
        if tabs is None or not changes:
            return
        sheets = {}
        for index in range(tabs.count()):
            table = tabs.widget(index)
            engine = getattr(table, "formula_engine", None)
            if isinstance(engine, FormulaEngine):
                sheets[engine] = (tabs.tabText(index).strip().lower(), table)
        if self not in sheets or not any(engine._cross_rev_deps for engine in sheets):
            return

        queue = deque((self, rc, False) for rc in changes)
        seen = set(queue)
        refresh = {}
        while queue:
            engine, rc, crossed = queue.popleft()
            if crossed and engine.auto_calc:
                refresh.setdefault(engine, set()).add(rc)
            if not engine.auto_calc:
                continue
            edges = [(engine, dest, crossed) for dest in engine._rev_deps.get(rc, ())]
            ref = (sheets[engine][0], *rc)
            edges.extend((other, dest, True) for other in sheets
                         for dest in other._cross_rev_deps.get(ref, ()))
            for node in edges:
                if node not in seen:
                    seen.add(node)
                    queue.append(node)

        for engine, cells in refresh.items():
            for rc in cells:
                engine._cache.pop(rc, None)
        for engine, cells in refresh.items():
            table = sheets[engine][1]
            previous = table.blockSignals(True)
            try:
                for row, col in sorted(cells):
                    item = table.item(row, col)
                    if item is not None and str(engine.get_raw_value(row, col) or "").lstrip().startswith("="):
                        value = engine.evaluate_cell(row, col)
                        if item.text() != value:
                            item.setText(value)
            finally:
                table.blockSignals(previous)
            table.viewport().update()

    def get_dependents(self, row: int, col: int) -> set[tuple[int, int]]:
        return set(self._rev_deps.get((row, col), set()))

    def get_transitive_dependents(self, start_cells: list[tuple[int, int]]) -> list[tuple[int, int]]:
        ordered: list[tuple[int, int]] = []
        visited = set(start_cells)
        queue = deque()
        for src in start_cells:
            for dep in self._rev_deps.get(src, ()):
                if dep not in visited:
                    visited.add(dep)
                    queue.append(dep)
        while queue:
            cur = queue.popleft()
            ordered.append(cur)
            for nxt in self._rev_deps.get(cur, ()):
                if nxt not in visited:
                    visited.add(nxt)
                    queue.append(nxt)
        return ordered

    def get_precedent_ranges(self, row: int, col: int) -> list[tuple[int, int, int, int]]:
        raw = self.get_raw_value(row, col)
        if not raw or not str(raw).strip().startswith("="):
            return []
        expr = str(raw).strip()[1:]
        if isinstance(self._named_ranges_ref, dict) and self._named_ranges_ref:
            expr = _expand_named_ranges_in_expr(expr, self._named_ranges_ref)

        cleaned = _INLINE_SHEET_REF_RE.sub(" ", expr)
        parts = re.split(r'("(?:""|[^"])*"|\'(?:\'\'|[^\'])*\')', cleaned)
        cleaned = " ".join(parts[i] for i in range(0, len(parts), 2))

        boxes: list[tuple[int, int, int, int]] = []
        seen_cells: set[tuple[int, int]] = set()

        def _strip_span(m: re.Match) -> str:
            c1 = letter_to_col_index(m.group(1))
            r1 = max(0, int(m.group(2)) - 1)
            c2 = letter_to_col_index(m.group(3))
            r2 = max(0, int(m.group(4)) - 1)
            rr1, rr2 = min(r1, r2), max(r1, r2)
            cc1, cc2 = min(c1, c2), max(c1, c2)
            box = (rr1, cc1, rr2, cc2)
            if box not in boxes:
                boxes.append(box)
            for rr in range(rr1, min(rr2 + 1, rr1 + 500)):
                for cc in range(cc1, min(cc2 + 1, cc1 + 100)):
                    seen_cells.add((rr, cc))
            return " "

        cleaned = _INLINE_RANGE_RE.sub(_strip_span, cleaned)
        for m in _INLINE_CELL_RE.finditer(cleaned):
            c = letter_to_col_index(m.group(1))
            r = max(0, int(m.group(2)) - 1)
            if (r, c) not in seen_cells:
                seen_cells.add((r, c))
                boxes.append((r, c, r, c))
        return boxes

    def get_precedents(self, row: int, col: int) -> list[tuple[int, int]]:
        cells: list[tuple[int, int]] = []
        seen: set[tuple[int, int]] = set()
        for r1, c1, r2, c2 in self.get_precedent_ranges(row, col):
            for r in range(r1, min(r2 + 1, r1 + 200)):
                for c in range(c1, min(c2 + 1, c1 + 50)):
                    if (r, c) not in seen:
                        seen.add((r, c))
                        cells.append((r, c))
        return cells

    def explain_evaluation(self, row: int, col: int) -> list[dict[str, str]]:
        raw = str(self.get_raw_value(row, col) or "").strip()
        if not raw.startswith("="):
            return [{"stage": "القيمة المباشرة", "expr": raw, "value": raw}]

        expr = raw[1:].strip()
        if isinstance(self._named_ranges_ref, dict) and self._named_ranges_ref:
            expr = _expand_named_ranges_in_expr(expr, self._named_ranges_ref)

        steps: list[dict[str, str]] = [{"stage": "الصيغة الأصلية", "expr": raw, "value": ""}]

        tokens = re.split(
            r'("(?:""|[^"])*"|\'(?:\'\'|[^\'])*\'|(?:\'(?:\'\'|[^\'])+\'|"(?:""|[^"])+"|[A-Za-z0-9_\u0600-\u06FF]+)!\$?[A-Za-z]{1,3}\$?\d+)',
            expr,
        )
        resolved_parts: list[str] = []
        for idx, seg in enumerate(tokens):
            if idx % 2 == 1:
                resolved_parts.append(seg)
            else:
                def _repl_cell(m: re.Match) -> str:
                    cc = letter_to_col_index(m.group(1))
                    rr = max(0, int(m.group(2)) - 1)
                    try:
                        v = self._get_cell_value(rr, cc)
                        return f'"{v}"' if isinstance(v, str) and v != "" else (str(v) if v != "" else "0")
                    except Exception:
                        return m.group(0)
                resolved_parts.append(_INLINE_CELL_RE.sub(_repl_cell, seg))
        resolved_expr = "=" + "".join(resolved_parts)
        if resolved_expr != raw:
            steps.append({"stage": "استبدال قيم الخلايا", "expr": resolved_expr, "value": ""})

        self.invalidate_cell(row, col)
        final_val = self.evaluate_cell(row, col)
        err = self.get_cell_error_info(row, col)
        steps.append({
            "stage": "النتيجة النهائية" if not err else f"خطأ ({err['code']})",
            "expr": err["reason"] if err else resolved_expr,
            "value": final_val,
        })
        return steps

    def evaluate_expression(self, expr_text: str, cur_r: int = 0, cur_c: int = 0) -> tuple[bool, str]:
        s = str(expr_text or "").strip()
        if not s:
            return False, ""
        expr = s[1:].strip() if s.startswith("=") else s
        if not expr:
            return False, ""
        self._eval_stack.append({"deps": {}, "volatile": False})
        try:
            val = self._eval_expr(expr, cur_r, cur_c)
            if isinstance(val, _SpillGrid):
                val = val.rows[0][0] if val.rows and val.rows[0] else ""
            return True, _format_result(val)
        except _FormulaEvalError as e:
            return False, e.code
        except ZeroDivisionError:
            return False, "#DIV/0!"
        except (ValueError, OverflowError):
            return False, "#NUM!"
        except Exception:
            return False, "#ERROR!"
        finally:
            self._eval_stack.pop()

    def get_cell_error_info(self, row: int, col: int) -> dict[str, str] | None:
        return self.last_errors.get((row, col))

    def _record_dep(self, dep_rc: tuple[int, int], dep_raw: str) -> None:
        if self._eval_stack:
            ctx = self._eval_stack[-1]
            ctx["deps"][dep_rc] = dep_raw

    def _mark_volatile(self) -> None:
        if self._eval_stack:
            self._eval_stack[-1]["volatile"] = True

    def _is_cache_valid(self, rc: tuple[int, int], raw: str) -> bool:
        entry = self._cache.get(rc)
        if not entry or entry.get("volatile") or entry.get("raw") != raw:
            return False
        for dep_rc, old_dep_raw in entry.get("deps", {}).items():
            if self.get_raw_value(dep_rc[0], dep_rc[1]) != old_dep_raw:
                return False
        return True

    def _update_graph_links(self, src_rc: tuple[int, int], new_deps: set[tuple[int, int]]) -> None:
        old_deps = self._deps_graph.get(src_rc, set())
        for od in old_deps - new_deps:
            if od in self._rev_deps:
                self._rev_deps[od].discard(src_rc)
        for nd in new_deps:
            self._rev_deps.setdefault(nd, set()).add(src_rc)
        self._deps_graph[src_rc] = set(new_deps)

    def _update_cross_graph_links(self, src_rc, new_deps) -> None:
        old_deps = self._cross_deps.get(src_rc, set())
        for ref in old_deps - new_deps:
            attached = self._cross_rev_deps[ref]
            attached.discard(src_rc)
            if not attached:
                del self._cross_rev_deps[ref]
        for ref in new_deps - old_deps:
            self._cross_rev_deps.setdefault(ref, set()).add(src_rc)
        if new_deps:
            self._cross_deps[src_rc] = new_deps
        else:
            self._cross_deps.pop(src_rc, None)

    def _get_table_ref(self):
        return getattr(self.get_raw_value, "__self__", None)

    def _recalc_spill_dependents(self, tbl, cells: set[tuple[int, int]], src_rc: tuple[int, int]) -> None:
        targets = [rc for rc in self.get_transitive_dependents(list(cells)) if rc != src_rc]
        if not targets:
            return
        for rr, cc in targets:
            self._cache.pop((rr, cc), None)
        tbl.blockSignals(True)
        try:
            for rr, cc in targets:
                it = tbl.item(rr, cc)
                if it is not None:
                    raw_f = it.data(258)  # ROLE_FORMULA
                    if isinstance(raw_f, str) and raw_f.strip().startswith("="):
                        it.setText(self.evaluate_cell(rr, cc))
        finally:
            tbl.blockSignals(False)

    def _clear_old_spill(self, src_rc: tuple[int, int]) -> None:
        old_cells = self._spill_targets.pop(src_rc, None)
        if not old_cells:
            return
        tbl = self._get_table_ref()
        if tbl is None or not hasattr(tbl, "item"):
            return
        owners = getattr(tbl, "_spill_owners", {})
        cleared: set[tuple[int, int]] = set()
        tbl.blockSignals(True)
        try:
            for rr, cc in old_cells:
                if owners.get((rr, cc)) == src_rc:
                    owners.pop((rr, cc), None)
                    it = tbl.item(rr, cc)
                    if it is not None:
                        it.setText("")
                    cleared.add((rr, cc))
        finally:
            tbl.blockSignals(False)
        if cleared:
            self._recalc_spill_dependents(tbl, cleared, src_rc)

    def _apply_spill_grid(self, src_r: int, src_c: int, grid: _SpillGrid) -> str:
        tbl = self._get_table_ref()
        rows = grid.rows
        if not rows or not rows[0]:
            return ""
        if tbl is None or not hasattr(tbl, "item"):
            return _format_result(rows[0][0])

        src_rc = (src_r, src_c)
        if not hasattr(tbl, "_spill_owners"):
            tbl._spill_owners = {}
        owners: dict[tuple[int, int], tuple[int, int]] = tbl._spill_owners

        for r_off, row_vals in enumerate(rows):
            for c_off, _ in enumerate(row_vals):
                if r_off == 0 and c_off == 0:
                    continue
                rr, cc = src_r + r_off, src_c + c_off
                if rr >= tbl.rowCount() or cc >= tbl.columnCount():
                    ref = f"{col_index_to_letter(cc)}{rr + 1}"
                    raise _FormulaEvalError("#SPILL!", f"الانسكاب يتجاوز حدود الجدول عند {ref}.", "وسّع الجدول أو حرّك المعادلة.")
                it = tbl.item(rr, cc)
                if it is not None and it.text().strip() != "" and owners.get((rr, cc)) != src_rc:
                    ref = f"{col_index_to_letter(cc)}{rr + 1}"
                    raise _FormulaEvalError(
                        "#SPILL!",
                        f"الخلية {ref} غير فارغة وتعيق انسكاب النتائج.",
                        f"أفرغ الخلية {ref} وما حولها لكي تنسكب النتيجة تلقائياً.",
                    )

        self._clear_old_spill(src_rc)
        written: set[tuple[int, int]] = set()

        try:
            from PySide6.QtWidgets import QTableWidgetItem
        except ImportError:
            return _format_result(rows[0][0])

        tbl.blockSignals(True)
        try:
            for r_off, row_vals in enumerate(rows):
                for c_off, v in enumerate(row_vals):
                    if r_off == 0 and c_off == 0:
                        continue
                    rr, cc = src_r + r_off, src_c + c_off
                    it = tbl.item(rr, cc)
                    if it is None:
                        it = QTableWidgetItem("")
                        tbl.setItem(rr, cc, it)
                    it.setText(_format_result(v))
                    owners[(rr, cc)] = src_rc
                    written.add((rr, cc))
        finally:
            tbl.blockSignals(False)

        self._spill_targets[src_rc] = written
        if written:
            self._recalc_spill_dependents(tbl, written, src_rc)
        return _format_result(rows[0][0])

    def _sync_error_tooltip(self, row: int, col: int, err: _FormulaEvalError | None) -> None:
        tbl = self._get_table_ref()
        if tbl is None or not hasattr(tbl, "item"):
            return
        it = tbl.item(row, col)
        if it is None:
            return
        if it.data(260):  # ROLE_COMMENT
            return
        if err is not None:
            it.setToolTip(f"⚠️ {err.code}: {err.reason_ar}\n💡 الحل: {err.hint_ar}")
        elif it.toolTip().startswith("⚠️ #"):
            it.setToolTip("")

    def evaluate_cell(self, row: int, col: int) -> str:
        raw = self.get_raw_value(row, col)
        if raw is None:
            return ""
        s = str(raw).strip()
        if not s.startswith("="):
            self._update_cross_graph_links((row, col), set())
            self._clear_old_spill((row, col))
            self.last_errors.pop((row, col), None)
            self._sync_error_tooltip(row, col, None)
            return raw

        rc = (row, col)
        if rc in self._visiting:
            err = _FormulaEvalError("#REF!", "مرجع دائري: الخلية تعتمد على نفسها.", "تأكد أن المعادلة لا تشير لنفس الخلية.")
            self.last_errors[rc] = {"code": err.code, "reason": err.reason_ar, "hint": err.hint_ar}
            self._sync_error_tooltip(row, col, err)
            return err.code

        if self._is_cache_valid(rc, s):
            cached = self._cache[rc]
            if self._eval_stack:
                for d_rc, d_raw in cached["deps"].items():
                    self._record_dep(d_rc, d_raw)
                if cached.get("volatile"):
                    self._mark_volatile()
            return cached["result"]

        self._visiting.add(rc)
        self._eval_stack.append({"deps": {}, "volatile": False, "cross_deps": set()})
        try:
            expr = s[1:].strip()
            if not expr:
                self._clear_old_spill(rc)
                self._update_graph_links(rc, set())
                return ""
            val = self._eval_expr(expr, row, col)
            if isinstance(val, _SpillGrid):
                res_str = self._apply_spill_grid(row, col, val)
                self._mark_volatile()
            else:
                self._clear_old_spill(rc)
                res_str = _format_result(val)

            ctx = self._eval_stack[-1]
            self._update_graph_links(rc, set(ctx["deps"].keys()))
            if not ctx["volatile"]:
                self._cache[rc] = {
                    "raw": s,
                    "result": res_str,
                    "deps": dict(ctx["deps"]),
                    "volatile": False,
                }
            else:
                self._cache.pop(rc, None)
            self.last_errors.pop(rc, None)
            self._sync_error_tooltip(row, col, None)
            return res_str
        except _FormulaEvalError as e:
            ctx = self._eval_stack[-1]
            deps_set = set(ctx["deps"].keys())
            for pr_r, pr_c in self.get_precedents(row, col):
                deps_set.add((pr_r, pr_c))
            self._update_graph_links(rc, deps_set)
            self._cache.pop(rc, None)
            self._clear_old_spill(rc)
            self.last_errors[rc] = {"code": e.code, "reason": e.reason_ar, "hint": e.hint_ar}
            self._sync_error_tooltip(row, col, e)
            return e.code
        except ZeroDivisionError:
            ctx = self._eval_stack[-1]
            deps_set = set(ctx["deps"].keys())
            for pr_r, pr_c in self.get_precedents(row, col):
                deps_set.add((pr_r, pr_c))
            self._update_graph_links(rc, deps_set)
            self._cache.pop(rc, None)
            err = _FormulaEvalError("#DIV/0!")
            self._clear_old_spill(rc)
            self.last_errors[rc] = {"code": err.code, "reason": err.reason_ar, "hint": err.hint_ar}
            self._sync_error_tooltip(row, col, err)
            return err.code
        except (ValueError, OverflowError):
            ctx = self._eval_stack[-1]
            deps_set = set(ctx["deps"].keys())
            for pr_r, pr_c in self.get_precedents(row, col):
                deps_set.add((pr_r, pr_c))
            self._update_graph_links(rc, deps_set)
            self._cache.pop(rc, None)
            err = _FormulaEvalError("#NUM!")
            self._clear_old_spill(rc)
            self.last_errors[rc] = {"code": err.code, "reason": err.reason_ar, "hint": err.hint_ar}
            self._sync_error_tooltip(row, col, err)
            return err.code
        except Exception:
            ctx = self._eval_stack[-1]
            deps_set = set(ctx["deps"].keys())
            for pr_r, pr_c in self.get_precedents(row, col):
                deps_set.add((pr_r, pr_c))
            self._update_graph_links(rc, deps_set)
            self._cache.pop(rc, None)
            err = _FormulaEvalError("#ERROR!")
            self._clear_old_spill(rc)
            self.last_errors[rc] = {"code": err.code, "reason": err.reason_ar, "hint": err.hint_ar}
            self._sync_error_tooltip(row, col, err)
            return err.code
        finally:
            finished_ctx = self._eval_stack.pop()
            self._update_cross_graph_links(rc, finished_ctx["cross_deps"])
            if self._eval_stack and finished_ctx["volatile"]:
                self._eval_stack[-1]["volatile"] = True
            self._visiting.discard(rc)

    def _get_cell_value(self, r: int, c: int, sheet_name: str | None = None) -> Any:
        if r < 0 or c < 0:
            return ""
        if sheet_name is not None:
            self._mark_volatile()
            if self._eval_stack:
                ref = (str(sheet_name).strip().strip("'\"").lower(), r, c)
                self._eval_stack[-1].setdefault("cross_deps", set()).add(ref)
            if self.sheet_lookup is None:
                raise _FormulaEvalError("#REF!", f"الورقة «{sheet_name}» غير متوفرة.")
            txt = str(self.sheet_lookup(sheet_name, r, c) or "")
            up = txt.strip().upper()
            if up in _EXCEL_ERROR_CODES:
                raise _FormulaEvalError(up)
        else:
            raw_dep = self.get_raw_value(r, c)
            self._record_dep((r, c), raw_dep if raw_dep is not None else "")
            txt = self.evaluate_cell(r, c)
            up = txt.strip().upper()
            if (r, c) in self.last_errors or up in _EXCEL_ERROR_CODES:
                info = self.last_errors.get((r, c), {})
                code = info.get("code") or up
                raise _FormulaEvalError(code, info.get("reason", ""), info.get("hint", ""))

        if txt == "":
            return ""
        try:
            clean = txt.replace(",", "").strip()
            if re.fullmatch(r"[-+]?\d+(?:\.\d+)?(?:[eE][-+]?\d+)?", clean):
                v = float(clean)
                if math.isfinite(v):
                    return v
        except Exception:
            pass
        return txt

    def _expand_arg_values(self, arg: Any) -> list[Any]:
        if isinstance(arg, _MissingArgType):
            return []
        if isinstance(arg, _CellRange):
            vals = []
            for r in range(arg.r1, arg.r2 + 1):
                for c in range(arg.c1, arg.c2 + 1):
                    vals.append(self._get_cell_value(r, c, arg.sheet_name))
            return vals
        return [arg]

    def _expand_numeric_values(self, args: list[Any]) -> list[float]:
        nums: list[float] = []
        for a in args:
            if isinstance(a, _MissingArgType):
                continue
            if isinstance(a, _CellRange):
                for v in self._expand_arg_values(a):
                    if isinstance(v, (int, float)) and not isinstance(v, bool):
                        nums.append(float(v))
                    elif isinstance(v, str) and v.strip():
                        try:
                            nums.append(_to_float(v))
                        except _FormulaEvalError:
                            pass
            else:
                if a != "" and a is not None:
                    nums.append(_to_float(a))
        return nums

    def _eval_expr(self, expr: str, cur_r: int, cur_c: int) -> Any:
        if isinstance(self._named_ranges_ref, dict) and self._named_ranges_ref:
            expr = _expand_named_ranges_in_expr(expr, self._named_ranges_ref)
        p = _ExprParser(expr, self, cur_r, cur_c)
        res = p.parse_comparison()
        p.skip_ws()
        if p.pos < len(p.s):
            raise _FormulaEvalError("#ERROR!")
        return res

    def _call_function(self, name: str, raw_arg_strs: list[str], cur_r: int, cur_c: int) -> Any:
        key = self._aliases.get(name.strip()) or self._aliases.get(name.strip().upper())
        if not key:
            raise _FormulaEvalError("#NAME?", f"الدالة «{name}» غير معروفة في المحرك.")

        if key == "IF":
            if len(raw_arg_strs) < 2 or not raw_arg_strs[0].strip():
                raise _FormulaEvalError("#VALUE!", "الصيغة الصحيحة: =إذا(الشرط, النتيجة_صح, [النتيجة_خطأ])")
            cond = _to_bool(self._eval_expr(raw_arg_strs[0], cur_r, cur_c))
            if cond:
                return self._eval_expr(raw_arg_strs[1], cur_r, cur_c) if raw_arg_strs[1].strip() else ""
            if len(raw_arg_strs) >= 3:
                return self._eval_expr(raw_arg_strs[2], cur_r, cur_c) if raw_arg_strs[2].strip() else ""
            return False

        if key == "IFERROR":
            if len(raw_arg_strs) < 2 or not raw_arg_strs[0].strip():
                raise _FormulaEvalError("#VALUE!", "الصيغة الصحيحة: =إذا_خطأ(القيمة, البديل)")
            try:
                val = self._eval_expr(raw_arg_strs[0], cur_r, cur_c)
                if isinstance(val, str) and val.strip().upper() in _EXCEL_ERROR_CODES:
                    return self._eval_expr(raw_arg_strs[1], cur_r, cur_c) if raw_arg_strs[1].strip() else ""
                return val
            except (_FormulaEvalError, ZeroDivisionError, ValueError, OverflowError):
                return self._eval_expr(raw_arg_strs[1], cur_r, cur_c) if raw_arg_strs[1].strip() else ""

        if key in ("ROW", "COLUMN"):
            if not raw_arg_strs or not raw_arg_strs[0].strip():
                return (cur_r + 1) if key == "ROW" else (cur_c + 1)
            ref_txt = _strip_outer_parens(raw_arg_strs[0])
            ms = _SHEET_CELL_REF_RE.match(ref_txt)
            if ms:
                c_idx = letter_to_col_index(ms.group(4))
                r_idx = int(ms.group(5)) - 1
                return (r_idx + 1) if key == "ROW" else (c_idx + 1)
            m = _CELL_REF_RE.match(ref_txt) or _RANGE_REF_RE.match(ref_txt)
            if m:
                c_idx = letter_to_col_index(m.group(1))
                r_idx = int(m.group(2)) - 1
                return (r_idx + 1) if key == "ROW" else (c_idx + 1)
            raise _FormulaEvalError("#REF!")

        args = [_MISSING if a.strip() == "" else self._eval_arg(a, cur_r, cur_c) for a in raw_arg_strs]
        present = [a for a in args if not isinstance(a, _MissingArgType)]

        def _req(idx: int) -> Any:
            if idx >= len(args) or isinstance(args[idx], _MissingArgType):
                raise _FormulaEvalError("#VALUE!", "معاملات الدالة غير مكتملة.")
            return args[idx]

        def _opt(idx: int, default: Any = None) -> Any:
            if idx >= len(args) or isinstance(args[idx], _MissingArgType):
                return default
            return args[idx]

        if key == "SUM":
            # fsum keeps exact cents and avoids accumulated binary float error.
            return math.fsum(self._expand_numeric_values(present))
        if key == "MINUS":
            return _to_float(_req(0)) - _to_float(_req(1))
        if key == "MULTIPLY":
            nums = self._expand_numeric_values(present)
            if not nums:
                return 0.0
            res = 1.0
            for n in nums:
                res *= n
            return res
        if key == "DIVIDE":
            b = _to_float(_req(1))
            if b == 0:
                raise _FormulaEvalError("#DIV/0!")
            return _to_float(_req(0)) / b
        if key == "MOD":
            b = _to_float(_req(1))
            if b == 0:
                raise _FormulaEvalError("#DIV/0!")
            return _to_float(_req(0)) % b
        if key == "POWER":
            try:
                res = math.pow(_to_float(_req(0)), _to_float(_req(1)))
                if not math.isfinite(res):
                    raise _FormulaEvalError("#NUM!")
                return res
            except (ValueError, OverflowError):
                raise _FormulaEvalError("#NUM!", "العملية الرياضية خارج النطاق المسموح.")
        if key == "SQRT":
            v = _to_float(_opt(0, 0.0))
            if v < 0:
                raise _FormulaEvalError("#NUM!", "لا يمكن أخذ الجذر التربيعي لرقم سالب.")
            return math.sqrt(v)
        if key == "ABS":
            return abs(_to_float(_opt(0, 0.0)))
        if key == "ROUND":
            v = _to_float(_req(0))
            d = max(-50, min(50, int(_to_float(_opt(1, 0)))))
            # Excel rounds ties away from zero, unlike Python's round().
            with localcontext() as context:
                context.prec = 400
                quantum = Decimal(1).scaleb(-d)
                return float(Decimal(str(v)).quantize(quantum, rounding=ROUND_HALF_UP))

        if key == "AVERAGE":
            nums = self._expand_numeric_values(present)
            if not nums:
                raise _FormulaEvalError("#DIV/0!", "النطاق لا يحتوي أرقاماً لحساب المتوسط.")
            return math.fsum(nums) / len(nums)
        if key == "COUNT":
            return len(self._expand_numeric_values(present))
        if key == "COUNTA":
            return sum(1 for a in present for v in self._expand_arg_values(a) if _format_result(v).strip() != "")
        if key == "VALUE":
            return _to_float(_req(0))
        if key == "MAX":
            nums = self._expand_numeric_values(present)
            return max(nums) if nums else 0.0
        if key == "MIN":
            nums = self._expand_numeric_values(present)
            return min(nums) if nums else 0.0
        if key == "MEDIAN":
            nums = self._expand_numeric_values(present)
            if not nums:
                raise _FormulaEvalError("#NUM!")
            return statistics.median(nums)
        if key == "COUNTIF":
            rng_arg = _req(0)
            crit = _format_result(_req(1)).strip()
            vals = self._expand_arg_values(rng_arg)
            return sum(1 for v in vals if self._match_criteria(v, crit))

        if key == "CONCATENATE":
            return "".join(_format_result(v) for a in present for v in self._expand_arg_values(a))
        if key == "LEN":
            return len(_format_result(_opt(0, "")))
        if key == "RIGHT":
            s = _format_result(_opt(0, ""))
            n = int(_to_float(_opt(1, 1)))
            return s[-n:] if n > 0 else ""
        if key == "LEFT":
            s = _format_result(_opt(0, ""))
            n = int(_to_float(_opt(1, 1)))
            return s[:max(0, n)]
        if key == "MID":
            s = _format_result(_req(0))
            start = max(1, int(_to_float(_req(1)))) - 1
            length = max(0, int(_to_float(_req(2))))
            return s[start:start + length]
        if key == "UPPER":
            return _format_result(_opt(0, "")).upper()
        if key == "LOWER":
            return _format_result(_opt(0, "")).lower()
        if key == "TRIM":
            return " ".join(_format_result(_opt(0, "")).split())

        if key == "FIND":
            needle = _format_result(_req(0))
            hay = _format_result(_req(1))
            start = max(1, int(_to_float(_opt(2, 1)))) - 1
            idx = hay.find(needle, start)
            if idx < 0:
                raise _FormulaEvalError("#VALUE!", f"النص «{needle}» غير موجود.")
            return idx + 1
        if key == "SUBSTITUTE":
            txt = _format_result(_req(0))
            old = _format_result(_req(1))
            new = _format_result(_req(2))
            if not old:
                return txt
            nth_val = _opt(3, None)
            if nth_val is not None:
                nth = int(_to_float(nth_val))
                parts = txt.split(old)
                if nth <= 0 or nth >= len(parts):
                    return txt
                return old.join(parts[:nth]) + new + old.join(parts[nth:])
            return txt.replace(old, new)
        if key == "VLOOKUP":
            return self._do_vlookup(args)
        if key == "XLOOKUP":
            return self._do_xlookup(args)
        if key == "INDEX":
            return self._do_index(args)
        if key == "MATCH":
            return self._do_match(args)

        if key == "TODAY":
            self._mark_volatile()
            return datetime.date.today()
        if key == "NOW":
            self._mark_volatile()
            return datetime.datetime.now()
        if key == "YEAR":
            return _parse_date(_req(0)).year
        if key == "MONTH":
            return _parse_date(_req(0)).month
        if key == "DAY":
            return _parse_date(_req(0)).day
        if key == "DAYS":
            return (_parse_date(_req(0)) - _parse_date(_req(1))).days

        if key == "AND":
            bools = []
            for a in present:
                if isinstance(a, _CellRange):
                    for v in self._expand_arg_values(a):
                        if isinstance(v, (bool, int, float)):
                            bools.append(_to_bool(v))
                elif a != "" and a is not None:
                    bools.append(_to_bool(a))
            return all(bools) if bools else False
        if key == "OR":
            bools = []
            for a in present:
                if isinstance(a, _CellRange):
                    for v in self._expand_arg_values(a):
                        if isinstance(v, (bool, int, float)):
                            bools.append(_to_bool(v))
                elif a != "" and a is not None:
                    bools.append(_to_bool(a))
            return any(bools) if bools else False
        if key == "NOT":
            return not _to_bool(_req(0))

        if key == "HLOOKUP":
            return self._do_hlookup(args)
        if key == "PMT":
            return self._do_pmt(args)
        if key == "IPMT":
            return self._do_ipmt(args)
        if key == "EDATE":
            dt = _parse_date(_req(0))
            months = int(_to_float(_req(1)))
            total_m = (dt.year * 12 + (dt.month - 1)) + months
            ny, nm = divmod(total_m, 12)
            nm += 1
            if not (1 <= ny <= 9999):
                raise _FormulaEvalError("#NUM!", "التاريخ الناتج خارج النطاق المسموح.")
            max_d = [31, 29 if (ny % 4 == 0 and (ny % 100 != 0 or ny % 400 == 0)) else 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31][nm - 1]
            return datetime.date(ny, nm, min(dt.day, max_d))
        if key == "ROUNDUP":
            v = _to_float(_req(0))
            d = max(-50, min(50, int(_to_float(_opt(1, 0)))))
            # Decimal ROUND_UP rounds away from zero, like Excel, without 1.1*100 drift.
            with localcontext() as context:
                context.prec = 400
                quantum = Decimal(1).scaleb(-d)
                return float(Decimal(str(v)).quantize(quantum, rounding=ROUND_UP))

        if key == "LOOKUP_WHERE":
            return self._do_lookup_where(args)
        if key == "SUMIFS_SMART":
            return self._do_sumifs_smart(args)
        if key == "COUNTIFS_SMART":
            return self._do_countifs_smart(args)
        if key == "GROUP_SUMMARY":
            return self._do_group_summary(args)
        if key == "TEXT_PART":
            s = _format_result(_req(0))
            delim = _format_result(_req(1))
            idx = int(_to_float(_req(2)))
            parts = s.split(delim) if delim else s.split()
            if 0 < idx <= len(parts):
                return parts[idx - 1].strip()
            if idx < 0 and abs(idx) <= len(parts):
                return parts[idx].strip()
            return ""
        if key == "TEXT_BEFORE":
            s = _format_result(_req(0))
            delim = _format_result(_req(1))
            occ = int(_to_float(_opt(2, 1)))
            if not delim:
                return s
            parts = s.split(delim)
            return delim.join(parts[:max(1, occ)]) if len(parts) > max(0, occ) else s
        if key == "TEXT_AFTER":
            s = _format_result(_req(0))
            delim = _format_result(_req(1))
            occ = int(_to_float(_opt(2, 1)))
            if not delim:
                return ""
            parts = s.split(delim)
            return delim.join(parts[max(1, occ):]) if len(parts) > max(0, occ) else ""
        if key == "CLEAN_TEXT":
            s = _format_result(_opt(0, ""))
            cleaned = "".join(ch for ch in s if ch.isprintable())
            return " ".join(cleaned.split())
        if key == "LOAN_PAYMENT":
            principal = _to_float(_req(0))
            annual_raw = _to_float(_req(1))
            months = _to_float(_req(2))
            if months <= 0:
                raise _FormulaEvalError("#NUM!", "عدد الأشهر يجب أن يكون أكبر من 0.")
            annual_rate = (annual_raw / 100.0) if annual_raw >= 1.0 else annual_raw
            m_rate = annual_rate / 12.0
            if m_rate == 0:
                return round(principal / months, 2)
            pay = principal * (m_rate * (1 + m_rate) ** months) / (((1 + m_rate) ** months) - 1)
            return round(pay, 2)
        if key == "DATE_DIFF_SMART":
            d1 = _parse_date(_req(0))
            d2 = _parse_date(_req(1))
            unit = _format_result(_opt(2, "d")).strip().lower()
            if unit in ("y", "year", "years", "سنة", "سنوات"):
                return round((d2 - d1).days / 365.25, 2)
            if unit in ("m", "month", "months", "شهر", "أشهر", "شهور"):
                months = (d2.year - d1.year) * 12 + (d2.month - d1.month)
                if d2.day < d1.day:
                    months -= 1
                return months
            return (d2 - d1).days

        raise _FormulaEvalError("#NAME?")

    def _range_coords_1d(self, rng: _CellRange) -> list[tuple[int, int]]:
        if rng.r1 != rng.r2 and rng.c1 != rng.c2:
            raise _FormulaEvalError("#VALUE!", "يجب أن يكون نطاق البحث صفاً واحداً أو عموداً واحداً.")
        coords: list[tuple[int, int]] = []
        if rng.c1 == rng.c2:
            for r in range(rng.r1, rng.r2 + 1):
                coords.append((r, rng.c1))
        else:
            for c in range(rng.c1, rng.c2 + 1):
                coords.append((rng.r1, c))
        return coords

    def _do_match(self, args: list[Any]) -> int:
        if len(args) < 2 or isinstance(args[0], _MissingArgType) or not isinstance(args[1], _CellRange):
            raise _FormulaEvalError("#VALUE!", "الصيغة الصحيحة: =MATCH(القيمة, النطاق, [نوع_المطابقة])")
        lookup_val = args[0]
        rng: _CellRange = args[1]
        match_type = int(_to_float(args[2])) if (len(args) > 2 and not isinstance(args[2], _MissingArgType)) else 1

        coords = self._range_coords_1d(rng)
        target_str = _format_result(lookup_val).strip().lower()
        try:
            target_num = _to_float(lookup_val) if str(lookup_val).strip() != "" else None
        except _FormulaEvalError:
            target_num = None

        has_wc = ("*" in target_str) or ("?" in target_str)
        best_pos: int | None = None
        best_num: float | None = None
        best_str: str | None = None

        for idx, (r, c) in enumerate(coords, start=1):
            cur = self._get_cell_value(r, c, rng.sheet_name)
            cur_str = _format_result(cur).strip().lower()

            if match_type == 0:
                if target_num is not None:
                    try:
                        if str(cur).strip() != "" and _to_float(cur) == target_num:
                            return idx
                    except _FormulaEvalError:
                        pass
                if has_wc and _wildcard_match(target_str, cur_str):
                    return idx
                if cur_str == target_str:
                    return idx
            elif match_type > 0:
                if target_num is not None:
                    try:
                        if str(cur).strip() != "":
                            cn = _to_float(cur)
                            if cn <= target_num and (best_num is None or cn >= best_num):
                                best_num = cn
                                best_pos = idx
                    except _FormulaEvalError:
                        pass
                elif cur_str and cur_str <= target_str and (best_str is None or cur_str >= best_str):
                    best_str = cur_str
                    best_pos = idx
            else:
                if target_num is not None:
                    try:
                        if str(cur).strip() != "":
                            cn = _to_float(cur)
                            if cn >= target_num and (best_num is None or cn <= best_num):
                                best_num = cn
                                best_pos = idx
                    except _FormulaEvalError:
                        pass
                elif cur_str and cur_str >= target_str and (best_str is None or cur_str <= best_str):
                    best_str = cur_str
                    best_pos = idx

        if match_type != 0 and best_pos is not None:
            return best_pos
        raise _FormulaEvalError("#N/A")

    def _do_index(self, args: list[Any]) -> Any:
        if len(args) < 2 or isinstance(args[1], _MissingArgType) or not isinstance(args[0], _CellRange):
            raise _FormulaEvalError("#VALUE!", "الصيغة الصحيحة: =INDEX(النطاق, رقم_الصف, [رقم_العمود])")
        rng: _CellRange = args[0]
        rows_cnt = rng.r2 - rng.r1 + 1
        cols_cnt = rng.c2 - rng.c1 + 1

        row_num = int(_to_float(args[1]))
        has_col_arg = len(args) > 2 and not isinstance(args[2], _MissingArgType)
        if not has_col_arg and rows_cnt == 1 and cols_cnt > 1:
            col_num = row_num
            row_num = 1
        else:
            col_num = int(_to_float(args[2])) if has_col_arg else 1

        if row_num < 0 or col_num < 0 or row_num > rows_cnt or col_num > cols_cnt:
            raise _FormulaEvalError("#REF!", "رقم الصف أو العمود خارج حدود النطاق المحدد.")

        if row_num == 0 and col_num == 0:
            grid = [
                [self._get_cell_value(r, c, rng.sheet_name) for c in range(rng.c1, rng.c2 + 1)]
                for r in range(rng.r1, rng.r2 + 1)
            ]
            return _SpillGrid(grid)
        if row_num == 0:
            grid = [[self._get_cell_value(r, rng.c1 + col_num - 1, rng.sheet_name)] for r in range(rng.r1, rng.r2 + 1)]
            return _SpillGrid(grid)
        if col_num == 0:
            grid = [[self._get_cell_value(rng.r1 + row_num - 1, c, rng.sheet_name) for c in range(rng.c1, rng.c2 + 1)]]
            return _SpillGrid(grid)

        return self._get_cell_value(rng.r1 + row_num - 1, rng.c1 + col_num - 1, rng.sheet_name)

    def _do_xlookup(self, args: list[Any]) -> Any:
        if len(args) < 3 or isinstance(args[0], _MissingArgType) or not isinstance(args[1], _CellRange) or not isinstance(args[2], _CellRange):
            raise _FormulaEvalError("#VALUE!", "الصيغة الصحيحة: =XLOOKUP(القيمة, نطاق_البحث, نطاق_النتائج, [بديل])")
        lookup_val = args[0]
        l_rng: _CellRange = args[1]
        r_rng: _CellRange = args[2]
        has_not_found = len(args) >= 4 and not isinstance(args[3], _MissingArgType)
        if_not_found = args[3] if has_not_found else None
        match_mode = int(_to_float(args[4])) if (len(args) >= 5 and not isinstance(args[4], _MissingArgType)) else 0
        search_mode = int(_to_float(args[5])) if (len(args) >= 6 and not isinstance(args[5], _MissingArgType)) else 1

        l_coords = self._range_coords_1d(l_rng)
        is_vert = (l_rng.c1 == l_rng.c2)
        ret_slices: list[list[Any]] = []
        if is_vert:
            if (r_rng.r2 - r_rng.r1 + 1) != len(l_coords):
                raise _FormulaEvalError("#VALUE!", "طول نطاق النتائج لا يطابق نطاق البحث.")
            for rr in range(r_rng.r1, r_rng.r2 + 1):
                ret_slices.append([self._get_cell_value(rr, cc, r_rng.sheet_name) for cc in range(r_rng.c1, r_rng.c2 + 1)])
        else:
            if (r_rng.c2 - r_rng.c1 + 1) != len(l_coords):
                raise _FormulaEvalError("#VALUE!", "عرض نطاق النتائج لا يطابق نطاق البحث.")
            for cc in range(r_rng.c1, r_rng.c2 + 1):
                ret_slices.append([self._get_cell_value(rr, cc, r_rng.sheet_name) for rr in range(r_rng.r1, r_rng.r2 + 1)])

        target_str = _format_result(lookup_val).strip().lower()
        try:
            target_num = _to_float(lookup_val) if str(lookup_val).strip() != "" else None
        except _FormulaEvalError:
            target_num = None

        indices = range(len(l_coords) - 1, -1, -1) if search_mode == -1 else range(len(l_coords))
        matched_idx: int | None = None
        best_num: float | None = None
        best_str: str | None = None

        for i in indices:
            rr, cc = l_coords[i]
            cur = self._get_cell_value(rr, cc, l_rng.sheet_name)
            cur_str = _format_result(cur).strip().lower()

            if match_mode == 2:
                if _wildcard_match(target_str, cur_str):
                    matched_idx = i
                    break
                continue

            exact_hit = (cur_str == target_str)
            if not exact_hit and target_num is not None:
                try:
                    exact_hit = (str(cur).strip() != "" and _to_float(cur) == target_num)
                except _FormulaEvalError:
                    pass
            if exact_hit:
                matched_idx = i
                break

            if match_mode == -1:
                if target_num is not None:
                    try:
                        if str(cur).strip() != "":
                            cn = _to_float(cur)
                            if cn < target_num and (best_num is None or cn > best_num):
                                best_num = cn
                                matched_idx = i
                    except _FormulaEvalError:
                        pass
                elif cur_str and cur_str < target_str and (best_str is None or cur_str > best_str):
                    best_str = cur_str
                    matched_idx = i
            elif match_mode == 1:
                if target_num is not None:
                    try:
                        if str(cur).strip() != "":
                            cn = _to_float(cur)
                            if cn > target_num and (best_num is None or cn < best_num):
                                best_num = cn
                                matched_idx = i
                    except _FormulaEvalError:
                        pass
                elif cur_str and cur_str > target_str and (best_str is None or cur_str < best_str):
                    best_str = cur_str
                    matched_idx = i

        if matched_idx is not None:
            row_or_col = ret_slices[matched_idx]
            if len(row_or_col) == 1:
                return row_or_col[0]
            return _SpillGrid([row_or_col] if is_vert else [[v] for v in row_or_col])

        if has_not_found:
            return if_not_found
        raise _FormulaEvalError("#N/A")

    def _resolve_col_offset(self, col_spec: Any, rng: _CellRange) -> tuple[int, bool]:
        by_header = False
        if isinstance(col_spec, (int, float)) and not isinstance(col_spec, bool):
            off = int(col_spec) - 1
        else:
            s = str(col_spec).strip()
            if s.isdigit():
                off = int(s) - 1
            else:
                # A real header such as "name" is alphabetic too. Match headers
                # first, then fall back to an A1 column letter (at most 3 letters).
                off = -1
                for c in range(rng.c1, rng.c2 + 1):
                    hdr = str(self._get_cell_value(rng.r1, c, rng.sheet_name) or "").strip()
                    if hdr == s:
                        off = c - rng.c1
                        by_header = True
                        break
                if off < 0 and s.isalpha() and 1 <= len(s) <= 3:
                    off = letter_to_col_index(s) - rng.c1
        if off < 0 or rng.c1 + off > rng.c2:
            raise _FormulaEvalError("#REF!", "رقم أو اسم العمود المطلوب خارج نطاق الجدول.")
        return off, by_header

    def _do_lookup_where(self, args: list[Any]) -> Any:
        if len(args) < 4 or not isinstance(args[0], _CellRange) or any(isinstance(args[i], _MissingArgType) for i in range(4)):
            raise _FormulaEvalError("#VALUE!", "الصيغة الصحيحة: =ابحث_بشروط(نطاق_الجدول, عمود_الشرط, الشرط, عمود_النتيجة)")
        rng: _CellRange = args[0]
        cond_off, by_hdr1 = self._resolve_col_offset(args[1], rng)
        crit = _format_result(args[2])
        ret_off, by_hdr2 = self._resolve_col_offset(args[3], rng)
        start_r = (rng.r1 + 1) if ((by_hdr1 or by_hdr2) and rng.r2 > rng.r1) else rng.r1
        for r in range(start_r, rng.r2 + 1):
            val = self._get_cell_value(r, rng.c1 + cond_off, rng.sheet_name)
            if self._match_criteria(val, crit):
                return self._get_cell_value(r, rng.c1 + ret_off, rng.sheet_name)
        raise _FormulaEvalError("#N/A", f"لم يتم العثور على سجل يطابق الشرط «{crit}».")

    def _do_sumifs_smart(self, args: list[Any]) -> float:
        if len(args) < 3 or not isinstance(args[0], _CellRange) or (len(args) - 1) % 2 != 0:
            raise _FormulaEvalError("#VALUE!", "الصيغة: =اجمع_بشروط(نطاق_الجمع, نطاق_شرط1, شرط1, ...)")
        sum_vals = self._expand_arg_values(args[0])
        pairs = []
        for i in range(1, len(args), 2):
            if not isinstance(args[i], _CellRange) or isinstance(args[i + 1], _MissingArgType):
                raise _FormulaEvalError("#VALUE!")
            pairs.append((self._expand_arg_values(args[i]), _format_result(args[i + 1])))
        terms: list[float] = []
        for idx, sv in enumerate(sum_vals):
            if all(idx < len(cv) and self._match_criteria(cv[idx], crit) for cv, crit in pairs):
                try:
                    if sv != "" and sv is not None:
                        terms.append(_to_float(sv))
                except _FormulaEvalError:
                    pass
        return math.fsum(terms)

    def _do_countifs_smart(self, args: list[Any]) -> int:
        if len(args) < 2 or len(args) % 2 != 0:
            raise _FormulaEvalError("#VALUE!", "الصيغة: =عد_بشروط(نطاق_شرط1, شرط1, ...)")
        pairs = []
        for i in range(0, len(args), 2):
            if not isinstance(args[i], _CellRange) or isinstance(args[i + 1], _MissingArgType):
                raise _FormulaEvalError("#VALUE!")
            pairs.append((self._expand_arg_values(args[i]), _format_result(args[i + 1])))
        n = len(pairs[0][0])
        cnt = 0
        for idx in range(n):
            if all(idx < len(cv) and self._match_criteria(cv[idx], crit) for cv, crit in pairs):
                cnt += 1
        return cnt

    def _do_group_summary(self, args: list[Any]) -> _SpillGrid:
        if len(args) < 3 or not isinstance(args[0], _CellRange) or isinstance(args[1], _MissingArgType) or isinstance(args[2], _MissingArgType):
            raise _FormulaEvalError("#VALUE!", "الصيغة: =تجميع_جدول(النطاق, عمود_التجميع, عمود_القيمة, [SUM|AVG|COUNT])")
        rng: _CellRange = args[0]
        g_off, by_hdr1 = self._resolve_col_offset(args[1], rng)
        v_off, by_hdr2 = self._resolve_col_offset(args[2], rng)
        agg = _format_result(args[3]).strip().upper() if (len(args) > 3 and not isinstance(args[3], _MissingArgType)) else "SUM"
        if agg not in ("SUM", "AVG", "COUNT", "MAX", "MIN"):
            agg = "SUM"

        start_r = (rng.r1 + 1) if ((by_hdr1 or by_hdr2) and rng.r2 > rng.r1) else rng.r1
        groups: dict[str, list[float]] = {}
        for r in range(start_r, rng.r2 + 1):
            gk = _format_result(self._get_cell_value(r, rng.c1 + g_off, rng.sheet_name)).strip()
            if not gk or gk in ("الإجمالي", "الاجمالي", "المجموع", "Total", "TOTAL"):
                continue
            vv = self._get_cell_value(r, rng.c1 + v_off, rng.sheet_name)
            groups.setdefault(gk, [])
            if vv != "" and vv is not None:
                try:
                    groups[gk].append(_to_float(vv))
                except _FormulaEvalError:
                    pass

        out_rows: list[list[Any]] = []
        for gk, nums in groups.items():
            if agg == "COUNT": val = len(nums)
            elif not nums: val = 0.0
            elif agg == "SUM": val = math.fsum(nums)
            elif agg == "AVG": val = math.fsum(nums) / len(nums)
            elif agg == "MAX": val = max(nums)
            else: val = min(nums)
            with localcontext() as context:
                context.prec = 400
                val = float(Decimal(str(val)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))
            out_rows.append([gk, val])

        if not out_rows:
            return _SpillGrid([["لا توجد بيانات"]])
        return _SpillGrid(out_rows)

    def _eval_arg(self, raw_arg: str, cur_r: int, cur_c: int) -> Any:
        if isinstance(self._named_ranges_ref, dict) and self._named_ranges_ref:
            raw_arg = _expand_named_ranges_in_expr(raw_arg, self._named_ranges_ref)
        s = _strip_outer_parens(raw_arg)
        ms = _SHEET_RANGE_REF_RE.match(s)
        if ms:
            sheet_name = (ms.group(1) or ms.group(2) or ms.group(3) or "").replace("''", "'").replace('""', '"').strip()
            c1 = letter_to_col_index(ms.group(4))
            r1 = int(ms.group(5)) - 1
            c2 = letter_to_col_index(ms.group(6))
            r2 = int(ms.group(7)) - 1
            return _CellRange(r1, c1, r2, c2, sheet_name=sheet_name)

        m = _RANGE_REF_RE.match(s)
        if m:
            c1 = letter_to_col_index(m.group(1))
            r1 = int(m.group(2)) - 1
            c2 = letter_to_col_index(m.group(3))
            r2 = int(m.group(4)) - 1
            return _CellRange(r1, c1, r2, c2)

        return self._eval_expr(raw_arg.strip(), cur_r, cur_c)

    def _match_criteria(self, val: Any, crit: str) -> bool:
        for op in (">=", "<=", "<>", "!=", ">", "<", "="):
            if crit.startswith(op):
                rhs = crit[len(op):].strip()
                try:
                    lv, rv = _to_float(val), _to_float(rhs)
                    if op == ">=": return lv >= rv
                    if op == "<=": return lv <= rv
                    if op in ("<>", "!="): return lv != rv
                    if op == ">": return lv > rv
                    if op == "<": return lv < rv
                    if op == "=": return lv == rv
                except _FormulaEvalError:
                    ls, rs = _format_result(val).lower(), rhs.lower()
                    if op in ("<>", "!="): return ls != rs
                    if op == "=": return ls == rs
                    return False
        s_val = _format_result(val).strip()
        if "*" in crit or "?" in crit:
            return _wildcard_match(crit.strip(), s_val)
        return s_val.lower() == crit.strip().lower()

    def _do_vlookup(self, args: list[Any]) -> Any:
        if len(args) < 3 or isinstance(args[0], _MissingArgType) or not isinstance(args[1], _CellRange) or isinstance(args[2], _MissingArgType):
            raise _FormulaEvalError("#VALUE!")
        lookup_val = args[0]
        rng: _CellRange = args[1]
        col_idx = int(_to_float(args[2]))
        exact = not _to_bool(args[3]) if (len(args) > 3 and not isinstance(args[3], _MissingArgType)) else False
        if col_idx < 1 or rng.c1 + col_idx - 1 > rng.c2:
            raise _FormulaEvalError("#REF!")

        target_str = _format_result(lookup_val).strip().lower()
        try:
            target_num = _to_float(lookup_val) if str(lookup_val).strip() != "" else None
        except _FormulaEvalError:
            target_num = None

        best_row: int | None = None
        best_num: float | None = None
        best_str: str | None = None

        for r in range(rng.r1, rng.r2 + 1):
            cur = self._get_cell_value(r, rng.c1, rng.sheet_name)
            cur_str = _format_result(cur).strip().lower()
            if cur_str == target_str:
                return self._get_cell_value(r, rng.c1 + col_idx - 1, rng.sheet_name)
            if target_num is not None:
                try:
                    cur_num = _to_float(cur) if str(cur).strip() != "" else None
                    if cur_num is not None:
                        if cur_num == target_num:
                            return self._get_cell_value(r, rng.c1 + col_idx - 1, rng.sheet_name)
                        if not exact and cur_num <= target_num:
                            if best_num is None or cur_num >= best_num:
                                best_num = cur_num
                                best_row = r
                            continue
                except _FormulaEvalError:
                    pass
            if not exact and cur_str and cur_str <= target_str and target_num is None:
                if best_str is None or cur_str >= best_str:
                    best_str = cur_str
                    best_row = r

        if not exact and best_row is not None:
            return self._get_cell_value(best_row, rng.c1 + col_idx - 1, rng.sheet_name)
        raise _FormulaEvalError("#N/A")

    def _do_hlookup(self, args: list[Any]) -> Any:
        if len(args) < 3 or isinstance(args[0], _MissingArgType) or not isinstance(args[1], _CellRange) or isinstance(args[2], _MissingArgType):
            raise _FormulaEvalError("#VALUE!")
        lookup_val = args[0]
        rng: _CellRange = args[1]
        row_idx = int(_to_float(args[2]))
        exact = not _to_bool(args[3]) if (len(args) > 3 and not isinstance(args[3], _MissingArgType)) else False
        if row_idx < 1 or rng.r1 + row_idx - 1 > rng.r2:
            raise _FormulaEvalError("#REF!")

        target_str = _format_result(lookup_val).strip().lower()
        try:
            target_num = _to_float(lookup_val) if str(lookup_val).strip() != "" else None
        except _FormulaEvalError:
            target_num = None

        best_col: int | None = None
        best_num: float | None = None
        best_str: str | None = None

        for c in range(rng.c1, rng.c2 + 1):
            cur = self._get_cell_value(rng.r1, c, rng.sheet_name)
            cur_str = _format_result(cur).strip().lower()
            if cur_str == target_str:
                return self._get_cell_value(rng.r1 + row_idx - 1, c, rng.sheet_name)
            if target_num is not None:
                try:
                    cur_num = _to_float(cur) if str(cur).strip() != "" else None
                    if cur_num is not None:
                        if cur_num == target_num:
                            return self._get_cell_value(rng.r1 + row_idx - 1, c, rng.sheet_name)
                        if not exact and cur_num <= target_num:
                            if best_num is None or cur_num >= best_num:
                                best_num = cur_num
                                best_col = c
                            continue
                except _FormulaEvalError:
                    pass
            if not exact and cur_str and cur_str <= target_str and target_num is None:
                if best_str is None or cur_str >= best_str:
                    best_str = cur_str
                    best_col = c

        if not exact and best_col is not None:
            return self._get_cell_value(rng.r1 + row_idx - 1, best_col, rng.sheet_name)
        raise _FormulaEvalError("#N/A")

    def _do_pmt(self, args: list[Any]) -> float:
        if len(args) < 3 or any(isinstance(args[i], _MissingArgType) for i in range(3)):
            raise _FormulaEvalError("#VALUE!")
        rate = _to_float(args[0])
        nper = _to_float(args[1])
        pv = _to_float(args[2])
        fv = _to_float(args[3]) if (len(args) > 3 and not isinstance(args[3], _MissingArgType)) else 0.0
        typ = int(_to_float(args[4])) if (len(args) > 4 and not isinstance(args[4], _MissingArgType)) else 0
        if nper == 0:
            raise _FormulaEvalError("#DIV/0!")
        if rate == 0:
            return -(pv + fv) / nper
        pvif = (1 + rate) ** nper
        if pvif == 1:
            raise _FormulaEvalError("#DIV/0!")
        pmt = rate / (pvif - 1) * -(pv * pvif + fv)
        if typ == 1:
            pmt /= (1 + rate)
        return pmt

    def _do_ipmt(self, args: list[Any]) -> float:
        if len(args) < 4 or any(isinstance(args[i], _MissingArgType) for i in range(4)):
            raise _FormulaEvalError("#VALUE!")
        rate = _to_float(args[0])
        per = _to_float(args[1])
        nper = _to_float(args[2])
        pv = _to_float(args[3])
        fv = _to_float(args[4]) if (len(args) > 4 and not isinstance(args[4], _MissingArgType)) else 0.0
        typ = int(_to_float(args[5])) if (len(args) > 5 and not isinstance(args[5], _MissingArgType)) else 0
        if per < 1 or per > nper:
            raise _FormulaEvalError("#NUM!")
        if typ == 1 and per == 1:
            return 0.0
        pmt = self._do_pmt([rate, nper, pv, fv, typ])
        bal = pv * ((1 + rate) ** (per - 1)) + pmt * (((1 + rate) ** (per - 1) - 1) / rate) if rate != 0 else pv + pmt * (per - 1)
        if typ == 1:
            bal -= pmt
        return bal * rate


class _ExprParser:
    """محلل تعابير رياضي ومنطقي آمن يدعم الدوال العربية والإنجليزية بمسافات ومراجع الأوراق."""

    def __init__(self, s: str, engine: FormulaEngine, cur_r: int, cur_c: int):
        self.s = s
        self.pos = 0
        self.engine = engine
        self.cur_r = cur_r
        self.cur_c = cur_c

    def skip_ws(self) -> None:
        while self.pos < len(self.s) and self.s[self.pos].isspace():
            self.pos += 1

    def parse_comparison(self) -> Any:
        left = self.parse_concat()
        while True:
            self.skip_ws()
            op = None
            for cand in ("<>", "!=", "<=", ">=", "==", "=", "<", ">"):
                if self.s.startswith(cand, self.pos):
                    op = cand
                    self.pos += len(cand)
                    break
            if not op:
                break
            right = self.parse_concat()
            left = self._compare(left, right, op)
        return left

    def _compare(self, a: Any, b: Any, op: str) -> bool:
        # Excel type rules: numbers < text < logicals for ordering, and values of
        # different types are never equal (e.g. 1="1" is FALSE, "10">"9" FALSE).
        def _kind(v: Any) -> int:
            if isinstance(v, bool):
                return 3
            if isinstance(v, (int, float)):
                return 1
            if v is None or (isinstance(v, str) and v == ""):
                return 0
            return 2

        ka, kb = _kind(a), _kind(b)
        if ka == 0 and kb == 0:
            return op in ("=", "==", "<=", ">=")
        # A blank cell behaves like 0, "" or FALSE depending on the other side.
        if ka == 0:
            ka = kb
            a = 0.0 if kb == 1 else ("" if kb == 2 else False)
        elif kb == 0:
            kb = ka
            b = 0.0 if ka == 1 else ("" if ka == 2 else False)

        if ka == kb:
            if ka == 1:
                fa, fb = float(a), float(b)
                close = math.isclose(fa, fb, rel_tol=1e-12, abs_tol=1e-12)
                if op in ("=", "=="): return close
                if op in ("<>", "!="): return not close
                if op == "<": return fa < fb
                if op == ">": return fa > fb
                if op == "<=": return fa <= fb
                if op == ">=": return fa >= fb
            elif ka == 2:
                sa, sb = _format_result(a).lower(), _format_result(b).lower()
                if op in ("=", "=="): return sa == sb
                if op in ("<>", "!="): return sa != sb
                if op == "<": return sa < sb
                if op == ">": return sa > sb
                if op == "<=": return sa <= sb
                if op == ">=": return sa >= sb
            else:
                ba, bb = bool(a), bool(b)
                if op in ("=", "=="): return ba == bb
                if op in ("<>", "!="): return ba != bb
                if op == "<": return (not ba) and bb
                if op == ">": return ba and (not bb)
                if op == "<=": return (not ba) or bb
                if op == ">=": return ba or (not bb)
            return False

        if op in ("=", "=="):
            return False
        if op in ("<>", "!="):
            return True
        if op == "<":
            return ka < kb
        if op == ">":
            return ka > kb
        if op == "<=":
            return ka <= kb
        if op == ">=":
            return ka >= kb
        return False

    def parse_concat(self) -> Any:
        left = self.parse_add_sub()
        while True:
            self.skip_ws()
            if self.pos < len(self.s) and self.s[self.pos] == "&":
                self.pos += 1
                right = self.parse_add_sub()
                left = _format_result(left) + _format_result(right)
            else:
                break
        return left

    def parse_add_sub(self) -> Any:
        left = self.parse_mul_div()
        while True:
            self.skip_ws()
            if self.pos < len(self.s) and self.s[self.pos] in ("+", "-"):
                op = self.s[self.pos]
                self.pos += 1
                right = self.parse_mul_div()
                left = (_to_float(left) + _to_float(right)) if op == "+" else (_to_float(left) - _to_float(right))
            else:
                break
        return left

    def parse_mul_div(self) -> Any:
        left = self.parse_power()
        while True:
            self.skip_ws()
            if self.pos < len(self.s) and self.s[self.pos] in ("*", "/"):
                op = self.s[self.pos]
                self.pos += 1
                right = self.parse_power()
                if op == "*":
                    left = _to_float(left) * _to_float(right)
                else:
                    r_val = _to_float(right)
                    if r_val == 0:
                        raise _FormulaEvalError("#DIV/0!")
                    left = _to_float(left) / r_val
            else:
                break
        return left

    def parse_power(self) -> Any:
        left = self.parse_unary()
        # Excel raises powers left to right: 2^3^2 = (2^3)^2 = 64.
        while True:
            self.skip_ws()
            if self.pos < len(self.s) and self.s[self.pos] == "^":
                self.pos += 1
                right = self.parse_unary()
                try:
                    res = math.pow(_to_float(left), _to_float(right))
                    if not math.isfinite(res):
                        raise _FormulaEvalError("#NUM!")
                    left = res
                except (ValueError, OverflowError):
                    raise _FormulaEvalError("#NUM!")
            else:
                break
        return left

    def parse_unary(self) -> Any:
        self.skip_ws()
        if self.pos < len(self.s) and self.s[self.pos] in ("+", "-"):
            op = self.s[self.pos]
            self.pos += 1
            val = self.parse_unary()
            val = _to_float(val) if op == "+" else -_to_float(val)
        else:
            val = self.parse_primary()
        # Postfix percent applies to any value, including cell references.
        while True:
            self.skip_ws()
            if self.pos < len(self.s) and self.s[self.pos] == "%":
                self.pos += 1
                val = _to_float(val) / 100.0
            else:
                break
        return val

    def parse_primary(self) -> Any:
        self.skip_ws()
        if self.pos >= len(self.s):
            raise _FormulaEvalError("#ERROR!")

        ch = self.s[self.pos]

        if ch == "(":
            self.pos += 1
            val = self.parse_comparison()
            self.skip_ws()
            if self.pos >= len(self.s) or self.s[self.pos] != ")":
                raise _FormulaEvalError("#ERROR!", "قوس الإغلاق ) مفقود في المعادلة.")
            self.pos += 1
            return val

        if ch in ('"', "'"):
            quote = ch
            self.pos += 1
            chars: list[str] = []
            closed = False
            while self.pos < len(self.s):
                cur_c = self.s[self.pos]
                if cur_c == quote:
                    if self.pos + 1 < len(self.s) and self.s[self.pos + 1] == quote:
                        chars.append(quote)
                        self.pos += 2
                        continue
                    self.pos += 1
                    closed = True
                    break
                chars.append(cur_c)
                self.pos += 1
            if not closed:
                raise _FormulaEvalError("#ERROR!", "علامة التنصيص غير مغلقة في المعادلة.")
            txt = "".join(chars)
            if quote == "'" and self.pos < len(self.s) and self.s[self.pos] == "!":
                self.pos += 1
                ref_start = self.pos
                while self.pos < len(self.s) and (self.s[self.pos].isalnum() or self.s[self.pos] == "$"):
                    self.pos += 1
                cell_part = self.s[ref_start:self.pos].strip()
                m_cell = _CELL_REF_RE.match(cell_part)
                if not m_cell:
                    raise _FormulaEvalError("#REF!")
                c = letter_to_col_index(m_cell.group(1))
                r = int(m_cell.group(2)) - 1
                return self.engine._get_cell_value(r, c, sheet_name=txt)
            return txt

        if ch.isdigit() or (ch == "." and self.pos + 1 < len(self.s) and self.s[self.pos + 1].isdigit()):
            start = self.pos
            dot_seen = False
            while self.pos < len(self.s):
                c_num = self.s[self.pos]
                if c_num.isdigit():
                    self.pos += 1
                elif c_num == "." and not dot_seen:
                    dot_seen = True
                    self.pos += 1
                else:
                    break
            if self.pos < len(self.s) and self.s[self.pos] == ".":
                raise _FormulaEvalError("#ERROR!", "صيغة الرقم غير صالحة (نقطة عشرية مكررة).")
            if self.pos < len(self.s) and self.s[self.pos] in ("e", "E"):
                exp_pos = self.pos + 1
                if exp_pos < len(self.s) and self.s[exp_pos] in ("+", "-"):
                    exp_pos += 1
                if exp_pos < len(self.s) and self.s[exp_pos].isdigit():
                    self.pos = exp_pos
                    while self.pos < len(self.s) and self.s[self.pos].isdigit():
                        self.pos += 1
            num_val = float(self.s[start:self.pos])
            if self.pos < len(self.s) and self.s[self.pos] == "%":
                self.pos += 1
                return num_val / 100.0
            return num_val

        if ch == "#":
            rem_up = self.s[self.pos:].upper()
            for err_code in _EXCEL_ERROR_CODES:
                if rem_up.startswith(err_code):
                    self.pos += len(err_code)
                    raise _FormulaEvalError(err_code)

        start = self.pos
        while self.pos < len(self.s):
            if self.s.startswith("!=", self.pos):
                break
            if self.s[self.pos] in "+-*/^&=<>(),;\"'%":
                break
            self.pos += 1
        token = self.s[start:self.pos].strip()

        self.skip_ws()
        if self.pos < len(self.s) and self.s[self.pos] == "(":
            self.pos += 1
            raw_args = self._read_func_args()
            return self.engine._call_function(token, raw_args, self.cur_r, self.cur_c)

        up = token.upper()
        if up in _EXCEL_ERROR_CODES:
            raise _FormulaEvalError(up)
        if up in ("TRUE", "صحيح"):
            return True
        if up in ("FALSE", "خطأ"):
            return False

        ms = _SHEET_CELL_REF_RE.match(token)
        if ms:
            sheet_name = (ms.group(1) or ms.group(2) or ms.group(3) or "").replace("''", "'").replace('""', '"').strip()
            c = letter_to_col_index(ms.group(4))
            r = int(ms.group(5)) - 1
            return self.engine._get_cell_value(r, c, sheet_name=sheet_name)

        m = _CELL_REF_RE.match(token)
        if m:
            c = letter_to_col_index(m.group(1))
            r = int(m.group(2)) - 1
            return self.engine._get_cell_value(r, c)

        raise _FormulaEvalError("#NAME?", f"الاسم أو المرجع «{token}» غير مفهوم.")

    def _read_func_args(self) -> list[str]:
        args: list[str] = []
        depth = 1
        in_quote: str | None = None
        cur_start = self.pos

        while self.pos < len(self.s) and depth > 0:
            c = self.s[self.pos]
            if in_quote:
                if c == in_quote:
                    if self.pos + 1 < len(self.s) and self.s[self.pos + 1] == in_quote:
                        self.pos += 2
                        continue
                    in_quote = None
            else:
                if c in ('"', "'"):
                    in_quote = c
                elif c == "(":
                    depth += 1
                elif c == ")":
                    depth -= 1
                    if depth == 0:
                        part = self.s[cur_start:self.pos].strip()
                        if part or args:
                            args.append(part)
                        self.pos += 1
                        return args
                elif c in (",", ";") and depth == 1:
                    args.append(self.s[cur_start:self.pos].strip())
                    cur_start = self.pos + 1
            self.pos += 1

        raise _FormulaEvalError("#ERROR!")