"""
i18n.py
ملف الترجمة المركزية الشامل للتطبيق (العربية <-> الإنجليزية).
يضمن تبديل كامل الواجهات، التبويبات، القوائم، الأزرار، والميزات الجديدة بسلاسة تامة.
"""

RTL_LANGUAGES = frozenset({"ar", "he", "fa", "ur"})

TRANSLATIONS: dict[str, dict[str, str]] = {
    # --- العناوين والحالة العامة ---
    "app_title": {"ar": "المصنف — محرر الجداول الاحترافي", "en": "Workbook — Pro Spreadsheet Editor"},
    "unsaved_book": {"ar": "مصنف غير محفوظ", "en": "Unsaved Workbook"},
    "ready": {"ar": "جاهز", "en": "Ready"},
    "status_hint": {
        "ar": "F8 لتحريك الجدول (Enter للتثبيت) | F9 لتعديل العمود الجانبي",
        "en": "F8 to move sheet (Enter to lock) | F9 to edit sidebar",
    },
    "locked_badge": {"ar": " | 🔒 محمية", "en": " | 🔒 Protected"},
    "zoom": {"ar": "التكبير", "en": "Zoom"},
    "global_search_ph": {"ar": "🔍 ابحث عن أمر أو أداة... (Alt+Q)", "en": "🔍 Search commands... (Alt+Q)"},
    "share_btn": {"ar": "مشاركة", "en": "Share"},
    "user_badge": {"ar": "👤 المستخدم", "en": "👤 User"},

    # --- التبويبات الرئيسية ---
    "tab_file": {"ar": "ملف", "en": "File"},
    "tab_home": {"ar": "الشريط الرئيسي", "en": "Home"},
    "tab_insert": {"ar": "إدراج", "en": "Insert"},
    "tab_draw": {"ar": "رسم", "en": "Draw"},
    "tab_layout": {"ar": "تخطيط الصفحة", "en": "Page Layout"},
    "tab_formulas": {"ar": "الصيغ", "en": "Formulas"},
    "tab_data": {"ar": "بيانات", "en": "Data"},
    "tab_review": {"ar": "مراجعة", "en": "Review"},
    "tab_view": {"ar": "عرض", "en": "View"},
    "tab_help": {"ar": "تعليمات", "en": "Help"},

    # --- قائمة 'ملف' ---
    "file_return_home": {"ar": "العودة إلى القائمة الرئيسية", "en": "Return to Home Screen"},
    "file_new": {"ar": "مصنف جديد فارغ (Ctrl+N)", "en": "New Blank Workbook (Ctrl+N)"},
    "file_open": {"ar": "فتح ملف... (Ctrl+O)", "en": "Open File... (Ctrl+O)"},
    "file_save": {"ar": "حفظ (Ctrl+S)", "en": "Save (Ctrl+S)"},
    "file_save_as": {"ar": "حفظ باسم... (Ctrl+Shift+S)", "en": "Save As... (Ctrl+Shift+S)"},
    "file_print": {"ar": "طباعة / PDF (Ctrl+P)", "en": "Print / PDF (Ctrl+P)"},
    "file_preview": {"ar": "معاينة قبل الطباعة", "en": "Print Preview"},
    "file_options": {"ar": "خيارات (الشاشة واللغة)", "en": "Options (Display & Language)"},
    "file_close": {"ar": "إغلاق المحرر", "en": "Close Editor"},

    # --- العمود الجانبي ---
    "sb_brand": {"ar": "أهلاً بك\nالمصنّف", "en": "Welcome\nWorkbook"},
    "sb_new": {"ar": "مصنف جديد فارغ", "en": "New Workbook"},
    "sb_open": {"ar": "فتح ملف", "en": "Open File"},
    "sb_save": {"ar": "حفظ", "en": "Save"},
    "sb_save_as": {"ar": "حفظ باسم", "en": "Save As"},
    "sb_print": {"ar": "تصدير / PDF / طباعة", "en": "Export / PDF / Print"},
    "sb_settings": {"ar": "الإعدادات واللغة", "en": "Settings & Language"},
    "sb_account": {"ar": "حسابي", "en": "My Account"},
    "sb_ctx_img": {"ar": "تحميل / تغيير صورة العمود الجانبي", "en": "Load / Change Sidebar Image"},
    "sb_ctx_clear": {"ar": "إزالة صورة العمود (التصميم الافتراضي)", "en": "Remove Sidebar Image"},
    "sb_ctx_edit_on": {"ar": "ترتيب أزرار العمود (F9)", "en": "Arrange Sidebar Buttons (F9)"},
    "sb_ctx_edit_off": {"ar": "إيقاف ترتيب الأزرار وحفظ", "en": "Finish Arranging & Save"},
    "sb_edit_img": {"ar": "صورة", "en": "Image"},
    "sb_edit_reset": {"ar": "ضبط", "en": "Reset"},
    "sb_edit_done": {"ar": "حفظ ✓", "en": "Save ✓"},

    # --- تبويب الشريط الرئيسي ---
    "undo": {"ar": "تراجع", "en": "Undo"},
    "redo": {"ar": "إعادة", "en": "Redo"},
    "cut": {"ar": "قص", "en": "Cut"},
    "copy": {"ar": "نسخ", "en": "Copy"},
    "paste": {"ar": "لصق", "en": "Paste"},
    "paste_values": {"ar": "لصق القيم فقط", "en": "Paste Values Only"},
    "paste_format": {"ar": "لصق التنسيق فقط", "en": "Paste Formatting"},
    "format_painter": {"ar": "نسخ التنسيق", "en": "Format Painter"},
    "font_plus": {"ar": "تكبير", "en": "Grow"},
    "font_minus": {"ar": "تصغير", "en": "Shrink"},
    "bold": {"ar": "عريض", "en": "Bold"},
    "italic": {"ar": "مائل", "en": "Italic"},
    "underline": {"ar": "تسطير", "en": "Underline"},
    "strike": {"ar": "يتوسطه خط", "en": "Strikethrough"},
    "borders": {"ar": "حدود", "en": "Borders"},
    "fill": {"ar": "تعبئة", "en": "Fill"},
    "fill_gradient": {"ar": "تعبئة متدرجة", "en": "Gradient Fill"},
    "autofill": {"ar": "تعبئة تلقائية", "en": "AutoFill"},
    "auto_sum": {"ar": "∑ جمع تلقائي", "en": "∑ AutoSum"},
    "text_color": {"ar": "لون الخط", "en": "Font Color"},
    "align_right": {"ar": "يمين", "en": "Right"},
    "align_center": {"ar": "توسيط", "en": "Center"},
    "align_left": {"ar": "يسار", "en": "Left"},
    "v_top": {"ar": "أعلى", "en": "Top"},
    "v_mid": {"ar": "وسط", "en": "Middle"},
    "v_bot": {"ar": "أسفل", "en": "Bottom"},
    "merge": {"ar": "دمج", "en": "Merge"},
    "wrap": {"ar": "التفاف", "en": "Wrap"},
    "table_styles": {"ar": "أنماط جدول", "en": "Table Styles"},
    "currency": {"ar": "عملة", "en": "Currency"},
    "percent": {"ar": "%", "en": "%"},
    "thousands": {"ar": "آلاف", "en": "Comma"},
    "dec_plus": {"ar": "عشري+", "en": ".00+"},
    "dec_minus": {"ar": "عشري-", "en": ".00-"},
    "clear": {"ar": "مسح", "en": "Clear"},
    "clear_all": {"ar": "مسح الكل (المحتوى + التنسيق)", "en": "Clear All (Content + Format)"},
    "clear_fmt": {"ar": "مسح التنسيق فقط", "en": "Clear Formatting Only"},
    "clear_cnt": {"ar": "مسح المحتوى فقط", "en": "Clear Content Only"},

    # --- تبويب الإدراج ---
    "add_row": {"ar": "+ إدراج صف", "en": "+ Insert Row"},
    "del_row": {"ar": "- حذف صف", "en": "- Delete Row"},
    "add_col": {"ar": "+ إدراج عمود", "en": "+ Insert Col"},
    "del_col": {"ar": "- حذف عمود", "en": "- Delete Col"},
    "today": {"ar": "تاريخ اليوم", "en": "Today Date"},
    "float_img": {"ar": "صورة حرة فوق الجدول", "en": "Floating Picture"},
    "sheet_bg": {"ar": "خلفية الورقة وتعديلها", "en": "Sheet Background"},
    "comment": {"ar": "تعليق / ملاحظة", "en": "Comment / Note"},
    "link": {"ar": "إدراج رابط", "en": "Hyperlink"},
    "dropdown": {"ar": "قائمة منسدلة", "en": "Dropdown List"},
    "insert_table": {"ar": "جدول (Table)", "en": "Table"},
    "rec_pivots": {"ar": "PivotTables موصى بها", "en": "Recommended Pivots"},
    "insert_icons": {"ar": "أيقونات", "en": "Icons"},
    "insert_3d": {"ar": "نماذج 3D", "en": "3D Models"},
    "insert_smartart": {"ar": "SmartArt", "en": "SmartArt"},
    "insert_screenshot": {"ar": "لقطة شاشة", "en": "Screenshot"},
    "addins_btn": {"ar": "الوظائف الإضافية", "en": "Add-ins"},
    "rec_charts": {"ar": "مخططات موصى بها", "en": "Recommended Charts"},
    "pivot_chart": {"ar": "PivotChart", "en": "PivotChart"},
    "map_3d": {"ar": "خريطة 3D", "en": "3D Map"},
    "timeline_btn": {"ar": "مخطط زمني", "en": "Timeline"},
    "header_footer": {"ar": "رأس وتذييل", "en": "Header & Footer"},
    "insert_symbol": {"ar": "رمز Ω", "en": "Symbol Ω"},
    "insert_equation": {"ar": "معادلة π", "en": "Equation π"},

    # --- تبويب رسم (Draw) ---
    "draw_select": {"ar": "تحديد", "en": "Select"},
    "draw_lasso": {"ar": "تحديد حر", "en": "Lasso"},
    "draw_eraser": {"ar": "ممحاة", "en": "Eraser"},
    "draw_pen": {"ar": "قلم", "en": "Pen"},
    "draw_highlighter": {"ar": "تمييز", "en": "Highlighter"},
    "ink_to_shape": {"ar": "حبر إلى شكل", "en": "Ink to Shape"},
    "ink_to_math": {"ar": "حبر إلى معادلة", "en": "Ink to Math"},
    "ink_replay": {"ar": "إعادة العرض", "en": "Ink Replay"},
    "clear_ink": {"ar": "مسح الحبر", "en": "Clear Ink"},
    "hide_ink": {"ar": "إخفاء الحبر", "en": "Hide Ink"},

    # --- الأشكال وخطوط المؤشر والترتيب ---
    "shape_rect": {"ar": "▢ مستطيل", "en": "▢ Rect"},
    "shape_circle": {"ar": "◯ دائرة", "en": "◯ Circle"},
    "shape_arrow": {"ar": "➡ سهم", "en": "➡ Arrow"},
    "shape_textbox": {"ar": "T مربع نص", "en": "T TextBox"},
    "shape_wordart": {"ar": "WordArt", "en": "WordArt"},
    "sparkline_line": {"ar": "📈 خط", "en": "📈 Line"},
    "sparkline_col": {"ar": "📊 عمود", "en": "📊 Column"},
    "sparkline_winloss": {"ar": "⚖️ ربح/خسارة", "en": "⚖️ Win/Loss"},
    "arrange_front": {"ar": "⬆ للأمام", "en": "⬆ Front"},
    "arrange_back": {"ar": "⬇ للخلف", "en": "⬇ Back"},
    "arrange_rotate": {"ar": "↻ تدوير", "en": "↻ Rotate"},
    "arrange_align": {"ar": "📐 توسيط", "en": "📐 Align"},
    "arrange_group": {"ar": "تجميع", "en": "Group"},
    "arrange_ungroup": {"ar": "فك التجميع", "en": "Ungroup"},
    "selection_pane": {"ar": "📋 التحديد", "en": "📋 Pane"},

    # --- تبويب تخطيط الصفحة والجدول ---
    "themes_btn": {"ar": "نسق (Themes)", "en": "Themes"},
    "margins_btn": {"ar": "الهوامش", "en": "Margins"},
    "breaks_btn": {"ar": "فواصل", "en": "Breaks"},
    "print_titles_btn": {"ar": "عناوين الطباعة", "en": "Print Titles"},
    "scale_fit_btn": {"ar": "ملاءمة الطباعة", "en": "Scale to Fit"},
    "print_gridlines": {"ar": "طباعة الشبكة", "en": "Print Grid"},
    "print_headers": {"ar": "طباعة الرؤوس (A,1)", "en": "Print Headers"},
    "rtl_ltr": {"ar": "اتجاه الورقة (RTL/LTR)", "en": "Sheet Direction (RTL/LTR)"},
    "freeze_top": {"ar": "تجميد الصف الأول", "en": "Freeze Top Row"},
    "freeze_first_col": {"ar": "تجميد العمود الأول", "en": "Freeze First Col"},
    "freeze_panes": {"ar": "تجميد الأجزاء", "en": "Freeze Panes"},
    "autofit": {"ar": "احتواء تلقائي", "en": "AutoFit Toggle"},
    "col_width": {"ar": "عرض العمود", "en": "Column Width"},
    "row_height": {"ar": "ارتفاع الصف", "en": "Row Height"},
    "reset_tbl": {"ar": "إعادة الجدول لمكانه", "en": "Reset Table Position"},
    "hide_unhide": {"ar": "إخفاء / إظهار", "en": "Hide / Unhide"},
    "gridlines": {"ar": "خطوط الشبكة", "en": "Gridlines"},
    "headers_vis": {"ar": "العناوين (A,1)", "en": "Headers (A,1)"},
    "tab_color": {"ar": "لون التبويب", "en": "Tab Color"},
    "print_area": {"ar": "منطقة الطباعة", "en": "Print Area"},
    "clear_print_area": {"ar": "مسح منطقة الطباعة", "en": "Clear Print Area"},
    "print_setup": {"ar": "إعداد الطباعة", "en": "Page Setup"},
    "print_preview": {"ar": "معاينة الطباعة", "en": "Print Preview"},
    "fullscreen": {"ar": "ملء الشاشة (F11)", "en": "Fullscreen (F11)"},

    # --- تبويب الصيغ والتدقيق ---
    "fx_library": {"ar": "ƒx مكتبة الدوال", "en": "ƒx Functions"},
    "fx_rename": {"ar": "تخصيص الأسماء (Ctrl+528)", "en": "Rename (Ctrl+528)"},
    "recent_fx": {"ar": "المستخدمة مؤخراً", "en": "Recently Used"},
    "show_formulas": {"ar": "إظهار الصيغ", "en": "Show Formulas"},
    "auto_calc": {"ar": "حساب تلقائي", "en": "Auto Calc"},
    "calc_now": {"ar": "حساب الآن", "en": "Calculate Now"},
    "calc_sheet": {"ar": "حساب الورقة", "en": "Calculate Sheet"},
    "trace_precedents": {"ar": "تتبع السابقات", "en": "Trace Precedents"},
    "trace_dependents": {"ar": "تتبع التوابع", "en": "Trace Dependents"},
    "remove_arrows": {"ar": "إزالة الأسهم", "en": "Remove Arrows"},
    "eval_formula": {"ar": "تقييم الصيغة", "en": "Evaluate Formula"},
    "watch_window": {"ar": "نافذة المراقبة", "en": "Watch Window"},

    # --- تبويب البيانات وماذا-لو ---
    "from_web": {"ar": "من الويب", "en": "From Web"},
    "refresh_all": {"ar": "تحديث الكل", "en": "Refresh All"},
    "connections": {"ar": "الاتصالات", "en": "Connections"},
    "cond_fmt": {"ar": "التنسيق الشرطي", "en": "Conditional Format"},
    "sort_asc": {"ar": "فرز تصاعدي", "en": "Sort A-Z / 0-9"},
    "sort_desc": {"ar": "فرز تنازلي", "en": "Sort Z-A / 9-0"},
    "multi_sort": {"ar": "فرز مخصص", "en": "Custom Sort"},
    "filter": {"ar": "تصفية (فلتر)", "en": "Filter"},
    "adv_filter": {"ar": "تصفية متقدمة", "en": "Advanced Filter"},
    "clear_filter": {"ar": "إلغاء الفلتر", "en": "Clear Filter"},
    "dedup": {"ar": "إزالة التكرارات", "en": "Remove Duplicates"},
    "split_col": {"ar": "تقسيم نص لأعمدة", "en": "Text to Columns"},
    "consolidate": {"ar": "دمج البيانات", "en": "Consolidate"},
    "relationships": {"ar": "علاقات", "en": "Relationships"},
    "find_replace": {"ar": "بحث واستبدال", "en": "Find & Replace"},
    "stats": {"ar": "إحصائيات الورقة", "en": "Sheet Statistics"},
    "protect_sheet": {"ar": "حماية الورقة 🔒", "en": "Protect Sheet 🔒"},
    "protect_workbook": {"ar": "حماية المصنف 🔒", "en": "Protect Workbook 🔒"},
    "flash_fill": {"ar": "⚡ تعبئة سريعة", "en": "⚡ Flash Fill"},
    "data_validation": {"ar": "التحقق من البيانات", "en": "Data Validation"},
    "what_if": {"ar": "تحليل ماذا-لو", "en": "What-If Analysis"},
    "goal_seek": {"ar": "🎯 الاستهداف (Goal Seek)", "en": "🎯 Goal Seek"},
    "scenario_mgr": {"ar": "🎭 مدير السيناريوهات", "en": "🎭 Scenario Manager"},
    "data_table_whatif": {"ar": "جدول البيانات", "en": "Data Table"},
    "forecast_sheet": {"ar": "ورقة التنبؤ", "en": "Forecast Sheet"},
    "group_rows": {"ar": "تجميع", "en": "Group"},
    "fold_rows": {"ar": "طي/فتح", "en": "Fold/Unfold"},
    "ungroup_rows": {"ar": "فك التجميع", "en": "Ungroup"},
    "subtotal": {"ar": "إجمالي فرعي", "en": "Subtotal"},
    "slicer": {"ar": "مقسم العرض", "en": "Slicer"},

    # --- تبويبا مراجعة وعرض والماكرو ---
    "prev_comment": {"ar": "السابق", "en": "Previous"},
    "next_comment": {"ar": "التالي", "en": "Next"},
    "show_all_comments": {"ar": "كل التعليقات", "en": "Show Comments"},
    "del_comment": {"ar": "حذف تعليق", "en": "Delete Note"},
    "spell_check": {"ar": "تدقيق إملائي", "en": "Spelling"},
    "thesaurus": {"ar": "قاموس المرادفات", "en": "Thesaurus"},
    "accessibility": {"ar": "إمكانية الوصول", "en": "Accessibility"},
    "smart_lookup": {"ar": "بحث ذكي", "en": "Smart Lookup"},
    "translate_btn": {"ar": "ترجمة", "en": "Translate"},
    "allow_edit_ranges": {"ar": "نطاقات التحرير", "en": "Allow Edit Ranges"},
    "split_window": {"ar": "تقسيم النافذة", "en": "Split"},
    "ruler_chk": {"ar": "المسطرة", "en": "Ruler"},
    "zoom_to_sel": {"ar": "تكبير للتحديد", "en": "Zoom to Selection"},
    "new_window": {"ar": "نافذة جديدة", "en": "New Window"},
    "arrange_windows": {"ar": "ترتيب الكل", "en": "Arrange All"},
    "hide_window": {"ar": "إخفاء", "en": "Hide"},
    "unhide_window": {"ar": "إظهار", "en": "Unhide"},
    "side_by_side": {"ar": "جنباً إلى جنب", "en": "Side by Side"},
    "record_macro": {"ar": "تسجيل ماكرو", "en": "Record Macro"},
    "stop_macro": {"ar": "⏹ إيقاف التسجيل", "en": "⏹ Stop Recording"},
    "view_macros": {"ar": "وحدات الماكرو", "en": "View Macros"},
    "view_normal": {"ar": "عادي", "en": "Normal"},
    "view_page_layout": {"ar": "تخطيط الصفحة", "en": "Page Layout"},
    "view_page_break": {"ar": "معاينة فواصل الصفحات", "en": "Page Break Preview"},

    # --- الأدوات الذكية للخلية والشبكة ---
    "scratchpad_ph": {"ar": "=±/ مسودة سريعة...", "en": "=±/ Scratchpad..."},
    "flow_down": {"ar": "↵ أسفل", "en": "↵ Down"},
    "flow_left": {"ar": "← يسار", "en": "← Left"},
    "flow_right": {"ar": "→ يمين", "en": "→ Right"},
    "snippets_btn": {"ar": "⚡ قوالب", "en": "⚡ Snippets"},
    "cell_trash_btn": {"ar": "🗑️ السلة", "en": "🗑️ Trash"},
    "audio_feedback_btn": {"ar": "🔊 صوت", "en": "🔊 Audio"},
    "minimap_btn": {"ar": "🗺️ خريطة", "en": "🗺️ MiniMap"},
    "pins_btn": {"ar": "📌 دبابيس", "en": "📌 Pins"},
    "accordion_btn": {"ar": "⊞ طي أعمدة", "en": "⊞ Accordion"},
    "formula_lock_btn": {"ar": "fx🔒 قفل الصيغ", "en": "fx🔒 Lock Fx"},
    "live_unit": {"ar": "⇄ وحدة حية", "en": "⇄ Unit"},
    "twin_radar": {"ar": "◎ رادار توأم", "en": "◎ Radar"},
    "cell_stepper": {"ar": "± تدرج", "en": "± Stepper"},
    "focus_tunnel": {"ar": "نفق التركيز", "en": "Focus"},
    "cell_stamp": {"ar": "🕒 البصمة", "en": "🕒 Stamp"},

    # --- التقارير والرسوم والبيانات الضخمة والإنتاجية والذكاء ---
    "export_docs": {"ar": "📤 تقارير ومستندات", "en": "📤 Export & Docs"},
    "export_word": {"ar": "📄 تصدير إلى Word (.docx)", "en": "📄 Export to Word (.docx)"},
    "export_pdf": {"ar": "📕 تصدير PDF احترافي", "en": "📕 Export Professional PDF"},
    "export_html": {"ar": "🌐 تقرير HTML تنفيذي", "en": "🌐 Executive HTML Report"},
    "export_png": {"ar": "🖼️ حفظ الجدول كصورة PNG", "en": "🖼️ Save Sheet as PNG"},
    "smart_paste": {"ar": "📋 لصق ذكي", "en": "📋 Smart Paste"},
    "sheet_diff": {"ar": "🔍 مقارنة أوراق", "en": "🔍 Sheet Diff"},
    "smart_chart": {"ar": "📊 رسم بياني", "en": "📊 Smart Chart"},
    "pivot_table": {"ar": "⚡ جدول محوري", "en": "⚡ Pivot Table"},
    "instant_clean": {"ar": "🧹 تنظيف فوري", "en": "🧹 Instant Clean"},
    "data_health": {"ar": "🩺 مدقق البيانات", "en": "🩺 Data Health"},
    "big_data_sql": {"ar": "🗄️ بيانات ضخمة", "en": "🗄️ Big Data SQL"},
    "templates_btn": {"ar": "📋 قوالب جاهزة", "en": "📋 Templates"},
    "named_range_btn": {"ar": "🏷️ نطاق مسمى", "en": "🏷️ Named Range"},
    "kpi_bar_btn": {"ar": "📈 شريط المؤشرات", "en": "📈 KPI Bar"},
    "ai_assistant": {"ar": "المساعد الذكي", "en": "AI Assistant"},

    # --- شريط الصيغ والأوراق ---
    "formulas_empty_note": {
        "ar": "مساحة الصيغ والدوال المخصصة (formulas_engine.py).",
        "en": "Formulas & Custom Functions Space (formulas_engine.py).",
    },
    "formula_placeholder": {"ar": "محتوى الخلية المحددة...", "en": "Selected cell content..."},
    "apply": {"ar": "تطبيق ✓", "en": "Apply ✓"},
    "add_sheet": {"ar": "+ ورقة", "en": "+ Sheet"},
    "sheet_prefix": {"ar": "ورقة", "en": "Sheet"},
    "sheet_nav_first": {"ar": "الورقة الأولى", "en": "First Sheet"},
    "sheet_nav_prev": {"ar": "الورقة السابقة", "en": "Previous Sheet"},
    "sheet_nav_next": {"ar": "الورقة التالية", "en": "Next Sheet"},
    "sheet_nav_last": {"ar": "الورقة الأخيرة", "en": "Last Sheet"},
    "rename_sheet": {"ar": "إعادة تسمية الورقة", "en": "Rename Sheet"},
    "dup_sheet": {"ar": "تكرار الورقة", "en": "Duplicate Sheet"},
    "del_sheet": {"ar": "حذف الورقة", "en": "Delete Sheet"},

    # --- تحريك الجدول + تعديل الخلفية المباشر ---
    "tbl_move_hint": {
        "ar": "✋ وضع تحريك الجدول: اسحب الجدول بالماوس (أو كبّر من الزاوية)، ثم اضغط Enter للتثبيت",
        "en": "✋ Move Table Mode: Drag table with mouse, then press Enter to lock",
    },
    "tbl_move_lock": {"ar": "تثبيت (Enter) ✓", "en": "Lock (Enter) ✓"},
    "tbl_move_reset": {"ar": "إعادة للوضع الكامل", "en": "Reset Full Size"},
    "bg_edit_hint": {
        "ar": "🖼️ حرّك الخلفية، كبّر/صغّر من الدوائر، أو دوّر من الدائرة العليا (↻)",
        "en": "🖼️ Move, resize with circles, or rotate with top circle (↻)",
    },
    "bg_edit_pin": {"ar": "تثبيت كخلفية (Enter) ✓", "en": "Set as Background (Enter) ✓"},
    "bg_edit_remove": {"ar": "إزالة الخلفية", "en": "Remove Background"},
    "bg_opacity_lbl": {"ar": "الشفافية:", "en": "Opacity:"},

    # --- نافذة الإعدادات ---
    "settings_title": {"ar": "إعدادات التطبيق — الشاشة واللغة", "en": "App Settings — Display & Language"},
    "settings_header": {"ar": "⚙️ الإعدادات العامة", "en": "⚙️ General Settings"},
    "sec_display": {"ar": "🖥️ الشاشة — تبديل الأجواء الليلية والنهارية", "en": "🖥️ Display — Day & Night Theme"},
    "theme_night": {"ar": "🌙 الأجواء الليلية (الزمرد الداكن)", "en": "🌙 Night Atmosphere (Dark Emerald)"},
    "theme_day": {"ar": "☀️ الأجواء النهارية (أسلوب Excel الصافي)", "en": "☀️ Day Atmosphere (Clear Excel Style)"},
    "sec_lang": {"ar": "🌐 اللغة / Language", "en": "🌐 Language / اللغة"},
    "lang_ar": {"ar": "العربية (Arabic - RTL)", "en": "العربية (Arabic - RTL)"},
    "lang_en": {"ar": "English (الإنجليزية - LTR)", "en": "English (LTR)"},
    "sec_sheet": {"ar": "📄 خيارات ورقة العمل", "en": "📄 Worksheet Options"},
    "default_font_sz": {"ar": "حجم الخط الافتراضي للخلايا:", "en": "Default Cell Font Size:"},
    "show_grid_open": {"ar": "إظهار خطوط شبكة الجدول عند الفتح", "en": "Show gridlines on open"},
    "btn_save_apply": {"ar": "حفظ وتطبيق الإعدادات", "en": "Save & Apply Settings"},
}


def _normalize_lang(lang: str | None) -> str:
    """توحيد رمز اللغة (مثل EN أو en-US إلى en)."""
    if not isinstance(lang, str):
        return "ar"
    cleaned = lang.strip().lower()
    if not cleaned:
        return "ar"
    base = cleaned.replace("_", "-").split("-", 1)[0]
    return base or "ar"


def tr(key: str, lang: str = "ar", **kwargs: object) -> str:
    """إرجاع النص المترجم حسب اللغة المختارة ('ar' أو 'en')."""
    if not isinstance(key, str):
        return "" if key is None else str(key)
    entry = TRANSLATIONS.get(key)
    if not entry:
        return key
    norm_lang = _normalize_lang(lang)
    text = entry.get(norm_lang)
    if text is None:
        text = entry.get("ar")
    if text is None:
        text = entry.get("en", key)
    if kwargs:
        try:
            return text.format(**kwargs)
        except Exception:
            return text
    return text


def is_rtl(lang: str = "ar") -> bool:
    """تحديد اتجاه الواجهة: True للغات التي تُكتب من اليمين لليسار (مثل العربية)."""
    return _normalize_lang(lang) in RTL_LANGUAGES