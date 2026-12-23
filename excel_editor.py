"""
excel_editor.py
المحرر الرئيسي بواجهة Excel القياسية الاحترافية (RTL/LTR):
- شريط العنوان الأخضر (#107C41) مع الحفظ السريع، التراجع/الإعادة، والبحث الشامل للأوامر (Alt+Q).
- شريط التبويبات الـ 10 بمجموعات مفصولة وتسميات سفلية + حالات معطلة ديناميكياً.
- شريط الصيغ (مربع الاسم، إلغاء ✕، إدخال ✓، fx، وحقل الصيغة).
- شبكة الخلايا + شريط أوراق العمل مع أزرار التنقل (|< < > >|) + شريط الحالة (طرق العرض والزوم).
"""

import os
import re

from PySide6.QtCore import QPoint, QRect, QSize, QTimer, Qt, QUrl
from PySide6.QtGui import QColor, QDesktopServices, QFont
from PySide6.QtWidgets import (
    QApplication,
    QButtonGroup,
    QCheckBox,
    QFileDialog,
    QFrame,
    QHBoxLayout,
    QInputDialog,
    QLabel,
    QLineEdit,
    QMainWindow,
    QMenu,
    QMessageBox,
    QPushButton,
    QScrollArea,
    QSlider,
    QSplitter,
    QStatusBar,
    QTabWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
    QWidgetAction,
)

from excel_editor_actions import ExcelActionsMixin
from excel_features import (
    ROLE_COMMENT,
    ROLE_DROPDOWN,
    ROLE_FORMULA,
    ROLE_NUMBER_FORMAT,
    ROLE_HYPERLINK,
    LivePreviewComboBox,
    get_available_fonts,
    open_movable_color_dialog,
)
from excel_sheet_widget import SheetTableWidget
from formulas_dialogs import CustomFunctionsDialog, FormulaPickerDialog
from formulas_engine import col_index_to_letter, get_active_function_names
from i18n import is_rtl, tr
from sidebar_dock import SidebarOverlayPanel
from theme_icons import (
    SettingsDialog,
    build_editor_stylesheet,
    get_active_office_theme,
    get_excel_table_stylesheet,
    get_icon,
    load_app_settings,
    save_custom_icon_mapping,
)


class ExcelWorkbookWindow(ExcelActionsMixin, QMainWindow):
    def __init__(self, parent: QWidget | None = None, open_on_start: bool = False, home_window: QWidget | None = None):
        super().__init__(parent)
        self.home_window = home_window
        self.settings = load_app_settings()
        self.lang = self.settings.get("language", "ar")
        self.theme = self.settings.get("theme", "pearl_day")

        self.current_file_path: str | None = None
        self.is_modified = False
        self._updating = False
        self._last_cell_text = ""
        self.print_landscape = False
        self.print_paper_a4 = True
        self.copied_format: dict | None = None

        self._i18n_items: list[tuple[QWidget, str, str]] = []
        self._icon_buttons: list[QPushButton] = []
        self._title_buttons: list[QPushButton] = []
        self._command_registry: list[tuple[str, object]] = []
        self._recent_formulas: list[str] = ["SUM", "AVERAGE", "IF", "XLOOKUP"]
        self._active_color_popup = None
        self._font_preview_snap = None
        self._color_preview_snap = None

        self._table_move_mode = False
        self._table_custom_pos = False
        self._moving_table = False
        self._resizing_table = False
        self._move_start_global = QPoint()
        self._move_start_geo = QRect()
        self._ctrl_seq_buf = ""

        self._bg_overlay = None
        self._bg_bar = None
        self._cross_visiting: set[tuple[int, int, int]] = set()

        self.setWindowTitle(tr("app_title", self.lang))
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft if is_rtl(self.lang) else Qt.LayoutDirection.LeftToRight)
        self.resize(1380, 820)

        self._apply_theme(self.theme)
        self._build_layout()
        self._setup_shortcuts()
        self._register_default_commands()
        self._refresh_contextual_states()

        app_inst = QApplication.instance()
        if app_inst is not None:
            app_inst.installEventFilter(self)

        if open_on_start:
            QTimer.singleShot(120, self.open_file)

    def _reg_i18n(self, widget, key: str, shortcut: str = ""):
        self._i18n_items.append((widget, key, shortcut))
        return widget

    def _build_layout(self) -> None:
        root = QWidget(self)
        root.setObjectName("WorkspaceRoot")
        self.setCentralWidget(root)

        outer_h = QHBoxLayout(root)
        outer_h.setContentsMargins(0, 0, 0, 0)
        outer_h.setSpacing(0)

        self.right_dock = SidebarOverlayPanel(self.theme, self.lang, self)
        self.right_dock.action_triggered.connect(self._handle_sidebar_action)
        self.right_dock.collapse_requested.connect(lambda: self._toggle_sidebar(False))
        self.right_dock.hide()
        outer_h.addWidget(self.right_dock)

        self.main_splitter = QSplitter(Qt.Orientation.Horizontal, root)
        self.main_splitter.setChildrenCollapsible(False)
        outer_h.addWidget(self.main_splitter, 1)

        main_panel = QWidget(self.main_splitter)
        main_v = QVBoxLayout(main_panel)
        main_v.setContentsMargins(0, 0, 0, 0)
        main_v.setSpacing(0)

        main_v.addWidget(self._create_excel_title_bar())
        main_v.addWidget(self._create_top_command_bar())
        main_v.addWidget(self._create_formula_bar())
        self._create_status_bar()

        self.sheet_workspace = QWidget(main_panel)
        self.sheet_card = self._create_sheets_card(self.sheet_workspace)
        self._create_floating_mode_bars()
        main_v.addWidget(self.sheet_workspace, 1)

        self.main_splitter.addWidget(main_panel)

    def _make_title_btn(self, icon_name: str, tip: str, cb, text: str = "", checkable: bool = False) -> QPushButton:
        b = QPushButton(text, self)
        b.setProperty("class", "TitleBarBtn")
        b.setCheckable(checkable)
        b._icon_name = icon_name
        if icon_name:
            b.setIcon(get_icon(icon_name, color_override="#FFFFFF"))
            b.setIconSize(QSize(15, 15))
        b.setToolTip(tip)
        b.clicked.connect(cb)
        self._title_buttons.append(b)
        return b

    def _create_excel_title_bar(self) -> QFrame:
        ar = (self.lang == "ar")
        bar = QFrame(self)
        bar.setObjectName("ExcelTitleBar")
        bar.setFixedHeight(36)
        h = QHBoxLayout(bar)
        h.setContentsMargins(10, 3, 10, 3)
        h.setSpacing(6)

        self.btn_toggle_sidebar = self._make_title_btn("sidebar", "إظهار/إخفاء الشريط الجانبي" if ar else "Toggle Sidebar", self._toggle_sidebar, checkable=True)
        self.btn_title_save = self._make_title_btn("save", "حفظ (Ctrl+S)" if ar else "Save (Ctrl+S)", self.save_file)
        self.btn_title_undo = self._make_title_btn("undo", "تراجع (Ctrl+Z)" if ar else "Undo (Ctrl+Z)", self.undo)
        self.btn_title_redo = self._make_title_btn("redo", "إعادة (Ctrl+Y)" if ar else "Redo (Ctrl+Y)", self.redo)

        self.title_doc_badge = QLabel("المصنف 1" if ar else "Workbook 1", bar)
        self.title_doc_badge.setObjectName("TitleDocBadge")

        self.global_search_box = QLineEdit(bar)
        self.global_search_box.setObjectName("GlobalSearchBox")
        self.global_search_box.setMaximumWidth(340)
        self.global_search_box.setPlaceholderText(tr("global_search_ph", self.lang))
        self.global_search_box.returnPressed.connect(self._run_global_search)

        self.title_user_badge = QLabel(tr("user_badge", self.lang), bar)
        self.title_user_badge.setObjectName("TitleUserBadge")
        self.btn_title_share = self._make_title_btn("share", "مشاركة / تصدير" if ar else "Share / Export", self.print_or_pdf, text=tr("share_btn", self.lang))

        h.addWidget(self.btn_toggle_sidebar)
        h.addWidget(self.btn_title_save)
        h.addWidget(self.btn_title_undo)
        h.addWidget(self.btn_title_redo)
        h.addSpacing(8)
        h.addWidget(self.title_doc_badge)
        h.addStretch()
        h.addWidget(self.global_search_box, 1)
        h.addStretch()
        h.addWidget(self.title_user_badge)
        h.addWidget(self.btn_title_share)
        self._title_bar_layout = h
        return bar

    def _register_default_commands(self) -> None:
        self._command_registry = [
            ("حفظ ملف save", self.save_file),
            ("فتح ملف open", self.open_file),
            ("مصنف جديد new", self.new_workbook),
            ("تراجع undo", self.undo),
            ("إعادة redo", self.redo),
            ("جمع تلقائي sum autosum", self.auto_sum_selection),
            ("مكتبة الدوال functions fx", self.open_formula_picker),
            ("تخصيص الدوال rename functions", self.open_custom_functions_dialog),
            ("لقطة شاشة screenshot", self.insert_screen_capture),
            ("الوظائف الاضافية addins", self.open_addins_manager),
            ("نسق الوان themes", self.open_themes_menu),
            ("الهوامش margins", self.open_margins_menu),
            ("فواصل الصفحات breaks", self.open_breaks_menu),
            ("طباعة العناوين print titles", self.configure_print_titles),
            ("ملاءمة الطباعة scale to fit", self.open_scale_to_fit_menu),
            ("تجميد الصف freeze top", self.toggle_freeze_top_row),
            ("تجميد العمود freeze col", self.toggle_freeze_first_col),
            ("تنسيق شرطي conditional", self.open_conditional_formatting),
            ("أنماط جدول table style", self.open_table_styles_gallery),
            ("حدود borders", self.open_borders_dialog),
            ("بحث واستبدال find replace", self.open_find_replace),
            ("فرز تصاعدي sort asc", lambda: self.sort_column(True)),
            ("فرز تنازلي sort desc", lambda: self.sort_column(False)),
            ("إزالة التكرارات duplicates", self.remove_duplicates_in_col),
            ("حماية الورقة protect", self.toggle_protect_sheet),
            ("طباعة print pdf", self.print_or_pdf),
            ("إعدادات settings theme", self.open_settings),
        ]

    def _run_global_search(self) -> None:
        q = self.global_search_box.text().strip().lower()
        if not q:
            return
        for keys, fn in self._command_registry:
            if q in keys.lower():
                self.global_search_box.clear()
                fn()
                return
        QMessageBox.information(self, "بحث الأوامر", f"لم يتم العثور على أمر يطابق: {q}" if self.lang == "ar" else f"No command matching: {q}")

    def _toggle_sidebar(self, visible: bool) -> None:
        self.right_dock.setVisible(visible)
        if hasattr(self, "btn_toggle_sidebar"):
            self.btn_toggle_sidebar.blockSignals(True)
            self.btn_toggle_sidebar.setChecked(visible)
            self.btn_toggle_sidebar.blockSignals(False)

    def _toggle_ribbon_collapsed(self, collapsed: bool) -> None:
        if hasattr(self, "ribbon_scroll"):
            self.ribbon_scroll.setVisible(not collapsed)
        if hasattr(self, "btn_collapse_ribbon"):
            icon_n = "chevron_down" if collapsed else "chevron_up"
            self.btn_collapse_ribbon._icon_name = icon_n
            self.btn_collapse_ribbon.setIcon(get_icon(icon_n))

    def _create_floating_mode_bars(self) -> None:
        self.move_bar = QFrame(self.sheet_workspace)
        self.move_bar.setStyleSheet(
            "QFrame { background-color: rgba(15,23,42,235); border: 1.5px solid #00E5FF; border-radius: 8px; }"
            "QLabel { color: #F8FAFC; font-weight: bold; font-size: 11px; border: none; }"
            "QPushButton { background-color: #107C41; color: white; border-radius: 5px; padding: 4px 10px; font-weight: bold; }"
        )
        mh = QHBoxLayout(self.move_bar)
        mh.setContentsMargins(8, 4, 8, 4)
        self.lbl_move_hint = self._reg_i18n(QLabel(tr("tbl_move_hint", self.lang), self.move_bar), "tbl_move_hint")
        b_lock = self._reg_i18n(QPushButton(tr("tbl_move_lock", self.lang), self.move_bar), "tbl_move_lock")
        b_lock.clicked.connect(lambda: self._set_table_move_mode(False))
        b_rst = self._reg_i18n(QPushButton(tr("tbl_move_reset", self.lang), self.move_bar), "tbl_move_reset")
        b_rst.clicked.connect(self.reset_table_card_position)
        mh.addWidget(self.lbl_move_hint)
        mh.addWidget(b_lock)
        mh.addWidget(b_rst)
        self.move_bar.adjustSize()
        self.move_bar.move(12, 8)
        self.move_bar.hide()

        self._bg_bar = QFrame(self.sheet_workspace)
        self._bg_bar.setStyleSheet(
            "QFrame { background-color: rgba(15,23,42,235); border: 1.5px solid #E5C158; border-radius: 8px; }"
            "QLabel { color: #FEF3C7; font-weight: bold; font-size: 11px; border: none; }"
            "QPushButton { background-color: #107C41; color: white; border-radius: 5px; padding: 4px 10px; font-weight: bold; }"
        )
        bh = QHBoxLayout(self._bg_bar)
        bh.setContentsMargins(8, 4, 8, 4)
        self.lbl_bg_hint = self._reg_i18n(QLabel(tr("bg_edit_hint", self.lang), self._bg_bar), "bg_edit_hint")
        self.lbl_bg_op = self._reg_i18n(QLabel(tr("bg_opacity_lbl", self.lang), self._bg_bar), "bg_opacity_lbl")
        self.sl_bg_op = QSlider(Qt.Orientation.Horizontal, self._bg_bar)
        self.sl_bg_op.setRange(5, 100)
        self.sl_bg_op.setValue(28)
        self.sl_bg_op.setFixedWidth(95)
        self.sl_bg_op.valueChanged.connect(self._on_bg_slider_changed)

        b_pin = self._reg_i18n(QPushButton(tr("bg_edit_pin", self.lang), self._bg_bar), "bg_edit_pin")
        b_pin.clicked.connect(self._commit_bg_overlay)
        b_rem = self._reg_i18n(QPushButton(tr("bg_edit_remove", self.lang), self._bg_bar), "bg_edit_remove")
        b_rem.setStyleSheet("background-color: #991B1B; color: white; border-radius: 5px; padding: 4px 10px; font-weight: bold;")
        b_rem.clicked.connect(self._remove_bg_overlay)

        bh.addWidget(self.lbl_bg_hint)
        bh.addWidget(self.lbl_bg_op)
        bh.addWidget(self.sl_bg_op)
        bh.addWidget(b_pin)
        bh.addWidget(b_rem)
        self._bg_bar.adjustSize()
        self._bg_bar.move(12, 8)
        self._bg_bar.hide()

    def _handle_sidebar_action(self, action_id: str) -> None:
        actions = {
            "new_workbook": self.new_workbook,
            "open": self.open_file,
            "save": self.save_file,
            "save_as": lambda: self.save_file(force_dialog=True),
            "print": self.print_or_pdf,
            "settings": self.open_settings,
            "account": lambda: QMessageBox.information(self, tr("sb_account", self.lang), "قسم الحساب جاهز للربط."),
        }
        fn = actions.get(action_id)
        if fn:
            fn()

    def _make_btn(self, key: str, icon_name: str, callback, shortcut: str = "", custom_key: str | None = None, checkable: bool = False, icon_only: bool = False) -> QPushButton:
        text = "" if icon_only else tr(key, self.lang)
        btn = QPushButton(text, self)
        btn.setProperty("class", "RibbonBtn")
        btn.setCheckable(checkable)
        ckey = custom_key or icon_name or key
        btn._icon_name = icon_name
        btn._custom_key = ckey
        btn._icon_only = icon_only
        btn.setIcon(get_icon(icon_name, custom_key=ckey))
        btn.setIconSize(QSize(16, 16))
        btn.setToolTip(tr(key, self.lang) + (f" ({shortcut})" if shortcut else ""))
        btn.clicked.connect(callback)
        btn.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        btn.customContextMenuRequested.connect(lambda pos, b=btn: self._ribbon_btn_icon_menu(b, pos))
        self._icon_buttons.append(btn)
        self._i18n_items.append((btn, key, shortcut))
        return btn

    def _make_raw_btn(self, label: str, icon_name: str, callback, tip: str = "", checkable: bool = False) -> QPushButton:
        btn = QPushButton(label, self)
        btn.setProperty("class", "RibbonBtn")
        btn.setCheckable(checkable)
        btn._icon_name = icon_name
        btn._custom_key = icon_name
        btn.setIcon(get_icon(icon_name))
        btn.setIconSize(QSize(16, 16))
        if tip:
            btn.setToolTip(tip)
        btn.clicked.connect(callback)
        self._icon_buttons.append(btn)
        return btn

    def _refresh_all_icons(self) -> None:
        for btn in self._icon_buttons:
            iname = getattr(btn, "_icon_name", "")
            ckey = getattr(btn, "_custom_key", None)
            if iname:
                btn.setIcon(get_icon(iname, custom_key=ckey))
        for tb in self._title_buttons:
            iname = getattr(tb, "_icon_name", "")
            if iname:
                tb.setIcon(get_icon(iname, color_override="#FFFFFF"))
        if hasattr(self, "btn_file_menu"):
            self.btn_file_menu.setIcon(get_icon("file_menu", color_override="#FFFFFF"))
        if hasattr(self, "btn_collapse_ribbon"):
            self.btn_collapse_ribbon.setIcon(get_icon(getattr(self.btn_collapse_ribbon, "_icon_name", "chevron_up")))

    def _ribbon_btn_icon_menu(self, btn: QPushButton, pos) -> None:
        menu = QMenu(self)
        act_set = menu.addAction("تغيير أيقونة هذا الزر بصورة..." if self.lang == "ar" else "Change Button Icon...")
        act_rst = menu.addAction("استعادة الأيقونة الافتراضية" if self.lang == "ar" else "Restore Default Icon")
        chosen = menu.exec(btn.mapToGlobal(pos))
        if chosen == act_set:
            path, _ = QFileDialog.getOpenFileName(self, "اختر صورة للأيقونة", "", "Images (*.png *.jpg *.jpeg *.svg *.ico)")
            if path:
                save_custom_icon_mapping(btn._custom_key, path)
                btn.setIcon(get_icon(btn._icon_name, custom_key=btn._custom_key))
        elif chosen == act_rst:
            save_custom_icon_mapping(btn._custom_key, None)
            btn.setIcon(get_icon(btn._icon_name))

    def _wrap_group(self, widgets: list[QWidget], title: str = "", row2_widgets: list[QWidget] | None = None) -> QWidget:
        holder = QWidget(self)
        outer = QHBoxLayout(holder)
        outer.setContentsMargins(0, 0, 0, 0)
        outer.setSpacing(2)

        box = QFrame(holder)
        box.setObjectName("RibbonGroupBox")
        bv = QVBoxLayout(box)
        bv.setContentsMargins(4, 2, 4, 1)
        bv.setSpacing(2)

        r1 = QHBoxLayout()
        r1.setSpacing(2)
        for w in widgets:
            r1.addWidget(w)
        bv.addLayout(r1)

        if row2_widgets:
            r2 = QHBoxLayout()
            r2.setSpacing(2)
            for w in row2_widgets:
                r2.addWidget(w)
            bv.addLayout(r2)

        if title:
            lbl = QLabel(title, box)
            lbl.setProperty("class", "RibbonGroupLabel")
            lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
            bv.addWidget(lbl)

        div = QFrame(holder)
        div.setObjectName("RibbonGroupDivider")
        div.setFrameShape(QFrame.Shape.VLine)

        outer.addWidget(box)
        outer.addWidget(div)
        return holder

    def _make_ribbon_page_shell(self) -> tuple[QWidget, QHBoxLayout, QHBoxLayout]:
        w = QWidget(self)
        v = QVBoxLayout(w)
        v.setContentsMargins(4, 2, 4, 2)
        v.setSpacing(2)
        r1 = QHBoxLayout()
        r1.setSpacing(4)
        r2 = QHBoxLayout()
        r2.setSpacing(4)
        v.addLayout(r1)
        v.addLayout(r2)
        return w, r1, r2

    def _create_top_command_bar(self) -> QFrame:
        container = QFrame(self)
        container.setObjectName("TopBlendedBar")
        v = QVBoxLayout(container)
        v.setContentsMargins(6, 2, 6, 2)
        v.setSpacing(0)

        tab_row = QHBoxLayout()
        tab_row.setSpacing(3)

        self.btn_file_menu = QPushButton(tr("tab_file", self.lang), container)
        self.btn_file_menu.setObjectName("FileTabBtn")
        self.btn_file_menu.setIcon(get_icon("file_menu", color_override="#FFFFFF"))
        self.btn_file_menu.setIconSize(QSize(14, 14))
        self.btn_file_menu.clicked.connect(self.open_file_tab_menu)
        self._reg_i18n(self.btn_file_menu, "tab_file")
        tab_row.addWidget(self.btn_file_menu)

        tabs_spec = [
            (0, "tab_home"),
            (1, "tab_insert"),
            (5, "tab_draw"),
            (2, "tab_layout"),
            (4, "tab_formulas"),
            (3, "tab_data"),
            (6, "tab_review"),
            (7, "tab_view"),
            (8, "tab_help"),
        ]
        self.tab_buttons: list[QPushButton] = []
        for page_idx, tkey in tabs_spec:
            b = QPushButton(tr(tkey, self.lang), container)
            b.setProperty("class", "TabPill")
            b.setProperty("page_idx", page_idx)
            b.setProperty("active", "true" if page_idx == 0 else "false")
            b.clicked.connect(lambda _c=False, i=page_idx: self._switch_ribbon_tab(i))
            self._reg_i18n(b, tkey)
            self.tab_buttons.append(b)
            tab_row.addWidget(b)
        tab_row.addStretch()

        self.btn_collapse_ribbon = QPushButton("", container)
        self.btn_collapse_ribbon.setProperty("class", "RibbonBtn")
        self.btn_collapse_ribbon.setCheckable(True)
        self.btn_collapse_ribbon.setFixedSize(26, 24)
        self.btn_collapse_ribbon._icon_name = "chevron_up"
        self.btn_collapse_ribbon.setIcon(get_icon("chevron_up"))
        self.btn_collapse_ribbon.setIconSize(QSize(13, 13))
        self.btn_collapse_ribbon.clicked.connect(self._toggle_ribbon_collapsed)
        tab_row.addWidget(self.btn_collapse_ribbon)

        self.file_name_badge = QLabel(tr("unsaved_book", self.lang), container)
        self.file_name_badge.setObjectName("FileNameBadge")
        self.file_name_badge.hide()
        tab_row.addWidget(self.file_name_badge)
        v.addLayout(tab_row)

        self.ribbon_scroll = QScrollArea(container)
        self.ribbon_scroll.setObjectName("RibbonScrollArea")
        self.ribbon_scroll.setWidgetResizable(True)
        self.ribbon_scroll.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.ribbon_scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAsNeeded)
        self.ribbon_scroll.setFixedHeight(92)

        scroll_content = QWidget(self.ribbon_scroll)
        scroll_content.setObjectName("RibbonScrollContent")
        sc_v = QVBoxLayout(scroll_content)
        sc_v.setContentsMargins(0, 0, 0, 0)
        sc_v.setSpacing(0)

        self.ribbon_pages: list[QWidget] = [
            self._build_tab_home(),        # 0
            self._build_tab_insert(),      # 1
            self._build_tab_page_layout(), # 2
            self._build_tab_data_review(), # 3
            self._build_tab_formulas(),    # 4
            self._build_tab_draw(),        # 5
            self._build_tab_review(),      # 6
            self._build_tab_view(),        # 7
            self._build_tab_help(),        # 8
        ]
        for idx, page in enumerate(self.ribbon_pages):
            page.setVisible(idx == 0)
            sc_v.addWidget(page)

        self.ribbon_scroll.setWidget(scroll_content)
        v.addWidget(self.ribbon_scroll)
        return container

    def open_file_tab_menu(self) -> None:
        menu = QMenu(self)
        a_home = menu.addAction(get_icon("home"), tr("file_return_home", self.lang)) if self.home_window is not None else None
        if a_home:
            menu.addSeparator()
        a_new = menu.addAction(get_icon("new_file"), tr("file_new", self.lang))
        a_open = menu.addAction(get_icon("open"), tr("file_open", self.lang))
        a_open_fast = menu.addAction(get_icon("open"), ("⚡ فتح سريع (قيم فقط)" if self.lang == "ar" else "⚡ Fast Open (values only)"))
        a_save = menu.addAction(get_icon("save"), tr("file_save", self.lang))
        a_save_as = menu.addAction(get_icon("save_as"), tr("file_save_as", self.lang))
        menu.addSeparator()
        a_print = menu.addAction(get_icon("print"), tr("file_print", self.lang))
        a_prev = menu.addAction(get_icon("preview"), tr("file_preview", self.lang))
        menu.addSeparator()
        a_opt = menu.addAction(get_icon("settings"), tr("file_options", self.lang))
        a_close = menu.addAction(get_icon("clear"), tr("file_close", self.lang))

        chosen = menu.exec(self.btn_file_menu.mapToGlobal(QPoint(0, self.btn_file_menu.height() + 4)))
        if chosen == a_home and a_home is not None: self.return_to_home_screen()
        elif chosen == a_new: self.new_workbook()
        elif chosen == a_open: self.open_file()
        elif chosen == a_open_fast: self.open_file_fast()
        elif chosen == a_save: self.save_file()
        elif chosen == a_save_as: self.save_file(force_dialog=True)
        elif chosen == a_print: self.print_or_pdf()
        elif chosen == a_prev: self.print_preview()
        elif chosen == a_opt: self.open_settings()
        elif chosen == a_close: self.close()

    def return_to_home_screen(self) -> None:
        if self.close() and self.home_window is not None:
            self.home_window.showNormal()
            self.home_window.raise_()
            self.home_window.activateWindow()

    def _switch_ribbon_tab(self, index: int) -> None:
        if hasattr(self, "ribbon_scroll") and not self.ribbon_scroll.isVisible():
            self.btn_collapse_ribbon.setChecked(False)
            self._toggle_ribbon_collapsed(False)
        for btn in self.tab_buttons:
            is_act = (btn.property("page_idx") == index)
            btn.setProperty("active", "true" if is_act else "false")
            btn.style().unpolish(btn)
            btn.style().polish(btn)
        for idx, page in enumerate(self.ribbon_pages):
            page.setVisible(idx == index)

    def _build_tab_home(self) -> QWidget:
        ar = (self.lang == "ar")
        w, r1, r2 = self._make_ribbon_page_shell()

        self.combo_font = LivePreviewComboBox(w, show_font_samples=True)
        self.combo_font.setMinimumWidth(130)
        self.combo_font.addItems(get_available_fonts())
        self.combo_font.popup_opened.connect(self._snapshot_fonts_for_preview)
        self.combo_font.preview_requested.connect(lambda fam: self._apply_font_preview(family=fam))
        self.combo_font.committed.connect(lambda fam: self._commit_font_change(family=fam))
        self.combo_font.cancelled.connect(self._revert_font_preview)

        self.combo_size = LivePreviewComboBox(w)
        self.combo_size.addItems(["8", "9", "10", "11", "12", "14", "16", "18", "20", "22", "24", "26", "28", "32", "36", "40", "48", "56", "72"])
        self.combo_size.setCurrentText(str(self.settings.get("default_font_size", 11)))
        self.combo_size.popup_opened.connect(self._snapshot_fonts_for_preview)
        self.combo_size.preview_requested.connect(lambda sz: self._apply_font_preview(size=int(sz)))
        self.combo_size.committed.connect(lambda sz: self._commit_font_change(size=int(sz)))
        self.combo_size.cancelled.connect(self._revert_font_preview)

        self.btn_undo = self._make_btn("undo", "undo", self.undo, "Ctrl+Z", icon_only=True)
        self.btn_redo = self._make_btn("redo", "redo", self.redo, "Ctrl+Y", icon_only=True)
        self.btn_painter = self._make_btn("format_painter", "painter", self.copy_cell_format, checkable=True)
        self.btn_bold = self._make_btn("bold", "bold", self.toggle_bold, "Ctrl+B", checkable=True, icon_only=True)
        self.btn_italic = self._make_btn("italic", "italic", self.toggle_italic, "Ctrl+I", checkable=True, icon_only=True)
        self.btn_underline = self._make_btn("underline", "underline", self.toggle_underline, "Ctrl+U", checkable=True, icon_only=True)
        self.btn_strike = self._make_btn("strike", "strike", self.toggle_strike, checkable=True, icon_only=True)
        self.btn_fill = self._make_btn("fill", "fill_color", self.open_fill_color_popup)
        self.btn_text_color = self._make_btn("text_color", "text_color", self.open_text_color_popup)
        self.btn_wrap = self._make_btn("wrap", "wrap", self.toggle_wrap_text, checkable=True)

        r1.addWidget(self._wrap_group(
            [self.btn_undo, self.btn_redo, self._make_btn("cut", "cut", self.cut_selection, "Ctrl+X", icon_only=True),
             self._make_btn("copy", "copy", self.copy_selection, "Ctrl+C", icon_only=True),
             self._make_btn("paste", "paste", self.paste_selection, "Ctrl+V"), self.btn_painter],
            "الحافظة" if ar else "Clipboard",
        ))
        r1.addWidget(self._wrap_group(
            [self.combo_font, self.combo_size,
             self._make_btn("font_plus", "font_plus", lambda: self.step_font_size(2), icon_only=True),
             self._make_btn("font_minus", "font_minus", lambda: self.step_font_size(-2), icon_only=True)],
            "الخط" if ar else "Font",
            [self.btn_bold, self.btn_italic, self.btn_underline, self.btn_strike,
             self._make_btn("borders", "borders", self.open_borders_dialog, icon_only=True),
             self.btn_fill, self._make_btn("fill_gradient", "gradient", self.open_gradient_dialog, icon_only=True), self.btn_text_color],
        ))
        r1.addWidget(self._wrap_group(
            [self._make_btn("align_right", "align_right", lambda: self.set_h_align(Qt.AlignmentFlag.AlignRight), icon_only=True),
             self._make_btn("align_center", "align_center", lambda: self.set_h_align(Qt.AlignmentFlag.AlignCenter), icon_only=True),
             self._make_btn("align_left", "align_left", lambda: self.set_h_align(Qt.AlignmentFlag.AlignLeft), icon_only=True),
             self._make_btn("v_top", "v_top", lambda: self.set_v_align(Qt.AlignmentFlag.AlignTop), icon_only=True),
             self._make_btn("v_mid", "v_mid", lambda: self.set_v_align(Qt.AlignmentFlag.AlignVCenter), icon_only=True),
             self._make_btn("v_bot", "v_bot", lambda: self.set_v_align(Qt.AlignmentFlag.AlignBottom), icon_only=True)],
            "المحاذاة" if ar else "Alignment",
            [self._make_btn("merge", "merge", self.toggle_merge_cells, "Ctrl+M"), self.btn_wrap],
        ))
        r1.addWidget(self._wrap_group(
            [self._make_btn("currency", "currency", self.format_currency, icon_only=True),
             self._make_btn("percent", "percent", self.format_percent, icon_only=True),
             self._make_btn("thousands", "comma", self.format_thousands, icon_only=True),
             self._make_btn("dec_plus", "dec_plus", lambda: self.change_decimals(1), icon_only=True),
             self._make_btn("dec_minus", "dec_minus", lambda: self.change_decimals(-1), icon_only=True)],
            "الرقم" if ar else "Number",
        ))
        r1.addWidget(self._wrap_group(
            [self._make_btn("cond_fmt", "cond_fmt", self.open_conditional_formatting),
             self._make_btn("table_styles", "table_style", self.open_table_styles_gallery, "Ctrl+T")],
            "الأنماط" if ar else "Styles",
        ))
        r1.addWidget(self._wrap_group(
            [self._make_btn("auto_sum", "fx", self.auto_sum_selection, "Alt+="),
             self._make_btn("autofill", "autofill", self.autofill_selection, "Ctrl+D", icon_only=True),
             self._make_btn("clear", "clear", self.open_clear_menu, "Delete", icon_only=True),
             self._make_btn("find_replace", "search", self.open_find_replace, "Ctrl+F", icon_only=True)],
            "تحرير" if ar else "Editing",
        ))
        r1.addStretch()
        r2.addStretch()
        return w

    def _build_tab_insert(self) -> QWidget:
        ar = (self.lang == "ar")
        w, r1, r2 = self._make_ribbon_page_shell()
        r1.addWidget(self._wrap_group(
            [self._make_btn("add_row", "add_row", self.add_row, "Ctrl++"),
             self._make_btn("del_row", "del_row", self.delete_selected_row, "Ctrl+-"),
             self._make_btn("add_col", "add_col", self.add_column),
             self._make_btn("del_col", "del_col", self.delete_selected_column),
             self._make_btn("today", "date", self.insert_today_date, "Ctrl+;")],
            "خلايا وصفوف" if ar else "Cells & Rows",
        ))
        r1.addWidget(self._wrap_group(
            [self._make_btn("float_img", "bg_img", self.insert_floating_image),
             self._make_btn("insert_screenshot", "screenshot", self.insert_screen_capture),
             self._make_btn("sheet_bg", "bg_img", self.start_background_edit_mode, custom_key="sheet_bg_btn")],
            "صور ولقطة شاشة" if ar else "Pictures & Screen",
        ))
        r1.addWidget(self._wrap_group(
            [self._make_btn("addins_btn", "addin", self.open_addins_manager)],
            "الوظائف الإضافية" if ar else "Add-ins",
        ))
        r1.addWidget(self._wrap_group(
            [self._make_btn("link", "link", self.insert_hyperlink),
             self._make_btn("comment", "comment", self.add_cell_comment),
             self._make_btn("dropdown", "dropdown", self.setup_cell_dropdown)],
            "ارتباطات وتعليقات" if ar else "Links & Notes",
        ))
        r1.addStretch()
        r2.addStretch()
        return w

    def _build_tab_draw(self) -> QWidget:
        ar = (self.lang == "ar")
        w, r1, r2 = self._make_ribbon_page_shell()
        self.lbl_draw_placeholder = QLabel("🎨 أدوات الرسم بالحبر الحر" if ar else "🎨 Draw Ink Tools", w)
        r1.addWidget(self._wrap_group([self.lbl_draw_placeholder], "أدوات الرسم" if ar else "Drawing Tools"))
        r1.addStretch()
        r2.addStretch()
        return w

    def _build_tab_page_layout(self) -> QWidget:
        ar = (self.lang == "ar")
        w, r1, r2 = self._make_ribbon_page_shell()

        self.btn_clear_print_area = self._make_btn("clear_print_area", "clear", self.clear_print_area)

        self.chk_layout_grid_view = QCheckBox("عرض الشبكة" if ar else "View Grid", w)
        self.chk_layout_grid_view.setChecked(True)
        self.chk_layout_grid_view.toggled.connect(lambda v: self.current_table().setShowGrid(v) if self.current_table() else None)

        self.chk_layout_grid_print = QCheckBox("طباعة الشبكة" if ar else "Print Grid", w)
        self.chk_layout_grid_print.setChecked(True)
        self.chk_layout_grid_print.toggled.connect(lambda v: setattr(self.current_table(), "print_gridlines", v) if self.current_table() else None)

        self.chk_layout_hdr_view = QCheckBox("عرض العناوين" if ar else "View Headers", w)
        self.chk_layout_hdr_view.setChecked(True)
        self.chk_layout_hdr_view.toggled.connect(self._set_headers_vis)

        self.chk_layout_hdr_print = QCheckBox("طباعة العناوين" if ar else "Print Headers", w)
        self.chk_layout_hdr_print.setChecked(False)
        self.chk_layout_hdr_print.toggled.connect(lambda v: setattr(self.current_table(), "print_headers", v) if self.current_table() else None)

        r1.addWidget(self._wrap_group(
            [self._make_btn("themes_btn", "theme_palette", self.open_themes_menu)],
            "نسق (Themes)" if ar else "Themes",
        ))
        r1.addWidget(self._wrap_group(
            [self._make_btn("margins_btn", "margins", self.open_margins_menu),
             self._make_btn("print_setup", "print", self.configure_print_page),
             self._make_btn("print_area", "preview", self.set_print_area_from_selection),
             self.btn_clear_print_area],
            "إعداد الصفحة" if ar else "Page Setup",
            [self._make_btn("breaks_btn", "page_break", self.open_breaks_menu),
             self._make_btn("print_titles_btn", "print_titles", self.configure_print_titles),
             self._make_btn("print_preview", "preview", self.print_preview)],
        ))
        r1.addWidget(self._wrap_group(
            [self._make_btn("scale_fit_btn", "scale_fit", self.open_scale_to_fit_menu)],
            "ملاءمة الطباعة" if ar else "Scale to Fit",
        ))
        r1.addWidget(self._wrap_group(
            [self._make_btn("rtl_ltr", "rtl", self.toggle_rtl_direction),
             self.chk_layout_grid_view,
             self.chk_layout_hdr_view],
            "خيارات الورقة" if ar else "Sheet Options",
            [self._make_btn("tab_color", "fill_color", self.set_sheet_tab_color),
             self.chk_layout_grid_print,
             self.chk_layout_hdr_print],
        ))
        r1.addWidget(self._wrap_group(
            [self._make_btn("col_width", "col_w", self.set_exact_col_width),
             self._make_btn("row_height", "row_h", self.set_exact_row_height),
             self._make_btn("hide_unhide", "hide_rc", self.open_hide_unhide_menu),
             self._make_btn("reset_tbl", "reset_tbl", self.reset_table_card_position)],
            "حجم وموضع" if ar else "Size & Position",
        ))
        r1.addStretch()
        r2.addStretch()
        return w

    def _build_tab_formulas(self) -> QWidget:
        ar = (self.lang == "ar")
        w, r1, r2 = self._make_ribbon_page_shell()

        self.btn_fx_lib = self._make_btn("fx_library", "fx", self.open_formula_picker)
        self.btn_fx_recent = self._make_btn("recent_fx", "stamp", self._open_recent_formulas_menu)
        self.btn_fx_cust = self._make_btn("fx_rename", "settings", self.open_custom_functions_dialog)

        self._quick_fx_buttons = []
        for fid in ("SUM", "AVERAGE", "MAX", "MIN", "IF", "XLOOKUP", "INDEX"):
            b = QPushButton(fid, w)
            b.setProperty("class", "RibbonBtn")
            b.clicked.connect(lambda _c=False, f_id=fid: self._insert_quick_formula_by_id(f_id))
            b.setProperty("fx_id", fid)
            self._quick_fx_buttons.append(b)
        self._refresh_quick_fx_labels()

        r1.addWidget(self._wrap_group(
            [self.btn_fx_lib, self.btn_fx_recent, self.btn_fx_cust],
            "مكتبة الدالات" if ar else "Function Library",
            self._quick_fx_buttons,
        ))

        self.btn_show_formulas = self._make_btn("show_formulas", "preview", self._toggle_show_formulas, checkable=True)
        self.btn_auto_calc = self._make_btn("auto_calc", "calc_now", self._toggle_auto_calc, checkable=True)
        self.btn_auto_calc.setChecked(True)
        self.btn_fx_recalc = self._make_btn("calc_now", "reset_tbl", self._recalculate_all_sheets)
        self.btn_fx_calc_sheet = self._make_btn("calc_sheet", "calc_sheet", self._recalculate_current_sheet)

        r1.addWidget(self._wrap_group(
            [self.btn_show_formulas, self.btn_auto_calc, self.btn_fx_recalc, self.btn_fx_calc_sheet],
            "حساب وتدقيق" if ar else "Calculation",
        ))
        r1.addStretch()
        r2.addStretch()
        return w

    def _build_tab_data_review(self) -> QWidget:
        ar = (self.lang == "ar")
        w, r1, r2 = self._make_ribbon_page_shell()
        r1.addWidget(self._wrap_group(
            [self._make_btn("sort_asc", "sort_asc", lambda: self.sort_column(True)),
             self._make_btn("sort_desc", "sort_desc", lambda: self.sort_column(False)),
             self._make_btn("filter", "filter", self.quick_filter_column),
             self._make_btn("clear_filter", "clr_flt", self.clear_all_filters)],
            "فرز وتصفية" if ar else "Sort & Filter",
        ))
        r1.addWidget(self._wrap_group(
            [self._make_btn("dedup", "dedup", self.remove_duplicates_in_col),
             self._make_btn("split_col", "split_col", self.text_to_columns),
             self._make_btn("cond_fmt", "cond_fmt", self.open_conditional_formatting)],
            "معالجة البيانات" if ar else "Data Tools",
        ))
        r1.addStretch()
        r2.addStretch()
        return w

    def _build_tab_review(self) -> QWidget:
        ar = (self.lang == "ar")
        w, r1, r2 = self._make_ribbon_page_shell()
        self.btn_lock = self._make_btn("protect_sheet", "lock", self.toggle_protect_sheet, checkable=True)
        r1.addWidget(self._wrap_group(
            [self._make_btn("stats", "stats", self.show_sheet_stats),
             self._make_btn("comment", "comment", self.add_cell_comment),
             self.btn_lock],
            "مراجعة وحماية" if ar else "Review & Protect",
        ))
        r1.addStretch()
        r2.addStretch()
        return w

    def _build_tab_view(self) -> QWidget:
        ar = (self.lang == "ar")
        w, r1, r2 = self._make_ribbon_page_shell()
        self.btn_freeze = self._make_btn("freeze_top", "freeze", self.toggle_freeze_top_row, checkable=True)
        self.btn_freeze_col = self._make_btn("freeze_first_col", "freeze", self.toggle_freeze_first_col)
        self.btn_autofit = self._make_btn("autofit", "autofit", self.toggle_autofit_columns_rows, checkable=True)

        self.chk_view_grid = QCheckBox("خطوط الشبكة" if ar else "Gridlines", w)
        self.chk_view_grid.setChecked(True)
        self.chk_view_grid.toggled.connect(lambda v: self.current_table().setShowGrid(v) if self.current_table() else None)

        self.chk_view_fbar = QCheckBox("شريط الصيغة" if ar else "Formula Bar", w)
        self.chk_view_fbar.setChecked(True)
        self.chk_view_fbar.toggled.connect(lambda v: self.formula_bar_frame.setVisible(v) if hasattr(self, "formula_bar_frame") else None)

        self.chk_view_hdrs = QCheckBox("العناوين" if ar else "Headings", w)
        self.chk_view_hdrs.setChecked(True)
        self.chk_view_hdrs.toggled.connect(self._set_headers_vis)

        r1.addWidget(self._wrap_group([self.chk_view_grid, self.chk_view_fbar, self.chk_view_hdrs], "إظهار" if ar else "Show"))
        r1.addWidget(self._wrap_group(
            [self.btn_freeze, self.btn_freeze_col, self.btn_autofit,
             self._make_btn("fullscreen", "fullscreen", self.toggle_fullscreen, "F11"),
             self._make_raw_btn("100%", "zoom_in", lambda: self.zoom_slider.setValue(100))],
            "تجميد وتكبير" if ar else "Freeze & Zoom",
        ))
        r1.addStretch()
        r2.addStretch()
        return w

    def _build_tab_help(self) -> QWidget:
        ar = (self.lang == "ar")
        w, r1, r2 = self._make_ribbon_page_shell()
        r1.addWidget(self._wrap_group(
            [self._make_raw_btn("⚙️ الإعدادات والمظهر" if ar else "⚙️ Settings", "settings", self.open_settings),
             self._make_raw_btn("⌨️ الاختصارات" if ar else "⌨️ Shortcuts", "fx", lambda: QMessageBox.information(
                 self, "الاختصارات" if ar else "Shortcuts",
                 "Ctrl+S حفظ | Ctrl+Z تراجع | Ctrl+Y إعادة | Alt+= جمع تلقائي\nAlt+Q بحث | F2 تحرير | F8 تحريك الجدول | Ctrl+528 تخصيص الدوال",
             ))],
            "تعليمات" if ar else "Help",
        ))
        r1.addStretch()
        r2.addStretch()
        return w

    def _create_formula_bar(self) -> QFrame:
        frame = QFrame(self)
        frame.setObjectName("FormulaContainer")
        self.formula_bar_frame = frame
        h = QHBoxLayout(frame)
        h.setContentsMargins(8, 4, 8, 4)
        h.setSpacing(5)

        self.cell_ref_label = QLabel("A1", frame)
        self.cell_ref_label.setObjectName("CellRefLabel")
        self.cell_ref_label.setFixedWidth(64)
        self.cell_ref_label.setAlignment(Qt.AlignmentFlag.AlignCenter)

        btn_cancel = QPushButton("", frame)
        btn_cancel.setProperty("class", "RibbonBtn")
        btn_cancel.setFixedSize(26, 24)
        btn_cancel._icon_name = "cancel_fx"
        btn_cancel.setIcon(get_icon("cancel_fx"))
        btn_cancel.clicked.connect(self._cancel_formula_bar)
        self._icon_buttons.append(btn_cancel)

        btn_ok = QPushButton("", frame)
        btn_ok.setProperty("class", "RibbonBtn")
        btn_ok.setFixedSize(26, 24)
        btn_ok._icon_name = "apply_fx"
        btn_ok.setIcon(get_icon("apply_fx"))
        btn_ok.clicked.connect(self._apply_formula_bar)
        self._icon_buttons.append(btn_ok)

        btn_fx = QPushButton("fx", frame)
        btn_fx.setProperty("class", "RibbonBtn")
        btn_fx.setFixedSize(30, 24)
        btn_fx.clicked.connect(self.open_formula_picker)

        self.formula_input = QLineEdit(frame)
        self.formula_input.setPlaceholderText(tr("formula_placeholder", self.lang))
        self.formula_input.returnPressed.connect(self._apply_formula_bar)
        self._formula_edit_target = None
        self._formula_ref_span = None
        self.formula_input.textEdited.connect(self._formula_text_edited)

        h.addWidget(self.cell_ref_label)
        h.addWidget(btn_cancel)
        h.addWidget(btn_ok)
        h.addWidget(btn_fx)
        h.addWidget(self.formula_input, 1)
        return frame

    def _nav_sheet(self, where: str) -> None:
        cnt = self.sheets_tabs.count()
        if cnt == 0:
            return
        cur = self.sheets_tabs.currentIndex()
        if where == "first":
            self.sheets_tabs.setCurrentIndex(0)
        elif where == "prev":
            self.sheets_tabs.setCurrentIndex(max(0, cur - 1))
        elif where == "next":
            self.sheets_tabs.setCurrentIndex(min(cnt - 1, cur + 1))
        elif where == "last":
            self.sheets_tabs.setCurrentIndex(cnt - 1)

    def _create_sheets_card(self, parent_widget: QWidget) -> QFrame:
        card = QFrame(parent_widget)
        card.setObjectName("SheetCard")
        v = QVBoxLayout(card)
        v.setContentsMargins(0, 0, 0, 0)
        v.setSpacing(0)

        self.sheets_tabs = QTabWidget(card)
        self.sheets_tabs.setTabPosition(QTabWidget.TabPosition.South)
        self.sheets_tabs.setUsesScrollButtons(True)
        self.sheets_tabs.currentChanged.connect(self._on_sheet_changed)
        self.sheets_tabs.tabBar().setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.sheets_tabs.tabBar().customContextMenuRequested.connect(self._sheet_tab_menu)

        # أزرار التنقل بين الأوراق (|< < > >|) + زر (+)
        nav_box = QWidget(card)
        nh = QHBoxLayout(nav_box)
        nh.setContentsMargins(4, 1, 4, 1)
        nh.setSpacing(2)

        for key_id, icon_n, action_w in [
            ("sheet_nav_first", "nav_first", "first"),
            ("sheet_nav_prev", "nav_prev", "prev"),
            ("sheet_nav_next", "nav_next", "next"),
            ("sheet_nav_last", "nav_last", "last"),
        ]:
            nb = QPushButton("", nav_box)
            nb.setProperty("class", "SheetNavBtn")
            nb.setFixedSize(22, 22)
            nb._icon_name = icon_n
            nb.setIcon(get_icon(icon_n))
            nb.setIconSize(QSize(13, 13))
            nb.setToolTip(tr(key_id, self.lang))
            nb.clicked.connect(lambda _c=False, w_mode=action_w: self._nav_sheet(w_mode))
            self._icon_buttons.append(nb)
            self._i18n_items.append((nb, key_id, ""))
            nh.addWidget(nb)

        self.btn_add_sheet = QPushButton("+", nav_box)
        self.btn_add_sheet.setProperty("class", "RibbonBtn")
        self.btn_add_sheet.setFixedSize(26, 22)
        self.btn_add_sheet.setToolTip(tr("add_sheet", self.lang))
        self.btn_add_sheet.clicked.connect(lambda: self.add_new_sheet())
        nh.addWidget(self.btn_add_sheet)

        self.sheets_tabs.setCornerWidget(nav_box, Qt.Corner.BottomRightCorner)

        self.add_new_sheet(f"{tr('sheet_prefix', self.lang)} 1")
        v.addWidget(self.sheets_tabs)
        return card

    def _create_status_bar(self) -> None:
        ar = (self.lang == "ar")
        bar = QStatusBar(self)
        self.setStatusBar(bar)
        self.status_info_label = QLabel(tr("ready", self.lang), self)
        bar.addWidget(self.status_info_label, 1)

        self._view_mode_group = QButtonGroup(self)
        self._status_view_btns: dict[str, QPushButton] = {}
        for mode_id, ic_n, tip in [
            ("normal", "view_normal", "عادي" if ar else "Normal"),
            ("page_layout", "view_page", "تخطيط الصفحة" if ar else "Page Layout"),
            ("page_break", "view_break", "معاينة فواصل الصفحات" if ar else "Page Break Preview"),
        ]:
            b = QPushButton("", self)
            b.setProperty("class", "ViewModeBtn")
            b.setCheckable(True)
            b.setChecked(mode_id == "normal")
            b._icon_name = ic_n
            b.setIcon(get_icon(ic_n))
            b.setIconSize(QSize(14, 14))
            b.setToolTip(tip)
            b.clicked.connect(lambda _c=False, m=mode_id: self._set_sheet_view_mode(m))
            self._icon_buttons.append(b)
            self._view_mode_group.addButton(b)
            self._status_view_btns[mode_id] = b
            bar.addPermanentWidget(b)

        self.btn_zoom_out = QPushButton("−", self)
        self.btn_zoom_out.setProperty("class", "ZoomMiniBtn")
        self.btn_zoom_out.clicked.connect(lambda: self._step_zoom(-10))

        self.zoom_slider = QSlider(Qt.Orientation.Horizontal, self)
        self.zoom_slider.setRange(50, 200)
        self.zoom_slider.setValue(100)
        self.zoom_slider.setFixedWidth(110)
        self.zoom_slider.valueChanged.connect(self._on_zoom_changed)

        self.btn_zoom_in = QPushButton("+", self)
        self.btn_zoom_in.setProperty("class", "ZoomMiniBtn")
        self.btn_zoom_in.clicked.connect(lambda: self._step_zoom(10))

        self.zoom_lbl = QPushButton("100%", self)
        self.zoom_lbl.setProperty("class", "ZoomMiniBtn")
        self.zoom_lbl.clicked.connect(lambda: self.zoom_slider.setValue(100))

        bar.addPermanentWidget(self.btn_zoom_out)
        bar.addPermanentWidget(self.zoom_slider)
        bar.addPermanentWidget(self.btn_zoom_in)
        bar.addPermanentWidget(self.zoom_lbl)

    def _set_sheet_view_mode(self, mode: str) -> None:
        t = self.current_table()
        if t:
            t.view_mode = mode
            t.viewport().update()
        if hasattr(self, "_status_view_btns") and mode in self._status_view_btns:
            self._status_view_btns[mode].setChecked(True)
        if hasattr(self, "_rev_view_btns") and len(self._rev_view_btns) >= 14:
            idx_map = {"normal": 11, "page_layout": 12, "page_break": 13}
            if mode in idx_map:
                self._rev_view_btns[idx_map[mode]].setChecked(True)

    def _set_headers_vis(self, vis: bool) -> None:
        t = self.current_table()
        if t:
            t.horizontalHeader().setVisible(vis)
            t.verticalHeader().setVisible(vis)

    def _toggle_show_formulas(self, checked: bool) -> None:
        t = self.current_table()
        if t:
            t.show_formulas_mode = checked
            t.viewport().update()

    def _toggle_auto_calc(self, checked: bool) -> None:
        t = self.current_table()
        if t:
            t.formula_engine.auto_calc = checked
            if checked:
                t.recalculate_all()

    def _step_zoom(self, delta: int) -> None:
        self.zoom_slider.setValue(max(50, min(200, self.zoom_slider.value() + delta)))

    def _refresh_contextual_states(self) -> None:
        t = self.current_table() if hasattr(self, "sheets_tabs") else None
        has_undo = bool(t and t.undo_stack)
        has_redo = bool(t and t.redo_stack)
        if hasattr(self, "btn_undo"):
            self.btn_undo.setEnabled(has_undo)
            self.btn_redo.setEnabled(has_redo)
        if hasattr(self, "btn_title_undo"):
            self.btn_title_undo.setEnabled(has_undo)
            self.btn_title_redo.setEnabled(has_redo)
        if hasattr(self, "btn_clear_print_area"):
            self.btn_clear_print_area.setEnabled(bool(t and t.custom_print_area is not None))
        if hasattr(self, "title_doc_badge"):
            name = os.path.basename(self.current_file_path) if self.current_file_path else tr("unsaved_book", self.lang)
            self.title_doc_badge.setText(f"{name}{'*' if self.is_modified else ''}")

    def _refresh_quick_fx_labels(self) -> None:
        if not hasattr(self, "_quick_fx_buttons"):
            return
        names_map = {item["id"]: item["preferred"] for item in get_active_function_names(self.lang)}
        for b in self._quick_fx_buttons:
            fid = b.property("fx_id")
            b.setText(names_map.get(fid, fid))

    def _track_recent_formula(self, formula_str: str) -> None:
        m = re.match(r"=\s*([^\s(]+)\s*\(", str(formula_str or "").strip())
        if m:
            fname = m.group(1).strip()
            if fname in self._recent_formulas:
                self._recent_formulas.remove(fname)
            self._recent_formulas.insert(0, fname)
            self._recent_formulas = self._recent_formulas[:12]

    def _open_recent_formulas_menu(self) -> None:
        menu = QMenu(self)
        act_map = {}
        for fn in self._recent_formulas:
            act_map[menu.addAction(f"ƒx  {fn}()")] = fn
        chosen = menu.exec(self.btn_fx_recent.mapToGlobal(QPoint(0, self.btn_fx_recent.height() + 4)))
        if chosen in act_map:
            fn = act_map[chosen]
            self.formula_input.setText(f"={fn}()")
            self._formula_text_edited(self.formula_input.text())
            self.formula_input.setFocus()
            self.formula_input.setCursorPosition(len(self.formula_input.text()) - 1)

    def _insert_quick_formula_by_id(self, fid: str) -> None:
        names_map = {item["id"]: item["preferred"] for item in get_active_function_names(self.lang)}
        fname = names_map.get(fid, fid)
        self._track_recent_formula(f"={fname}()")
        self.formula_input.setText(f"={fname}()")
        self._formula_text_edited(self.formula_input.text())
        self.formula_input.setFocus()
        self.formula_input.setCursorPosition(len(self.formula_input.text()) - 1)

    def open_formula_picker(self) -> None:
        dlg = FormulaPickerDialog(self)
        dlg.formula_selected.connect(self._on_formula_picked)
        dlg.exec()

    def _on_formula_picked(self, text: str) -> None:
        self._track_recent_formula(text)
        self.formula_input.setText(text)
        self._formula_text_edited(text)
        self.formula_input.setFocus()
        if text.endswith("()"):
            self.formula_input.setCursorPosition(len(text) - 1)

    def open_custom_functions_dialog(self) -> None:
        dlg = CustomFunctionsDialog(self, self)
        dlg.functions_updated.connect(self._on_custom_functions_updated)
        dlg.exec()

    def _on_custom_functions_updated(self, _mapping: dict) -> None:
        for i in range(self.sheets_tabs.count()):
            t = self.sheets_tabs.widget(i)
            if isinstance(t, SheetTableWidget):
                t.formula_engine.reload_aliases()
                t.recalculate_all()
        self._refresh_quick_fx_labels()

    def current_table(self) -> SheetTableWidget:
        return self.sheets_tabs.currentWidget()

    def _get_cross_sheet_cell_value(self, sheet_name: str, row: int, col: int) -> str:
        target = str(sheet_name or "").strip().strip("'\"").lower()
        if not target or row < 0 or col < 0:
            return ""
        for idx in range(self.sheets_tabs.count()):
            if self.sheets_tabs.tabText(idx).strip().lower() == target:
                t = self.sheets_tabs.widget(idx)
                if not isinstance(t, SheetTableWidget) or row >= t.rowCount() or col >= t.columnCount():
                    return ""
                key = (idx, row, col)
                if key in self._cross_visiting:
                    return "#REF!"
                self._cross_visiting.add(key)
                try:
                    return t.formula_engine.evaluate_cell(row, col)
                finally:
                    self._cross_visiting.discard(key)
        return "#REF!"

    def _recalculate_current_sheet(self) -> None:
        t = self.current_table()
        if t:
            t.recalculate_all()

    def _recalculate_all_sheets(self) -> None:
        for i in range(self.sheets_tabs.count()):
            t = self.sheets_tabs.widget(i)
            if isinstance(t, SheetTableWidget):
                t.recalculate_all()

    def add_new_sheet(self, name: str | None = None) -> SheetTableWidget:
        idx = self.sheets_tabs.count() + 1
        table = SheetTableWidget(
            rows=80, cols=24,
            font_size=int(self.settings.get("default_font_size", 11)),
            show_grid=bool(self.settings.get("show_gridlines", True)),
            theme_name=self.theme, lang=self.lang,
        )
        table.set_sheet_lookup_fn(self._get_cross_sheet_cell_value)
        table.currentCellChanged.connect(self._on_cell_selected)
        table.itemChanged.connect(lambda item, t=table: self._on_item_changed(t, item))
        table.itemSelectionChanged.connect(self._update_selection_stats)
        table.zoom_wheel_requested.connect(self._step_zoom)
        table.fill_handle_dragged.connect(self.handle_fill_handle_drag)
        table.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        table.customContextMenuRequested.connect(lambda pos, t=table: self._cell_context_menu(t, pos))

        self.sheets_tabs.addTab(table, name or f"{tr('sheet_prefix', self.lang)} {idx}")
        self.sheets_tabs.setCurrentWidget(table)
        return table

    def _build_mini_toolbar_widget(self, menu: QMenu) -> QFrame:
        bar = QFrame(menu)
        v = QVBoxLayout(bar)
        v.setContentsMargins(6, 5, 6, 5)
        v.setSpacing(4)

        def mb(icon_n: str, fn, tip_key: str):
            b = QPushButton("", bar)
            b.setProperty("class", "RibbonBtn")
            b.setIcon(get_icon(icon_n))
            b.setIconSize(QSize(15, 15))
            b.setFixedSize(28, 26)
            b.setToolTip(tr(tip_key, self.lang))
            b.clicked.connect(lambda: (menu.close(), fn()))
            return b

        r1 = QHBoxLayout()
        r1.setSpacing(3)
        for icon_n, fn, tk in [
            ("font_plus", lambda: self.step_font_size(2), "font_plus"),
            ("font_minus", lambda: self.step_font_size(-2), "font_minus"),
            ("merge", self.toggle_merge_cells, "merge"),
            ("percent", self.format_percent, "percent"),
            ("comma", self.format_thousands, "thousands"),
            ("painter", self.copy_cell_format, "format_painter"),
            ("table_style", self.open_table_styles_gallery, "table_styles"),
        ]:
            r1.addWidget(mb(icon_n, fn, tk))

        r2 = QHBoxLayout()
        r2.setSpacing(3)
        for icon_n, fn, tk in [
            ("bold", self.toggle_bold, "bold"),
            ("italic", self.toggle_italic, "italic"),
            ("underline", self.toggle_underline, "underline"),
            ("borders", self.open_borders_dialog, "borders"),
            ("fill_color", self.open_fill_color_popup, "fill"),
            ("text_color", self.open_text_color_popup, "text_color"),
            ("align_center", lambda: self.set_h_align(Qt.AlignmentFlag.AlignCenter), "align_center"),
        ]:
            r2.addWidget(mb(icon_n, fn, tk))

        v.addLayout(r1)
        v.addLayout(r2)
        return bar

    def _cell_context_menu(self, table: SheetTableWidget, pos) -> None:
        if self._table_move_mode:
            return
        menu = QMenu(self)
        menu.setLayoutDirection(Qt.LayoutDirection.RightToLeft if is_rtl(self.lang) else Qt.LayoutDirection.LeftToRight)

        wa = QWidgetAction(menu)
        wa.setDefaultWidget(self._build_mini_toolbar_widget(menu))
        menu.addAction(wa)
        menu.addSeparator()

        a_cut = menu.addAction(get_icon("cut"), f"{tr('cut', self.lang)} (Ctrl+X)")
        a_copy = menu.addAction(get_icon("copy"), f"{tr('copy', self.lang)} (Ctrl+C)")
        a_paste = menu.addAction(get_icon("paste"), f"{tr('paste', self.lang)} (Ctrl+V)")
        a_pval = menu.addAction(get_icon("paste"), tr("paste_values", self.lang))
        menu.addSeparator()

        a_add_r = menu.addAction(get_icon("add_row"), f"{tr('add_row', self.lang)} (Ctrl++)")
        a_del_r = menu.addAction(get_icon("del_row"), f"{tr('del_row', self.lang)} (Ctrl+-)")
        a_add_c = menu.addAction(get_icon("add_col"), tr("add_col", self.lang))
        a_del_c = menu.addAction(get_icon("del_col"), tr("del_col", self.lang))
        a_clr = menu.addAction(get_icon("clear"), f"{tr('clear_cnt', self.lang)} (Del)")
        a_clr_all = menu.addAction(get_icon("clear"), tr("clear_all", self.lang))
        menu.addSeparator()

        a_tbl = menu.addAction(get_icon("table_style"), f"{tr('table_styles', self.lang)} (Ctrl+T)")
        a_auto = menu.addAction(get_icon("autofill"), f"{tr('autofill', self.lang)} (Ctrl+D)")
        a_cond = menu.addAction(get_icon("cond_fmt"), tr("cond_fmt", self.lang))
        a_sort_a = menu.addAction(get_icon("sort_asc"), tr("sort_asc", self.lang))
        a_flt = menu.addAction(get_icon("filter"), tr("filter", self.lang))
        menu.addSeparator()

        a_cmt = menu.addAction(get_icon("comment"), tr("comment", self.lang))
        a_drp = menu.addAction(get_icon("dropdown"), tr("dropdown", self.lang))
        a_lnk = menu.addAction(get_icon("link"), tr("link", self.lang))
        it = table.itemAt(pos)
        url = it.data(ROLE_HYPERLINK) if it else None
        a_open_lnk = menu.addAction(get_icon("link"), f"Open: {url}") if url else None

        chosen = menu.exec(table.viewport().mapToGlobal(pos))
        if chosen == a_cut: self.cut_selection()
        elif chosen == a_copy: self.copy_selection()
        elif chosen in (a_paste, a_pval): self.paste_selection()
        elif chosen == a_add_r: self.add_row()
        elif chosen == a_del_r: self.delete_selected_row()
        elif chosen == a_add_c: self.add_column()
        elif chosen == a_del_c: self.delete_selected_column()
        elif chosen == a_clr: self.clear_selection()
        elif chosen == a_clr_all: self.clear_all_selection()
        elif chosen == a_tbl: self.open_table_styles_gallery()
        elif chosen == a_auto: self.autofill_selection()
        elif chosen == a_cond: self.open_conditional_formatting()
        elif chosen == a_sort_a: self.sort_column(True)
        elif chosen == a_flt: self.quick_filter_column()
        elif chosen == a_cmt: self.add_cell_comment()
        elif chosen == a_drp: self.setup_cell_dropdown()
        elif chosen == a_lnk: self.insert_hyperlink()
        elif a_open_lnk and chosen == a_open_lnk: QDesktopServices.openUrl(QUrl(url))

    def _sheet_tab_menu(self, pos) -> None:
        tab_idx = self.sheets_tabs.tabBar().tabAt(pos)
        if tab_idx < 0:
            return
        menu = QMenu(self)
        a_ren = menu.addAction(tr("rename_sheet", self.lang))
        a_dup = menu.addAction(tr("dup_sheet", self.lang))
        a_col = menu.addAction(tr("tab_color", self.lang))
        a_del = menu.addAction(tr("del_sheet", self.lang))
        chosen = menu.exec(self.sheets_tabs.tabBar().mapToGlobal(pos))

        if chosen in (a_ren, a_dup, a_del) and getattr(self, "_workbook_locked", False):
            QMessageBox.warning(
                self,
                tr("protect_workbook", self.lang),
                "🔒 المصنف محمي ولا يمكن تعديل أوراقه." if self.lang == "ar" else "🔒 Workbook structure is protected.",
            )
            return

        if chosen == a_ren:
            name, ok = QInputDialog.getText(self, tr("rename_sheet", self.lang), ":", text=self.sheets_tabs.tabText(tab_idx))
            if ok and name.strip():
                self.sheets_tabs.setTabText(tab_idx, name.strip())
        elif chosen == a_dup:
            self._duplicate_sheet(tab_idx)
        elif chosen == a_col:
            c = open_movable_color_dialog(QColor("#107C41"), self, tr("tab_color", self.lang), self.theme)
            if c:
                self.sheets_tabs.tabBar().setTabTextColor(tab_idx, c)
        elif chosen == a_del and self.sheets_tabs.count() > 1:
            self.sheets_tabs.removeTab(tab_idx)

    def _duplicate_sheet(self, tab_idx: int) -> None:
        src: SheetTableWidget = self.sheets_tabs.widget(tab_idx)
        dst = self.add_new_sheet(self.sheets_tabs.tabText(tab_idx) + " (2)")
        dst.setRowCount(src.rowCount())
        dst.setColumnCount(src.columnCount())
        dst.refresh_headers()
        self._updating = True
        try:
            for r in range(src.rowCount()):
                for c in range(src.columnCount()):
                    it = src.item(r, c)
                    if it:
                        dst.setItem(r, c, it.clone())
        finally:
            self._updating = False
        dst.recalculate_all()

    def _on_sheet_changed(self) -> None:
        t = self.current_table()
        if t:
            t.recalculate_all()
            self._on_cell_selected(max(0, t.currentRow()), max(0, t.currentColumn()), 0, 0)
            self._update_selection_stats()
            if hasattr(self, "btn_freeze"): self.btn_freeze.setChecked(t.is_top_frozen)
            if hasattr(self, "btn_lock"): self.btn_lock.setChecked(t.is_locked)
            if hasattr(self, "btn_wrap"): self.btn_wrap.setChecked(t.wordWrap())
            if hasattr(self, "btn_autofit"): self.btn_autofit.setChecked(t.is_autofit)
            if hasattr(self, "btn_show_formulas"): self.btn_show_formulas.setChecked(t.show_formulas_mode)
            if hasattr(self, "btn_auto_calc"): self.btn_auto_calc.setChecked(t.formula_engine.auto_calc)
            if hasattr(self, "chk_view_grid"): self.chk_view_grid.setChecked(t.showGrid())
            if hasattr(self, "chk_layout_grid_view"): self.chk_layout_grid_view.setChecked(t.showGrid())
            if hasattr(self, "chk_layout_grid_print"): self.chk_layout_grid_print.setChecked(bool(getattr(t, "print_gridlines", True)))
            if hasattr(self, "chk_layout_hdr_view"): self.chk_layout_hdr_view.setChecked(t.horizontalHeader().isVisible())
            if hasattr(self, "chk_layout_hdr_print"): self.chk_layout_hdr_print.setChecked(bool(getattr(t, "print_headers", False)))
            if hasattr(self, "zoom_slider"):
                pct = int(round(t.zoom_factor * 100))
                self.zoom_slider.blockSignals(True)
                self.zoom_slider.setValue(pct)
                self.zoom_slider.blockSignals(False)
                self.zoom_lbl.setText(f"{pct}%")
            self._set_sheet_view_mode(getattr(t, "view_mode", "normal"))
            self._refresh_contextual_states()

    def _on_cell_selected(self, row: int, col: int, _pr: int, _pc: int) -> None:
        if row < 0 or col < 0:
            return
        t = self.current_table()
        if not t:
            return
        if getattr(self, "_formula_edit_target", None) is not None:
            return
        self.cell_ref_label.setText(f"{col_index_to_letter(col)}{row + 1}")
        it = t.item(row, col)
        raw_text = t.get_raw_cell_text(row, col) if it else ""
        self._last_cell_text = raw_text
        self.formula_input.setText(raw_text)
        self._sync_toolbar_with_cell(it, t)

    def _sync_toolbar_with_cell(self, it: QTableWidgetItem | None, table: SheetTableWidget) -> None:
        if not hasattr(self, "combo_font"):
            return
        f = it.font() if it else QFont("Tahoma", table.base_font_size)
        idx = self.combo_font.findText(f.family())
        if idx >= 0:
            self.combo_font.setCurrentIndex(idx)
        sz = f.pointSize() if f.pointSize() > 0 else int(self.settings.get("default_font_size", 11))
        sz_idx = self.combo_size.findText(str(sz))
        if sz_idx >= 0:
            self.combo_size.setCurrentIndex(sz_idx)
        self.btn_bold.setChecked(f.bold())
        self.btn_italic.setChecked(f.italic())
        self.btn_underline.setChecked(f.underline())
        self.btn_strike.setChecked(f.strikeOut())

    def _check_not_locked(self) -> bool:
        t = self.current_table()
        if t and t.is_locked:
            r, c = max(0, t.currentRow()), max(0, t.currentColumn())
            for r1, c1, r2, c2 in getattr(t, "editable_ranges", []):
                if r1 <= r <= r2 and c1 <= c <= c2:
                    return True
            QMessageBox.warning(self, tr("protect_sheet", self.lang), "🔒 الورقة محمية بكلمة مرور." if self.lang == "ar" else "🔒 Sheet is protected.")
            return False
        return t is not None

    def _formula_text_edited(self, text):
        t = self.current_table()
        self._formula_ref_span = None
        if t is not None and text.lstrip().startswith("="):
            if self._formula_edit_target is None:
                self._formula_edit_target = (t, max(0, t.currentRow()), max(0, t.currentColumn()))
        else:
            self._formula_edit_target = None

    def _insert_formula_reference(self, table, row, col):
        target = getattr(self, "_formula_edit_target", None)
        if target is None or not self.formula_input.text().lstrip().startswith("="):
            return False
        owner, _r, _c = target
        if self.sheets_tabs.indexOf(owner) < 0:
            self._formula_edit_target = None
            return False
        reference = f"{col_index_to_letter(col)}{row + 1}"
        if table is not owner:
            index = self.sheets_tabs.indexOf(table)
            sheet = self.sheets_tabs.tabText(index).replace("'", "''")
            reference = f"'{sheet}'!{reference}"
        self.formula_input.insert(reference)
        self.formula_input.setFocus()
        return True

    def _apply_formula_bar(self) -> None:
        target = getattr(self, "_formula_edit_target", None)
        t = target[0] if target else self.current_table()
        if t is None or self.sheets_tabs.indexOf(t) < 0:
            self._formula_edit_target = None
            return
        r, c = target[1:] if target else (max(0, t.currentRow()), max(0, t.currentColumn()))
        if t.is_locked and not any(r1 <= r <= r2 and c1 <= c <= c2 for r1,c1,r2,c2 in t.editable_ranges):
            return
        txt = self.formula_input.text()
        self._formula_edit_target = None
        self._formula_ref_span = None
        if txt.strip().startswith("="):
            self._track_recent_formula(txt)
        self._set_cell_value(t, r, c, txt)
        self.formula_input.setText(t.get_raw_cell_text(r, c))

    def _cancel_formula_bar(self) -> None:
        target = getattr(self, "_formula_edit_target", None)
        self._formula_edit_target = None
        self._formula_ref_span = None
        t = target[0] if target else self.current_table()
        if t:
            r, c = target[1:] if target else (max(0, t.currentRow()), max(0, t.currentColumn()))
            self.formula_input.setText(t.get_raw_cell_text(r, c))

    def _on_item_changed(self, table: SheetTableWidget, item: QTableWidgetItem) -> None:
        if self._updating:
            return
        r, c = item.row(), item.column()
        raw_text = item.text()
        formula = item.data(ROLE_FORMULA)
        if formula and not getattr(table, '_cell_edit_in_progress', False) and raw_text == table.formula_engine.evaluate_cell(r, c):
            self.is_modified = True
            return
        old_v = getattr(self, "_last_cell_text", "")
        if old_v != raw_text:
            self._push_delta_undo(table, [(r, c, old_v, raw_text)])

        self._updating = True
        try:
            if raw_text.strip().startswith("="):
                self._track_recent_formula(raw_text)
                item.setData(ROLE_FORMULA, raw_text.strip())
                item.setText(table.formula_engine.evaluate_cell(r, c))
            else:
                item.setData(ROLE_FORMULA, None)
        finally:
            self._updating = False

        self._last_cell_text = table.get_raw_cell_text(r, c)
        if table.formula_engine.auto_calc:
            table.recalculate_dependents([(r, c)])
        table.refresh_duplicates_cache()
        if table.is_autofit:
            table.schedule_autofit([c])
        self.is_modified = True
        if r == table.currentRow() and c == table.currentColumn() and self._formula_edit_target is None:
            self.formula_input.setText(self._last_cell_text)
        self._refresh_contextual_states()

    def _set_cell_value(self, table: SheetTableWidget, row: int, col: int, text: str, record_undo: bool = True, recalc: bool = True) -> None:
        self._updating = True
        try:
            it = table.item(row, col)
            old_v = table.get_raw_cell_text(row, col) if it else ""
            if not it:
                it = QTableWidgetItem()
                table.setItem(row, col, it)
            if str(text).strip().startswith("="):
                it.setData(ROLE_FORMULA, str(text).strip())
                it.setText(table.formula_engine.evaluate_cell(row, col))
            else:
                it.setData(ROLE_FORMULA, None)
                it.setText(text)
            if it.data(ROLE_NUMBER_FORMAT) is None:
                spec = getattr(table, "_number_column_formats", {}).get(col)
                if spec:
                    from excel_editor_actions import _parse_clean_float
                    if _parse_clean_float(it.text()) is not None:
                        it.setData(ROLE_NUMBER_FORMAT, dict(spec))
            if record_undo and old_v != text:
                self._push_delta_undo(table, [(row, col, old_v, text)])
        finally:
            self._updating = False
        if recalc and table.formula_engine.auto_calc:
            table.recalculate_dependents([(row, col)])
        self.is_modified = True
        if not getattr(self, "_batch_ai_edit", False):
            table.refresh_duplicates_cache()
            if table.is_autofit:
                table.schedule_autofit([col])
            self._refresh_contextual_states()

    def _update_selection_stats(self) -> None:
        if not hasattr(self, "status_info_label"):
            return
        t = self.current_table()
        if not t:
            return
        nums = []
        for it in t.selectedItems():
            try:
                nums.append(float(it.text().replace(",", "").replace("%", "").replace("ر.س", "").strip()))
            except ValueError:
                pass
        lock_txt = tr("locked_badge", self.lang) if t.is_locked else ""
        if len(nums) >= 2:
            total = sum(nums)
            self.status_info_label.setText(f"Count: {len(nums)} | Sum: {round(total, 4)} | Avg: {round(total / len(nums), 4)}{lock_txt}")
        else:
            self.status_info_label.setText(f"{tr('ready', self.lang)}{lock_txt}")

    def _on_zoom_changed(self, value: int) -> None:
        self.zoom_lbl.setText(f"{value}%")
        t = self.current_table()
        if t:
            t.apply_zoom(value)

    def open_settings(self) -> None:
        dlg = SettingsDialog(self)
        dlg.settings_updated.connect(self._on_settings_updated)
        dlg.exec()

    def _on_settings_updated(self, new_settings: dict) -> None:
        self.settings = new_settings
        self.theme = new_settings.get("theme", "pearl_day")
        self.lang = new_settings.get("language", "ar")

        self._apply_theme(self.theme)
        self._apply_language(self.lang)
        self._refresh_all_icons()

        if hasattr(self, "right_dock"):
            self.right_dock.set_theme_and_language(self.theme, self.lang)
        for i in range(self.sheets_tabs.count()):
            t = self.sheets_tabs.widget(i)
            if isinstance(t, SheetTableWidget):
                t.theme_name = self.theme
                t.setShowGrid(bool(new_settings.get("show_gridlines", True)))
                t.setStyleSheet(get_excel_table_stylesheet(self.theme))
                t.cell_delegate.is_dark = (self.theme != "pearl_day")
                t.viewport().update()

    def _apply_theme(self, theme_name: str) -> None:
        self.setStyleSheet(build_editor_stylesheet(theme_name, office_theme=get_active_office_theme(self.settings)) + _responsive_styles(theme_name))
        self._refresh_all_icons()

    def _apply_language(self, lang: str) -> None:
        ar = (lang == "ar")
        self.setWindowTitle(tr("app_title", lang))
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft if is_rtl(lang) else Qt.LayoutDirection.LeftToRight)
        self.formula_input.setPlaceholderText(tr("formula_placeholder", lang))
        if hasattr(self, "global_search_box"):
            self.global_search_box.setPlaceholderText(tr("global_search_ph", lang))
        if hasattr(self, "title_user_badge"):
            self.title_user_badge.setText(tr("user_badge", lang))
        if hasattr(self, "btn_title_share"):
            self.btn_title_share.setText(tr("share_btn", lang))

        for w, key, sc in self._i18n_items:
            if isinstance(w, QPushButton):
                if not getattr(w, "_icon_only", False) and not getattr(w, "_icon_name", "").startswith("nav_"):
                    w.setText(tr(key, lang))
                w.setToolTip(tr(key, lang) + (f" ({sc})" if sc else ""))
            elif isinstance(w, QLabel):
                w.setText(tr(key, lang))

        if hasattr(self, "chk_layout_grid_view"):
            self.chk_layout_grid_view.setText("عرض الشبكة" if ar else "View Grid")
            self.chk_layout_grid_print.setText("طباعة الشبكة" if ar else "Print Grid")
            self.chk_layout_hdr_view.setText("عرض العناوين" if ar else "View Headers")
            self.chk_layout_hdr_print.setText("طباعة العناوين" if ar else "Print Headers")

        for page in getattr(self, "ribbon_pages", []):
            if hasattr(page, "reflow"):
                page.reflow()
        self._refresh_quick_fx_labels()
        self._refresh_contextual_states()
        self._update_selection_stats()


from ai_bridge import enable_ai_assistant
enable_ai_assistant(ExcelWorkbookWindow)

from project_persistence import enable_project_persistence
enable_project_persistence(ExcelWorkbookWindow)

from ai_pro_addon import enable_ai_pro_addon
enable_ai_pro_addon(ExcelWorkbookWindow)

from charts_echarts import enable_echarts
enable_echarts(ExcelWorkbookWindow)

from duckdb_engine import enable_duckdb_engine
enable_duckdb_engine(ExcelWorkbookWindow)

from pro_productivity import enable_pro_productivity
enable_pro_productivity(ExcelWorkbookWindow)

from export_reports import enable_export_reports
enable_export_reports(ExcelWorkbookWindow)

from voice_and_media import enable_voice_and_media
enable_voice_and_media(ExcelWorkbookWindow)

from web_and_ux_addon import enable_web_and_ux_addon
enable_web_and_ux_addon(ExcelWorkbookWindow)

for _mod, _fn in [
    ("smart_cell_ux", "enable_smart_cell_ux"),
    ("smart_grid_tools", "enable_smart_grid_tools"),
    ("draw_ink_overlay", "enable_draw_ink"),
    ("shapes_and_sparklines", "enable_shapes_and_sparklines"),
    ("formulas_audit_tools", "enable_formulas_audit"),
    ("data_whatif_tools", "enable_data_whatif"),
    ("review_view_macros", "enable_review_view_macros"),
]:
    try:
        getattr(__import__(_mod, fromlist=[_fn]), _fn)(ExcelWorkbookWindow)
    except (ImportError, AttributeError) as _exc:
        import logging
        logging.getLogger(__name__).exception("تعذر تفعيل الإضافة %s: %s", _mod, _exc)



"""Responsive command groups: retain every original control and its callbacks."""
from PySide6.QtWidgets import QGridLayout, QToolButton, QComboBox, QSizePolicy


class ResponsiveGroup(QFrame):
    def __init__(self, original, parent=None):
        super().__init__(parent)
        self.original = original
        self.setObjectName('ProfessionalCommandGroup')
        self.setSizePolicy(QSizePolicy.Policy.Fixed, QSizePolicy.Policy.Preferred)
        self.setMinimumWidth(0)
        self.row = QVBoxLayout(self)
        self.row.setContentsMargins(0, 0, 0, 0)
        self.row.setSpacing(0)
        self.button = QToolButton(self)
        self.button.setObjectName('ProfessionalGroupMenu')
        self.button.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonTextUnderIcon)
        self.button.setIconSize(QSize(24, 24))
        self.menu = QMenu(self.button)
        self.menu.setObjectName('ProfessionalGroupPopup')
        self.button.setMenu(self.menu)
        self.button.setPopupMode(QToolButton.ToolButtonPopupMode.InstantPopup)
        self.action = QWidgetAction(self.menu)
        self.row.addWidget(original)
        self.row.addWidget(self.button)
        self.button.hide()
        self.collapsed = False
        labels = original.findChildren(QLabel)
        self.title_label = next((x for x in labels if x.property('class') == 'RibbonGroupLabel'), None)
        self.sync_title()
        controls = original.findChildren(QPushButton)
        if controls:
            self.button.setIcon(controls[0].icon())
        else:
            self.button.setIcon(get_icon('settings'))
        self._compact_contents()
        self.menu.aboutToShow.connect(self.sync_title)

    def sync_title(self):
        title = self.title_label.text() if self.title_label is not None else 'أدوات'
        self.title = title
        self.button.setText(title)
        self.button.setToolTip(title)
        for control in self.original.findChildren(QPushButton):
            if control.property('professionalCaption') is not None and control.text():
                caption = control.text()
                control.setProperty('professionalCaption', caption)
                control.setToolTip(caption)
                control.setText('')

    def _compact_contents(self):
        box = self.original.findChild(QFrame, 'RibbonGroupBox')
        if box is None or box.layout() is None:
            return
        old = box.layout()
        controls = []
        def take(layout):
            while layout.count():
                item = layout.takeAt(0)
                if item.layout() is not None:
                    take(item.layout())
                elif item.widget() is not None:
                    widget = item.widget()
                    if widget is self.title_label:
                        continue
                    controls.append(widget)
        take(old)
        grid = QGridLayout()
        grid.setContentsMargins(1, 1, 1, 1)
        grid.setSpacing(2)
        for i, widget in enumerate(controls):
            if isinstance(widget, QPushButton):
                if not widget.toolTip():
                    widget.setToolTip(widget.text())
                if not widget.icon().isNull():
                    # Names remain in tooltips and the expanded popup; compact icons in groups.
                    widget.setProperty('professionalCaption', widget.text())
                    widget._icon_only = True
                    widget.setText('')
                    widget.setMinimumSize(26, 24)
                    widget.setMaximumSize(30, 26)
                    widget.setIconSize(QSize(17, 17))
            elif isinstance(widget, QComboBox):
                widget.setMinimumWidth(50)
                widget.setMaximumWidth(110)
            grid.addWidget(widget, i % 3, i // 3)
        old.addLayout(grid)
        if self.title_label is not None:
            old.addWidget(self.title_label)
        for divider in self.original.findChildren(QFrame, 'RibbonGroupDivider'):
            divider.hide()

    def expanded_width(self):
        return max(55, self.original.sizeHint().width())

    def set_collapsed(self, collapsed, width=None):
        if self.menu.isVisible():
            return
        if self.collapsed != collapsed:
            self.collapsed = collapsed
            if collapsed:
                self.row.removeWidget(self.original)
                self.action.setDefaultWidget(self.original)
                self.menu.addAction(self.action)
                self.original.show()
                self.button.show()
            else:
                self.menu.removeAction(self.action)
                self.action.releaseWidget(self.original)
                self.original.setParent(self)
                self.row.insertWidget(0, self.original)
                self.original.show()
                self.button.hide()
        if collapsed:
            self.button.setFixedWidth(width or 68)
            self.setFixedWidth(width or 68)
        else:
            self.setFixedWidth(self.expanded_width())


class ResponsivePage(QWidget):
    def __init__(self, original_page, parent=None):
        super().__init__(parent)
        self.groups = []
        self.row = QHBoxLayout(self)
        self.row.setContentsMargins(3, 3, 3, 3)
        self.row.setSpacing(3)
        self.setMinimumWidth(0)
        self.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Preferred)
        def collect(layout):
            while layout.count():
                item = layout.takeAt(0)
                if item.layout() is not None:
                    collect(item.layout())
                elif item.widget() is not None:
                    widget = item.widget()
                    if widget.findChild(QFrame, 'RibbonGroupBox') is not None:
                        group = ResponsiveGroup(widget, self)
                        self.groups.append(group)
                    else:
                        widget.hide()
        collect(original_page.layout())
        for group in self.groups:
            self.row.addWidget(group)
        self.row.addStretch(1)

    def reflow(self):
        if not self.groups or not self.isVisible():
            return
        available = max(40, self.width() - 6 - 3 * (len(self.groups) - 1))
        sizes = [g.expanded_width() for g in self.groups]
        compact_width = min(78, max(32, available // len(self.groups)))
        collapsed = set()
        total = sum(sizes)
        for i in sorted(range(len(sizes)), key=lambda x: sizes[x], reverse=True):
            if total <= available:
                break
            if sizes[i] > compact_width:
                total -= sizes[i] - compact_width
                collapsed.add(i)
        for i, group in enumerate(self.groups):
            group.sync_title()
            group.set_collapsed(i in collapsed, compact_width)

    def resizeEvent(self, event):
        super().resizeEvent(event)
        self.reflow()

    def showEvent(self, event):
        super().showEvent(event)
        QTimer.singleShot(0, self.reflow)


def _install(editor):
    old_pages = list(editor.ribbon_pages)
    parent = old_pages[0].parentWidget()
    layout = parent.layout()
    pages = [ResponsivePage(page, parent) for page in old_pages]
    # Cells/rows belong on Home, not mixed with illustrations on Insert.
    for group in list(pages[1].groups):
        if group.title in ('خلايا وصفوف', 'Cells & Rows'):
            pages[1].groups.remove(group)
            pages[1].row.removeWidget(group)
            pages[0].groups.insert(max(0, len(pages[0].groups) - 1), group)
            pages[0].row.insertWidget(max(0, pages[0].row.count() - 2), group)
            group.setParent(pages[0])
    for old, page in zip(old_pages, pages):
        layout.removeWidget(old)
        old.hide()
        layout.addWidget(page)
    editor._legacy_ribbon_pages = old_pages
    editor.ribbon_pages = pages
    editor.ribbon_scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
    editor.ribbon_scroll.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
    editor.ribbon_scroll.setFixedHeight(112)
    editor._switch_ribbon_tab(0)
    if hasattr(editor, 'ai_panel'):
        editor.ai_panel.setMinimumWidth(300)
        editor.ai_panel.setMaximumWidth(16777215)
        editor.main_splitter.setSizes([max(650, editor.width() - 360), 360])
    editor._apply_theme(editor.theme)
    screen = editor.screen()
    if screen is not None:
        area = screen.availableGeometry()
        editor.resize(min(1380, max(800, area.width() - 30)), min(820, max(600, area.height() - 40)))
    for page in pages:
        page.reflow()


def enable_professional_layout(editor_cls):
    if getattr(editor_cls, '_professional_layout_attached', False):
        return
    editor_cls._professional_layout_attached = True
    original = editor_cls.__init__
    def init(self, *args, **kwargs):
        original(self, *args, **kwargs)
        _install(self)
        from excel_editor_actions import restore_trusted_addins
        restore_trusted_addins(self)
    editor_cls.__init__ = init


enable_professional_layout(ExcelWorkbookWindow)


def _responsive_styles(theme):
    dark = theme != "pearl_day"
    border = "#475569" if dark else "#CBD5E1"
    foreground = "#E2E8F0" if dark else "#0F766E"
    background = "#1E293B" if dark else "#F8FAFC"
    hover = "#334155" if dark else "#CCFBF1"
    return f"""
        QFrame#ProfessionalCommandGroup {{ border: none; border-left: 1px solid {border}; border-radius: 0; }}
        QToolButton#ProfessionalGroupMenu {{ border: none; background: transparent; padding: 6px 1px; color: {foreground}; font-size: 10px; }}
        QToolButton#ProfessionalGroupMenu:hover {{ background: {hover}; border-radius: 7px; }}
        QMenu#ProfessionalGroupPopup {{ background: {background}; color: {foreground}; border: 1px solid {border}; padding: 8px; }}
        QFrame#TopBlendedBar {{ background: {background}; border-bottom: 1px solid {border}; }}
    """


from new_features import enable_new_features
enable_new_features(ExcelWorkbookWindow)


# Preserve new display state without changing the original metadata schema for older fields.
def _enable_extended_sheet_state():
    import project_persistence as persistence
    if getattr(persistence, "_extended_sheet_state", False):
        return
    persistence._extended_sheet_state = True
    collect = persistence._collect_sheet_meta
    load = persistence.load_workbook_meta
    def collect_extended(editor, idx, table, base_dir):
        meta = collect(editor, idx, table, base_dir)
        if isinstance(meta, dict):
            meta["background_fit"] = getattr(table, "bg_fit", "contain")
            meta["background_crop"] = getattr(table, "bg_crop", None)
            meta["number_column_formats"] = getattr(table, "_number_column_formats", {})
            from excel_features import FloatingImageWidget
            from PySide6.QtCore import QBuffer, QByteArray, QIODevice
            import base64
            widgets = table.viewport().findChildren(FloatingImageWidget)
            raw_images = meta.get("floating_images", [])
            for widget, image in zip(widgets, raw_images):
                data = QByteArray()
                buffer = QBuffer(data)
                buffer.open(QIODevice.OpenModeFlag.WriteOnly)
                if widget.orig_pixmap.save(buffer, "PNG"):
                    image["display_png"] = base64.b64encode(bytes(data)).decode("ascii")
                buffer.close()
        return meta
    def load_extended(editor, file_path):
        result = load(editor, file_path)
        import json
        try:
            with open(persistence._meta_path(file_path), "r", encoding="utf-8") as stream:
                raw = json.load(stream)
            for idx, meta in persistence._match_sheets_meta(editor, raw.get("sheets", [])):
                table = editor.sheets_tabs.widget(idx)
                fit = meta.get("background_fit", "contain")
                table.bg_fit = fit if fit in ("contain", "cover", "stretch") else "contain"
                crop = meta.get("background_crop")
                if isinstance(crop, list) and len(crop) == 4 and all(isinstance(v, int) for v in crop):
                    table.bg_crop = crop
                else:
                    table.bg_crop = None
                specs = meta.get("number_column_formats", {})
                table._number_column_formats = {int(k): v for k,v in specs.items()
                    if str(k).isdigit() and isinstance(v,dict) and v.get("kind") in ("thousands","currency","percent","number")}
                from excel_features import FloatingImageWidget
                from PySide6.QtGui import QPixmap
                import base64
                widgets = table.viewport().findChildren(FloatingImageWidget)
                for widget, image in zip(widgets, meta.get("floating_images", [])):
                    encoded = image.get("display_png")
                    if isinstance(encoded, str) and len(encoded) < 32 * 1024 * 1024:
                        pixmap = QPixmap()
                        if pixmap.loadFromData(base64.b64decode(encoded, validate=True), "PNG"):
                            widget.orig_pixmap = pixmap
                            widget._scaled_cache = None
                            widget.update()
                table.viewport().update()
        except FileNotFoundError:
            pass  # No sidecar metadata was saved for this workbook.
        except (OSError, ValueError, TypeError, AttributeError):
            import logging
            logging.getLogger(__name__).exception("Could not restore extended display state")
        return result
    persistence._collect_sheet_meta = collect_extended
    persistence.load_workbook_meta = load_extended

_enable_extended_sheet_state()
