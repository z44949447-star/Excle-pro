"""Only wholly new capabilities. Existing tools remain in their original modules."""
from copy import deepcopy
from PySide6.QtCore import Qt
from PySide6.QtWidgets import QDialog, QVBoxLayout, QHBoxLayout, QListWidget, QPushButton, QInputDialog, QMessageBox


def capture_view(editor):
    table = editor.current_table()
    if table is None:
        return None
    return {
        'sheet': editor.sheets_tabs.currentIndex(),
        'sheet_name': editor.sheets_tabs.tabText(editor.sheets_tabs.currentIndex()),
        'row': table.currentRow(), 'col': table.currentColumn(),
        'zoom': round(table.zoom_factor * 100),
        'vertical_scroll': table.verticalScrollBar().value(),
        'horizontal_scroll': table.horizontalScrollBar().value(),
        'hidden_rows': [r for r in range(table.rowCount()) if table.isRowHidden(r)],
        'hidden_cols': [c for c in range(table.columnCount()) if table.isColumnHidden(c)],
        'frozen_rows': table.frozen_rows, 'frozen_cols': table.frozen_cols,
        'frozen_row_idx': table._frozen_row_idx,
        'direction': 'rtl' if table.layoutDirection() == Qt.LayoutDirection.RightToLeft else 'ltr',
        'grid': table.showGrid(), 'headers': not table.horizontalHeader().isHidden(),
        'formula_bar': not editor.formula_bar_frame.isHidden() if hasattr(editor, 'formula_bar_frame') else True,
        'mode': table.view_mode, 'ruler': table.show_ruler,
        'filter_state': deepcopy(list(getattr(table, '_adv_filter_hidden', set()))),
    }


def restore_view(editor, state):
    if not isinstance(state, dict):
        raise ValueError('Invalid saved view')
    name = state.get('sheet_name')
    index = next((i for i in range(editor.sheets_tabs.count()) if editor.sheets_tabs.tabText(i) == name), -1)
    if index < 0 and not name:
        index = int(state.get('sheet', -1))
    if not 0 <= index < editor.sheets_tabs.count():
        raise ValueError('ورقة العرض المحفوظ لم تعد موجودة / Saved view sheet no longer exists')
    # Validate the entire payload before changing tabs or any display state.
    table = editor.sheets_tabs.widget(index)
    if table is None:
        raise ValueError('Saved view has no worksheet')
    state = dict(state)
    for key, default in [('row', 0), ('col', 0), ('zoom', 100),
                         ('vertical_scroll', 0), ('horizontal_scroll', 0),
                         ('frozen_rows', 0), ('frozen_cols', 0), ('frozen_row_idx', 0)]:
        value = state.get(key, default)
        if isinstance(value, bool) or not isinstance(value, (int, str)):
            raise ValueError('Invalid saved view field: ' + key)
        try:
            state[key] = int(value)
        except (ValueError, TypeError, OverflowError) as error:
            raise ValueError('Invalid saved view field: ' + key) from error
    for key in ('hidden_rows', 'hidden_cols', 'filter_state'):
        values = state.get(key, [])
        if not isinstance(values, (list, tuple)) or any(type(v) is not int for v in values):
            raise ValueError('Invalid saved view field: ' + key)
    for key in ('grid', 'headers', 'formula_bar', 'ruler'):
        if key in state and not isinstance(state[key], bool):
            raise ValueError('Invalid saved view field: ' + key)
    editor.sheets_tabs.setCurrentIndex(index)
    table = editor.current_table()
    rows = {r for r in state.get('hidden_rows', []) if isinstance(r, int) and 0 <= r < table.rowCount()}
    cols = {c for c in state.get('hidden_cols', []) if isinstance(c, int) and 0 <= c < table.columnCount()}
    table.setUpdatesEnabled(False)
    try:
        for r in range(table.rowCount()): table.setRowHidden(r, r in rows)
        for c in range(table.columnCount()): table.setColumnHidden(c, c in cols)
        table.setLayoutDirection(Qt.LayoutDirection.RightToLeft if state.get('direction') == 'rtl' else Qt.LayoutDirection.LeftToRight)
        table.setShowGrid(bool(state.get('grid', True)))
        table.horizontalHeader().setVisible(bool(state.get('headers', True)))
        table.verticalHeader().setVisible(bool(state.get('headers', True)))
        table.view_mode = state.get('mode') if state.get('mode') in ('normal', 'page_layout', 'page_break') else 'normal'
        table.show_ruler = bool(state.get('ruler', False))
        table.set_freeze_panes(int(state.get('frozen_rows', 0)), int(state.get('frozen_cols', 0)), int(state.get('frozen_row_idx', 0)))
        zoom = max(50, min(200, int(state.get('zoom', 100))))
        table.apply_zoom(zoom)
        if hasattr(editor, 'zoom_slider'): editor.zoom_slider.setValue(zoom)
        table.setCurrentCell(max(0, min(table.rowCount()-1, int(state.get('row', 0)))), max(0, min(table.columnCount()-1, int(state.get('col', 0)))))
        table.verticalScrollBar().setValue(int(state.get('vertical_scroll', 0)))
        table.horizontalScrollBar().setValue(int(state.get('horizontal_scroll', 0)))
        if hasattr(editor, 'formula_bar_frame'): editor.formula_bar_frame.setVisible(bool(state.get('formula_bar', True)))
        table._adv_filter_hidden = {r for r in state.get('filter_state', []) if 0 <= r < table.rowCount()}
        table.sync_frozen_overlays()
    finally:
        table.setUpdatesEnabled(True)
    editor._notify_state_changed()


class CustomViewsDialog(QDialog):
    def __init__(self, editor):
        super().__init__(editor)
        self.editor = editor
        self.setWindowTitle('طرق العرض المخصصة / Custom Views')
        self.resize(460, 330)
        self.list = QListWidget(self)
        layout = QVBoxLayout(self); layout.addWidget(self.list)
        row = QHBoxLayout(); layout.addLayout(row)
        for text, callback in [('حفظ / Save', self.save_current), ('تطبيق / Apply', self.apply_selected), ('حذف / Delete', self.delete_selected)]:
            button = QPushButton(text, self); button.clicked.connect(callback); row.addWidget(button)
        self.list.itemDoubleClicked.connect(lambda *_: self.apply_selected())
        self.reload()

    def reload(self):
        self.list.clear(); self.list.addItems(sorted(getattr(self.editor, '_custom_views', {})))

    def save_current(self):
        name, ok = QInputDialog.getText(self, 'حفظ العرض / Save View', 'اسم العرض / Name:')
        if not ok or not name.strip(): return
        if not hasattr(self.editor, '_custom_views'): self.editor._custom_views = {}
        if name.strip() in self.editor._custom_views and QMessageBox.question(self, 'استبدال / Replace', 'استبدال العرض الموجود؟ / Replace existing view?') != QMessageBox.StandardButton.Yes: return
        self.editor._custom_views[name.strip()] = capture_view(self.editor)
        self.editor.is_modified = True; self.reload()

    def apply_selected(self):
        if self.list.currentItem() is None: return
        try: restore_view(self.editor, self.editor._custom_views[self.list.currentItem().text()])
        except (ValueError, TypeError, KeyError) as error: QMessageBox.warning(self, 'العرض / View', str(error))

    def delete_selected(self):
        if self.list.currentItem() is None: return
        self.editor._custom_views.pop(self.list.currentItem().text(), None)
        self.editor.is_modified = True; self.reload()


def enable_new_features(editor_cls):
    if getattr(editor_cls, '_new_features_attached', False): return
    editor_cls._new_features_attached = True
    original = editor_cls.__init__
    def init(self, *args, **kwargs):
        self._custom_views = {}
        original(self, *args, **kwargs)
        button = self._make_raw_btn('طرق عرض مخصصة / Custom Views', 'view_page', lambda: CustomViewsDialog(self).exec())
        self._custom_views_button = button
        group = self._wrap_group([button], 'طرق عرض مخصصة / Custom Views')
        page = self.ribbon_pages[7]
        if hasattr(page, 'groups'):
            from excel_editor import ResponsiveGroup
            wrapped = ResponsiveGroup(group, page)
            page.groups.append(wrapped); page.row.insertWidget(page.row.count()-1, wrapped); page.reflow()
        else: page.layout().addWidget(group)
        self._command_registry.append(('طرق العرض المخصصة custom views', button.click))
    editor_cls.__init__ = init
