"""Entry point with actionable dependency errors, before creating Qt widgets."""
import importlib.util
import sys
from pathlib import Path


def main():
    if sys.version_info < (3, 10):
        print('يلزم Python 3.10 أو أحدث، بنسخة 64-bit.')
        return 1
    required = {'PySide6': 'PySide6', 'openpyxl': 'openpyxl', 'requests': 'requests'}
    missing = [package for module, package in required.items() if importlib.util.find_spec(module) is None]
    if missing:
        print('مكتبات أساسية غير مثبتة: ' + ', '.join(missing))
        print('ثبّت المكتبات الأساسية: python -m pip install PySide6 openpyxl requests')
        print('للميزات الإضافية: python -m pip install duckdb python-docx pypdf')
        return 1
    try:
        from PySide6.QtWidgets import QApplication
        from app_stability import install_stability_hooks
        from front_side import TransparentOverlayApp, get_initial_image
        app = QApplication(sys.argv)
        install_stability_hooks('ExcelWorkbookApp')
        window = TransparentOverlayApp(get_initial_image())
        window.show()
        return app.exec()
    except Exception:
        import traceback
        details = traceback.format_exc()
        print('تعذر بدء التطبيق. تفاصيل التشخيص:')
        print(details)
        try:
            (Path(__file__).resolve().parent / 'startup_error.txt').write_text(details, encoding='utf-8')
        except OSError:
            pass
        return 1


if __name__ == '__main__':
    sys.exit(main())
