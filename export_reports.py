"""
export_reports.py
منظومة إنشاء وتصدير المستندات والتقارير ومقارنة الأوراق واللصق الذكي:
1) تصدير وإنشاء ملفات Word (.docx) منسقة (عربي RTL / إنجليزي LTR).
2) تصدير PDF احترافي (بالهوامش الحقيقية) + تقارير HTML تنفيذية + حفظ الجدول كصورة PNG.
3) مقارنة ورقتين (Sheet Diff) مع احترام الحماية وتلوين الاختلافات تلقائياً.
4) اللصق الذكي من الحافظة (تحويل نصوص الواتساب والويب المبعثرة إلى جدول دون كسر الأرقام).
"""

from __future__ import annotations

import datetime
import html
import os
import re

from PySide6.QtCore import QMarginsF, QPoint, QSize, Qt
from PySide6.QtGui import QColor, QPageLayout, QPageSize, QTextDocument
from PySide6.QtWidgets import (
    QApplication,
    QComboBox,
    QDialog,
    QFileDialog,
    QFormLayout,
    QMenu,
    QMessageBox,
    QPushButton,
    QTableWidgetItem,
    QVBoxLayout,
)

from excel_features import ROLE_BORDER, ROLE_FORMULA, ROLE_NUMBER_FORMAT, format_number_display
from excel_sheet_widget import build_sheet_html_doc, get_table_margins_mm
from i18n import is_rtl
from theme_icons import get_base_dir, get_dialog_stylesheet, get_icon

try:
    from PySide6.QtPrintSupport import QPrinter
    HAS_PRINTER = True
except ImportError:
    HAS_PRINTER = False

try:
    import docx
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml import OxmlElement, parse_xml
    from docx.oxml.ns import nsdecls
    from docx.shared import Pt, RGBColor
    HAS_DOCX = True
except ImportError:
    HAS_DOCX = False

try:
    from pptx import Presentation
    from pptx.dml.color import RGBColor as PptxRGBColor
    from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
    from pptx.util import Inches, Pt as PptxPt
    HAS_PPTX = True
except ImportError:
    HAS_PPTX = False


EXPORTS_DIR = os.path.join(get_base_dir(), "exports")


def _ensure_exports_dir() -> str:
    os.makedirs(EXPORTS_DIR, exist_ok=True)
    return EXPORTS_DIR


def _resolve_export_path(path: str | None, prefix: str, ext: str) -> str:
    _ensure_exports_dir()
    if not path or not str(path).strip():
        ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        out = os.path.join(EXPORTS_DIR, f"{prefix}_{ts}{ext}")
    else:
        raw = str(path).strip()
        if not os.path.isabs(raw):
            clean_name = os.path.basename(raw) or f"{prefix}{ext}"
            out = os.path.join(EXPORTS_DIR, clean_name)
        else:
            out = raw
    if not out.lower().endswith(ext):
        out += ext
    parent_dir = os.path.dirname(os.path.abspath(out))
    if parent_dir:
        os.makedirs(parent_dir, exist_ok=True)
    return out


def _format_cell_display_text(item) -> str:
    if item is None:
        return ""
    return format_number_display(item.text().strip(), item.data(ROLE_NUMBER_FORMAT))


def _extract_used_table_matrix(table) -> list[list[str]]:
    if table is None:
        return []
    r_lim = min(table.rowCount(), 2000)
    c_lim = min(table.columnCount(), 50)
    coords = [
        (r, c)
        for r in range(r_lim)
        for c in range(c_lim)
        if not table.isRowHidden(r) and not table.isColumnHidden(c)
        and table.item(r, c) and table.item(r, c).text().strip()
    ]
    if not coords:
        return []
    r1, r2 = min(r for r, _ in coords), max(r for r, _ in coords)
    c1, c2 = min(c for _, c in coords), max(c for _, c in coords)
    vis_cols = [c for c in range(c1, c2 + 1) if not table.isColumnHidden(c)]
    matrix = []
    for r in range(r1, r2 + 1):
        if table.isRowHidden(r):
            continue
        matrix.append([_format_cell_display_text(table.item(r, c)) for c in vis_cols])
    return matrix


# ==============================================================================
# 1. إنشاء وتصدير ملفات Word (.docx)
# ==============================================================================

def _set_docx_rtl_paragraph(p, rtl: bool) -> None:
    if not rtl:
        return
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    pPr = p._p.get_or_add_pPr()
    bidi = OxmlElement("w:bidi")
    pPr.append(bidi)


def _set_docx_cell_bg(cell, hex_color: str) -> None:
    clean = hex_color.lstrip("#")
    tcPr = cell._tc.get_or_add_tcPr()
    tcPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{clean}"/>'))


def export_to_word(
    editor,
    path: str | None = None,
    title: str = "",
    content: str = "",
    include_sheet: bool = True,
    custom_rows: list[list[str]] | None = None,
) -> tuple[bool, str]:
    ar = (editor.lang == "ar")
    if not HAS_DOCX:
        msg = "مكتبة python-docx غير مثبتة. شغّل: pip install python-docx" if ar else "Install python-docx: pip install python-docx"
        return False, msg

    try:
        out_path = _resolve_export_path(path, "document", ".docx")
        doc = docx.Document()
        style = doc.styles["Normal"]
        style.font.name = "Tahoma"
        style.font.size = Pt(11)

        doc_title = str(title or "").strip() or ("تقرير جدول البيانات" if ar else "Spreadsheet Report")
        h_p = doc.add_heading(doc_title, level=1)
        _set_docx_rtl_paragraph(h_p, ar)

        meta_p = doc.add_paragraph(f"{'التاريخ:' if ar else 'Date:'} {datetime.datetime.now().strftime('%Y-%m-%d %H:%M')}")
        _set_docx_rtl_paragraph(meta_p, ar)

        clean_content = str(content or "").strip()
        if clean_content:
            for line in clean_content.splitlines():
                if line.strip():
                    p = doc.add_paragraph(line.strip())
                    _set_docx_rtl_paragraph(p, ar)

        rows = custom_rows if custom_rows else (_extract_used_table_matrix(editor.current_table()) if include_sheet else [])
        if rows:
            cols_cnt = max(len(r) for r in rows)
            tbl = doc.add_table(rows=len(rows), cols=cols_cnt)
            tbl.style = "Table Grid"
            tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
            if ar:
                tblPr = tbl._tbl.tblPr
                bidi_v = OxmlElement("w:bidiVisual")
                tblPr.append(bidi_v)

            for r_idx, r_vals in enumerate(rows):
                for c_idx in range(cols_cnt):
                    val = str(r_vals[c_idx]) if c_idx < len(r_vals) else ""
                    cell = tbl.cell(r_idx, c_idx)
                    cell.text = val
                    for p in cell.paragraphs:
                        _set_docx_rtl_paragraph(p, ar)
                        for run in p.runs:
                            run.font.name = "Tahoma"
                            run.font.size = Pt(10)
                            if r_idx == 0:
                                run.bold = True
                                run.font.color.rgb = RGBColor(255, 255, 255)
                    if r_idx == 0:
                        _set_docx_cell_bg(cell, "064E3B")
                    elif r_idx % 2 == 1:
                        _set_docx_cell_bg(cell, "F1F5F9")

        doc.save(out_path)
        return True, out_path
    except PermissionError:
        return False, (
            "تعذر الحفظ لأن الملف مفتوح حالياً في برنامج Word. أغلقه ثم أعد المحاولة."
            if ar else "File is currently open in Word. Close it and try again."
        )
    except Exception as e:
        return False, str(e)


# ==============================================================================
# 1.5 إنشاء وتصدير عرض PowerPoint (.pptx) عبر python-pptx
# ==============================================================================

PPTX_MAX_COLS_PER_SLIDE = 8
PPTX_MAX_ROWS_PER_SLIDE = 12
PPTX_MAX_TABLE_SLIDES = 25


def _set_pptx_rtl_paragraph(paragraph, rtl: bool) -> None:
    if not rtl:
        return
    paragraph.alignment = PP_ALIGN.RIGHT
    try:
        paragraph._p.get_or_add_pPr().set("rtl", "1")
    except Exception:
        pass


def _style_pptx_cell(cell, text: str, rtl: bool, header: bool, bg_hex: str = "") -> None:
    cell.text = str(text or "")
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    try:
        cell.margin_left = Inches(0.05)
        cell.margin_right = Inches(0.05)
        cell.margin_top = Inches(0.02)
        cell.margin_bottom = Inches(0.02)
    except Exception:
        pass
    if bg_hex:
        try:
            cell.fill.solid()
            cell.fill.fore_color.rgb = PptxRGBColor.from_string(bg_hex.lstrip("#"))
        except Exception:
            pass
    for paragraph in cell.text_frame.paragraphs:
        _set_pptx_rtl_paragraph(paragraph, rtl)
        for run in paragraph.runs:
            run.font.name = "Tahoma"
            run.font.size = PptxPt(14 if header else 11)
            if header:
                run.font.bold = True
                run.font.color.rgb = PptxRGBColor(0xFF, 0xFF, 0xFF)


def export_to_pptx(
    editor,
    path: str | None = None,
    title: str = "",
    notes: str = "",
) -> tuple[bool, str]:
    """إنشاء عرض PowerPoint من الورقة النشطة (جدول موزع على شرائح) مع دعم العربية."""
    ar = (editor.lang == "ar")
    if not HAS_PPTX:
        msg = ("مكتبة python-pptx غير مثبتة. شغّل: pip install python-pptx" if ar
               else "Install python-pptx: pip install python-pptx")
        return False, msg
    try:
        out_path = _resolve_export_path(path, "presentation", ".pptx")
        prs = Presentation()
        prs.slide_width = Inches(13.333)
        prs.slide_height = Inches(7.5)
        slide_w, slide_h = prs.slide_width, prs.slide_height

        doc_title = str(title or "").strip() or ("عرض تقديمي" if ar else "Presentation")
        # شريحة العنوان
        title_slide = prs.slides.add_slide(prs.slide_layouts[0])
        title_slide.shapes.title.text = doc_title
        for paragraph in title_slide.shapes.title.text_frame.paragraphs:
            _set_pptx_rtl_paragraph(paragraph, ar)
            for run in paragraph.runs:
                run.font.name = "Tahoma"
        subtitle_parts = [datetime.datetime.now().strftime("%Y-%m-%d %H:%M")]
        clean_notes = str(notes or "").strip()
        if clean_notes:
            subtitle_parts.append(clean_notes[:500])
        try:
            subtitle = title_slide.placeholders[1]
            subtitle.text = "\n".join(subtitle_parts)
            for paragraph in subtitle.text_frame.paragraphs:
                _set_pptx_rtl_paragraph(paragraph, ar)
                for run in paragraph.runs:
                    run.font.name = "Tahoma"
        except Exception:
            pass

        matrix = _extract_used_table_matrix(editor.current_table())
        if matrix:
            has_header = len(matrix) > 1
            header = matrix[0] if has_header else []
            data_rows = matrix[1:] if has_header else matrix
            total_cols = max((len(r) for r in matrix), default=0)
            col_starts = list(range(0, total_cols, PPTX_MAX_COLS_PER_SLIDE))
            slides_added = 0
            truncated = False
            for col_start in col_starts:
                col_end = col_start + PPTX_MAX_COLS_PER_SLIDE
                row_chunks: list[list[list[str]]] = []
                if not data_rows:
                    row_chunks = [[]]
                else:
                    for i in range(0, len(data_rows), PPTX_MAX_ROWS_PER_SLIDE):
                        row_chunks.append(data_rows[i:i + PPTX_MAX_ROWS_PER_SLIDE])
                for chunk_idx, chunk in enumerate(row_chunks):
                    if slides_added >= PPTX_MAX_TABLE_SLIDES:
                        truncated = True
                        break
                    slide = prs.slides.add_slide(prs.slide_layouts[5])
                    slide.shapes.title.text = doc_title
                    for paragraph in slide.shapes.title.text_frame.paragraphs:
                        _set_pptx_rtl_paragraph(paragraph, ar)
                        for run in paragraph.runs:
                            run.font.name = "Tahoma"
                            run.font.size = PptxPt(20)
                            run.font.bold = True
                    page_no = len(prs.slides) - 1
                    slide.shapes.title.text = f"{doc_title} — {page_no}"

                    table_rows = ([header] if has_header else []) + list(chunk)
                    if not table_rows:
                        continue
                    n_cols = max(1, col_end - col_start)
                    left, top = Inches(0.35), Inches(1.25)
                    width = slide_w - Inches(0.7)
                    height = slide_h - Inches(1.65)
                    shape = slide.shapes.add_table(len(table_rows), n_cols, left, top, width, height)
                    tbl = shape.table
                    for r_idx, row_vals in enumerate(table_rows):
                        is_header = has_header and r_idx == 0
                        for c_idx in range(n_cols):
                            src_c = col_start + c_idx
                            val = row_vals[src_c] if src_c < len(row_vals) else ""
                            bg = "064E3B" if is_header else ("F1F5F9" if r_idx % 2 == 0 else "FFFFFF")
                            _style_pptx_cell(tbl.cell(r_idx, c_idx), val, ar, is_header, bg)
                    slides_added += 1
                if truncated:
                    break
            if truncated:
                try:
                    note_slide = prs.slides.add_slide(prs.slide_layouts[5])
                    note_slide.shapes.title.text = "ملاحظة" if ar else "Note"
                    if ar:
                        note_slide.shapes.title.text = "⚠️ تم اقتطاع العرض لطول الجدول؛ صدّر Excel أو PDF لكل الصفوف."
                except Exception:
                    pass

        prs.save(out_path)
        return True, out_path
    except PermissionError:
        return False, (
            "تعذر الحفظ لأن الملف مفتوح حالياً في PowerPoint. أغلقه ثم أعد المحاولة."
            if ar else "File is currently open in PowerPoint. Close it and try again."
        )
    except Exception as e:
        return False, str(e)


# ==============================================================================
# 2. إنشاء وتصدير PDF + تقرير HTML تنفيذي + صورة الجدول
# ==============================================================================

def _build_executive_html(editor, title: str = "", notes: str = "") -> str:
    t = editor.current_table()
    ar = (editor.lang == "ar")
    direction = "rtl" if ar else "ltr"
    rows = _extract_used_table_matrix(t)

    # A generic exporter cannot infer which amounts describe the same metric.
    # Keep all report values in their rows and show only an unambiguous count.
    counted_rows = sum(any(cell.strip() for cell in row) for row in rows)
    kpi_html = ""
    if counted_rows:
        count_label = "الصفوف غير الفارغة" if ar else "Non-empty rows"
        kpi_html = f'<div class="kpis"><div class="kpi"><span>{count_label}</span><b>{counted_rows}</b></div></div>'

    tbl_html = ""
    if rows:
        thead = "".join(f"<th>{html.escape(c)}</th>" for c in rows[0])
        tbody = "".join(
            "<tr>" + "".join(f"<td>{html.escape(c)}</td>" for c in row) + "</tr>"
            for row in rows[1:]
        )
        tbl_html = f"<table><thead><tr>{thead}</tr></thead><tbody>{tbody}</tbody></table>"

    clean_notes = str(notes or "").strip()
    notes_html = f"<div class='notes'>{html.escape(clean_notes).replace(chr(10), '<br>')}</div>" if clean_notes else ""
    rep_title = html.escape(str(title or "").strip() or ("التقرير التنفيذي للجدول" if ar else "Executive Sheet Report"))
    note_border_side = "border-right" if ar else "border-left"

    return f"""<!DOCTYPE html>
<html dir="{direction}">
<head>
<meta charset="utf-8">
<style>
  body {{ font-family: Tahoma, Arial, sans-serif; background:#F8FAFC; color:#0F172A; margin:28px; }}
  .card {{ background:#FFFFFF; border-radius:12px; padding:24px; border:1px solid #CBD5E1; }}
  h1 {{ color:#064E3B; margin:0 0 6px 0; font-size:22px; }}
  .meta {{ color:#64748B; font-size:12px; margin-bottom:18px; }}
  .kpis {{ display:flex; gap:12px; margin-bottom:18px; flex-wrap:wrap; }}
  .kpi {{ flex:1; min-width:120px; background:#ECFDF5; border:1px solid #6EE7B7; border-radius:8px; padding:10px 14px; text-align:center; }}
  .kpi span {{ display:block; font-size:11px; color:#065F46; }}
  .kpi b {{ font-size:16px; color:#0F172A; }}
  .notes {{ background:#F1F5F9; {note_border_side}:4px solid #059669; padding:10px 14px; border-radius:6px; margin-bottom:16px; font-size:13px; }}
  table {{ width:100%; border-collapse:collapse; font-size:12px; }}
  th {{ background:#064E3B; color:#FFFFFF; padding:8px; border:1px solid #047857; }}
  td {{ padding:7px 8px; border:1px solid #CBD5E1; text-align:center; }}
  tr:nth-child(even) td {{ background:#F8FAFC; }}
</style>
</head>
<body>
<div class="card">
  <h1>{rep_title}</h1>
  <div class="meta">{'تاريخ الإنشاء:' if ar else 'Generated:'} {datetime.datetime.now().strftime('%Y-%m-%d %H:%M')}</div>
  {kpi_html}
  {notes_html}
  {tbl_html}
</div>
</body>
</html>"""


def export_to_pdf(editor, path: str | None = None, title: str = "", notes: str = "", rich_report: bool = True) -> tuple[bool, str]:
    ar = (editor.lang == "ar")
    if not HAS_PRINTER:
        return False, "وحدة الطباعة QPrinter غير متوفرة." if ar else "QPrinter unavailable."
    t = editor.current_table()
    if not t:
        return False, "لا توجد ورقة نشطة." if ar else "No active sheet."

    try:
        out_path = _resolve_export_path(path, "report", ".pdf")
        if os.path.exists(out_path):
            try:
                with open(out_path, "ab"):
                    pass
            except PermissionError:
                return False, (
                    "تعذر الحفظ لأن ملف PDF مفتوح حالياً في برنامج آخر. أغلقه ثم أعد المحاولة."
                    if ar else "PDF file is currently open in another app. Close it and retry."
                )

        printer = QPrinter(QPrinter.PrinterMode.HighResolution)
        printer.setOutputFormat(QPrinter.OutputFormat.PdfFormat)
        printer.setOutputFileName(out_path)
        printer.setPageOrientation(QPageLayout.Orientation.Landscape if getattr(editor, "print_landscape", False) else QPageLayout.Orientation.Portrait)
        printer.setPageSize(QPageSize(QPageSize.PageSizeId.A4 if getattr(editor, "print_paper_a4", True) else QPageSize.PageSizeId.Letter))
        ml, mt, mr, mb = get_table_margins_mm(t)
        printer.setPageMargins(QMarginsF(ml, mt, mr, mb), QPageLayout.Unit.Millimeter)

        clean_title = str(title or "").strip()
        clean_notes = str(notes or "").strip()
        if rich_report and (clean_title or clean_notes):
            doc = QTextDocument()
            doc.setHtml(_build_executive_html(editor, clean_title, clean_notes))
        else:
            doc = build_sheet_html_doc(t)
        doc.print_(printer)
        return True, out_path
    except Exception as e:
        return False, str(e)


def export_html_report(editor, path: str | None = None, title: str = "", notes: str = "") -> tuple[bool, str]:
    ar = (editor.lang == "ar")
    try:
        out_path = _resolve_export_path(path, "report", ".html")
        with open(out_path, "w", encoding="utf-8") as f:
            f.write(_build_executive_html(editor, str(title or ""), str(notes or "")))
        return True, out_path
    except PermissionError:
        return False, ("الملف مفتوح حالياً ولا يمكن الكتابة فوقه." if ar else "File is open and cannot be overwritten.")
    except Exception as e:
        return False, str(e)


def export_sheet_png(editor, path: str | None = None) -> tuple[bool, str]:
    ar = (editor.lang == "ar")
    t = editor.current_table()
    if not t:
        return False, "لا توجد ورقة نشطة." if ar else "No active sheet."
    try:
        out_path = _resolve_export_path(path, "sheet", ".png")
        t.clearSelection()
        pix = editor.sheet_card.grab() if hasattr(editor, "sheet_card") else t.grab()
        if pix.isNull() or not pix.save(out_path, "PNG"):
            return False, ("فشل حفظ الصورة في المسار المحدد." if ar else "Failed to save image to destination.")
        return True, out_path
    except Exception as e:
        return False, str(e)


# ==============================================================================
# 3. مقارنة ورقتين (Sheet Diff) + اللصق الذكي من الحافظة
# ==============================================================================

def compare_two_sheets(editor, idx_a: int, idx_b: int, highlight: bool = True) -> dict:
    ar = (editor.lang == "ar")
    ta = editor.sheets_tabs.widget(idx_a)
    tb = editor.sheets_tabs.widget(idx_b)
    if not ta or not tb or idx_a == idx_b:
        return {
            "changed": 0, "added": 0, "removed": 0,
            "summary": "اختر ورقتين مختلفتين للمقارنة." if ar else "Please select two different sheets to compare.",
        }

    if highlight and getattr(tb, "is_locked", False):
        return {
            "changed": 0, "added": 0, "removed": 0,
            "summary": "🔒 الورقة المقارنة محمية بكلمة مرور ولا يمكن تلوينها." if ar else "🔒 Target sheet is password-protected.",
        }

    max_r = min(max(ta.rowCount(), tb.rowCount()), 2000)
    max_c = min(max(ta.columnCount(), tb.columnCount()), 50)
    changed, added, removed = 0, 0, 0

    before = editor._capture_table_state(tb) if highlight else None
    previous_updating = getattr(editor, "_updating", False)
    if highlight:
        editor._updating = True
        if tb.rowCount() < max_r:
            tb.setRowCount(max_r)
        if tb.columnCount() < max_c:
            tb.setColumnCount(max_c)
            tb.refresh_headers()

    try:
        for r in range(max_r):
            for c in range(max_c):
                va = ta.get_raw_cell_text(r, c).strip() if (r < ta.rowCount() and c < ta.columnCount() and ta.item(r, c)) else ""
                vb = tb.get_raw_cell_text(r, c).strip() if (r < tb.rowCount() and c < tb.columnCount() and tb.item(r, c)) else ""
                if va == vb:
                    continue
                if not va and vb:
                    added += 1
                    bg = QColor("#DCFCE7")
                elif va and not vb:
                    removed += 1
                    bg = QColor("#FEE2E2")
                else:
                    changed += 1
                    bg = QColor("#FEF3C7")

                if highlight:
                    it = tb.item(r, c) or QTableWidgetItem("")
                    if tb.item(r, c) is None:
                        tb.setItem(r, c, it)
                    it.setBackground(bg)
                    it.setForeground(QColor("#0F172A"))
    finally:
        if highlight:
            editor._updating = previous_updating
            if (changed + added + removed) > 0 and before is not None:
                editor._push_undo_snapshot(tb, before)
                tb.viewport().update()
                editor.sheets_tabs.setCurrentIndex(idx_b)
                editor.is_modified = True
                if hasattr(editor, "_refresh_contextual_states"):
                    editor._refresh_contextual_states()

    if (changed + added + removed) == 0:
        summary = "الورقتان متطابقتان تماماً بدون أي اختلافات." if ar else "Both sheets are identical with zero differences."
    else:
        summary = (
            f"نتيجة المقارنة:\n• خلايا معدّلة (أصفر): {changed}\n• خلايا مضافة (أخضر): {added}\n• خلايا محذوفة (أحمر): {removed}"
            if ar else
            f"Diff Result:\n• Modified (Yellow): {changed}\n• Added (Green): {added}\n• Removed (Red): {removed}"
        )
    return {"changed": changed, "added": added, "removed": removed, "summary": summary}


class SheetDiffDialog(QDialog):
    def __init__(self, editor, parent=None):
        super().__init__(parent or editor)
        self.editor = editor
        ar = (editor.lang == "ar")
        self.setWindowTitle("🔍 مقارنة ورقتين (Sheet Diff)" if ar else "🔍 Compare Sheets (Diff)")
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft if is_rtl(editor.lang) else Qt.LayoutDirection.LeftToRight)
        self.setFixedSize(380, 190)
        self.setStyleSheet(get_dialog_stylesheet(editor.theme))

        names = [editor.sheets_tabs.tabText(i) for i in range(editor.sheets_tabs.count())]
        v = QVBoxLayout(self)
        form = QFormLayout()
        self.ca = QComboBox(self)
        self.cb = QComboBox(self)
        self.ca.addItems(names)
        self.cb.addItems(names)
        if len(names) > 1:
            self.cb.setCurrentIndex(1)
        form.addRow("الورقة الأصلية:" if ar else "Base Sheet:", self.ca)
        form.addRow("الورقة المقارنة:" if ar else "Target Sheet:", self.cb)
        v.addLayout(form)

        b_go = QPushButton("مقارنة وتلوين الاختلافات ✓" if ar else "Compare & Highlight ✓", self)
        b_go.clicked.connect(self._run)
        v.addWidget(b_go)

    def _run(self) -> None:
        res = compare_two_sheets(self.editor, self.ca.currentIndex(), self.cb.currentIndex(), True)
        QMessageBox.information(self, "مقارنة" if self.editor.lang == "ar" else "Diff", res["summary"])
        self.accept()


def _split_smart_line(ln: str) -> list[str]:
    if "\t" in ln:
        return [p.strip() for p in ln.split("\t")]
    if "|" in ln:
        return [p.strip() for p in ln.strip("|").split("|")]
    if " - " in ln:
        return [p.strip() for p in ln.split(" - ")]
    if "،" in ln or ", " in ln:
        return [p.strip() for p in re.split(r"،|,\s+", ln)]
    if "," in ln and not re.fullmatch(r"[-+]?\d{1,3}(?:,\d{3})+(?:\.\d+)?", ln.strip()):
        return [p.strip() for p in ln.split(",")]
    if ":" in ln:
        return [p.strip() for p in ln.split(":", 1)]
    return [p.strip() for p in re.split(r"\s{2,}", ln)]


def smart_paste_clipboard_to_table(editor) -> None:
    """تحويل النصوص المنسوخة المبعثرة (واتساب، ويب، أعمدة) إلى جدول مرتب بضغطة زر."""
    ar = (editor.lang == "ar")
    raw = QApplication.clipboard().text().strip()
    if not raw:
        QMessageBox.information(editor, "لصق ذكي" if ar else "Smart Paste", "الحافظة فارغة." if ar else "Clipboard is empty.")
        return

    if not editor._check_not_locked():
        return
    t = editor.current_table()
    if not t:
        return

    lines = [ln.strip() for ln in raw.splitlines() if ln.strip()]
    parsed_rows: list[list[str]] = []
    for ln in lines:
        parts = _split_smart_line(ln)
        if any(parts):
            parsed_rows.append(parts)

    if not parsed_rows:
        return

    sr, sc = max(0, t.currentRow()), max(0, t.currentColumn())
    max_cols = max(len(r) for r in parsed_rows)
    if sr + len(parsed_rows) >= t.rowCount():
        t.setRowCount(sr + len(parsed_rows) + 10)
    if sc + max_cols >= t.columnCount():
        t.setColumnCount(sc + max_cols + 4)
        t.refresh_headers()

    before = editor._capture_table_state(t)
    editor._updating = True
    try:
        for r_off, row_vals in enumerate(parsed_rows):
            is_hdr = (r_off == 0 and len(parsed_rows) > 1)
            for c_off in range(max_cols):
                val = row_vals[c_off] if c_off < len(row_vals) else ""
                r, c = sr + r_off, sc + c_off
                it = QTableWidgetItem(val)
                if val.startswith("="):
                    it.setData(ROLE_FORMULA, val)
                if is_hdr:
                    it.setBackground(QColor("#1E3A8A"))
                    it.setForeground(QColor("#FFFFFF"))
                    f = it.font()
                    f.setBold(True)
                    it.setFont(f)
                else:
                    it.setBackground(QColor("#EFF6FF") if r_off % 2 == 1 else QColor("#FFFFFF"))
                    it.setForeground(QColor("#0F172A"))
                it.setData(ROLE_BORDER, {"edges": ["top", "bottom", "left", "right"], "color": "#CBD5E1", "width": 1.0, "style": "solid"})
                t.setItem(r, c, it)
        t.recalculate_all()
        t.refresh_duplicates_cache()
        t.resizeColumnsToContents()
        for c in range(sc, sc + max_cols):
            t.setColumnWidth(c, max(100, min(280, t.columnWidth(c) + 18)))
    finally:
        editor._updating = False
    editor._push_undo_snapshot(t, before)
    editor.is_modified = True
    if hasattr(editor, "_refresh_contextual_states"):
        editor._refresh_contextual_states()


# ==============================================================================
# 4. الربط بالمحرر والذكاء الاصطناعي (بسطرين فقط)
# ==============================================================================

def _ask_and_export(editor, kind: str) -> None:
    ar = (editor.lang == "ar")
    saved_prefix = "تم الحفظ:\n" if ar else "Saved:\n"
    if kind == "word":
        p, _ = QFileDialog.getSaveFileName(editor, "تصدير إلى Word" if ar else "Export Word", "report.docx", "Word (*.docx)")
        if p:
            ok, res = export_to_word(editor, p)
            QMessageBox.information(editor, "Word", f"{saved_prefix}{res}" if ok else res)
    elif kind == "pdf":
        p, _ = QFileDialog.getSaveFileName(editor, "تصدير إلى PDF" if ar else "Export PDF", "report.pdf", "PDF (*.pdf)")
        if p:
            ok, res = export_to_pdf(editor, p)
            QMessageBox.information(editor, "PDF", f"{saved_prefix}{res}" if ok else res)
    elif kind == "html":
        p, _ = QFileDialog.getSaveFileName(editor, "تقرير HTML" if ar else "HTML Report", "report.html", "HTML (*.html)")
        if p:
            ok, res = export_html_report(editor, p)
            QMessageBox.information(editor, "HTML", f"{saved_prefix}{res}" if ok else res)
    elif kind == "png":
        p, _ = QFileDialog.getSaveFileName(editor, "صورة الجدول" if ar else "Sheet Image", "sheet.png", "PNG (*.png)")
        if p:
            ok, res = export_sheet_png(editor, p)
            QMessageBox.information(editor, "PNG", f"{saved_prefix}{res}" if ok else res)
    elif kind == "pptx":
        p, _ = QFileDialog.getSaveFileName(editor, "تصدير إلى PowerPoint" if ar else "Export PowerPoint", "presentation.pptx", "PowerPoint (*.pptx)")
        if p:
            ok, res = export_to_pptx(editor, p)
            QMessageBox.information(editor, "PowerPoint", f"{saved_prefix}{res}" if ok else res)
    elif kind == "fast_xlsx":
        p, _ = QFileDialog.getSaveFileName(editor, "تصدير Excel سريع" if ar else "Fast Excel Export", "workbook.xlsx", "Excel (*.xlsx)")
        if p:
            ok, res = _export_fast_xlsx(editor, p)
            QMessageBox.information(editor, "Excel", f"{saved_prefix}{res}" if ok else res)


def _open_export_menu(editor, anchor_btn: QPushButton) -> None:
    ar = (editor.lang == "ar")
    menu = QMenu(editor)
    a_word = menu.addAction("📄 تصدير إلى Word (.docx)" if ar else "📄 Export to Word (.docx)")
    a_pdf = menu.addAction("📕 تصدير PDF احترافي" if ar else "📕 Export Professional PDF")
    a_pptx = menu.addAction("🎞️ تصدير عرض PowerPoint (.pptx)" if ar else "🎞️ Export PowerPoint (.pptx)")
    a_html = menu.addAction("🌐 تقرير HTML تنفيذي" if ar else "🌐 Executive HTML Report")
    a_png = menu.addAction("🖼️ حفظ الجدول كصورة PNG" if ar else "🖼️ Save Sheet as PNG")
    a_fast = menu.addAction("⚡ تصدير Excel سريع (قيم ومعادلات)" if ar else "⚡ Fast Excel Export (values & formulas)")
    menu.addSeparator()
    a_paste = menu.addAction("📋 لصق ذكي من الحافظة -> جدول" if ar else "📋 Smart Paste Clipboard -> Table")
    a_diff = menu.addAction("🔍 مقارنة ورقتين (Sheet Diff)" if ar else "🔍 Compare Two Sheets")

    chosen = menu.exec(anchor_btn.mapToGlobal(QPoint(0, anchor_btn.height() + 4)))
    if chosen == a_word: _ask_and_export(editor, "word")
    elif chosen == a_pdf: _ask_and_export(editor, "pdf")
    elif chosen == a_pptx: _ask_and_export(editor, "pptx")
    elif chosen == a_html: _ask_and_export(editor, "html")
    elif chosen == a_png: _ask_and_export(editor, "png")
    elif chosen == a_fast: _ask_and_export(editor, "fast_xlsx")
    elif chosen == a_paste: smart_paste_clipboard_to_table(editor)
    elif chosen == a_diff: SheetDiffDialog(editor, editor).exec()


def _ai_export_word(ed, act: dict) -> None:
    ar = (ed.lang == "ar")
    ok, res = export_to_word(
        ed,
        act.get("filename"),
        str(act.get("title") or ""),
        str(act.get("content") or ""),
        bool(act.get("include_sheet", True)),
        act.get("rows") if isinstance(act.get("rows"), list) else None,
    )
    if hasattr(ed, "ai_panel"):
        lbl = ("تم إنشاء ملف Word:" if ar else "Word file created:") if ok else ""
        ed.ai_panel._append_bubble("assistant" if ok else "error", f"📄 {lbl}\n{res}".strip())


def _ai_export_pdf(ed, act: dict) -> None:
    ar = (ed.lang == "ar")
    ok, res = export_to_pdf(ed, act.get("filename"), str(act.get("title") or ""), str(act.get("notes") or ""))
    if hasattr(ed, "ai_panel"):
        lbl = ("تم إنشاء ملف PDF:" if ar else "PDF file created:") if ok else ""
        ed.ai_panel._append_bubble("assistant" if ok else "error", f"📕 {lbl}\n{res}".strip())


def _ai_export_html(ed, act: dict) -> None:
    ar = (ed.lang == "ar")
    ok, res = export_html_report(ed, act.get("filename"), str(act.get("title") or ""), str(act.get("notes") or ""))
    if hasattr(ed, "ai_panel"):
        lbl = ("تم إنشاء تقرير HTML:" if ar else "HTML report created:") if ok else ""
        ed.ai_panel._append_bubble("assistant" if ok else "error", f"🌐 {lbl}\n{res}".strip())


def _export_fast_xlsx(editor, path: str) -> tuple[bool, str]:
    ar = (editor.lang == "ar")
    try:
        from fast_xlsx import export_workbook_fast_xlsx
        out = export_workbook_fast_xlsx(editor, path)
        return True, out
    except PermissionError:
        return False, ("تعذر الحفظ لأن الملف مفتوح في Excel. أغلقه ثم أعد المحاولة." if ar
                       else "File is open in Excel. Close it and try again.")
    except Exception as e:
        return False, str(e)


def _ai_export_pptx(ed, act: dict) -> None:
    ar = (ed.lang == "ar")
    ok, res = export_to_pptx(ed, act.get("filename"), str(act.get("title") or ""), str(act.get("notes") or ""))
    if hasattr(ed, "ai_panel"):
        lbl = ("تم إنشاء عرض PowerPoint:" if ar else "PowerPoint created:") if ok else ""
        ed.ai_panel._append_bubble("assistant" if ok else "error", f"🎞️ {lbl}\n{res}".strip())


def _ai_export_fast_xlsx(ed, act: dict) -> None:
    ar = (ed.lang == "ar")
    ok, res = _export_fast_xlsx(ed, str(act.get("filename") or "workbook.xlsx"))
    if hasattr(ed, "ai_panel"):
        lbl = ("تم تصدير Excel سريعاً:" if ar else "Fast Excel export created:") if ok else ""
        ed.ai_panel._append_bubble("assistant" if ok else "error", f"⚡ {lbl}\n{res}".strip())


def _ai_compare_sheets(ed, act: dict) -> None:
    ar = (ed.lang == "ar")
    n1 = str(act.get("sheet1") or "").strip()
    n2 = str(act.get("sheet2") or "").strip()
    tab_names = [ed.sheets_tabs.tabText(i).strip() for i in range(ed.sheets_tabs.count())]
    i1 = tab_names.index(n1) if (n1 and n1 in tab_names) else (0 if not n1 else -1)
    i2 = tab_names.index(n2) if (n2 and n2 in tab_names) else ((1 if len(tab_names) > 1 else 0) if not n2 else -1)
    if i1 < 0 or i2 < 0:
        msg = "لم يتم العثور على اسم الورقة المطلوبة للمقارنة." if ar else "Requested sheet name not found for comparison."
        if hasattr(ed, "ai_panel"):
            ed.ai_panel._append_bubble("error", msg)
        return
    res = compare_two_sheets(ed, i1, i2, True)
    if hasattr(ed, "ai_panel"):
        ed.ai_panel._append_bubble("assistant", res["summary"])


def _attach_export_ui(editor) -> None:
    ar = (editor.lang == "ar")
    btn = QPushButton("📤 تقارير ومستندات" if ar else "📤 Export & Docs", editor)
    btn.setProperty("class", "RibbonBtn")
    btn._icon_name = "save_as"
    btn._custom_key = "export_docs_btn"
    btn.setIcon(get_icon("save_as"))
    btn.setIconSize(QSize(17, 17))
    btn.clicked.connect(lambda: _open_export_menu(editor, btn))
    editor.btn_export_docs = btn
    if hasattr(editor, "_icon_buttons"):
        editor._icon_buttons.append(btn)

    try:
        ins_r1 = editor.ribbon_pages[1].layout().itemAt(0).layout()
        ins_r1.insertWidget(max(0, ins_r1.count() - 1), editor._wrap_group([btn]))
    except Exception:
        pass

    if hasattr(editor, "_command_registry"):
        editor._command_registry.extend([
            ("تصدير وورد word docx", lambda: _ask_and_export(editor, "word")),
            ("تصدير بي دي اف pdf", lambda: _ask_and_export(editor, "pdf")),
            ("تصدير بوربوينت powerpoint pptx", lambda: _ask_and_export(editor, "pptx")),
            ("تصدير اكسل سريع xlsx", lambda: _ask_and_export(editor, "fast_xlsx")),
            ("تقرير ويب html", lambda: _ask_and_export(editor, "html")),
            ("مقارنة ورقتين sheet diff", lambda: SheetDiffDialog(editor, editor).exec()),
            ("لصق ذكي smart paste", lambda: smart_paste_clipboard_to_table(editor)),
        ])


def enable_export_reports(editor_cls) -> None:
    """تفعيل إنشاء وتصدير Word / PDF / HTML ومقارنة الأوراق بسطرين فقط."""
    if getattr(editor_cls, "_export_reports_attached", False):
        return
    editor_cls._export_reports_attached = True

    try:
        from ai_bridge import register_ai_tool
    except ImportError:
        try:
            from ai_pro_addon import register_ai_tool
        except ImportError:
            register_ai_tool = None

    if register_ai_tool is not None:
        register_ai_tool("export_word", "إنشاء وحفظ مستند Word (.docx) منسق من الجدول أو من نص مخصص",
                         {"title": "عنوان المستند", "content": "نص إضافي", "include_sheet": True, "filename": "report.docx"}, _ai_export_word)
        register_ai_tool("export_pdf", "إنشاء وحفظ ملف PDF احترافي للجدول أو كتقرير",
                         {"title": "عنوان التقرير", "notes": "ملاحظات", "filename": "report.pdf"}, _ai_export_pdf)
        register_ai_tool("export_html_report", "إنشاء تقرير HTML تنفيذي أنيق",
                         {"title": "عنوان التقرير", "notes": "ملخص", "filename": "report.html"}, _ai_export_html)
        register_ai_tool("export_pptx", "إنشاء عرض PowerPoint (.pptx) من الورقة النشطة مع دعم العربية",
                         {"title": "عنوان العرض", "notes": "ملاحظات", "filename": "presentation.pptx"}, _ai_export_pptx)
        register_ai_tool("export_xlsx_fast", "تصدير سريع للمصنف بصيغة xlsx عبر xlsxwriter (قيم ومعادلات بدون تنسيقات)",
                         {"filename": "workbook.xlsx"}, _ai_export_fast_xlsx)
        register_ai_tool("compare_sheets", "مقارنة ورقتين وتلوين الخلايا المختلفة",
                         {"sheet1": "ورقة 1", "sheet2": "ورقة 2"}, _ai_compare_sheets)

    orig_init = editor_cls.__init__
    orig_settings = editor_cls._on_settings_updated

    def wrapped_init(self, *args, **kwargs):
        orig_init(self, *args, **kwargs)
        _attach_export_ui(self)

    def wrapped_settings(self, new_settings: dict):
        orig_settings(self, new_settings)
        if hasattr(self, "btn_export_docs"):
            self.btn_export_docs.setText("📤 تقارير ومستندات" if self.lang == "ar" else "📤 Export & Docs")

    editor_cls.__init__ = wrapped_init
    editor_cls._on_settings_updated = wrapped_settings
