# -*- coding: utf-8 -*-
"""Единые стили и вспомогательные функции для студенческих документов ООО «КорсаЛогик»."""
from __future__ import annotations

import datetime
import io
import os
import re
import shutil
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# Спокойные студенческие цвета (без фиолетового корпоративного глянца)
FONT_DOCX = "Times New Roman"
FONT_XLSX = "Calibri"

COLOR_TEXT = RGBColor(0x11, 0x11, 0x11)
COLOR_HEAD = RGBColor(0x1F, 0x38, 0x64)   # тёмно-синий строгий заголовок
COLOR_MUTE = RGBColor(0x55, 0x55, 0x55)

HEX_TBL_HDR = "E9EDF4"     # спокойная светло-серо-синяя шапка таблицы
HEX_TBL_SUB = "F4F6F9"
HEX_BORDER = "A6A6A6"
HEX_RULE = "BFBFBF"

PROJECT_LINE = "ООО «КорсаЛогик» · OIBAS_KORSALOGIC_T1 · группа 11ОБ-397"
STUDENT_NAME = "Ситников Артём Денисович"
STUDENT_SHORT = "Ситников А. Д."


# ---------------------------------------------------------------------------
# Очистка метаданных OOXML (docProps) — без следов генераторов
# ---------------------------------------------------------------------------
def scrub_ooxml_metadata(path: Path) -> None:
    """Очищает служебные поля docProps/core.xml и docProps/app.xml в .docx/.xlsx/.pptx."""
    if not path.exists() or path.suffix.lower() not in {".docx", ".xlsx", ".pptx"}:
        return
    tmp = path.with_suffix(path.suffix + ".tmp")
    with zipfile.ZipFile(path, "r") as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "docProps/core.xml":
                data = (
                    b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                    b'<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
                    b'xmlns:dc="http://purl.org/dc/elements/1.1/" '
                    b'xmlns:dcterms="http://purl.org/dc/terms/" '
                    b'xmlns:dcmitype="http://purl.org/dc/dcmitype/" '
                    b'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
                    b"<dc:title/><dc:subject/><dc:creator/><cp:keywords/><dc:description/>"
                    b"<cp:lastModifiedBy/><cp:revision>1</cp:revision>"
                    b"</cp:coreProperties>"
                )
            elif item.filename == "docProps/app.xml":
                if path.suffix.lower() == ".docx":
                    app = "Microsoft Office Word"
                elif path.suffix.lower() == ".xlsx":
                    app = "Microsoft Excel"
                else:
                    app = "Microsoft Office PowerPoint"
                data = (
                    f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                    f'<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" '
                    f'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
                    f"<Application>{app}</Application><Company/>"
                    f"</Properties>"
                ).encode("utf-8")
            zi = zipfile.ZipInfo(item.filename, date_time=(2026, 12, 7, 10, 0, 0))
            zi.compress_type = zipfile.ZIP_DEFLATED
            zout.writestr(zi, data)
    shutil.move(tmp, path)


# ---------------------------------------------------------------------------
# Вспомогательные функции DOCX
# ---------------------------------------------------------------------------
def _set_rfonts(rPr, font_name: str = FONT_DOCX) -> None:
    rf = rPr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts")
        rPr.insert(0, rf)
    for k in ("ascii", "hAnsi", "cs", "eastAsia"):
        rf.set(qn(f"w:{k}"), font_name)


def set_run_font(run, size: float | None = None, bold: bool | None = None,
                 italic: bool | None = None, color: RGBColor | None = None) -> None:
    run.font.name = FONT_DOCX
    if size is not None:
        run.font.size = Pt(size)
    if bold is not None:
        run.bold = bold
    if italic is not None:
        run.italic = italic
    if color is not None:
        run.font.color.rgb = color
    rPr = run._element.get_or_add_rPr()
    _set_rfonts(rPr, FONT_DOCX)


def set_cell_shading(cell, hex_color: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    for old in tcPr.findall(qn("w:shd")):
        tcPr.remove(old)
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top: int = 75, bottom: int = 75, left: int = 110, right: int = 110) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = tcPr.find(qn("w:tcMar"))
    if tcMar is None:
        tcMar = OxmlElement("w:tcMar")
        tcPr.append(tcMar)
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        el = tcMar.find(qn(f"w:{side}"))
        if el is None:
            el = OxmlElement(f"w:{side}")
            tcMar.append(el)
        el.set(qn("w:w"), str(val))
        el.set(qn("w:type"), "dxa")


def set_table_borders(table, color: str = HEX_BORDER, sz: str = "4") -> None:
    tblPr = table._tbl.tblPr
    for old in tblPr.findall(qn("w:tblBorders")):
        tblPr.remove(old)
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:right w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideV w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f"</w:tblBorders>"
    )
    tblPr.append(borders)


def add_page_number_field(paragraph) -> None:
    run = paragraph.add_run("Стр. ")
    set_run_font(run, size=9, color=COLOR_MUTE)
    fld1 = parse_xml(f'<w:fldSimple {nsdecls("w")} w:instr="PAGE"/>')
    paragraph._p.append(fld1)
    run2 = paragraph.add_run(" из ")
    set_run_font(run2, size=9, color=COLOR_MUTE)
    fld2 = parse_xml(f'<w:fldSimple {nsdecls("w")} w:instr="NUMPAGES"/>')
    paragraph._p.append(fld2)


def configure_student_doc(doc: Document, code: str, title_short: str, *,
                          margins=(2.0, 2.0, 2.5, 1.5), first_line_indent: float = 0.0) -> None:
    """Настраивает страницу A4, стили и аккуратные колонтитулы без картинок."""
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(margins[0])
    sec.bottom_margin = Cm(margins[1])
    sec.left_margin = Cm(margins[2])
    sec.right_margin = Cm(margins[3])
    sec.header_distance = Cm(0.8)
    sec.footer_distance = Cm(0.8)

    for st in doc.styles:
        try:
            st.font.name = FONT_DOCX
            rPr = st._element.get_or_add_rPr()
            _set_rfonts(rPr, FONT_DOCX)
        except Exception:
            pass

    normal = doc.styles["Normal"]
    normal.font.name = FONT_DOCX
    normal.font.size = Pt(12)
    normal.font.color.rgb = COLOR_TEXT
    normal.paragraph_format.line_spacing = 1.15
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.space_after = Pt(5)
    normal.paragraph_format.first_line_indent = Cm(first_line_indent)

    for hname, sz, sb, sa in (
        ("Heading 1", 14, 12, 5),
        ("Heading 2", 12.5, 9, 4),
    ):
        if hname in doc.styles:
            st = doc.styles[hname]
            st.font.name = FONT_DOCX
            st.font.size = Pt(sz)
            st.font.bold = True
            st.font.color.rgb = COLOR_HEAD
            st.paragraph_format.space_before = Pt(sb)
            st.paragraph_format.space_after = Pt(sa)
            st.paragraph_format.first_line_indent = Cm(0)
            st.paragraph_format.keep_with_next = True

    # Чистые колонтитулы
    sec.different_first_page_header_footer = False
    hdr = sec.header
    for p in hdr.paragraphs[1:]:
        p._element.getparent().remove(p._element)
    hp = hdr.paragraphs[0]
    hp.clear()
    hp.alignment = WD_ALIGN_PARAGRAPH.LEFT
    hp.paragraph_format.space_after = Pt(2)
    hp.paragraph_format.first_line_indent = Cm(0)
    hr = hp.add_run(f"ООО «КорсаЛогик» · Сквозной проект ОИБАС · {code} {title_short}")
    set_run_font(hr, size=9, color=COLOR_MUTE)
    pPr = hp._p.get_or_add_pPr()
    for old in pPr.findall(qn("w:pBdr")):
        pPr.remove(old)
    pPr.append(parse_xml(
        f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="4" w:space="2" w:color="{HEX_RULE}"/></w:pBdr>'
    ))

    ftr = sec.footer
    for p in ftr.paragraphs[1:]:
        p._element.getparent().remove(p._element)
    fp = ftr.paragraphs[0]
    fp.clear()
    fp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    fp.paragraph_format.space_before = Pt(2)
    fp.paragraph_format.first_line_indent = Cm(0)
    fr = fp.add_run(f"Учебный проект · {STUDENT_SHORT}, гр. 11ОБ-397   |   ")
    set_run_font(fr, size=9, color=COLOR_MUTE)
    add_page_number_field(fp)


def create_student_doc(code: str, version: str, date_str: str, title: str,
                       filename: str, subtitle: str = "") -> Document:
    """Создаёт новый .docx со стандартной шапкой и таблицей метаданных (для qa_check.py)."""
    doc = Document()
    configure_student_doc(doc, code, title)

    # Надзаголовок и заголовок документа
    p_k = doc.add_paragraph()
    p_k.paragraph_format.space_after = Pt(2)
    r_k = p_k.add_run(f"{code} · {title.upper()}")
    set_run_font(r_k, size=10, bold=True, color=COLOR_MUTE)

    p_t = doc.add_paragraph()
    p_t.paragraph_format.space_after = Pt(4)
    r_t = p_t.add_run(title)
    set_run_font(r_t, size=16, bold=True, color=COLOR_HEAD)

    if subtitle:
        p_s = doc.add_paragraph()
        p_s.paragraph_format.space_after = Pt(8)
        r_s = p_s.add_run(subtitle)
        set_run_font(r_s, size=11, italic=True, color=COLOR_MUTE)

    # Таблица 0: метаданные документа (строго совместима с qa_check.py)
    meta_rows = [
        ("Код / редакция", f"{code} · {version} · {date_str}"),
        ("Организация / проект", PROJECT_LINE),
        ("Ответственный участник", STUDENT_NAME),
        ("Файл", filename),
    ]
    tbl = doc.add_table(rows=len(meta_rows), cols=2)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl, color=HEX_BORDER, sz="4")
    widths = [Cm(5.0), Cm(12.0)]
    for i, (k, v) in enumerate(meta_rows):
        row = tbl.rows[i]
        for j, text in enumerate((k, v)):
            cell = row.cells[j]
            cell.width = widths[j]
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            set_cell_margins(cell, 55, 55, 95, 95)
            if j == 0:
                set_cell_shading(cell, HEX_TBL_SUB)
            p = cell.paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.08
            r = p.add_run(text)
            set_run_font(r, size=10, bold=(j == 0), color=COLOR_TEXT)

    sp = doc.add_paragraph()
    sp.paragraph_format.space_after = Pt(4)
    return doc


def add_heading(doc: Document, text: str, level: int = 1) -> None:
    h = doc.add_heading(text, level=level)
    for r in h.runs:
        set_run_font(r, size=(14 if level == 1 else 12.5), bold=True, color=COLOR_HEAD)


def add_p(doc: Document, text: str, *, bold_prefix: str = "", space_after: float = 5,
          italic: bool = False, size: float = 12) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.15
    if bold_prefix:
        rb = p.add_run(bold_prefix)
        set_run_font(rb, size=size, bold=True, italic=italic, color=COLOR_TEXT)
    if text:
        r = p.add_run(text)
        set_run_font(r, size=size, italic=italic, color=COLOR_TEXT)


def add_bullets(doc: Document, items: list[str], *, size: float = 11.5) -> None:
    for item in items:
        p = doc.add_paragraph(style="List Bullet")
        p.paragraph_format.space_after = Pt(3)
        p.paragraph_format.line_spacing = 1.12
        if " — " in item and len(item.split(" — ", 1)[0]) <= 45:
            head, rest = item.split(" — ", 1)
            r1 = p.add_run(head + " — ")
            set_run_font(r1, size=size, bold=True, color=COLOR_TEXT)
            r2 = p.add_run(rest)
            set_run_font(r2, size=size, color=COLOR_TEXT)
        else:
            r = p.add_run(item)
            set_run_font(r, size=size, color=COLOR_TEXT)


def add_table(doc: Document, headers: list[str], rows: list[list[str]],
              col_widths_cm: list[float] | None = None, font_size: float = 10.0) -> None:
    tbl = doc.add_table(rows=len(rows) + 1, cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl, color=HEX_BORDER, sz="4")

    # Заголовок таблицы (повтор на новой странице)
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))
    trPr.append(OxmlElement("w:cantSplit"))

    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        if col_widths_cm:
            cell.width = Cm(col_widths_cm[j])
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        set_cell_shading(cell, HEX_TBL_HDR)
        set_cell_margins(cell, 70, 70, 85, 85)
        p = cell.paragraphs[0]
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 1.05
        r = p.add_run(str(h))
        set_run_font(r, size=font_size, bold=True, color=COLOR_HEAD)

    for i, row_data in enumerate(rows):
        row = tbl.rows[i + 1]
        r_trPr = row._tr.get_or_add_trPr()
        r_trPr.append(OxmlElement("w:cantSplit"))
        for j, val in enumerate(row_data):
            cell = row.cells[j]
            if col_widths_cm:
                cell.width = Cm(col_widths_cm[j])
            cell.vertical_alignment = WD_ALIGN_VERTICAL.TOP
            set_cell_margins(cell, 60, 60, 85, 85)
            p = cell.paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.08
            r = p.add_run(str(val))
            set_run_font(r, size=font_size, bold=(j == 0 and len(str(val)) <= 20), color=COLOR_TEXT)

    sp = doc.add_paragraph()
    sp.paragraph_format.space_after = Pt(4)


def add_figure(doc: Document, img_path: Path, caption: str, width_cm: float = 16.5) -> None:
    if not img_path.exists():
        add_p(doc, f"[Схема: {img_path.name} — файл не найден]", italic=True)
        return
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(4)
    p_img.paragraph_format.space_after = Pt(2)
    p_img.paragraph_format.keep_with_next = True
    run = p_img.add_run()
    run.add_picture(str(img_path), width=Cm(width_cm))

    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_after = Pt(6)
    rc = p_cap.add_run(caption)
    set_run_font(rc, size=10, italic=True, color=COLOR_MUTE)


def add_history_table(doc: Document, entries: list[tuple[str, str, str]]) -> None:
    add_heading(doc, "История редакций", level=1)
    add_table(doc, ["Версия", "Дата", "Содержание изменения"], [list(e) for e in entries],
              col_widths_cm=[2.2, 2.8, 12.0], font_size=10.0)


# ---------------------------------------------------------------------------
# Вспомогательные функции XLSX (аккуратный студенческий стиль)
# ---------------------------------------------------------------------------
THIN_SIDE = Side(style="thin", color="A6A6A6")
CELL_BORDER = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
FILL_HDR = PatternFill("solid", fgColor="D9E1F2")
FILL_SUB = PatternFill("solid", fgColor="F2F4F8")
FILL_TOTAL = PatternFill("solid", fgColor="EDEDED")

FONT_TITLE = Font(name=FONT_XLSX, size=13, bold=True, color="1F3864")
FONT_SUBTITLE = Font(name=FONT_XLSX, size=10, italic=True, color="555555")
FONT_HDR = Font(name=FONT_XLSX, size=10, bold=True, color="1F3864")
FONT_CELL = Font(name=FONT_XLSX, size=10, bold=False, color="111111")
FONT_CELL_BOLD = Font(name=FONT_XLSX, size=10, bold=True, color="111111")


def style_xlsx_sheet(ws, title: str, headers: list[str], rows: list[list],
                     col_widths: list[float], *, subtitle: str = "ООО «КорсаЛогик» · Сквозной проект ОИБАС · OIBAS_KORSALOGIC_T1",
                     freeze_row: int = 5, bold_first_col: bool = True, last_row_total: bool = False) -> None:
    ws.views.sheetView[0].showGridLines = True
    ws.cell(1, 1, title).font = FONT_TITLE
    ws.cell(2, 1, subtitle).font = FONT_SUBTITLE

    hdr_row = 4
    for j, h in enumerate(headers, start=1):
        c = ws.cell(hdr_row, j, h)
        c.font = FONT_HDR
        c.fill = FILL_HDR
        c.border = CELL_BORDER
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[hdr_row].height = 26

    for idx, row_vals in enumerate(rows):
        r = hdr_row + 1 + idx
        is_tot = last_row_total and (idx == len(rows) - 1)
        max_lines = 1
        for j, val in enumerate(row_vals, start=1):
            c = ws.cell(r, j, val)
            c.border = CELL_BORDER
            if is_tot:
                c.fill = FILL_TOTAL
                c.font = FONT_CELL_BOLD
            else:
                c.fill = PatternFill(fill_type=None)
                c.font = FONT_CELL_BOLD if (bold_first_col and j == 1) else FONT_CELL
            is_num = isinstance(val, (int, float)) or (isinstance(val, str) and val.startswith("="))
            c.alignment = Alignment(
                horizontal=("right" if (is_num and not str(val).startswith("=IF")) else "left"),
                vertical="top",
                wrap_text=True,
            )
            w_chars = col_widths[j - 1] if j - 1 < len(col_widths) else 18
            sval = str(val or "")
            est_lines = sum(max(1, (len(line) + int(max(w_chars - 2, 8)) - 1) // int(max(w_chars - 2, 8))) for line in sval.splitlines() or [""])
            if est_lines > max_lines:
                max_lines = est_lines
        ws.row_dimensions[r].height = max(20, min(140, max_lines * 14.5 + 6))

    for j, w in enumerate(col_widths, start=1):
        ws.column_dimensions[get_column_letter(j)].width = w
    if freeze_row:
        ws.freeze_panes = f"A{freeze_row}"
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0


def retheme_existing_workbook(wb, *, bold_first_col: bool = True) -> None:
    """Переоформляет существующую книгу .xlsx в спокойный студенческий вид, не трогая формулы и данные."""
    for ws in wb.worksheets:
        ws.views.sheetView[0].showGridLines = True
        for r in range(1, ws.max_row + 1):
            is_title = r == 1
            is_sub = r == 2
            row_vals = [ws.cell(r, c).value for c in range(1, ws.max_column + 1)]
            if not any(v is not None for v in row_vals):
                continue
            # Определяем шапку таблицы по первой непустой ячейке в строках 3..4 или заливке
            first_cell = ws.cell(r, 1)
            old_fill = ""
            if first_cell.fill and first_cell.fill.fill_type == "solid" and first_cell.fill.fgColor:
                old_fill = str(first_cell.fill.fgColor.rgb or "")
            is_hdr = (r in (3, 4) and ws.cell(r, 2).value is not None) or ("1E1040" in old_fill or "F1EBFF" in old_fill)
            is_total = isinstance(first_cell.value, str) and first_cell.value.strip().upper().startswith("ИТОГО")

            for c in range(1, ws.max_column + 1):
                cell = ws.cell(r, c)
                if is_title:
                    cell.font = FONT_TITLE
                    cell.fill = PatternFill(fill_type=None)
                elif is_sub:
                    cell.font = FONT_SUBTITLE
                    cell.fill = PatternFill(fill_type=None)
                elif is_hdr:
                    cell.font = FONT_HDR
                    cell.fill = FILL_HDR
                    cell.border = CELL_BORDER
                    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                else:
                    if cell.value is not None or (
                        cell.border and any([getattr(cell.border.top, "style", None), getattr(cell.border.left, "style", None)])
                    ):
                        cell.border = CELL_BORDER
                    if is_total:
                        cell.fill = FILL_TOTAL
                        cell.font = FONT_CELL_BOLD
                    else:
                        cell.fill = PatternFill(fill_type=None)
                        cell.font = FONT_CELL_BOLD if (bold_first_col and c == 1 and cell.value is not None) else FONT_CELL
                    if cell.alignment:
                        cell.alignment = Alignment(
                            horizontal=cell.alignment.horizontal or "left",
                            vertical="top",
                            wrap_text=True,
                        )
                    else:
                        cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
        ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
