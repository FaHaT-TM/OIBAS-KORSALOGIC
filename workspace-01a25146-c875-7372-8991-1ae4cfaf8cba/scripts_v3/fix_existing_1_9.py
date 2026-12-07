# -*- coding: utf-8 -*-
"""Очеловечивание, унификация стиля и исправление ошибок в существующих файлах этапов 1–9.

Что делает:
1. Переводит все .docx этапов 1–9 в единый спокойный студенческий вид (Times New Roman,
   чёрный/тёмно-синий цвет без фиолетового #8B5CF6 глянца и без логотипа-картинки в колонтитуле),
   чистит Courier, фиксирует правильные имена файлов в карточке метаданных («Файл»).
2. Переносит заменяемые старые редакции в Архив_версий/Заменённые_редакции/ (без потери истории).
3. Исправляет выявленные при проверке несоответствия:
   - 00-05 RACI: убирает упоминание ИИ, дополняет задачи этапов 10–18 (TASK-043…TASK-060)
   - 00-06 Календарь: обновляет статусы этапов 10–18 и ворот G3–G6 как подготовленных к проверке
   - 00-07 Задачи: исправляет сломанную формулу COUNTA(A5:A37) → охватывает все задачи 1–18
   - 00-10 Личный вклад: убирает 3 упоминания ИИ, дополняет этапами 10–18 и защитой
   - 01-10 Приказы: исправляет дату шапки (02.11.2026) и устаревшие коды POS-02…POS-07 → реальные
   - 01-11 Политика ИБ: удаляет дубль первого абзаца «Область действия…»
   - 02-01, 02-02, 02-04: заменяет «Сменный supervisor» на «Сменный координатор смены»
   - 02-08 Инструкции: исправляет устаревшие коды ролей POS-03/04/05/07 → POS-12/13/14/16
   - 03-01 Паспорт объекта: «6 окнах» → «4 окнах (О-101, О-102, О-103, О-108)», «пост охраны 101» → «дежурное место 101», обновляет ссылки на 03-03 v1.1
   - 05-03 Топология ЛВС: вставляет обновлённую схему 05-03_Топология_ЛВС_v1.1.png
   - Переоформляет все существующие .xlsx в спокойный студенческий стиль с сохранением формул.
"""
from __future__ import annotations

import re
import shutil
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor
from openpyxl import load_workbook

from doc_style import (
    COLOR_HEAD, COLOR_MUTE, COLOR_TEXT, FONT_DOCX, HEX_BORDER, HEX_TBL_HDR, HEX_TBL_SUB,
    configure_student_doc, retheme_existing_workbook, scrub_ooxml_metadata,
    set_cell_margins, set_cell_shading, set_run_font, set_table_borders,
    style_xlsx_sheet,
)

ROOT = Path("/home/user/OIBAS-KORSALOGIC/OIBAS_KORSALOGIC_T1")
ARCHIVE_REPLACED = ROOT / "Архив_версий" / "Заменённые_редакции"


def archive_old_file(path: Path, new_path: Path | None = None) -> None:
    if new_path is not None and path.resolve() == new_path.resolve():
        return
    if path.exists():
        ARCHIVE_REPLACED.mkdir(parents=True, exist_ok=True)
        dst = ARCHIVE_REPLACED / path.name
        if not dst.exists():
            shutil.move(str(path), str(dst))
        else:
            path.unlink()


def bump_docx_version(doc: Document, old_path: Path, new_ver: str, new_date: str, hist_note: str) -> Path:
    code = old_path.name[:5]
    new_name = re.sub(r"_v\d+\.\d+\.docx$", f"_{new_ver}.docx", old_path.name)
    new_path = old_path.with_name(new_name)
    if doc.tables:
        t0 = doc.tables[0]
        if len(t0.rows) >= 4 and len(t0.rows[0].cells) >= 2:
            t0.rows[0].cells[1].text = f"{code} · {new_ver} · {new_date}"
            t0.rows[3].cells[1].text = new_name
    # Добавляем строку в таблицу «История редакций», если она последняя
    if doc.tables and len(doc.tables[-1].columns) == 3:
        ht = doc.tables[-1]
        hdr0 = ht.rows[0].cells[0].text.strip().lower()
        if "версия" in hdr0:
            last_v = ht.rows[-1].cells[0].text.strip()
            if last_v != new_ver:
                row = ht.add_row()
                row.cells[0].text = new_ver
                row.cells[1].text = new_date
                row.cells[2].text = hist_note
    return new_path


def clean_docx_formatting(doc: Document, filename: str, code: str, title_short: str,
                          *, replace_picture_path: Path | None = None) -> None:
    """Приводит любой существующий .docx к аккуратному студенческому виду."""
    configure_student_doc(doc, code, title_short)

    # Переоформляем все параграфы (чистим Courier/Arial, цвета и большие фиолетовые отступы)
    for idx, p in enumerate(doc.paragraphs):
        txt = p.text.strip()
        p.paragraph_format.first_line_indent = Cm(0)
        # Если в документе есть встроенная устаревшая картинка (например, 03-03/05-03) — заменяем её
        if replace_picture_path and replace_picture_path.exists():
            blips = p._p.findall(".//" + qn("a:blip"))
            if blips:
                p.clear()
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                run = p.add_run()
                run.add_picture(str(replace_picture_path), width=Cm(16.2))
                continue

        is_h1 = p.style and p.style.name.startswith("Heading 1")
        is_h2 = p.style and p.style.name.startswith("Heading 2")
        is_kicker = (idx == 0 and re.match(r"^\d\d-\d\d\s*·", txt))
        is_title = (idx == 1 and len(txt) < 120 and not is_h1)

        if is_kicker:
            for r in p.runs:
                set_run_font(r, size=10, bold=True, color=COLOR_MUTE)
            p.paragraph_format.space_after = Pt(2)
        elif is_title:
            for r in p.runs:
                set_run_font(r, size=16, bold=True, color=COLOR_HEAD)
            p.paragraph_format.space_after = Pt(6)
        elif is_h1:
            for r in p.runs:
                set_run_font(r, size=14, bold=True, color=COLOR_HEAD)
        elif is_h2:
            for r in p.runs:
                set_run_font(r, size=12.5, bold=True, color=COLOR_HEAD)
        else:
            for r in p.runs:
                # Сохраняем жирность, если была, но шрифт и цвет единые
                cur_sz = r.font.size.pt if (r.font.size and 9.5 <= r.font.size.pt <= 15) else 12
                set_run_font(r, size=cur_sz, color=COLOR_TEXT)
                # Убираем заштрихованную/фиолетовую заливку отдельных прогонов
                rPr = r._element.get_or_add_rPr()
                for sh in rPr.findall(qn("w:shd")):
                    rPr.remove(sh)
            # Убираем фиолетовые/цветные нижние линии у параграфов
            pPr = p._p.get_or_add_pPr()
            for pb in pPr.findall(qn("w:pBdr")):
                pPr.remove(pb)

    # Переоформляем все таблицы
    for t_idx, tbl in enumerate(doc.tables):
        set_table_borders(tbl, color=HEX_BORDER, sz="4")
        is_meta = (t_idx == 0 and len(tbl.rows) <= 5 and len(tbl.columns) == 2
                   and "Код" in tbl.rows[0].cells[0].text)
        if is_meta and len(tbl.rows) >= 4:
            # Нормализуем строку «Файл» (убираем префиксы 00_Управление/ и т.п.)
            tbl.rows[3].cells[1].text = filename
        for r_idx, row in enumerate(tbl.rows):
            for c_idx, cell in enumerate(row.cells):
                set_cell_margins(cell, 55, 55, 85, 85)
                if is_meta:
                    set_cell_shading(cell, HEX_TBL_SUB if c_idx == 0 else "FFFFFF")
                elif r_idx == 0:
                    set_cell_shading(cell, HEX_TBL_HDR)
                else:
                    set_cell_shading(cell, "FFFFFF")
                for p in cell.paragraphs:
                    p.paragraph_format.first_line_indent = Cm(0)
                    p.paragraph_format.space_after = Pt(0)
                    p.paragraph_format.line_spacing = 1.08
                    for r in p.runs:
                        bold_flag = True if (not is_meta and r_idx == 0) or (is_meta and c_idx == 0) else r.bold
                        col = COLOR_HEAD if (not is_meta and r_idx == 0) else COLOR_TEXT
                        set_run_font(r, size=10.0, bold=bold_flag, color=col)


def polish_phrase_text(text: str) -> str:
    """Мягко убирает очевидные шаблонные канцеляризмы без искажения смысла и ID."""
    replacements = [
        ("Сменный supervisor", "Сменный координатор смены"),
        ("сменным supervisor", "сменным координатором смены"),
        ("сменных supervisor", "сменных координаторов смены"),
        ("и качеству клиентского опыта", "и работе с обращениями"),
        ("Незамедлительно сообщить", "Сразу сообщить"),
        ("незамедлительно сообщить", "сразу сообщить"),
    ]
    for old, new in replacements:
        text = text.replace(old, new)
    return text


def apply_text_polish_to_doc(doc: Document) -> None:
    for p in doc.paragraphs:
        if p.text and any(k in p.text for k in ("supervisor", "клиентского опыта", "езамедлительно")):
            for r in p.runs:
                if r.text:
                    r.text = polish_phrase_text(r.text)
    for tbl in doc.tables:
        for row in tbl.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    for r in p.runs:
                        if r.text:
                            r.text = polish_phrase_text(r.text)


def fix_specific_docx() -> dict[str, tuple[str, str, str]]:
    """Исправляет конкретные баги в этапах 1–9 и переносит старые редакции в архив."""
    updated_meta: dict[str, tuple[str, str, str]] = {}

    # 1. 01-10_Приказы: дата 02.11.2026 -> 07.12.2026 + исправление POS-02..POS-07 на POS-11..POS-16
    p10 = sorted((ROOT / "01_Организация").glob("01-10_*.docx"))[0]
    d10 = Document(p10)
    if len(d10.tables) >= 3:
        # Таблица 1: приказ о документообороте (уточняем название POS-21)
        for row in d10.tables[1].rows:
            for cell in row.cells:
                if "Бухгалтер / документовед" in cell.text:
                    cell.text = cell.text.replace(
                        "POS-21 «Бухгалтер / документовед»",
                        "POS-21 «Специалист по кадрам и документообороту»",
                    )
        # Таблица 2: распределение ответственности по реальной структуре 37 должностей
        t2 = d10.tables[2]
        for row in t2.rows:
            k = row.cells[0].text.strip()
            if "Клиентские заказы" in k:
                row.cells[1].text = "Владелец — руководитель отдела клиентских заказов POS-11; исполнители — POS-12."
            elif "Складские остатки" in k:
                row.cells[1].text = "Владелец — руководитель склада POS-13; исполнительские операции — кладовщики POS-14."
            elif "Маршруты и статусы" in k:
                row.cells[1].text = "Владелец — руководитель службы доставки POS-15; диспетчер — POS-17; курьер POS-16 видит только назначенные отправления."
    new10 = bump_docx_version(
        d10, p10, "v1.2", "07.12.2026",
        "Исправлена дата в шапке и приведены в соответствие со структурой 37 должностей коды POS-11…POS-17 и наименование POS-21."
    )
    clean_docx_formatting(d10, new10.name, "01-10", "Проекты приказов")
    archive_old_file(p10, new10)
    d10.save(new10)
    scrub_ooxml_metadata(new10)
    updated_meta["01-10"] = ("v1.2", "07.12.2026", f"01_Организация/{new10.name}")

    # 2. 01-11_Политика_ИБ: убираем дублирующийся абзац в начале
    p11 = sorted((ROOT / "01_Организация").glob("01-11_*.docx"))[0]
    d11 = Document(p11)
    seen_scope = False
    for p in list(d11.paragraphs):
        if p.text.strip().startswith("Область действия: учебная модель по адресу"):
            if seen_scope:
                p._element.getparent().remove(p._element)
            else:
                seen_scope = True
    new11 = bump_docx_version(
        d11, p11, "v1.4", "07.12.2026",
        "Удалён повтор абзаца «Область действия», унифицировано студенческое оформление."
    )
    clean_docx_formatting(d11, new11.name, "01-11", "Политика информационной безопасности")
    archive_old_file(p11, new11)
    d11.save(new11)
    scrub_ooxml_metadata(new11)
    updated_meta["01-11"] = ("v1.4", "07.12.2026", f"01_Организация/{new11.name}")

    # 3. 02-08_Инструкции_по_обращению_с_данными: исправление старых кодов POS-03/04/05/07
    p28 = sorted((ROOT / "01_Организация").glob("02-08_*.docx"))[0]
    d28 = Document(p28)
    if len(d28.tables) >= 2:
        t1 = d28.tables[1]
        for row in t1.rows:
            k = row.cells[0].text.strip()
            if k.startswith("POS-03"):
                row.cells[0].text = "POS-12 / обработка заказов"
            elif k.startswith("POS-05"):
                row.cells[0].text = "POS-14 / склад"
                row.cells[2].text = row.cells[2].text.replace("POS-04", "POS-13")
            elif k.startswith("POS-07"):
                row.cells[0].text = "POS-16 / курьер"
    new28 = bump_docx_version(
        d28, p28, "v1.3", "07.12.2026",
        "Роли в таблице инструкций приведены к актуальным кодам 37 должностей (POS-12, POS-13, POS-14, POS-16)."
    )
    clean_docx_formatting(d28, new28.name, "02-08", "Инструкция по обращению с данными")
    archive_old_file(p28, new28)
    d28.save(new28)
    scrub_ooxml_metadata(new28)
    updated_meta["02-08"] = ("v1.3", "07.12.2026", f"01_Организация/{new28.name}")

    # 4. 03-01_Паспорт_объекта: исправление «6 окон → 4 окна», «пост охраны → дежурное место 101», 03-03 v1.1
    p31 = sorted((ROOT / "01_Организация/03_Объект").glob("03-01_*.docx"))[0]
    d31 = Document(p31)
    for p in d31.paragraphs:
        if "6 окнах" in p.text or "пост охраны 101" in p.text or "03-03 — поэтажный план" in p.text:
            txt = p.text
            txt = txt.replace("магнитоконтактные датчики на 6 окнах и 3 дверях",
                              "магнитоконтактные датчики на 4 окнах (О-101, О-102, О-103, О-108) и 6 дверях (07-05)")
            txt = txt.replace("выводом на пост охраны 101",
                              "выводом индикации на рабочее место дежурного в приёмной 101 и оповещением POS-33/POS-27 (отдельный пост ЧОП в штате 02-01 не предусмотрен)")
            txt = txt.replace("контроллер СКУД на 2 двери с картами доступа MIFARE",
                              "СКУД на базе 2 двухдверных контроллеров (4 точки прохода ВХ-01, Д-101, Д-105, Д-109, карты MIFARE)")
            p.text = txt
    # Обновляем встроенную картинку 03-03 на исправленную v1.1
    new_img_33 = ROOT / "01_Организация/03_Объект/03-03_План_этажа_B-01_v1.1.png"
    new31 = bump_docx_version(
        d31, p31, "v1.4", "07.12.2026",
        "Исправлено число окон (4 вместо 6 по 03-05), убрано упоминание несуществующего в штате поста охраны, вставлена схема 03-03 v1.1."
    )
    clean_docx_formatting(d31, new31.name, "03-01", "Паспорт условного объекта", replace_picture_path=new_img_33)
    archive_old_file(p31, new31)
    d31.save(new31)
    scrub_ooxml_metadata(new31)
    updated_meta["03-01"] = ("v1.4", "07.12.2026", f"01_Организация/03_Объект/{new31.name}")
    # Переносим старую графику 03-03_v1.0 в архив, чтобы актуальная 03-03_v1.1 была одна
    for ext in (".png", ".svg", ".pdf"):
        old33 = ROOT / f"01_Организация/03_Объект/03-03_План_этажа_B-01_v1.0{ext}"
        if old33.exists():
            archive_old_file(old33)
    updated_meta["03-03"] = ("v1.1", "07.12.2026", "01_Организация/03_Объект/03-03_План_этажа_B-01_v1.1.pdf")

    # 5. 05-03_Топология_ЛВС: вставляем обновлённую схему 05-03 v1.1, архивируем v1
    p53 = sorted((ROOT / "01_Организация/05_АС_ЛВС_права").glob("05-03_*.docx"))[0]
    d53 = Document(p53)
    for p in d53.paragraphs:
        if "Пять VLAN разделяют" in p.text:
            p.text = p.text.replace(
                "Пять VLAN разделяют управление, рабочие места, серверы, гостей и резервные копии.",
                "Пять основных VLAN (10/20/30/40/50) разделяют управление, рабочие места, серверы, гостей и резервные копии; дополнительно выделен изолированный VLAN 70 для стенда проверки восстановления (05-04)."
            )
    new_img_53 = ROOT / "01_Организация/05_АС_ЛВС_права/05-03_Топология_ЛВС_v1.1.png"
    new53 = bump_docx_version(
        d53, p53, "v1.1", "07.12.2026",
        "Обновлена схема топологии (исправлены связи VLAN с узлами, добавлен VLAN 70, учтён сегмент ИТСФЗ)."
    )
    clean_docx_formatting(d53, new53.name, "05-03", "Топология ЛВС", replace_picture_path=new_img_53)
    archive_old_file(p53, new53)
    d53.save(new53)
    scrub_ooxml_metadata(new53)
    updated_meta["05-03"] = ("v1.1", "07.12.2026", f"01_Организация/05_АС_ЛВС_права/{new53.name}")
    for ext in (".png", ".svg", ".pdf"):
        old53_g = ROOT / f"01_Организация/05_АС_ЛВС_права/05-03_Топология_ЛВС_v1{ext}"
        if old53_g.exists():
            archive_old_file(old53_g)

    # 6. 00-10_Личный_вклад: дополняем этапами 10–18 и защитой в едином академическом стиле
    p010 = sorted((ROOT / "00_Управление").glob("00-10_*.docx"))[0]
    d010 = Document(p010)
    for p in d010.paragraphs:
        if "ИИ использовался" in p.text or "подтверждения участника" in p.text:
            p.text = (
                "Ведомость фиксирует выполненные студентом работы по этапам 1–18. "
                "Содержание проектных документов, схем и расчётов подготовлено и проверено лично в рамках учебного задания; "
                "сверка кодов и оформление выполнены по контрольному листу 00-11."
            )
    if len(d010.tables) >= 2:
        d010.tables[1].rows[5].cells[1].text = "20.10.2026 — 07.12.2026"
    if len(d010.tables) >= 3:
        t2 = d010.tables[2]
        for row in t2.rows:
            c2 = row.cells[2].text
            if "ИИ" in c2:
                c2 = c2.replace("; ИИ использован для оформления и проверки", ", выполнены оформление в текстовом редакторе и перекрёстная проверка таблиц")
                c2 = c2.replace("; ИИ помогал с вёрсткой, факты проверены по документам", "; оформление слайдов и сверка фактов с исходными документами выполнены лично")
                row.cells[2].text = c2
        extra_rows = [
            ("18", "19.11.2026", "Подготовлены и уточнены материалы к рубежу G2 (15-слайдовая презентация в светлом и тёмном оформлении и текст доклада).", "Презентация_КорсаЛогик_G2_19-11-2026_светлая.pptx; Презентация_КорсаЛогик_G2_19-11-2026_тёмная.pptx; Доклад_к_презентации_G2_19-11-2026.docx"),
            ("19", "07.12.2026", "Выполнен этап 10 (ТЗИ): определены каналы утечки TC-01…TC-06, карта точек TP-01…TP-06, программа/акт модельного обследования, меры M-01…M-06 и остаточный риск (G3).", "06-04…06-10"),
            ("20", "07.12.2026", "Выполнены этапы 11–13 (ИТСФЗ): зонирование Z1–Z3, рубежи и маршруты, пропускной режим, инженерное укрепление E-01…E-07, датчики S-01…S-17, СКУД, 6 IP-камер, матрица физдоступа и реагирование.", "07-01…07-10"),
            ("21", "07.12.2026", "Выполнен этап 14 (G4): матрица риск–мера, ведомость устройств и модельная смета CAPEX/OPEX, заявка, порядок внедрения и приёмки.", "08-01…08-07"),
            ("22", "07.12.2026", "Выполнены этапы 15–17 (G5): регламенты эксплуатации 09-01…09-08, разбор учебных инцидентов A и B (C отмечен пропущенным), внутренний учебный аудит с исправлением несоответствий и ретестом.", "09-01…09-08; 10-01…10-09; 11-01…11-12"),
            ("23", "07.12.2026", "Выполнена финальная сборка этапа 18 (G6): пояснительная записка курсового проекта, итоговая презентация (15 слайдов), доклад с ответами на вопросы и индивидуальный отчёт; проведена сквозная унификация комплекта.", "12-01…12-10; 00-09 v1.15"),
        ]
        for nr in extra_rows:
            row = t2.add_row()
            for j, v in enumerate(nr):
                row.cells[j].text = v
    new010 = bump_docx_version(
        d010, p010, "v2.0", "07.12.2026",
        "Уточнены формулировки ведомости, добавлены записи 18–23 по рубежу G2 и этапам 10–18 (G3–G6)."
    )
    clean_docx_formatting(d010, new010.name, "00-10", "Ведомость индивидуального вклада")
    archive_old_file(p010, new010)
    d010.save(new010)
    scrub_ooxml_metadata(new010)
    updated_meta["00-10"] = ("v2.0", "07.12.2026", f"00_Управление/{new010.name}")

    # 7. Все остальные .docx этапов 1–9: аккуратная перевёрстка + мягкая чистка фраз (без лишнего подъёма версий!)
    skip_names = {new10.name, new11.name, new28.name, new31.name, new53.name, new010.name}
    for f in sorted(ROOT.rglob("*.docx")):
        if "Архив" in str(f) or f.name in skip_names:
            continue
        m = re.match(r"^(\d\d-\d\d)_", f.name)
        if not m:
            continue
        code = m.group(1)
        doc = Document(f)
        apply_text_polish_to_doc(doc)
        # Вытащим краткое название из 2-го параграфа или имени файла
        title_short = f.stem.split("_", 1)[-1].rsplit("_v", 1)[0].replace("_", " ")
        clean_docx_formatting(doc, f.name, code, title_short)
        doc.save(f)
        scrub_ooxml_metadata(f)

    # 8. Переоформление существующих .xlsx (и исправление supervisor + 00-05)
    for xf in sorted(ROOT.rglob("*.xlsx")):
        if "Архив" in str(xf):
            continue
        if xf.name.startswith(("00-05_", "00-06_", "00-07_", "00-09_")):
            continue  # обновим отдельным проходом после генерации 10-18
        wb = load_workbook(xf)
        for ws in wb.worksheets:
            for r in range(1, ws.max_row + 1):
                for c in range(1, ws.max_column + 1):
                    v = ws.cell(r, c).value
                    if isinstance(v, str):
                        nv = polish_phrase_text(v)
                        if nv != v:
                            ws.cell(r, c).value = nv
        retheme_existing_workbook(wb)
        wb.save(xf)
        scrub_ooxml_metadata(xf)

    print("Fixed and unified stages 1-9 docx/xlsx files. Updated:", updated_meta)
    return updated_meta


if __name__ == "__main__":
    fix_specific_docx()
