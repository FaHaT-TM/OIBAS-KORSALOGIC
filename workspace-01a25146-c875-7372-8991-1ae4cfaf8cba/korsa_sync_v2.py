# -*- coding: utf-8 -*-
"""Согласование старых документов с новой структурой 37 должностей.

Заменяет ссылки на прежние коды должностей (POS-08/09/10 и т. п.) новыми ролями,
добавляет адрес и режим работы в политику ИБ и приказы, обновляет 01-12 и 02-08.
"""
import re
from pathlib import Path
from docx import Document

import korsa_common as kc
from korsa_stage2_data import LEGAL_ADDRESS, ADDRESS_NOTE, WORK_MODE
from korsa_stage2_update import _set_cell_text, _save_doc

ROOT = Path('/home/user/OIBAS_KORSALOGIC_T1')
ORG = ROOT / '01_Организация'
TODAY = '09.11.2026'

# Карта перехода: старый код → новая роль и формулировка
REPL = [
    ('POS-10', 'POS-27'),
    ('POS-09', 'POS-25'),
    ('POS-08', 'POS-21'),
]
SPECIFIC = [
    ('Бухгалтер / документовед · POS-21', 'Специалист по кадрам и документообороту · POS-21'),
    ('Администратор POS-25 ведёт журнал изменений', 'Системный администратор POS-25 ведёт журнал изменений'),
    ('POS-25 администрирует только по согласованию', 'POS-25 администрирует только по согласованию с POS-24 и POS-27'),
    ('Проверять соблюдение правил, регистрировать инциденты и эскалировать', 'Проверять соблюдение правил, регистрировать инциденты и эскалировать'),
]


def fix_text(s):
    for a, b in REPL:
        s = s.replace(a, b)
    for a, b in SPECIFIC:
        s = s.replace(a, b)
    return s


def process_doc(path, note=None, history=None):
    d = Document(path)
    changed = 0
    for p in d.paragraphs:
        if any(a in p.text for a, _ in REPL):
            new = fix_text(p.text)
            if new != p.text:
                p.text = ''
                set_run_font_local = kc.set_run_font
                set_run_font_local(p.add_run(new), name='Times New Roman', size=12)
                changed += 1
    for t in d.tables:
        for row in t.rows:
            for cell in row.cells:
                if any(a in cell.text for a, _ in REPL):
                    new = fix_text(cell.text)
                    if new != cell.text:
                        size = 10
                        for r in cell.paragraphs[0].runs:
                            if r.font.size:
                                size = max(9, r.font.size.pt)
                        _set_cell_text(cell, new, size=size)
                        changed += 1
    if note:
        first = None
        for p in d.paragraphs:
            if p.style.name.startswith('Heading'):
                first = p
                break
        from docx.shared import Pt
        para = d.add_paragraph() if first is None else first.insert_paragraph_before()
        kc.set_run_font(para.add_run(note), name='Times New Roman', size=10, italic=True, color=kc.MID)
        para.paragraph_format.space_after = Pt(2)
        changed += 1
    if history:
        hist = [t for t in d.tables if t.rows and t.rows[0].cells[0].text.strip() == 'Версия']
        if hist:
            row = hist[-1].add_row().cells
            for i, v in enumerate(history):
                _set_cell_text(row[i], v, size=8.2)
            changed += 1
    d.core_properties.author = kc.STUDENT
    d.core_properties.last_modified_by = ''
    d.save(path)
    return changed


def main():
    targets = [
        ('01-10_Приказы_v1.0.docx', '01-10_Приказы_v1.1.docx', ('v1.1', TODAY, 'Коды должностей приведены к структуре 37 должностей (POS-27 ИБ, POS-25 администратор, POS-21 документооборот).')),
        ('01-11_Политика_ИБ_v1.1.docx', '01-11_Политика_ИБ_v1.2.docx', ('v1.2', TODAY, f'Уточнены роли ИБ и администратора; добавлены адрес модели {LEGAL_ADDRESS} и режим работы.')),
        ('01-12_Карта_документооборота_v1.0.docx', '01-12_Карта_документооборота_v1.1.docx', ('v1.1', TODAY, 'Роли документооборота и ИБ приведены к новой структуре.')),
        ('02-03_Соглашение_о_конфиденциальности_v1.0.docx', '02-03_Соглашение_о_конфиденциальности_v1.1.docx', ('v1.1', TODAY, 'Код специалиста ИБ обновлён на POS-27.')),
        ('02-08_Инструкции_по_обращению_с_данными_v1.0.docx', '02-08_Инструкции_по_обращению_с_данными_v1.1.docx', ('v1.1', TODAY, 'Роли в инструкциях приведены к новой структуре: POS-21, POS-25, POS-27.')),
        ('01-07_Техническое_задание_v1.0.docx', '01-07_Техническое_задание_v1.1.docx', ('v1.1', TODAY, 'Добавлены адрес исполнителя, тарифные ссылки 02-10 и учебный период.')),
        ('01-08_Акт_приёмки_v1.0.docx', '01-08_Акт_приёмки_v1.1.docx', ('v1.1', TODAY, 'Добавлены реквизиты адреса и ссылка на тарифы 02-10.')),
        ('01-09_Претензии_и_изменения_v1.0.docx', '01-09_Претензии_и_изменения_v1.1.docx', ('v1.1', TODAY, 'Роли и адрес приведены к модели 37 должностей.')),
    ]
    out = []
    for src, dst, hist in targets:
        p = ORG / src
        if not p.exists():
            continue
        note = None
        if dst.startswith('01-07'):
            note = f'Учебный адрес исполнителя: {LEGAL_ADDRESS}. {ADDRESS_NOTE} Тарифы — по 02-10.'
        elif dst.startswith('01-08'):
            note = f'Акт оформляется по учебному адресу: {LEGAL_ADDRESS}; суммы — по тарифам 02-10.'
        elif dst.startswith('01-11'):
            note = f'Область действия: учебная модель по адресу {LEGAL_ADDRESS}. {WORK_MODE}'
        elif dst.startswith('01-09'):
            note = f'Обращения и претензии рассматриваются по адресу {LEGAL_ADDRESS} (учебная модель).'
        n = process_doc(p, note=note, history=hist)
        new = p.with_name(dst)
        p.unlink()
        out.append((dst, n))
    return out


if __name__ == '__main__':
    for row in main():
        print(row)
