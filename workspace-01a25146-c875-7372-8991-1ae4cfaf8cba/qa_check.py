"""QA-проверка комплекта OIBAS_KORSALOGIC_T1 (этапы 1–18).

Запуск:  python qa_check.py
Проверяет: реестр версий ↔ файлы на диске, версии внутри docx, сквозные коды,
численность штата, единую карту должностей, отсутствие старых диапазонов.
Ничего не изменяет — только читает.
"""
from __future__ import annotations

import re
import sys
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent / 'OIBAS_KORSALOGIC_T1'
REG = ROOT / '00_Управление' / '00-09_Реестр_версий_v1.15.xlsx'

problems: list[str] = []
notes: list[str] = []


def docx_text(path: Path) -> str:
    with zipfile.ZipFile(path) as z:
        return re.sub(r'<[^>]+>', ' ', z.read('word/document.xml').decode('utf-8'))


def xlsx_text(path: Path) -> str:
    from openpyxl import load_workbook

    wb = load_workbook(path, read_only=True, data_only=True)
    out: list[str] = []
    for ws in wb.worksheets:
        for row in ws.iter_rows(values_only=True):
            out.extend(str(v) for v in row if isinstance(v, str))
    return ' '.join(out)


def check_registry() -> dict[str, str]:
    from openpyxl import load_workbook

    wb = load_workbook(REG, data_only=True)
    ws = wb['Актуальные документы']
    reg: dict[str, str] = {}
    codes: list[str] = []
    for r in range(5, ws.max_row + 1):
        code, ver, path = ws.cell(r, 1).value, ws.cell(r, 3).value, ws.cell(r, 8).value
        if not code:
            continue
        codes.append(str(code))
        if path:
            p = ROOT / str(path)
            if not p.exists():
                problems.append(f'00-09: битая ссылка {code} → {path}')
            elif ver and str(ver) not in p.name:
                problems.append(f'00-09: версия {code} {ver} ≠ имени файла {p.name}')
        if ver:
            reg[str(code)] = str(ver)
    dup = {c for c in codes if codes.count(c) > 1}
    if dup:
        problems.append(f'00-09: дубли кодов {sorted(dup)}')
    notes.append(f'реестр: {len(codes)} позиций, дублей {len(dup)}')
    return reg


def check_internal_versions(reg: dict[str, str]) -> None:
    bad = 0
    for f in ROOT.rglob('*.docx'):
        if 'Архив' in str(f):
            continue
        m = re.match(r'(\d\d-\d\d)_', f.name)
        if not m:
            continue
        code = m.group(1)
        t = docx_text(f)
        mm = re.search(rf'{code} · (v\d+\.\d+) ·', t)
        if mm and mm.group(1) not in f.name:
            problems.append(f'{f.name}: в шапке {mm.group(1)}, в имени {f.name}')
            bad += 1
    notes.append(f'версии внутри docx: расхождений {bad}')


def check_doc_dates(reg: dict[str, str]) -> None:
    from docx import Document

    bad = 0
    for f in ROOT.rglob('*.docx'):
        if 'Архив' in str(f):
            continue
        m = re.match(r'(\d\d-\d\d)_', f.name)
        if not m or m.group(1) not in reg:
            continue
        d = Document(f)
        if not d.tables:
            continue
        head = d.tables[0].rows[0].cells[1].text if len(d.tables[0].rows[0].cells) > 1 else ''
        mm = re.search(rf'{m.group(1)} · (v\d+\.\d+) · (\d\d\.\d\d\.\d{{4}})', head)
        if mm and mm.group(1) not in f.name:
            problems.append(f'{f.name}: шапка {mm.group(1)} ≠ имя файла')
            bad += 1
    notes.append(f'шапки docx: расхождений версии {bad}')


def check_job_codes() -> None:
    sys.path.insert(0, str(Path(__file__).resolve().parent))
    try:
        from korsa_stage2_data import POSITIONS
    except Exception as exc:  # pragma: no cover
        notes.append(f'korsa_stage2_data недоступен ({exc}); проверка штата пропущена')
        return
    units = sum(p['units'] for p in POSITIONS)
    if len(POSITIONS) != 37 or units != 48:
        problems.append(f'штат: {len(POSITIONS)} должностей / {units} единиц вместо 37/48')
    allowed = {f'POS-{i:02d}' for i in range(1, len(POSITIONS) + 1)}
    notes.append(f'штат: {len(POSITIONS)} должностей / {units} единиц')

    for f in ROOT.rglob('*'):
        if f.suffix not in ('.docx', '.xlsx') or 'Архив' in str(f):
            continue
        t = docx_text(f) if f.suffix == '.docx' else xlsx_text(f)
        for m in re.finditer(r'POS-(\d\d)', t):
            if f'POS-{m.group(1)}' not in allowed:
                problems.append(f'{f.name}: неизвестный код POS-{m.group(1)}')


def check_legacy_ranges() -> None:
    for f in ROOT.rglob('*.docx'):
        if 'Архив' in str(f):
            continue
        t = docx_text(f)
        if 'POS-01…POS-10' in t:
            problems.append(f'{f.name}: сохранён старый диапазон POS-01…POS-10')
        if re.search(r'13 условных единиц', t) and 'v1.0' not in t:
            problems.append(f'{f.name}: упоминание 13 единиц вне истории редакций')


def check_archive() -> None:
    arch = ROOT / 'Архив_версий'
    pdfs = list(arch.glob('*.pdf'))
    notes.append(f'архив: PDF {len(pdfs)}, заменённых редакций {len(list((arch / "Заменённые_редакции").glob("*")))}')


def check_placeholders() -> None:
    """Незаполненные поля {{...}} и строки «Файл:» со старым именем."""
    for f in sorted(ROOT.rglob('*.docx')):
        if 'Архив' in str(f):
            continue
        txt = docx_text(f)
        if '{{' in txt:
            problems.append(f'{f.name}: остались плейсхолдеры {{{{…}}}}')
        for m in re.finditer(r'([0-9]{2}-[0-9]{2}_[^\s|]*?_v[0-9.]+\.docx)', txt):
            if m.group(1) != f.name:
                problems.append(f'{f.name}: в шапке указан старый файл {m.group(1)}')
                break
    for f in sorted(ROOT.rglob('*.xlsx')):
        if 'Архив' in str(f):
            continue
        try:
            txt = xlsx_text(f)
        except Exception:
            continue
        if '{{' in txt:
            problems.append(f'{f.name}: остались плейсхолдеры {{{{…}}}}')


def main() -> int:
    if not ROOT.exists():
        print(f'нет папки {ROOT}')
        return 2
    reg = check_registry()
    check_internal_versions(reg)
    check_doc_dates(reg)
    check_job_codes()
    check_legacy_ranges()
    check_archive()
    check_placeholders()

    print('=== QA OIBAS_KORSALOGIC_T1 ===')
    for n in notes:
        print(' ·', n)
    if problems:
        print(f'\nНАЙДЕНО ПРОБЛЕМ: {len(problems)}')
        for p in problems[:40]:
            print('  -', p)
        return 1
    print('\nПроблем не найдено: реестр, версии и коды согласованы.')
    return 0


if __name__ == '__main__':
    raise SystemExit(main())
