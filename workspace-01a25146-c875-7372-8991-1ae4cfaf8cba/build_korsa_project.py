from pathlib import Path
import runpy, zipfile, json, sys, korsa_common
from korsa_common import init_root, ROOT, ZIP_PATH

init_root()
for script in ['korsa_part_00_docs.py','korsa_part_org_docs.py','korsa_part_sheets.py','korsa_part_jobs.py','korsa_part_logs.py']:
    parts=runpy.run_path('/home/user/'+script,run_name='korsa_build_part')
    parts['build']()
# Preserve original dates for unchanged stages; stamp only the new 5–6 revision with today's date.
korsa_common.TODAY='08.11.2026'
stage_builder=runpy.run_path('/home/user/korsa_part_stage5_6.py',run_name='korsa_stage5_6')
stage_builder['build']()
korsa_common.TODAY='02.11.2026'
logo_builder=runpy.run_path('/home/user/build_korsa_logo_pack.py',run_name='korsa_logo_pack')
logo_builder['main']()
refiner=runpy.run_path('/home/user/refine_korsa_project.py',run_name='korsa_refine')
refiner['main']()
metadata_cleaner=runpy.run_path('/home/user/scrub_korsa_metadata.py',run_name='korsa_metadata_clean')
metadata_report=metadata_cleaner['main']()

# Validate the target tree and Office packages before creating the handoff archive.
from docx import Document
from openpyxl import load_workbook
from pypdf import PdfReader
expected_top={'00_Управление','01_Организация','Архив_версий'}
actual_top={p.name for p in ROOT.iterdir() if p.is_dir()}
assert actual_top==expected_top,(actual_top,expected_top)
files=[p for p in ROOT.rglob('*') if p.is_file()]
assert len(files)>=45,len(files)
# The exact screenshot-aligned names are present.
required=[
'00_Управление/00-01_Заявка_v1.3.docx','00_Управление/00-02_Решение_01_v1.2.docx','00_Управление/00-03_Паспорт_проекта_v1.4.docx',
'00_Управление/00-04_Участники_v1.3.xlsx','00_Управление/00-05_RACI_v1.4.xlsx','00_Управление/00-06_Календарь_v1.4.xlsx',
'00_Управление/00-07_Задачи_v1.8.xlsx','00_Управление/00-09_Реестр_версий_v1.11.xlsx','00_Управление/00-10_Личный_вклад_v1.4.docx','00_Управление/доп_Реестр_рисков_v1.4.xlsx',
'01_Организация/01-01_Паспорт_предприятия_v1.2.docx','01_Организация/01-02_Устав_v1.0.docx','01_Организация/01-03_Организационная_структура_v1.0.docx','01_Организация/01-04_Модель_бизнес-процессов_v1.3.docx',
'01_Организация/01-05_Реестр_контрагентов_v1.0.xlsx','01_Организация/01-06_Договоры_v1.0.docx','01_Организация/01-07_Техническое_задание_v1.0.docx','01_Организация/01-08_Акт_приёмки_v1.0.docx','01_Организация/01-09_Претензии_и_изменения_v1.0.docx',
'01_Организация/01-10_Приказы_v1.0.docx','01_Организация/01-11_Политика_ИБ_v1.1.docx','01_Организация/01-12_Карта_документооборота_v1.0.docx',
'01_Организация/03_Объект/03-01_Паспорт_объекта_v1.0.docx','01_Организация/03_Объект/03-04_Реестры_объекта_v1.0.xlsx','01_Организация/04_Активы_и_информация/04-01_Реестр_активов_v1.0.xlsx',
'01_Организация/02-01_Штатная_модель_v1.0.xlsx','01_Организация/02-02_Карточки_должностей_v1.0.docx','01_Организация/02-03_Соглашение_о_конфиденциальности_v1.0.docx','01_Организация/02-04_Реестр_полномочий_и_допусков_v1.0.xlsx','01_Организация/02-08_Инструкции_по_обращению_с_данными_v1.0.docx']
for rel in required: assert (ROOT/rel).is_file(),rel
assert (ROOT/'01_Организация'/'ЛОГО'/'Логотип_КорсаЛогик.png').is_file()
assert (ROOT/'01_Организация'/'ЛОГО'/'Логотип_КорсаЛогик.svg').is_file()
# Verify office packages open and are non-empty.
docx_files=list(ROOT.rglob('*.docx')); xlsx_files=list(ROOT.rglob('*.xlsx'))
for p in docx_files:
    d=Document(p); assert len(d.paragraphs)+len(d.tables)>0,p
for p in xlsx_files:
    wb=load_workbook(p,data_only=False); assert wb.sheetnames,p
# Verify archive PDFs preserve the user's Korsalogic source content; metadata was intentionally scrubbed.
archive=list((ROOT/'Архив_версий').glob('*.pdf'))
assert len(archive)==17,len(archive)
for p in archive:
    t='\n'.join((pg.extract_text() or '') for pg in PdfReader(p).pages[:1])
    assert ('КорсаЛогик' in t or 'OIBAS_KORSALOGIC' in t),p.name
    assert 'Аура Контроль' not in t and 'Чурсин' not in t,p.name
# RACI and task journal include all task IDs 001–033, with formulas on all RACI rows.
raci=load_workbook(ROOT/'00_Управление'/'00-05_RACI_v1.4.xlsx',data_only=False)['Матрица']
assert raci.max_row>=30
for r in range(5,38): assert raci.cell(r,7).value.startswith('=') and raci.cell(r,9).value.startswith('=')
# Staffing total formula and expected positions.
staff=load_workbook(ROOT/'01_Организация'/'02-01_Штатная_модель_v1.0.xlsx',data_only=False)['Штат']
assert staff['D15'].value=='=SUM(D5:D14)'

# Stage 5: room IDs/areas, openings, engineering points, and exit routes reconcile.
object_wb=load_workbook(ROOT/'01_Организация'/'03_Объект'/'03-04_Реестры_объекта_v1.0.xlsx',data_only=False)
assert object_wb.sheetnames==['03-04 Экспликация','03-05 Проёмы','03-06 Размещение','03-07 Инженерия','03-08 Эвакуация']
room_ws=object_wb['03-04 Экспликация']
room_ids=[str(room_ws.cell(r,1).value) for r in range(5,14)]
room_areas=[room_ws.cell(r,4).value for r in range(5,14)]
assert room_ids==[str(i) for i in range(101,110)],room_ids
assert sum(room_areas)==216,room_areas
assert room_ws['D14'].value=='=SUM(D5:D13)'
opening_ws=object_wb['03-05 Проёмы']
opening_ids={opening_ws.cell(r,1).value for r in range(5,opening_ws.max_row+1) if opening_ws.cell(r,1).value}
assert {'ВХ-01','ВХ-02','ЭВ-01','Д-101','Д-106','Д-108','Д-109','О-101','О-108'}<=opening_ids
assert 'Д-107' not in opening_ids

# Stage 6: registers cover the intended model IDs/processes; all CIA scores are 1–3.
asset_wb=load_workbook(ROOT/'01_Организация'/'04_Активы_и_информация'/'04-01_Реестр_активов_v1.0.xlsx',data_only=False)
assert asset_wb.sheetnames==['04-01 Реестр','04-02 Классификация','04-03 Критические','04-04 Жизненный цикл','04-05 Носители','04-06 Оборудование','04-07 Размещение','04-08 Зависимости']
asset_ws=asset_wb['04-01 Реестр']
asset_ids={asset_ws.cell(r,1).value for r in range(5,asset_ws.max_row+1) if asset_ws.cell(r,1).value}
assert {f'A-{i:03d}' for i in range(1,12)}|{'S-001','MAT-001'}|{f'EQ-{i:03d}' for i in range(1,8)} <= asset_ids
for r in range(5,asset_ws.max_row+1):
    if asset_ws.cell(r,1).value:
        assert all(asset_ws.cell(r,c).value in (1,2,3) for c in (7,8,9)),(r,[asset_ws.cell(r,c).value for c in (7,8,9)])
equipment_ws=asset_wb['04-06 Оборудование']
assert {equipment_ws.cell(r,1).value for r in range(5,equipment_ws.max_row+1)}=={f'EQ-{i:03d}' for i in range(1,8)}
dep_ws=asset_wb['04-08 Зависимости']
assert {dep_ws.cell(r,1).value for r in range(5,dep_ws.max_row+1)}=={f'P-{i:02d}' for i in range(1,6)}
media_text=' '.join(str(c.value or '') for row in asset_wb['04-05 Носители'].iter_rows() for c in row)
assert 'Подтверждённых назначенных носителей нет' in media_text

# The earlier correction stands: 02-04 has no dropdown/DataValidation objects.
permissions=load_workbook(ROOT/'01_Организация'/'02-04_Реестр_полномочий_и_допусков_v1.0.xlsx',data_only=False)
assert all(ws.data_validations.count==0 for ws in permissions.worksheets)
# Current management references contain no stale v1.3/v1.7/v1.10 working filenames.
for rel in ['00_Управление/00-05_RACI_v1.4.xlsx','00_Управление/00-07_Задачи_v1.8.xlsx','00_Управление/00-09_Реестр_версий_v1.11.xlsx']:
    p=ROOT/rel
    wb=load_workbook(p,data_only=False)
    values=' '.join(str(c.value or '') for ws in wb.worksheets for row in ws.iter_rows() for c in row)
    assert 'доп_Реестр_рисков_v1.3' not in values and 'доп. риски v1.3' not in values,rel
# Confirm that metadata properties are blank/absent after the cleaner, including all diagrams.
from zipfile import ZipFile
from pypdf import PdfReader as _PdfReader
assert metadata_report['office_packages_cleaned']==len(docx_files)+len(xlsx_files),metadata_report
assert metadata_report['pdfs_cleaned']==len(list(ROOT.rglob('*.pdf'))),metadata_report
for p in docx_files:
    props=Document(p).core_properties
    assert all(not getattr(props,k) for k in ('author','title','subject','keywords','comments','last_modified_by')),p
for p in xlsx_files:
    with ZipFile(p) as package:
        assert 'docProps/custom.xml' not in package.namelist(),p
    props=load_workbook(p,read_only=True).properties
    assert all(not getattr(props,k) for k in ('creator','title','subject','description','keywords','lastModifiedBy')),p
for p in ROOT.rglob('*.pdf'):
    reader=_PdfReader(p,strict=False)
    assert reader.metadata is None and reader.xmp_metadata is None and reader.trailer.get('/ID') is None,p
# The source PDFs are preserved as content/pages, not as byte-identical copies after metadata removal.
# Create ZIP with root folder included.
if ZIP_PATH.exists(): ZIP_PATH.unlink()
with zipfile.ZipFile(ZIP_PATH,'w',zipfile.ZIP_DEFLATED,compresslevel=7) as z:
    for p in sorted(ROOT.rglob('*')):
        if p.is_file(): z.write(p,p.relative_to(ROOT.parent))
with zipfile.ZipFile(ZIP_PATH) as z:
    names=z.namelist(); assert any(n.startswith(ROOT.name+'/00_Управление/') for n in names); assert len(names)==len(files),(len(names),len(files)); assert z.testzip() is None
print(json.dumps({'project':str(ROOT),'zip':str(ZIP_PATH),'files':len(files),'docx':len(docx_files),'xlsx':len(xlsx_files),'archived_source_pdfs':len(archive),'zip_bytes':ZIP_PATH.stat().st_size,'top_level':sorted(actual_top)},ensure_ascii=False,indent=2))
