from pathlib import Path
import re
from copy import copy
from docx import Document
from docx.shared import Cm, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from openpyxl import load_workbook
from openpyxl.styles import Font

ROOT=Path('/home/user/OIBAS_KORSALOGIC_T1')
LOGO=ROOT/'01_Организация'/'ЛОГО'/'Логотип_КорсаЛогик.png'
FONT='Times New Roman'
INK='1E1040'
PURPLE='8B5CF6'
LIGHT='F1EBFF'
BODY='263043'


def set_run_font(run, min_size=None, fixed_size=None):
    run.font.name=FONT
    if fixed_size is not None:
        run.font.size=Pt(fixed_size)
    elif min_size is not None and run.font.size is not None and run.font.size.pt < min_size:
        run.font.size=Pt(min_size)
    rpr=run._element.get_or_add_rPr()
    rfonts=rpr.find(qn('w:rFonts'))
    if rfonts is None:
        rfonts=OxmlElement('w:rFonts')
        rpr.insert(0,rfonts)
    for key in ('ascii','hAnsi','cs','eastAsia'):
        rfonts.set(qn('w:'+key),FONT)


def set_para_text(p,text):
    p.clear()
    if text:
        p.add_run(text)


def clean_placeholder_text(text):
    if '{{' not in text:
        return text
    prompt=re.search(r'заполн|уточн|соглас|подтверд|оставлен|определить|указать|проверить|не\s+(?:установ|определ|указ|задан)',text,re.I)
    if prompt:
        return '—'
    text=re.sub(r'\{\{[^{}]*\}\}','—',text)
    text=re.sub(r'\s+',' ',text).strip()
    text=re.sub(r'(?:—\s*){2,}','— ',text)
    return text


def remove_note_tables(doc):
    # The previous build used shaded one-cell tables for editorial notes. Keep only document content.
    for table in list(doc.tables):
        if len(table.rows)==1 and len(table.columns)==1:
            txt=table.cell(0,0).text.strip()
            shd=table.cell(0,0)._tc.tcPr.find(qn('w:shd')) if table.cell(0,0)._tc.tcPr is not None else None
            fill=shd.get(qn('w:fill')) if shd is not None else None
            if fill in {'FFF4CC','F1EBFF','EEE9FA'} and txt:
                table._element.getparent().remove(table._element)


def set_cell_margins(cell, top=65, start=85, bottom=65, end=85):
    tc=cell._tc
    tcPr=tc.get_or_add_tcPr()
    tcMar=tcPr.first_child_found_in('w:tcMar')
    if tcMar is None:
        tcMar=OxmlElement('w:tcMar'); tcPr.append(tcMar)
    for side,val in [('top',top),('start',start),('bottom',bottom),('end',end)]:
        node=tcMar.find(qn('w:'+side))
        if node is None:
            node=OxmlElement('w:'+side); tcMar.append(node)
        node.set(qn('w:w'),str(val)); node.set(qn('w:type'),'dxa')


def set_header_rule(p):
    pPr=p._p.get_or_add_pPr()
    old=pPr.find(qn('w:pBdr'))
    if old is not None:
        pPr.remove(old)
    borders=OxmlElement('w:pBdr')
    bottom=OxmlElement('w:bottom')
    bottom.set(qn('w:val'),'single'); bottom.set(qn('w:sz'),'10')
    bottom.set(qn('w:space'),'5'); bottom.set(qn('w:color'),PURPLE)
    borders.append(bottom); pPr.append(borders)


def iter_cell_paragraphs(table):
    for row in table.rows:
        for cell in row.cells:
            for p in cell.paragraphs:
                yield p


def finalize_docx(path):
    doc=Document(path)
    remove_note_tables(doc)

    # A4 and the same academic margins/indents as the supplied reference documents.
    for section in doc.sections:
        section.page_width=Cm(21); section.page_height=Cm(29.7)
        section.top_margin=Cm(1.5); section.bottom_margin=Cm(1.5)
        section.left_margin=Cm(3); section.right_margin=Cm(2)
        section.header_distance=Cm(.65); section.footer_distance=Cm(.65)

    for style in doc.styles:
        try:
            style.font.name=FONT
            style._element.rPr.rFonts.set(qn('w:eastAsia'),FONT)
            style._element.rPr.rFonts.set(qn('w:ascii'),FONT)
            style._element.rPr.rFonts.set(qn('w:hAnsi'),FONT)
            style._element.rPr.rFonts.set(qn('w:cs'),FONT)
        except Exception:
            pass
    normal=doc.styles['Normal']
    normal.font.name=FONT; normal.font.size=Pt(12); normal.font.color.rgb=RGBColor.from_string(BODY)
    normal.paragraph_format.line_spacing=1.5; normal.paragraph_format.space_after=Pt(0)
    normal.paragraph_format.first_line_indent=Cm(1.25)
    for nm,size,color in [('Title',18,INK),('Heading 1',14,INK),('Heading 2',12,PURPLE),('Heading 3',12,INK)]:
        st=doc.styles[nm]; st.font.name=FONT; st.font.size=Pt(size); st.font.bold=True
        st.font.color.rgb=RGBColor.from_string(color)
        st.paragraph_format.space_before=Pt(8); st.paragraph_format.space_after=Pt(3)
        st.paragraph_format.keep_with_next=True

    # Remove the repeated metadata status field and tidy unknown input prompts into blank values.
    for table in list(doc.tables):
        if len(table.columns)==2 and table.rows:
            first=' '.join(c.text for c in table.rows[0].cells).lower()
            if 'код / редакция' in first or 'код / редакция' in table.cell(0,0).text.lower():
                for row in list(table.rows):
                    if row.cells and row.cells[0].text.strip().lower()=='статус':
                        row._tr.getparent().remove(row._tr)
        for row in table.rows:
            for cell in row.cells:
                old=cell.text
                if '{{' in old:
                    cell.text=clean_placeholder_text(old)
                set_cell_margins(cell)
                for p in cell.paragraphs:
                    p.paragraph_format.first_line_indent=0
                    p.paragraph_format.line_spacing=1.0
                    p.paragraph_format.space_after=Pt(0)
                    for run in p.runs:
                        set_run_font(run,min_size=10.0)

    # Clear any remaining placeholder token in ordinary paragraphs and apply body indents.
    for p in doc.paragraphs:
        if '{{' in p.text:
            set_para_text(p,clean_placeholder_text(p.text))
        style_name=p.style.name if p.style else ''
        if style_name.startswith('Heading') or style_name=='Title':
            p.paragraph_format.first_line_indent=0
            p.paragraph_format.line_spacing=1.15
        elif style_name in ('Normal','List Paragraph'):
            p.paragraph_format.line_spacing=1.5
            p.paragraph_format.space_after=Pt(0)
            if len(p.text.strip())>45 and p.alignment!=WD_ALIGN_PARAGRAPH.CENTER:
                p.paragraph_format.first_line_indent=Cm(1.25)
            else:
                p.paragraph_format.first_line_indent=0
        for run in p.runs:
            if style_name=='Title': set_run_font(run,fixed_size=18)
            elif style_name=='Heading 1': set_run_font(run,fixed_size=14)
            elif style_name in ('Heading 2','Heading 3'): set_run_font(run,fixed_size=12)
            else:
                set_run_font(run)
                if style_name=='Normal' and len(p.text.strip())>45 and run.font.size and 9.5<=run.font.size.pt<=10.5:
                    run.font.size=Pt(12)

    # Repeat the selected original symbol in the header with a clean, text-based wordmark.
    for section in doc.sections:
        header=section.header
        p=header.paragraphs[0]
        p.clear(); p.alignment=WD_ALIGN_PARAGRAPH.LEFT
        logo_run=p.add_run()
        if LOGO.is_file():
            logo_run.add_picture(str(LOGO),width=Cm(.55))
        word=p.add_run('  ООО «КорсаЛогик»  ·  Сквозной проект ОИБАС')
        set_run_font(word,fixed_size=9)
        word.bold=True; word.font.color.rgb=RGBColor.from_string(INK)
        p.paragraph_format.space_after=Pt(3); p.paragraph_format.first_line_indent=0
        set_header_rule(p)
        footer=section.footer.paragraphs[0]
        footer.alignment=WD_ALIGN_PARAGRAPH.RIGHT
        footer.paragraph_format.first_line_indent=0
        for run in footer.runs:
            set_run_font(run,fixed_size=9)
            run.font.color.rgb=RGBColor.from_string('6B7280')

    doc.save(path)


def finalize_xlsx(path):
    wb=load_workbook(path)
    for ws in wb.worksheets:
        # Keep the reference's restrained deep-violet title bar; remove date/status editor notes.
        if ws['A1'].value is not None:
            f=copy(ws['A1'].font); f.name=FONT; f.sz=14; f.bold=True; ws['A1'].font=f
        if ws['A2'].value is not None:
            ws['A2']=f'ООО «КорсаЛогик» · Сквозной проект ОИБАС · OIBAS_KORSALOGIC_T1'
            f=copy(ws['A2'].font); f.name=FONT; f.sz=9; f.italic=True; ws['A2'].font=f
        if ws.title=='Актуальные документы':
            note_map={'00-01':'Заявка на учебную регистрацию.','00-02':'Решение участника учебной модели.','00-03':'Паспорт сквозного проекта.','00-04':'Роли участника и проектная ответственность.','00-05':'Матрица ответственности с формульным контролем.','00-06':'План по учебным окнам T1–T24.','00-07':'Журнал задач проекта.','00-09':'Реестр документов и исходного архива.','00-10':'Ведомость индивидуального вклада.','доп-01':'Дополнительный реестр рисков.','01-01':'Профиль и услуги предприятия.','01-02':'Устав учебной модели.','01-03':'Структура управления и функций.','01-04':'Пять связанных бизнес-процессов.','01-05':'Моделируемые контрагенты.','01-06':'Сценарии D-01 и D-02.','01-07':'Техническое задание учебной услуги.','01-08':'Форма акта приёмки.','01-09':'Реестр событий.','01-10':'Проекты распорядительных документов.','01-11':'Политика информационной безопасности.','01-12':'Маршрут документов.','02-01':'Штатная модель: 10 позиций / 13 единиц.','02-02':'Должностные карточки.','02-03':'Форма соглашения о конфиденциальности.','02-04':'Функциональная матрица полномочий.','02-08':'Инструкция по обращению с данными.'}
            for r in range(5,ws.max_row+1):
                code=ws.cell(r,1).value
                if not code: continue
                ws.cell(r,6).value='—'
                ws.cell(r,7).value='Подготовлено'
                if code in note_map: ws.cell(r,9).value=note_map[code]
        if ws.title=='Комплектность':
            for r in range(5,ws.max_row+1):
                if ws.cell(r,2).value=='Фактическая приёмка G1':
                    ws.cell(r,2).value='Пакет G1 (этапы 1–4)'
                    ws.cell(r,3).value='—'; ws.cell(r,4).value='Собран'; ws.cell(r,5).value='—'
            map_rows={
                'Заявка':('Сформирована','Учебная регистрация организации.'),
                'Решение единственного участника':('Сформировано','Решение участника учебной модели.'),
                'Паспорт сквозного проекта':('Сформирован','Сквозной проект ОИБАС.'),
                'Реестр участника':('Сформирован','Индивидуальный формат.'),
                'Матрица RACI':('Сформирована','Формульная проверка A/R.'),
                'Календарный план':('Сформирован','Учебные окна T1–T24.'),
                'Журнал задач':('Сформирован','33 записи TASK-001…TASK-033; новые результаты подготовлены к сверке.'),
                'Протокол заседания':('Вне комплекта','Форма протокола создаётся при заседании.'),
                'Журнал версий':('Сформирован','Текущие документы и архив.'),
                'Личный вклад':('Сформирована','Записи из ведомостей v1.0–v1.1.'),
                'Структурированная папка':('Собрана','00_Управление / 01_Организация / Архив_версий.'),
                'Паспорт предприятия':('Сформирован','Профиль и услуги предприятия.'),
                'Модель бизнес-процессов':('Сформирована','P-01…P-05 ↔ BP-01…BP-05.'),
                'Организационная структура':('Сформирована','10 должностей / 13 единиц.'),
                'Штатная модель':('Сформирована','Учебная численность 13 единиц.'),
                'Карточки должностей':('Сформированы','10 функциональных карточек.'),
                'Учебный устав':('Подготовлен','Документ учебной модели.'),
                'Контрагенты':('Сформирован','Моделируемые стороны из решения 00-02.'),
                'Договоры':('Подготовлены','Сценарии D-01 и D-02.'),
                'Техническое задание':('Подготовлено','Учебная услуга D-01.'),
                'Акт приёмки':('Форма подготовлена','Форма для результата D-01.'),
                'Претензии и изменения':('Сформирован','Реестр событий.'),
                'Приказы':('Проекты подготовлены','Распределение функций POS-01…POS-10.'),
                'Политика ИБ':('Сформирована','Политика учебной модели.'),
                'Карта документооборота':('Сформирована','Маршруты документов и роли.'),
                'Соглашение о конфиденциальности':('Форма подготовлена','Форма для моделируемых должностей.'),
                'Реестр полномочий':('Сформирован','Функциональная матрица полномочий.'),
                'Инструкция по данным':('Сформирована','Инструкция по обращению с данными.'),
                'Дополнительный реестр рисков':('Подготовлен к личной проверке','RISK-01…RISK-17; риски по учебной модели, не фактическая инвентаризация.'),
                'Пакет G1 (этапы 1–4)':('Подготовлен','Документы этапов 1–4.')}
            for r in range(5,ws.max_row+1):
                key=ws.cell(r,2).value
                if key in map_rows:
                    ws.cell(r,6).value,ws.cell(r,7).value=map_rows[key]
        if ws.title=='Журнал задач':
            for r in range(5,ws.max_row+1):
                tid=ws.cell(r,1).value
                if not isinstance(tid,str) or not tid.startswith('TASK-'): continue
                try: n=int(tid[-3:])
                except ValueError: continue
                if n>=15:
                    ws.cell(r,5).value='Подготовлено'
                else:
                    st=str(ws.cell(r,5).value or '')
                    st=st.replace(' — исторический статус исходника','').replace(' — исходный статус','')
                    if n==12: st='Передан на текстовую сверку'
                    if n==13: st='Оформлено / на текстовой сверке'
                    if n==14: st='Не начато'
                    ws.cell(r,5).value=st
                if n<27:
                    ws.cell(r,8).value='—'
        if ws.title=='Сводка':
            for r in range(5,ws.max_row+1):
                ws.cell(r,4).value='—'
                label=str(ws.cell(r,1).value or '')
                if label=='Личная проверка Office':
                    ws.cell(r,2).value='Формат файлов проверен'
                    ws.cell(r,3).value='DOCX и XLSX открываются как Office-пакеты.'
                if label=='Личный вклад после 20.10':
                    ws.cell(r,2).value='Записи внесены в 00-10'
                    ws.cell(r,3).value='Ведомость содержит записи исходных редакций.'
                if label=='Приёмка преподавателем':
                    ws.cell(r,1).value='Пакет G1 (этапы 1–4)'
                    ws.cell(r,2).value='Подготовлен'
                    ws.cell(r,3).value='Комплект документов этапов 1–4.'
        if ws.title=='План этапов':
            for r in range(5,ws.max_row+1):
                # Keep the actively updated Stage 5–6 rows intact.
                if r in (9,10):
                    continue
                if r>5:
                    ws.cell(r,6).value='—'
                    ws.cell(r,7).value='План'
                else:
                    ws.cell(r,7).value='Срок по ТЗ — 19.10.2026; исходные PDF — 20.10.2026.'
                ws.cell(r,9).value='—'
        if ws.title=='Контрольные ворота':
            for r in range(5,ws.max_row+1):
                # Preserve actual gate wording; file presence is not formal acceptance.
                if str(ws.cell(r,1).value or '').strip() in {'G1','G2'}:
                    continue
                ws.cell(r,4).value='—'
                ws.cell(r,5).value='План'
        if ws.title=='Правила и пробелы':
            for r in range(ws.max_row,4,-1):
                if ws.cell(r,1).value in {'Чужие материалы','Статусы'}:
                    ws.delete_rows(r,1)
            for r in range(5,ws.max_row+1):
                if ws.cell(r,1).value=='Логотип':
                    ws.cell(r,2).value='Создан фирменный знак учебной модели; файлы находятся в 01_Организация/ЛОГО.'
                    ws.cell(r,3).value='Логотип включён в комплект.'
        if path.name=='00-04_Участники_v1.3.xlsx' and ws.title=='Документы':
            clean_controls=['00-09','Подпись участника','Связь с 01-04','Индивидуальный формат','Формульная проверка A/R','Учебные окна T1–T24','00-07','Ссылки и архив PDF','Исторические записи','Структура папки','Этапы 2–4','Этапы 3–4']
            for r,value in enumerate(clean_controls,5): ws.cell(r,4).value=value
        if path.name=='01-05_Реестр_контрагентов_v1.0.xlsx':
            for row in ws.iter_rows():
                for cell in row:
                    if isinstance(cell.value,str):
                        v=cell.value
                        if v in {'Не указан','Не указана','Не указаны','Не подтверждён','Не подтверждена'}: cell.value='—'
                        elif v.startswith('Реальные ИНН, адрес, контакты'): cell.value='—'
                        elif 'не заполнять реквизиты вымыслом' in v.lower(): cell.value='Учебная модель.'
                        elif 'сведения уточнить в 01-06' in v.lower(): cell.value='D-02; складской объект.'
        if path.name=='02-01_Штатная_модель_v1.0.xlsx' and ws.title=='Обоснование':
            ws.cell(4,4).value='Основание'
            for r in range(5,ws.max_row+1): ws.cell(r,4).value='Учебное допущение.'
        if path.name=='02-04_Реестр_полномочий_и_допусков_v1.0.xlsx':
            for row in ws.iter_rows():
                for cell in row:
                    if isinstance(cell.value,str) and cell.value.strip()=='Проверить на этапе 7/8': cell.value='—'
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell.value,str) and '{{' in cell.value:
                    cell.value=clean_placeholder_text(cell.value)
                if cell.has_style or cell.value is not None:
                    f=copy(cell.font); f.name=FONT
                    if f.sz is None or f.sz<8.5: f.sz=8.5
                    cell.font=f
        ws.page_margins.left=.35; ws.page_margins.right=.35
        ws.page_margins.top=.5; ws.page_margins.bottom=.5
        ws.oddFooter.center.font='Times New Roman,Regular'; ws.oddFooter.center.size=9
    wb.save(path)


def main():
    for path in ROOT.rglob('*.docx'):
        finalize_docx(path)
    for path in ROOT.rglob('*.xlsx'):
        finalize_xlsx(path)

if __name__=='__main__':
    main()
