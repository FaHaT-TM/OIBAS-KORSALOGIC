from pathlib import Path
from datetime import date
import os, re, shutil, zipfile
from docx import Document
from docx.shared import Inches, Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.utils import get_column_letter
from pypdf import PdfReader

ROOT=Path('/home/user/OIBAS_KORSALOGIC_T1')
ZIP_PATH=Path('/home/user/OIBAS_KORSALOGIC_T1.zip')
UPLOADS=Path('/home/user/uploads')
TODAY='02.11.2026'
ORG_FULL='Общество с ограниченной ответственностью «КорсаЛогик»'
ORG='ООО «КорсаЛогик»'
PROJECT='OIBAS_KORSALOGIC_T1'
STUDENT='Ситников Артём Денисович'
INITIALS='Ситников А. Д.'
GROUP='11ОБ-397'
PURPLE='8B5CF6'; VIOLET='1E1040'; LIGHT='F1EBFF'; DARK='160C36'; MID='6B7280'; PALE='FAF8FF'; WHITE='FFFFFF'; GREEN='E8F5E9'; AMBER='FFF4CC'; RED='FDE8E7'; BLUE='EAF2FF'
STATUS='Подготовлено'

# Recreate output only once, before generating any files.
def init_root():
    if ROOT.exists(): shutil.rmtree(ROOT)
    if ZIP_PATH.exists(): ZIP_PATH.unlink()
    for folder in ['00_Управление','01_Организация','Архив_версий']:
        (ROOT/folder).mkdir(parents=True,exist_ok=True)

def set_run_font(run,name='Times New Roman',size=12,bold=None,color=None,italic=None):
    run.font.name=name; run._element.rPr.rFonts.set(qn('w:eastAsia'),name); run.font.size=Pt(size)
    if bold is not None: run.bold=bold
    if italic is not None: run.italic=italic
    if color: run.font.color.rgb=RGBColor.from_string(color)
    return run

def shade_cell(cell,fill):
    tcPr=cell._tc.get_or_add_tcPr(); shd=tcPr.find(qn('w:shd'))
    if shd is None: shd=OxmlElement('w:shd'); tcPr.append(shd)
    shd.set(qn('w:fill'),fill)

def set_cell_margins(cell,top=70,start=90,bottom=70,end=90):
    tcPr=cell._tc.get_or_add_tcPr(); tcMar=tcPr.first_child_found_in('w:tcMar')
    if tcMar is None: tcMar=OxmlElement('w:tcMar'); tcPr.append(tcMar)
    for m,v in [('top',top),('start',start),('bottom',bottom),('end',end)]:
        node=tcMar.find(qn(f'w:{m}'))
        if node is None: node=OxmlElement(f'w:{m}'); tcMar.append(node)
        node.set(qn('w:w'),str(v)); node.set(qn('w:type'),'dxa')

def set_repeat_table_header(row):
    trPr=row._tr.get_or_add_trPr(); el=OxmlElement('w:tblHeader'); el.set(qn('w:val'),'true'); trPr.append(el)

def add_page_field(p):
    r=p.add_run(); a=OxmlElement('w:fldChar'); a.set(qn('w:fldCharType'),'begin')
    b=OxmlElement('w:instrText'); b.set(qn('xml:space'),'preserve'); b.text=' PAGE '
    c=OxmlElement('w:fldChar'); c.set(qn('w:fldCharType'),'end'); r._r.append(a); r._r.append(b); r._r.append(c); set_run_font(r,size=8,color=MID)

def setup_doc(code,version,filename,landscape=False):
    d=Document(); s=d.sections[0]
    s.page_width=Cm(29.7 if landscape else 21); s.page_height=Cm(21 if landscape else 29.7)
    s.top_margin=Cm(1.5); s.bottom_margin=Cm(1.5); s.left_margin=Cm(3); s.right_margin=Cm(2); s.header_distance=Cm(.7); s.footer_distance=Cm(.7)
    n=d.styles['Normal']; n.font.name='Times New Roman'; n._element.rPr.rFonts.set(qn('w:eastAsia'),'Times New Roman'); n.font.size=Pt(12); n.font.color.rgb=RGBColor.from_string('263043'); n.paragraph_format.space_after=Pt(0); n.paragraph_format.line_spacing=1.5; n.paragraph_format.first_line_indent=Cm(1.25)
    for nm,sz,col in [('Title',18,VIOLET),('Heading 1',14,VIOLET),('Heading 2',12,PURPLE),('Heading 3',12,VIOLET)]:
        st=d.styles[nm]; st.font.name='Times New Roman'; st._element.rPr.rFonts.set(qn('w:eastAsia'),'Times New Roman'); st.font.size=Pt(sz); st.font.bold=True; st.font.color.rgb=RGBColor.from_string(col); st.paragraph_format.space_before=Pt(8); st.paragraph_format.space_after=Pt(3); st.paragraph_format.keep_with_next=True
    h=s.header.paragraphs[0]; set_run_font(h.add_run('OIBAS · ООО «КорсаЛогик» · УЧЕБНАЯ МОДЕЛЬ'),size=8,bold=True,color=VIOLET)
    pPr=h._p.get_or_add_pPr(); pBdr=OxmlElement('w:pBdr'); bot=OxmlElement('w:bottom'); bot.set(qn('w:val'),'single'); bot.set(qn('w:sz'),'12'); bot.set(qn('w:space'),'5'); bot.set(qn('w:color'),PURPLE); pBdr.append(bot); pPr.append(pBdr)
    f=s.footer.paragraphs[0]; f.alignment=WD_ALIGN_PARAGRAPH.RIGHT; set_run_font(f.add_run(f'{code} · {version} · '),size=8,color=MID); add_page_field(f)
    d.core_properties.title=filename; d.core_properties.subject=f'{code} · {version} · {ORG} · OIBAS'; d.core_properties.author=STUDENT; d.core_properties.keywords='ОИБАС, учебный проект, КорсаЛогик'
    return d

def add_meta(d,code,title,version,filename,status=None,author=STUDENT):
    p=d.add_paragraph(); p.paragraph_format.space_after=Pt(1); set_run_font(p.add_run(f'{code} · {title.upper()}'),size=8.5,bold=True,color=PURPLE)
    p=d.add_paragraph(style='Title'); p.paragraph_format.space_after=Pt(4); set_run_font(p.add_run(title),name='Times New Roman',size=18,bold=True,color=VIOLET)
    rows=[('Код / редакция',f'{code} · {version} · {TODAY}'),('Организация / проект',f'{ORG} · {PROJECT} · группа {GROUP}'),('Ответственный участник',author),('Файл',filename)]
    t=d.add_table(rows=0,cols=2); t.alignment=WD_TABLE_ALIGNMENT.CENTER; t.autofit=True
    for a,b in rows:
        c=t.add_row().cells; c[0].width=Cm(4.2); c[1].width=Cm(13)
        shade_cell(c[0],LIGHT)
        for x in c: set_cell_margins(x,55,90,55,90); x.vertical_alignment=WD_CELL_VERTICAL_ALIGNMENT.CENTER
        set_run_font(c[0].paragraphs[0].add_run(a),name='Times New Roman',size=9.5,bold=True,color=VIOLET); set_run_font(c[1].paragraphs[0].add_run(b),name='Times New Roman',size=9.5)
        for x in c: x.paragraphs[0].paragraph_format.space_after=Pt(0)
    d.add_paragraph().paragraph_format.space_after=Pt(0)

def add_note(d,text,warning=False):
    # Editorial callouts are intentionally omitted from the submission-ready layout.
    return None

def add_text(d,text,italic=False):
    p=d.add_paragraph(); p.paragraph_format.line_spacing=1.5; set_run_font(p.add_run(str(text)),name='Times New Roman',size=12,italic=italic); return p

def add_bullets(d,items,numbered=False):
    for item in items:
        p=d.add_paragraph(style='List Number' if numbered else 'List Bullet'); p.paragraph_format.space_after=Pt(0); p.paragraph_format.line_spacing=1.5; set_run_font(p.add_run(str(item)),name='Times New Roman',size=12)

def add_table(d,headers,rows,font_size=9.5,widths=None,header_fill=VIOLET):
    font_size=max(9.0,float(font_size))
    t=d.add_table(rows=1,cols=len(headers)); t.style='Table Grid'; t.alignment=WD_TABLE_ALIGNMENT.CENTER; t.autofit=True; set_repeat_table_header(t.rows[0])
    for j,h in enumerate(headers):
        c=t.rows[0].cells[j]; shade_cell(c,header_fill); set_cell_margins(c,60,70,60,70); c.vertical_alignment=WD_CELL_VERTICAL_ALIGNMENT.CENTER; p=c.paragraphs[0]; p.alignment=WD_ALIGN_PARAGRAPH.CENTER; p.paragraph_format.space_after=Pt(0); set_run_font(p.add_run(str(h)),size=font_size,bold=True,color=WHITE)
        if widths and j<len(widths): c.width=Cm(widths[j])
    for ri,row in enumerate(rows):
        cells=t.add_row().cells
        for j,val in enumerate(row):
            c=cells[j]; set_cell_margins(c,45,70,45,70); c.vertical_alignment=WD_CELL_VERTICAL_ALIGNMENT.CENTER
            if ri%2: shade_cell(c,PALE)
            p=c.paragraphs[0]; p.paragraph_format.space_after=Pt(0); p.paragraph_format.line_spacing=1.0; set_run_font(p.add_run('' if val is None else str(val)),size=font_size,color='263043')
            if widths and j<len(widths): c.width=Cm(widths[j])
    d.add_paragraph().paragraph_format.space_after=Pt(0); return t

def add_signature(d,label='Участник / руководитель проекта'):
    add_text(d,f'{label}: ____________________________________')

def add_history(d,rows):
    d.add_heading('История редакций',level=2); add_table(d,['Версия','Дата','Содержание изменения'],rows,font_size=8.2)

def full_path(sub,filename): return f'{sub}/{filename}'

def add_sheet_title(ws,title,subtitle,ncols):
    ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=ncols); c=ws.cell(1,1,title); c.font=Font(name='Times New Roman',size=14,bold=True,color=WHITE); c.fill=PatternFill('solid',fgColor=VIOLET); c.alignment=Alignment(vertical='center'); ws.row_dimensions[1].height=28
    ws.merge_cells(start_row=2,start_column=1,end_row=2,end_column=ncols); c=ws.cell(2,1,f'{ORG} · Сквозной проект ОИБАС · {PROJECT}'); c.font=Font(name='Times New Roman',size=9,italic=True,color='594D72'); c.fill=PatternFill('solid',fgColor=LIGHT); c.alignment=Alignment(wrap_text=True,vertical='center'); ws.row_dimensions[2].height=26

def style_header_row(ws,row,start_col,end_col):
    for col in range(start_col,end_col+1):
        c=ws.cell(row,col); c.fill=PatternFill('solid',fgColor=VIOLET); c.font=Font(name='Times New Roman',size=10,bold=True,color=WHITE); c.alignment=Alignment(horizontal='center',vertical='center',wrap_text=True); c.border=Border(bottom=Side(style='medium',color=PURPLE))
    ws.row_dimensions[row].height=34

def style_data_range(ws,min_row,max_row,min_col,max_col,font_size=9):
    if max_row<min_row:return
    font_size=max(8.5,float(font_size))
    for r in range(min_row,max_row+1):
        for c in range(min_col,max_col+1):
            cell=ws.cell(r,c); cell.font=Font(name='Times New Roman',size=font_size,color='263043'); cell.alignment=Alignment(vertical='top',wrap_text=True); cell.border=Border(bottom=Side(style='hair',color='D8D4E2'))
            if (r-min_row)%2: cell.fill=PatternFill('solid',fgColor=PALE)

def init_wb():
    wb=Workbook(); wb.remove(wb.active); wb.properties.creator=STUDENT; wb.properties.title=f'{ORG} · {PROJECT}'; wb.calculation.fullCalcOnLoad=True; wb.calculation.forceFullCalc=True; wb.calculation.calcMode='auto'; return wb

def set_print(ws,landscape=True,fit=1):
    ws.sheet_view.showGridLines=False; ws.page_setup.orientation='landscape' if landscape else 'portrait'; ws.page_setup.paperSize=ws.PAPERSIZE_A4; ws.page_setup.fitToWidth=fit; ws.page_setup.fitToHeight=0; ws.sheet_properties.pageSetUpPr.fitToPage=True; ws.page_margins.left=.35; ws.page_margins.right=.35; ws.page_margins.top=.55; ws.page_margins.bottom=.55; ws.oddFooter.center.text='ООО «КорсаЛогик» · ОИБАС · &P'; ws.oddFooter.center.size=9; ws.oddFooter.center.font='Times New Roman,Regular'

processes=[
{'code':'P-01','bp':'BP-01','name':'Приём и регистрация заказа','start':'Получен заказ/заявка от интернет-магазина или покупателя','input':'Запись заказа; товарные позиции и количества; способ и зона доставки; контактные сведения в учебном наборе','steps':'Проверить обязательные поля → присвоить ID → подтвердить приём или запросить уточнение → передать в складской контур','output':'Зарегистрированный заказ или запрос на уточнение','receiver':'P-02; заказчик получает подтверждение','info':'ID заказа, учебные контакты/зона доставки, состав заказа, отметка времени','owner':'Руководитель отдела клиентов','executor':'Специалист по работе с заказами'},
{'code':'P-02','bp':'BP-02','name':'Складское хранение и комплектация','start':'Получен зарегистрированный заказ P-01','input':'ID заказа, позиции и количества; условные сведения об остатках','steps':'Проверить наличие → зарезервировать → собрать заказ → сверить комплектность → зафиксировать передачу в доставку','output':'Укомплектованное отправление и ведомость комплектации','receiver':'P-03; складской учёт обновляется','info':'Номенклатура, остатки, операции размещения/подбора, ведомость комплектации','owner':'Руководитель склада','executor':'Кладовщик / оператор склада'},
{'code':'P-03','bp':'BP-03','name':'Доставка и вручение','start':'Отправление и маршрут переданы логистике','input':'Ведомость комплектации, условная зона, маршрут, назначенный курьер','steps':'Сформировать маршрут → назначить курьера → выдать минимальный маршрутный лист → обновлять статусы → фиксировать вручение/исключение','output':'Статус доставки и запись о вручении либо исключении','receiver':'P-04; исключение — P-05','info':'Маршрут, статус, время события, подтверждение; минимум сведений для доставки','owner':'Координатор доставки','executor':'Координатор доставки / курьер'},
{'code':'P-04','bp':'BP-04','name':'Расчёты с клиентами и контрагентами','start':'Получены сведения о выполненных заказах и условных договорных условиях','input':'Договор, реестр статусов, подтверждённые услуги/поставки','steps':'Сверить объём → сопоставить с условным договором → подготовить учебную ведомость/акт сверки → передать руководителю','output':'Ведомость сверки и учебный статус расчёта','receiver':'Директор и бухгалтер; расхождение — P-05','info':'Условные суммы, договорные документы, агрегированные сведения','owner':'Директор; подготовка — бухгалтер/документовед','executor':'Бухгалтер / документовед'},
{'code':'P-05','bp':'BP-05','name':'Возвраты и претензии','start':'Получен запрос о возврате, недоставке, расхождении или претензии','input':'ID заказа, обращение, статус доставки/комплектации, условные договорные условия','steps':'Зарегистрировать → связать с заказом → запросить подтверждение → определить учебное решение → обновить статус и связанные записи','output':'Проект решения/возврат, корректировка учёта либо ответ','receiver':'Клиент; товарный возврат — P-02; расчётный спор — P-04','info':'Обращение, материалы проверки, решение, возврат/корректировка статуса','owner':'Руководитель отдела клиентов','executor':'Специалист по заказам; при возврате — склад'}]

roles=[
('ROLE-01','Руководитель проекта','Ситников Артём Денисович','Утверждать состав учебного комплекта; вести сроки, решения и согласованность; готовить передачу преподавателю.','00-01…00-10; доп. реестр рисков','Файлы, журнал задач, версии, устная защита'),
('ROLE-02','Аналитик проекта','Ситников Артём Денисович','Формировать профиль, цели, процессы, состав информации и проверять логические связи.','00-03; 01-01; 01-04; 01-03','Паспорта, модель процессов, сверка'),
('ROLE-03','Документовед','Ситников Артём Денисович','Поддерживать единую папку, реквизиты, версии, журнал и архив.','00-09; 01-12; все итоговые документы','Реестр версий, наличие файлов, история изменений'),
('ROLE-04','Контролёр комплектности и качества','Ситников Артём Денисович','Проверять комплект, RACI, внутреннюю непротиворечивость и форматы.','00-05; 00-07; 00-09; чек-лист G1','Формулы/чек-листы и внутренняя сверка')]

roles_jobs=[
{'id':'POS-01','department':'Руководство','title':'Генеральный директор','units':1,'purpose':'Управляет моделируемой организацией, принимает управленческие решения и контролирует результаты.','duties':'Утверждает учебные документы и договорные условия; распределяет полномочия; принимает эскалации; контролирует цели.','output':'Проекты управленческих решений, распоряжения и контрольные решения.','info':'Сводные сведения, договоры, управленческая и условная расчётная отчётность.','processes':'P-01…P-05; управление.','reports_to':'Единственный участник учебной модели / решение № 01.','limits':'Полномочия существуют только внутри учебной модели; не заменяют независимую проверку.'},
{'id':'POS-02','department':'Отдел клиентов и заказов','title':'Руководитель отдела клиентов','units':1,'purpose':'Отвечает за корректный приём заказов, коммуникацию и обработку возвратов/претензий.','duties':'Организует регистрацию; контролирует полноту; распределяет обращения; эскалирует спорные случаи.','output':'Актуальный реестр заказов и записи о закрытии обращений.','info':'Заказы, минимальные контакты/адресные поля, обращения.','processes':'P-01; P-05.','reports_to':'Генеральный директор.','limits':'Не утверждает договоры и исключения доступа самостоятельно.'},
{'id':'POS-03','department':'Отдел клиентов и заказов','title':'Специалист по работе с заказами','units':2,'purpose':'Принимает и сопровождает назначенные клиентские заказы.','duties':'Проверяет поля; регистрирует ID; фиксирует статус; запрашивает уточнения; оформляет обращения.','output':'Карточка заказа и запись коммуникации с проверяемым статусом.','info':'Назначенные заявки, состав заказа, минимум сведений доставки.','processes':'P-01; P-05.','reports_to':'Руководитель отдела клиентов.','limits':'Не выгружает базу клиентов; без доступа к кадровым и административным документам.'},
{'id':'POS-04','department':'Склад и комплектация','title':'Руководитель склада','units':1,'purpose':'Обеспечивает сохранность условных остатков и качество комплектации.','duties':'Организует приём/размещение; назначает операции; контролирует сверку; утверждает корректировки; принимает возвраты.','output':'Актуальный складской учёт и комплектовочные ведомости.','info':'Номенклатура, остатки, ID заказа и позиции; без полной клиентской базы.','processes':'P-02; складская часть P-05.','reports_to':'Генеральный директор.','limits':'Не меняет заказ и маршрут без владельца процесса.'},
{'id':'POS-05','department':'Склад и комплектация','title':'Кладовщик / оператор склада','units':2,'purpose':'Выполняет приём, размещение, подбор и передачу отправлений.','duties':'Сверяет позиции; фиксирует перемещения; комплектует; сообщает о расхождениях.','output':'Запись движения товара и ведомость комплектации.','info':'ID заказа, номенклатура, количество и остаток; минимум полей маркировки.','processes':'P-02.','reports_to':'Руководитель склада.','limits':'Не получает полную клиентскую базу; корректировки подтверждает руководитель.'},
{'id':'POS-06','department':'Доставка','title':'Координатор доставки','units':1,'purpose':'Планирует выдачу отправлений на маршруты и контролирует статусы.','duties':'Планирует маршрут; назначает курьеров; выдаёт минимальный лист; отслеживает исключения; сводит статусы.','output':'Маршрутный лист, реестр статусов и сводка исключений.','info':'Маршрут, ID, минимальные поля доставки, статусы.','processes':'P-03; передача в P-04/P-05.','reports_to':'Генеральный директор.','limits':'Нет доступа к полным финансовым документам и полной клиентской базе.'},
{'id':'POS-07','department':'Доставка','title':'Курьер','units':2,'purpose':'Передаёт назначенные отправления и сообщает результат доставки.','duties':'Принимает маршрут; сверяет ID/целостность; фиксирует вручение/неудачную попытку; сообщает об инцидентах.','output':'Подтверждённый статус по назначенным заказам.','info':'Только назначенные отправления и минимум сведений доставки.','processes':'P-03.','reports_to':'Координатор доставки.','limits':'Нет полной базы, финансов и других маршрутов; не копирует данные в личные каналы.'},
{'id':'POS-08','department':'Администрация и учёт','title':'Бухгалтер / документовед','units':1,'purpose':'Поддерживает учебный договорный, расчётный и документальный контур.','duties':'Ведёт реестр договоров; готовит сверки/акты; регистрирует, передаёт и архивирует файлы.','output':'Карточки договоров, учебные ведомости сверки и реестр документов.','info':'Договоры, условные суммы, документы проекта; данные заказа — агрегировано.','processes':'P-04; обеспечивающая функция.','reports_to':'Генеральный директор.','limits':'Не утверждает собственные корректировки и доступы.'},
{'id':'POS-09','department':'ИТ и сопровождение','title':'Системный администратор','units':1,'purpose':'Сопровождает учебную АС и технические сервисы по согласованным заявкам.','duties':'Поддерживает учётные записи и настройки; регистрирует изменения; поддерживает журналы/резервирование; эскалирует инциденты.','output':'Журнал администрирования, записи изменений и техническая сводка.','info':'Конфигурации, технические журналы и резервные копии; бизнес-данные только по разрешению.','processes':'Обеспечивает P-01…P-05.','reports_to':'Генеральный директор.','limits':'Не утверждает собственные привилегии; критические изменения согласуются отдельно; не выполняет независимый контроль собственной работы.'},
{'id':'POS-10','department':'Контроль информационной безопасности','title':'Специалист по информационной безопасности','units':1,'purpose':'Поддерживает организационные правила защиты и независимо контролирует соблюдение требований модели.','duties':'Консультирует владельцев; проверяет запросы/исключения; регистрирует инциденты; готовит рекомендации и контрольные записи.','output':'Записи проверок, рекомендации и сводка инцидентов.','info':'Правила доступа, журналы и сведения об инцидентах в необходимом объёме.','processes':'Независимый контроль P-01…P-05.','reports_to':'Генеральный директор с прямым каналом эскалации.','limits':'Не администрирует систему и не подтверждает собственные исключения; права предварительные.'}]
