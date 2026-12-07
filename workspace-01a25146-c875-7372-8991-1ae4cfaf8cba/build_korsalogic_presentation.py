from pathlib import Path
from io import BytesIO
from PIL import Image
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from docx import Document
from docx.shared import Inches as DocInches, Pt as DocPt, RGBColor as DocRGB
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_SECTION

ROOT = Path('/home/user/OIBAS_KORSALOGIC_T1')
LOGO = ROOT/'01_Организация'/'ЛОГО'/'korsalogic_horizontal_color_on-dark.png'
LOGO_LIGHT = ROOT/'01_Организация'/'ЛОГО'/'korsalogic_horizontal_color_on-white.png'
SITE = ROOT/'01_Организация'/'03_Объект'/'03-02_Ситуационный_план_OBJ-01_v1.0.png'
FLOOR = ROOT/'01_Организация'/'03_Объект'/'03-03_План_этажа_B-01_v1.0.png'
ASSET_MAP = ROOT/'01_Организация'/'04_Активы_и_информация'/'04-07_Размещение_активов_B-01_v1.0.png'
OUT = Path('/home/user/Презентация_КорсаЛогик_Контрольный_рубеж_09-11-2026.pptx')
SCRIPT_OUT = Path('/home/user/Сценарий_выступления_КорсаЛогик_7-10_минут.docx')

# Brand colors from the project's logo guide.
NAVY = '1E1040'
DARK = '160C36'
PURPLE = '8B5CF6'
LAVENDER = 'A78BFA'
BG = 'F7F6FB'
INK = '202233'
MUTED = '626A7A'
BORDER = 'E3E0EA'
WHITE = 'FFFFFF'
TEAL = '16845E'
TEAL_LIGHT = 'E6F5F1'
BLUE = '3D8BC9'
BLUE_LIGHT = 'E9F2FF'
ORANGE = 'E59A20'
ORANGE_LIGHT = 'FFF3DC'
RED = 'B94A48'
FONT = 'Arial'
W, H = 13.333, 7.5


def C(value):
    return RGBColor.from_string(value)


def set_bg(slide, color=BG):
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = C(color)


def rect(slide, x, y, w, h, fill=WHITE, line=BORDER, radius=True, line_width=0.8):
    kind = MSO_SHAPE.ROUNDED_RECTANGLE if radius else MSO_SHAPE.RECTANGLE
    sh = slide.shapes.add_shape(kind, Inches(x), Inches(y), Inches(w), Inches(h))
    sh.fill.solid(); sh.fill.fore_color.rgb = C(fill)
    sh.line.color.rgb = C(line); sh.line.width = Pt(line_width)
    return sh


def line(slide, x1, y1, x2, y2, color=BORDER, width=1.2, dash=None):
    sh = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
    sh.line.color.rgb = C(color); sh.line.width = Pt(width)
    if dash:
        sh.line.dash_style = dash
    return sh


def text(slide, x, y, w, h, value, size=14, color=INK, bold=False,
         align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.TOP, margin=0.02,
         font=FONT, italic=False, fit=False):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.clear(); tf.word_wrap = True
    tf.margin_left = Inches(margin); tf.margin_right = Inches(margin)
    tf.margin_top = Inches(margin); tf.margin_bottom = Inches(margin)
    tf.vertical_anchor = valign
    p = tf.paragraphs[0]
    p.alignment = align
    p.space_after = Pt(0)
    p.font.name = font; p.font.size = Pt(size); p.font.bold = bold; p.font.italic = italic
    p.font.color.rgb = C(color)
    p.text = value
    return tb


def pill(slide, x, y, w, label, fill=TEAL_LIGHT, color=TEAL, h=0.32, size=9.2):
    rect(slide, x, y, w, h, fill=fill, line=fill, radius=True, line_width=0.2)
    text(slide, x+0.06, y+0.005, w-0.12, h-0.01, label, size=size, color=color, bold=True,
         align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, margin=0)


def header(slide, section, title_txt, subtitle=None):
    text(slide, 0.55, 0.25, 5.5, 0.25, section.upper(), 8.5, PURPLE, True, valign=MSO_ANCHOR.MIDDLE)
    text(slide, 0.55, 0.54, 12.2, 0.48, title_txt, 25, NAVY, True, valign=MSO_ANCHOR.MIDDLE)
    if subtitle:
        text(slide, 0.57, 1.04, 12.0, 0.30, subtitle, 11, MUTED, False, valign=MSO_ANCHOR.MIDDLE)
        y = 1.42
    else:
        y = 1.22
    line(slide, 0.55, y, 12.78, y, BORDER, 1)
    return y + 0.18


def footer(slide, n, source=''):
    if source:
        text(slide, 0.55, 6.91, 11.95, 0.20, 'Основание: '+source, 7.5, MUTED, False, valign=MSO_ANCHOR.MIDDLE)
    line(slide, 0.55, 7.18, 12.78, 7.18, BORDER, 0.7)
    text(slide, 0.58, 7.20, 8.0, 0.18, 'OIBAS_KORSALOGIC_T1  ·  УЧЕБНАЯ МОДЕЛЬ', 7.5, MUTED, True, valign=MSO_ANCHOR.MIDDLE)
    text(slide, 11.8, 7.20, 0.95, 0.18, f'{n:02d} / 17', 7.5, MUTED, True,
         align=PP_ALIGN.RIGHT, valign=MSO_ANCHOR.MIDDLE)


def card(slide, x, y, w, h, title_txt, body, accent=PURPLE,
         title_size=14, body_size=11.5, fill=WHITE, body_color=INK):
    rect(slide, x, y, w, h, fill=fill, line=BORDER, radius=True)
    rect(slide, x, y, 0.075, h, fill=accent, line=accent, radius=False, line_width=0)
    text(slide, x+0.20, y+0.13, w-0.36, 0.32, title_txt, title_size, NAVY, True, valign=MSO_ANCHOR.MIDDLE)
    text(slide, x+0.20, y+0.53, w-0.38, h-0.65, body, body_size, body_color, False)


def add_picture_fit(slide, path, x, y, w, h):
    with Image.open(path) as im:
        iw, ih = im.size
    scale = min(w/iw, h/ih)
    nw, nh = iw*scale, ih*scale
    return slide.shapes.add_picture(str(path), Inches(x+(w-nw)/2), Inches(y+(h-nh)/2), width=Inches(nw), height=Inches(nh))


def crop_image_stream(path, box, bg='FFFFFF'):
    im = Image.open(path).convert('RGB')
    im = im.crop(box)
    buf = BytesIO(); im.save(buf, format='PNG'); buf.seek(0)
    return buf, im.size


def picture_stream_fit(slide, stream, dims, x, y, w, h):
    iw, ih = dims
    scale = min(w/iw, h/ih)
    nw, nh = iw*scale, ih*scale
    stream.seek(0)
    return slide.shapes.add_picture(stream, Inches(x+(w-nw)/2), Inches(y+(h-nh)/2), width=Inches(nw), height=Inches(nh))


def add_section_number(slide, x, y, number, color=PURPLE):
    sh = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x), Inches(y), Inches(0.36), Inches(0.36))
    sh.fill.solid(); sh.fill.fore_color.rgb = C(color); sh.line.color.rgb=C(color)
    text(slide, x, y+0.01, 0.36, 0.32, str(number), 10, WHITE, True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, margin=0)


prs = Presentation()
prs.slide_width = Inches(W); prs.slide_height = Inches(H)
blank = prs.slide_layouts[6]

# 01 — Title
s = prs.slides.add_slide(blank); set_bg(s, DARK)
# soft route motif on the right
line(s, 8.65, 1.05, 11.75, 1.05, PURPLE, 3)
line(s, 11.75, 1.05, 11.75, 5.9, LAVENDER, 3, MSO_LINE_DASH_STYLE.DASH)
line(s, 11.75, 5.9, 9.25, 5.9, PURPLE, 3)
for x,y,lab in [(8.55,0.94,'01'),(11.63,0.94,'02'),(11.63,5.77,'03'),(9.12,5.77,'04')]:
    sh=s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x), Inches(y), Inches(.24), Inches(.24)); sh.fill.solid(); sh.fill.fore_color.rgb=C(PURPLE); sh.line.color.rgb=C(PURPLE)
add_picture_fit(s, LOGO, 0.75, 0.55, 4.5, 1.35)
pill(s, 0.83, 2.18, 2.1, 'КОНТРОЛЬНЫЙ РУБЕЖ', fill='2A1A4B', color='D7C7FF', h=.36, size=9)
text(s, 0.82, 2.77, 8.75, 0.67, 'ООО «КорсаЛогик»', 34, WHITE, True, valign=MSO_ANCHOR.MIDDLE)
text(s, 0.85, 3.55, 8.35, 0.65, 'Представление учебной организации · ОИБАС · этапы 1–6', 19, 'E4DDF5', False)
text(s, 0.86, 4.53, 7.3, 0.38, 'Ситников Артём Денисович  ·  группа 11ОБ-397', 13, WHITE, True)
text(s, 0.86, 4.98, 5.8, 0.28, 'Индивидуальный проект  ·  9 ноября 2026', 11.5, 'CFC5E8')
rect(s, 0.84, 5.76, 7.1, 0.74, fill='24153F', line='45336A', radius=True)
text(s, 1.07, 5.92, 6.62, 0.35, 'УЧЕБНАЯ МОДЕЛЬ  ·  регистрация юрлица не выполнялась', 11, 'F1ECFF', True, valign=MSO_ANCHOR.MIDDLE)
text(s, 0.86, 6.83, 8.0, 0.22, 'Бизнес  ·  люди  ·  документы  ·  условный объект  ·  активы', 9.5, 'B9ADD2')
text(s, 11.85, 6.95, 0.75, 0.22, '01 / 17', 8.5, 'B9ADD2', True, align=PP_ALIGN.RIGHT)

# 02 — Logo meaning / origin
s=prs.slides.add_slide(blank); set_bg(s)
content_y=header(s,'01 · Идентичность','Знак: посылка · маршрут · защищённая доставка','Как выбран фирменный образ и что зафиксировано в проектных файлах')
add_picture_fit(s, LOGO_LIGHT, 0.65, 1.65, 5.15, 1.55)
rect(s, 6.05, 1.64, 6.58, 1.58, fill=NAVY, line=NAVY)
text(s, 6.36, 1.87, 5.95, 0.30, 'ПУТЬ СОЗДАНИЯ', 10, 'D7C7FF', True)
text(s, 6.36, 2.22, 5.95, 0.77, 'Вариант предложил ИИ; я выбрал знак и зафиксировал его в комплекте логотипа.', 16, WHITE, True, valign=MSO_ANCHOR.MIDDLE)
card(s,0.66,3.53,3.83,1.34,'Посылка','Заказ и складская логистика.',accent=PURPLE,body_size=12)
card(s,4.75,3.53,3.83,1.34,'Маршрут','Перемещение до получателя.',accent=BLUE,body_size=12)
card(s,8.84,3.53,3.83,1.34,'Щит + отметка','Контроль и защищённая доставка.',accent=TEAL,body_size=12)
text(s,0.67,5.18,2.0,0.25,'ПАЛИТРА ИЗ ГАЙДА',9,PURPLE,True)
for i,(label,col) in enumerate([('Основной','#1E1040'),('Акцент','#8B5CF6'),('Лаванда','#A78BFA'),('Фон','#160C36')]):
    x=0.7+i*3.02
    rect(s,x,5.55,2.62,0.34,fill=col[1:],line=col[1:],radius=True,line_width=.2)
    text(s,x,5.95,2.62,.25,f'{label}  {col}',9,MUTED,True,align=PP_ALIGN.CENTER,valign=MSO_ANCHOR.MIDDLE)
text(s,0.72,6.38,11.85,.25,'Символика и варианты для светлого/тёмного фона зафиксированы; цветам не приписывается неуказанная в проекте символика.',9.2,MUTED)
footer(s,2,'01_Организация/ЛОГО/README_логотип.md; комплект логотипа КорсаЛогик')

# 03 — Company profile
s=prs.slides.add_slide(blank); set_bg(s)
header(s,'02 · Предприятие','Кому и какую услугу моделирует КорсаЛогик','Региональный оператор складской и курьерской логистики для интернет-магазинов')
card(s,.66,1.65,3.8,3.8,'Клиент','Интернет-магазин / заказчик логистической услуги.\n\nООО «ТехноМаркет» — условная сторона учебного сценария, не подтверждённый действующий клиент.',accent=BLUE,title_size=16,body_size=14)
card(s,4.77,1.65,3.8,3.8,'Сервис','Приём заказа → складской учёт → комплектация → доставка → статус вручения или исключения.\n\nТакже: возвраты и претензии.',accent=PURPLE,title_size=16,body_size=14)
card(s,8.88,1.65,3.8,3.8,'Ценность','Единая прослеживаемая логистическая цепочка: заказчик видит, где заказ и чем завершилась доставка.\n\nЦелевой ориентир ≥98% доставок в срок — не измерен и не является гарантией.',accent=TEAL,title_size=16,body_size=14)
rect(s,.68,5.78,12.0,.62,fill=ORANGE_LIGHT,line=ORANGE_LIGHT)
text(s,.95,5.94,11.45,.27,'Проектная модель: реальные клиенты, объёмы заказов, тарифы и достигнутые показатели не заявляются.',10.5,'754B0E',True,valign=MSO_ANCHOR.MIDDLE)
footer(s,3,'01-01 v1.2; 00-02 v1.2')

# 04 — Foundation / legal model
s=prs.slides.add_slide(blank); set_bg(s)
header(s,'03 · Учреждение','Кто создал модель и какие решения приняты','Документы проекта фиксируют учебное учреждение, а не государственную регистрацию компании')
rect(s,.68,1.62,5.8,4.7,fill=WHITE,line=BORDER)
pill(s,.96,1.89,1.48,'УЧЕБНЫЙ СТАТУС',fill='F1EBFF',color=NAVY)
text(s,.98,2.43,5.05,.58,'Ситников Артём Денисович',20,NAVY,True)
text(s,.98,3.08,5.0,.35,'Единственный реальный участник проекта · группа 11ОБ-397',10.5,MUTED)
line(s,.98,3.62,6.10,3.62,BORDER,1)
text(s,.98,3.82,5.0,1.65,'00-01 — заявка\n00-02 — решение единственного участника\n00-03 — паспорт проекта\n00-05 — матрица ответственности',13,INK,False)
rect(s,6.82,1.62,5.82,4.7,fill=NAVY,line=NAVY)
text(s,7.15,1.91,5.12,.35,'ЧТО НЕ ЗАЯВЛЯЕТСЯ',10,'D7C7FF',True)
text(s,7.15,2.44,5.12,1.08,'Государственная регистрация не проводится.',21,WHITE,True)
text(s,7.15,3.63,5.05,1.0,'ИНН, ОГРН, реальные договоры и адрес не создавались.',15,'E4DDF5')
text(s,7.15,4.92,5.05,.86,'В модели автор назначен руководителем; ROLE-01…ROLE-04 — учебные проектные роли, не штат организации.',11.5,'D7C7FF')
footer(s,4,'00-01 v1.3; 00-02 v1.2; 00-03 v1.4; 00-05 v1.4')

# 05 — Business model
s=prs.slides.add_slide(blank); set_bg(s)
header(s,'04 · Бизнес-модель','Путь заказа — основа услуги и результата','Показываем логику ценности, не выдумывая финансовые условия')
steps=[('КЛИЕНТ','Интернет-магазин'),('ЗАКАЗ','Регистрация и ID'),('СКЛАД','Учёт и подбор'),('ДОСТАВКА','Маршрут и вручение'),('РЕЗУЛЬТАТ','Статус / исключение')]
xs=[.55,3.08,5.61,8.14,10.67]
for i,(a,b) in enumerate(steps):
    rect(s,xs[i],2.05,2.12,1.38,fill=WHITE,line=BORDER)
    pill(s,xs[i]+.17,2.22,1.78,a,fill=['E9F2FF','F1EBFF','E6F5F1','FFF3DC','E6F5F1'][i],color=[BLUE,NAVY,TEAL,'9A6500',TEAL][i],h=.30,size=8.2)
    text(s,xs[i]+.16,2.70,1.80,.48,b,12,INK,True,align=PP_ALIGN.CENTER,valign=MSO_ANCHOR.MIDDLE)
    if i<4:
        chevron=s.shapes.add_shape(MSO_SHAPE.CHEVRON, Inches(xs[i]+2.20), Inches(2.55), Inches(.28), Inches(.36))
        chevron.fill.solid(); chevron.fill.fore_color.rgb=C(LAVENDER); chevron.line.color.rgb=C(LAVENDER)
rect(s,.68,4.02,7.52,1.42,fill='F1EBFF',line='E3D8F8')
text(s,.98,4.27,6.9,.27,'ЗАКАЗЧИК ПОЛУЧАЕТ',9.2,PURPLE,True)
text(s,.98,4.67,6.9,.55,'Комплектованное отправление, понятный статус и документированную обработку исключения.',15,NAVY,True)
rect(s,8.55,4.02,4.08,1.42,fill=ORANGE_LIGHT,line=ORANGE_LIGHT)
text(s,8.82,4.25,3.53,.28,'ОГОВОРКА ПО D-01',9.2,'8C5C0A',True)
text(s,8.82,4.64,3.48,.60,'Объём, цена и сроки в учебном проекте не заполнены.',12.5,'704B13',True)
text(s,.73,5.91,11.85,.39,'Платёжная модель не раскрывается: документы задают сценарий услуги, но не подтверждённый доход.',10.5,MUTED,False)
footer(s,5,'01-01 v1.2; 01-06 v1.0; 01-07 v1.0; 01-08 v1.0')

# 06 — Processes
s=prs.slides.add_slide(blank); set_bg(s)
header(s,'05 · Процессы','Пять процессов связаны входами и результатами','Коды P-01…P-05 используются в текущей модели и документах')
proc=[
 ('P-01','Приём и регистрация','Заказ или запрос на уточнение',BLUE),
 ('P-02','Хранение и комплектация','Отправление + ведомость комплектации',TEAL),
 ('P-03','Доставка и вручение','Статус вручения / исключения',PURPLE),
 ('P-04','Расчёты и сверки','Ведомость сверки / учебный статус',ORANGE),
 ('P-05','Возвраты и претензии','Проект решения / корректировка',RED),
]
for i,(code,title_txt,outcome,accent) in enumerate(proc):
    x=.55+i*2.55
    rect(s,x,2.1,2.24,2.7,fill=WHITE,line=BORDER)
    add_section_number(s,x+.17,2.31,code[-2:],accent)
    text(s,x+.17,2.83,1.9,.24,code,10,accent,True)
    text(s,x+.17,3.15,1.91,.72,title_txt,13,NAVY,True)
    line(s,x+.17,4.00,x+2.04,4.00,BORDER,.8)
    text(s,x+.17,4.18,1.90,.46,'Выход',8.7,MUTED,True)
    text(s,x+.17,4.38,1.92,.36,outcome,9.3,INK,False)
    if i<4:
        chevron=s.shapes.add_shape(MSO_SHAPE.CHEVRON, Inches(x+2.28), Inches(3.18), Inches(.23), Inches(.34))
        chevron.fill.solid(); chevron.fill.fore_color.rgb=C(LAVENDER); chevron.line.color.rgb=C(LAVENDER)
rect(s,.68,5.36,11.95,.78,fill=NAVY,line=NAVY)
text(s,.98,5.53,11.34,.40,'Сквозной контроль: заказ → остаток → маршрут → результат → сверка/возврат',14,WHITE,True,align=PP_ALIGN.CENTER,valign=MSO_ANCHOR.MIDDLE)
footer(s,6,'01-01 v1.2; 01-04 v1.3; 04-08 «Зависимости»')

# 07 — Org structure
s=prs.slides.add_slide(blank); set_bg(s)
header(s,'06 · Структура','Подчинение соответствует процессам','Руководители функций владеют результатами; контроль ИБ отделён от администрирования')
rect(s,4.56,1.55,4.2,.66,fill=NAVY,line=NAVY)
text(s,4.75,1.65,3.82,.41,'POS-01  ·  Генеральный директор',14,WHITE,True,align=PP_ALIGN.CENTER,valign=MSO_ANCHOR.MIDDLE)
line(s,6.66,2.21,6.66,2.39,PURPLE,1.5)
line(s,1.65,2.39,11.68,2.39,PURPLE,1.5)
org=[
 ('КЛИЕНТЫ','POS-02 · руководитель\nPOS-03 ×2',BLUE),
 ('СКЛАД','POS-04 · руководитель\nPOS-05 ×2',TEAL),
 ('ДОСТАВКА','POS-06 · координатор\nPOS-07 ×2',PURPLE),
 ('АДМИНИСТРАЦИЯ','POS-08 · бухгалтер /\nдокументовед',ORANGE),
 ('ИТ-СОПРОВОЖДЕНИЕ','POS-09 · системный\nадминистратор',NAVY),
]
for i,(t,b,col) in enumerate(org):
    x=.48+i*2.56
    line(s,x+1.11,2.39,x+1.11,2.62,PURPLE,1.2)
    rect(s,x,2.62,2.30,1.55,fill=WHITE,line=BORDER)
    pill(s,x+.16,2.78,1.98,t,fill='F4F0FA',color=col,h=.30,size=8.0)
    text(s,x+.16,3.19,1.98,.74,b,10.5,INK,True,align=PP_ALIGN.CENTER,valign=MSO_ANCHOR.MIDDLE)
rect(s,1.05,4.72,11.20,.95,fill='E6F5F1',line='CFE7DE')
pill(s,1.30,4.91,1.50,'POS-10 · ИБ',fill=TEAL,color=TEAL,h=.32,size=8.8)
text(s,3.02,4.84,8.80,.57,'Независимая проверка и прямой канал к POS-01; POS-10 не подчинён системному администратору POS-09.',12,INK,True,valign=MSO_ANCHOR.MIDDLE)
text(s,1.08,5.94,11.2,.28,'Оргструктура и должности — учебная модель: фактический штат компании не заявляется.',10,MUTED,False,align=PP_ALIGN.CENTER)
footer(s,7,'01-03 v1.0; 02-01 v1.0; 02-02 v1.0')

# 08 — Staffing
s=prs.slides.add_slide(blank); set_bg(s)
header(s,'07 · Штатная модель','10 позиций распределены на 13 условных единиц','Численность объяснена нагрузкой процессов — это не фактическое расписание компании')
groups=[
 ('РУКОВОДСТВО','1','POS-01',NAVY),
 ('КЛИЕНТЫ','3','POS-02 ×1\nPOS-03 ×2',BLUE),
 ('СКЛАД','3','POS-04 ×1\nPOS-05 ×2',TEAL),
 ('ДОСТАВКА','3','POS-06 ×1\nPOS-07 ×2',PURPLE),
 ('ОБЕСПЕЧЕНИЕ','3','POS-08 ×1\nPOS-09 ×1\nPOS-10 ×1',ORANGE),
]
for i,(label,num,roles,col) in enumerate(groups):
    x=.57+i*2.53
    rect(s,x,2.00,2.26,2.76,fill=WHITE,line=BORDER)
    pill(s,x+.15,2.19,1.96,label,fill='F4F0FA',color=col,h=.31,size=8.1)
    text(s,x+.15,2.74,1.96,.62,num,32,col,True,align=PP_ALIGN.CENTER,valign=MSO_ANCHOR.MIDDLE)
    text(s,x+.18,3.50,1.90,.80,roles,10.5,INK,True,align=PP_ALIGN.CENTER,valign=MSO_ANCHOR.MIDDLE)
rect(s,.70,5.17,11.93,.88,fill=NAVY,line=NAVY)
text(s,.98,5.38,11.35,.45,'ИТОГО: 13 условных штатных единиц  ·  10 разных должностных позиций',16,WHITE,True,align=PP_ALIGN.CENTER,valign=MSO_ANCHOR.MIDDLE)
footer(s,8,'02-01 v1.0 · листы «Штат» и «Обоснование»; 02-02 v1.0')

# 09 — Authority
s=prs.slides.add_slide(blank); set_bg(s)
header(s,'08 · Полномочия','Решения, исполнение и контроль разделены','Матрица полномочий задаёт минимальный доступ; реальные учётные записи не создаются')
rows=[
 ('POS-01','Утверждает учебные решения и согласует критические изменения.','Не администрирует систему.',NAVY),
 ('POS-04','Владеет складским учётом; корректировки подтверждает руководитель склада.','Не меняет заказы и маршруты.',TEAL),
 ('POS-09','Выполняет технические изменения по согласованной заявке; ведёт журнал.','Не утверждает собственные привилегии.',PURPLE),
 ('POS-10','Независимо проверяет исключения и ведёт контрольные записи/эскалацию.','Не администрирует систему.',ORANGE),
]
for i,(code,desc,limit,col) in enumerate(rows):
    y=1.66+i*1.06
    rect(s,.70,y,11.93,.86,fill=WHITE,line=BORDER)
    pill(s,.88,y+.22,1.22,code,fill='F4F0FA',color=col,h=.34,size=9)
    text(s,2.30,y+.14,6.62,.60,desc,11.5,INK,True,valign=MSO_ANCHOR.MIDDLE)
    text(s,9.12,y+.12,3.22,.60,limit,9.5,MUTED,False,valign=MSO_ANCHOR.MIDDLE)
rect(s,.70,6.00,11.93,.48,fill='E6F5F1',line='CFE7DE')
text(s,.94,6.08,11.42,.30,'Принцип: исполнитель ≠ утверждающий ≠ независимый проверяющий',11,TEAL,True,align=PP_ALIGN.CENTER,valign=MSO_ANCHOR.MIDDLE)
footer(s,9,'02-04 v1.0; 01-10 v1.0; 01-11 v1.1')

# 10 — Contract chain
s=prs.slides.add_slide(blank); set_bg(s)
header(s,'09 · Документы и контрагенты','Два учебных сценария связывают услугу и объект','Шаблоны показывают логическую связность, а не заключённые договоры')
rect(s,.68,1.66,7.15,3.20,fill=WHITE,line=BORDER)
pill(s,.95,1.90,1.06,'D-01',fill='F1EBFF',color=NAVY,h=.33,size=9.4)
text(s,2.16,1.89,5.22,.34,'Оказание логистических услуг',15,NAVY,True)
text(s,.98,2.52,6.42,.65,'Исполнитель: ООО «КорсаЛогик»  →  условный заказчик: ООО «ТехноМаркет»',11.5,INK,True)
# linked documents
for i,(a,b) in enumerate([('01-06','проект договора'),('01-07','ТЗ услуги'),('01-08','форма акта')]):
    x=.98+i*2.13
    rect(s,x,3.44,1.88,.88,fill=['F4F0FA','E9F2FF','E6F5F1'][i],line=BORDER)
    text(s,x+.10,3.55,1.68,.22,a,10,[NAVY,BLUE,TEAL][i],True,align=PP_ALIGN.CENTER)
    text(s,x+.10,3.83,1.68,.28,b,9.5,INK,True,align=PP_ALIGN.CENTER)
    if i<2:
        line(s,x+1.9,3.88,x+2.10,3.88,LAVENDER,2)
rect(s,8.12,1.66,4.52,3.20,fill=NAVY,line=NAVY)
pill(s,8.42,1.91,1.06,'D-02',fill='2C1D4C',color='D7C7FF',h=.33,size=9.4)
text(s,9.62,1.88,2.67,.38,'Сценарий аренды',15,WHITE,True)
text(s,8.44,2.57,3.72,.68,'«ИП Северный склад» — предполагаемый арендодатель.',13,'E4DDF5',True)
text(s,8.44,3.48,3.72,.94,'Адрес, срок, плата и фактическое соглашение не подтверждены. Связь — с условной моделью OBJ-01.',10.5,'D7C7FF')
rect(s,.70,5.25,11.94,.80,fill=ORANGE_LIGHT,line=ORANGE_LIGHT)
text(s,.98,5.43,11.34,.42,'Даты, объём, стоимость, подписи и факт исполнения не выдумываются; пустой акт не подтверждает приёмку.',11,'754B0E',True,align=PP_ALIGN.CENTER,valign=MSO_ANCHOR.MIDDLE)
footer(s,10,'01-05 v1.0; 01-06 v1.0; 01-07 v1.0; 01-08 v1.0')

# 11 — Site / object
s=prs.slides.add_slide(blank); set_bg(s)
header(s,'10 · Объект','OBJ-01 — условная граница и размещение блока','Модель нужна для связки процессов, помещений и активов; это не реальный адрес объекта')
stream,dims=crop_image_stream(SITE,(55,180,1070,950))
picture_stream_fit(s,stream,dims,.42,1.55,7.45,5.15)
rect(s,8.18,1.68,4.45,4.92,fill=WHITE,line=BORDER)
text(s,8.48,1.96,3.85,.34,'УСЛОВНЫЕ ПАРАМЕТРЫ',10,PURPLE,True)
for y,big,small,col in [(2.48,'40 × 30 м','модельный участок',NAVY),(3.47,'18 × 12 м','блок B-01 · 216 м²',PURPLE),(4.46,'1 уровень','учебное допущение',TEAL)]:
    text(s,8.48,y,3.65,.42,big,21,col,True)
    text(s,8.50,y+.44,3.60,.25,small,10,MUTED)
line(s,8.48,5.36,12.30,5.36,BORDER,.8)
text(s,8.49,5.53,3.70,.82,'Адрес, обмер, аренда и права на реальный участок не подтверждены. План не является строительной или пожарной документацией.',10.2,'754B0E',True)
footer(s,11,'03-01 v1.0; 03-02 v1.0; 01-06 v1.0')

# 12 — Floor plan
s=prs.slides.add_slide(blank); set_bg(s)
header(s,'11 · Помещения','План B-01: девять функциональных зон','Номера и площади синхронизированы с экспликацией; значения условные')
stream,dims=crop_image_stream(FLOOR,(52,180,1048,950))
picture_stream_fit(s,stream,dims,.38,1.52,7.45,5.22)
rect(s,8.14,1.64,4.50,4.95,fill=WHITE,line=BORDER)
text(s,8.43,1.91,3.80,.32,'ФУНКЦИИ ПОМЕЩЕНИЙ',10,PURPLE,True)
text(s,8.44,2.35,3.80,1.14,'101–103  ·  приём, клиенты, координация\n104, 106  ·  комплектация и склад\n105  ·  архив документов',10.7,INK,True)
text(s,8.44,3.73,3.80,1.12,'107  ·  внутренний коридор\n108  ·  зона персонала\n109  ·  инженерная/связная точка',10.7,INK,True)
rect(s,8.41,5.21,3.92,.99,fill=ORANGE_LIGHT,line=ORANGE_LIGHT)
text(s,8.63,5.38,3.50,.62,'109 не проектируется как серверная. Оборудование и габариты не подтверждены.',10.0,'754B0E',True,valign=MSO_ANCHOR.MIDDLE)
footer(s,12,'03-03 v1.0; 03-04 «Экспликация»; 03-05 «Проёмы»')

# 13 — Asset inventory
s=prs.slides.add_slide(blank); set_bg(s)
header(s,'12 · Активы','Реестр связывает информацию, использование и ответственность','04-01 объединяет восемь рабочих листов; цифровой хостинг пока не выбран')
cols=[
 (.68,'ИНФОРМАЦИЯ','A-001  Заказ / получатель\nA-002, A-006  Складской учёт\nA-003  Маршрут / статус\nA-004  Договорные документы\nA-005  Возвраты / претензии','A-001/A-003 → POS-02/POS-06',BLUE),
 (4.77,'СИСТЕМА И КОНТРОЛЬ','S-001  Логическая АС УСКЛ\nA-007  Учётки / конфигурации\nA-008  Журнал ИБ\nA-009  Целевые резервные копии','Хостинг и резервирование не заданы',PURPLE),
 (8.86,'МАТЕРИАЛЫ / ОБОРУДОВАНИЕ','MAT-001  Товарные позиции\nEQ-001…EQ-007  Проектные ID\n101–109  Условные места использования','Фактическая инвентаризация не выполнена',TEAL),
]
for x,t,b,sub,col in cols:
    rect(s,x,1.76,3.78,3.90,fill=WHITE,line=BORDER)
    rect(s,x,1.76,3.78,.11,fill=col,line=col,radius=False,line_width=0)
    text(s,x+.22,2.05,3.34,.35,t,10.4,col,True)
    text(s,x+.22,2.63,3.34,1.65,b,11.2,INK,True)
    line(s,x+.22,4.52,x+3.55,4.52,BORDER,.8)
    text(s,x+.22,4.72,3.32,.67,sub,9.6,MUTED,False)
rect(s,.72,5.93,11.90,.47,fill='F1EBFF',line='E3D8F8')
text(s,.94,6.01,11.46,.28,'Значения A-001…A-011 — категории/модели, а не реальные записи; закупки и физическое размещение не подтверждены.',9.5,NAVY,True,align=PP_ALIGN.CENTER,valign=MSO_ANCHOR.MIDDLE)
footer(s,13,'04-01 v1.0; 04-02…04-08; 03-03/03-06/04-07 v1.0')

# 14 — CIA
s=prs.slides.add_slide(blank); set_bg(s)
header(s,'13 · Критичность информации','Пример К/Ц/Д: A-003 — маршрут и статус доставки','Шкала 1–3 — учебная оценка последствий, не правовая классификация или аудит угроз')
rect(s,.68,1.61,12.0,.75,fill=NAVY,line=NAVY)
text(s,.98,1.77,11.40,.42,'A-003  ·  Маршруты, назначения курьеров и статусы доставки  ·  владелец POS-06',14,WHITE,True,align=PP_ALIGN.CENTER,valign=MSO_ANCHOR.MIDDLE)
items=[
 ('К','КОНФИДЕНЦИАЛЬНОСТЬ','3','Лишняя копия может раскрыть маршрут и контакт получателя.',PURPLE),
 ('Ц','ЦЕЛОСТНОСТЬ','3','Подмена маршрута или статуса ведёт к неверному исполнению.',BLUE),
 ('Д','ДОСТУПНОСТЬ','3','Нет назначения/статуса — задерживается доставка и закрытие заказа.',TEAL),
]
for i,(letter,lab,num,why,col) in enumerate(items):
    x=.72+i*4.08
    rect(s,x,2.75,3.72,2.56,fill=WHITE,line=BORDER)
    add_section_number(s,x+.22,2.98,letter,col)
    text(s,x+.72,2.98,2.67,.30,lab,9.3,col,True,valign=MSO_ANCHOR.MIDDLE)
    text(s,x+.20,3.52,3.30,.72,num,40,col,True,align=PP_ALIGN.CENTER,valign=MSO_ANCHOR.MIDDLE)
    text(s,x+.26,4.37,3.20,.62,why,10.2,INK,False,align=PP_ALIGN.CENTER,valign=MSO_ANCHOR.MIDDLE)
rect(s,.72,5.68,11.90,.56,fill=ORANGE_LIGHT,line=ORANGE_LIGHT)
text(s,.98,5.81,11.38,.29,'К/Ц/Д = конфиденциальность / целостность / доступность. Реальные маршруты и получатели в комплект не включены.',10,'754B0E',True,align=PP_ALIGN.CENTER,valign=MSO_ANCHOR.MIDDLE)
footer(s,14,'04-01 «Классификация»; 04-03 «Критические активы»; 04-08 «Зависимости»')

# 15 — Traceability
s=prs.slides.add_slide(blank); set_bg(s)
header(s,'14 · Прослеживаемость','От процесса до последствий — единая цепочка','Пример P-03 показывает связь активов, помещений, ролей и результата')
nodes=[
 ('P-03','Доставка\nи вручение',BLUE),
 ('A-003','Маршрут\nи статус',PURPLE),
 ('103 → маршрут','Координация\nи назначение',TEAL),
 ('POS-06 → POS-07','Координатор\n→ курьер',ORANGE),
 ('Результат','Вручение /\nисключение',NAVY),
]
for i,(lab,desc,col) in enumerate(nodes):
    x=.58+i*2.55
    rect(s,x,2.14,2.19,1.48,fill=WHITE,line=BORDER)
    pill(s,x+.15,2.34,1.90,lab,fill='F4F0FA',color=col,h=.33,size=8.7)
    text(s,x+.16,2.86,1.88,.55,desc,11.2,INK,True,align=PP_ALIGN.CENTER,valign=MSO_ANCHOR.MIDDLE)
    if i<4:
        ch=s.shapes.add_shape(MSO_SHAPE.CHEVRON,Inches(x+2.23),Inches(2.69),Inches(.25),Inches(.32))
        ch.fill.solid(); ch.fill.fore_color.rgb=C(LAVENDER); ch.line.color.rgb=C(LAVENDER)
rect(s,.72,4.14,5.82,1.15,fill='E6F5F1',line='CFE7DE')
text(s,1.00,4.37,5.25,.25,'ЕСЛИ ЗВЕНО НЕДОСТУПНО',9.1,TEAL,True)
text(s,1.00,4.71,5.25,.40,'Маршрут не выдан → доставка задерживается → нужен статус исключения.',11,INK,True)
rect(s,6.78,4.14,5.83,1.15,fill='FFF3DC',line='F4E1B5')
text(s,7.06,4.37,5.25,.25,'ОГРАНИЧЕНИЕ ДОСТУПА',9.1,'9A6500',True)
text(s,7.06,4.71,5.25,.40,'Курьер видит только назначенное; A-003 не раскрывается всей базе.',11,INK,True)
text(s,.77,5.80,11.85,.30,'EQ-007 — проектное мобильное устройство, не подтверждённая закупка; реальный хостинг S-001 не выбран.',10,MUTED,False,align=PP_ALIGN.CENTER)
footer(s,15,'01-04 v1.3; 02-04 v1.0; 04-01/04-07/04-08 v1.0')

# 16 — Personal contribution & AI disclosure
s=prs.slides.add_slide(blank); set_bg(s)
header(s,'15 · Авторский вклад','Индивидуальная работа и использование ИИ','Важно показать не только результат, но и что именно подтверждено документами')
rect(s,.68,1.65,7.35,4.45,fill=WHITE,line=BORDER)
pill(s,.98,1.91,1.90,'ИНДИВИДУАЛЬНЫЙ ПРОЕКТ',fill='F1EBFF',color=NAVY,h=.34,size=8.2)
text(s,1.00,2.48,6.60,.36,'Ситников Артём Денисович  ·  ROLE-01',17,NAVY,True)
text(s,1.02,3.04,6.53,1.22,'В 00-10 зафиксированы 11 исходных действий от 20.10.2026: паспорт и профиль, заявка/решение, роли, RACI, календарь, журнал задач, реестр версий и сверка комплекта.',11.3,INK,False)
line(s,1.00,4.48,7.62,4.48,BORDER,.8)
text(s,1.02,4.69,6.52,.87,'Содержание модели этапов 5–6 разработано автором самостоятельно; результат — материалы 03-01…03-08 и 04-01…04-08.',11.2,INK,True)
rect(s,8.33,1.65,4.30,4.45,fill=NAVY,line=NAVY)
text(s,8.66,1.96,3.62,.32,'ИИ И ПРОВЕРКА',10,'D7C7FF',True)
text(s,8.66,2.43,3.62,1.08,'Логотип предложил ИИ; знак выбрал автор.',16,WHITE,True)
text(s,8.66,3.74,3.58,1.08,'ИИ помог с подготовкой структуры и визуального оформления этой презентации.',11.2,'E4DDF5',False)
text(s,8.66,5.03,3.56,.70,'Факты сверяются с проектными документами; решения и обоснование должен объяснить автор.',10.2,'D7C7FF',True)
rect(s,.70,6.27,11.92,.39,fill=ORANGE_LIGHT,line=ORANGE_LIGHT)
text(s,.92,6.31,11.45,.29,'Перед выступлением дополнить 00-10 v1.4 записью о личном вкладе в этапы 5–6: сейчас там отражены только исходные записи.',8.7,'754B0E',True,align=PP_ALIGN.CENTER,valign=MSO_ANCHOR.MIDDLE)
footer(s,16,'00-10 v1.4; авторское подтверждение о самостоятельной разработке содержания этапов 5–6')

# 17 — Conclusion / next step
s=prs.slides.add_slide(blank); set_bg(s)
header(s,'16 · Итог','Комплект этапов 1–6 готов к проверке — не к автоматической приёмке','Документы, цифры и схемы привязаны к текущей учебной модели')
card(s,.68,1.72,3.78,3.26,'ПОДГОТОВЛЕНО','Бизнес-модель, процессы, структура, полномочия, условный объект и реестр активов.\n\nКомплект проекта и версии — 00-09.',accent=TEAL,title_size=12.5,body_size=12)
card(s,4.77,1.72,3.78,3.26,'СТАТУС','G1/G2 не заявлены как пройденные.\n\nOBJ-01, размеры, штат и оборудование — учебные допущения; договоры не заключены.',accent=ORANGE,title_size=12.5,body_size=12)
card(s,8.86,1.72,3.78,3.26,'СЛЕДУЮЩИЙ ШАГ','До выступления — актуализировать 00-10.\n\nДалее: проектировать АС УСКЛ и сеть на этапах 7–8; вернуться к G2.',accent=PURPLE,title_size=12.5,body_size=12)
rect(s,.70,5.36,11.94,.86,fill=NAVY,line=NAVY)
text(s,1.02,5.56,11.30,.44,'Логистика — это путь заказа. Защита — контроль данных на каждом его шаге.',17,WHITE,True,align=PP_ALIGN.CENTER,valign=MSO_ANCHOR.MIDDLE)
footer(s,17,'00-06 v1.4; 00-07 v1.8; 00-09 v1.11; 03-01…03-08; 04-01…04-08')

# Presentation properties: leave metadata blank per project rules.
props = prs.core_properties
for attr in ('author','title','subject','keywords','comments','last_modified_by','category','content_status','identifier','language','version'):
    try: setattr(props, attr, '')
    except Exception: pass
prs.save(OUT)

# Speaker script, targeted at an 8-minute delivery.
notes = [
('1. Титульный слайд', 'Здравствуйте. Я представляю индивидуальный учебный проект ОИБАС — модель ООО «КорсаЛогик». Это учебная организация регионального оператора складской и курьерской логистики. Сегодня покажу, как связаны бизнес, люди, документы, условный объект и информационные активы. Реальная государственная регистрация не выполнялась.'),
('2. Логотип', 'Знак объединяет три идеи: посылку, маршрут и защиту доставки. Вариант предложил ИИ, а знак выбрал я. В папке проекта сохранены основные версии для светлого и тёмного фона, документов и печати. Я опираюсь на зафиксированный в README смысл и не приписываю цветам отдельную историю, которой в проекте нет.'),
('3. Профиль предприятия', 'КорсаЛогик моделируется как региональный оператор для интернет-магазинов. Компания принимает заказ, обеспечивает хранение и комплектацию, организует доставку, сообщает статус вручения или исключения и обрабатывает возвраты. ООО «ТехноМаркет» фигурирует только как условный заказчик. Ориентир по своевременности доставки указан как цель, а не достигнутый результат.'),
('4. Учреждение и статус', 'В проекте есть заявка, решение единственного участника и паспорт модели. Единственный реальный участник проекта — я, Ситников Артём Денисович; учебная модель назначает меня руководителем. При этом юридическое лицо не регистрировалось: ИНН, ОГРН, реальный адрес и юридический статус не заявляются. ROLE-01—04 — учебные роли проекта.'),
('5. Бизнес-модель', 'Ценность услуги — прослеживаемый путь заказа от регистрации до результата. Клиент получает комплектованное отправление или понятный документированный статус исключения. В проекте D-01 связан с техническим заданием и формой акта. Объём, цена и срок не заполнены, поэтому презентация не заявляет фактические продажи или выручку.'),
('6. Процессы', 'Модель разделена на пять связанных процессов. P-01 регистрирует заказ; P-02 отвечает за хранение и комплектацию; P-03 — за доставку и вручение; P-04 — за учебные расчёты и сверки; P-05 — за возвраты и претензии. Для каждого процесса определён результат, а коды одинаково используются в паспорте и модели процессов.'),
('7. Организационная структура', 'Функции группируются вокруг генерального директора: клиентский отдел, склад, доставка, администрация, ИТ-сопровождение и контроль ИБ. POS-10 выделен независимо от системного администратора POS-09 и имеет прямой канал эскалации к руководителю. Так разделены исполнение технических действий и их контроль.'),
('8. Штат', 'В учебной модели десять должностных позиций и тринадцать условных штатных единиц. По три единицы выделены клиентам, складу и доставке; остальные распределены между руководством, учётом, ИТ и контролем ИБ. Количество объясняет возможное разделение нагрузки, но не является реальным расписанием, наймом или подтверждённым штатом.'),
('9. Полномочия', 'Матрица полномочий ограничивает доступ по роли. Руководитель склада подтверждает складские корректировки; координатор видит только нужные для маршрута данные; системный администратор выполняет согласованные изменения, но не утверждает собственные привилегии; специалист ИБ проверяет независимо. Реальные учётные записи и сетевые ACL не создавались.'),
('10. Контрагенты и договоры', 'D-01 описывает условный логистический сценарий с ООО «ТехноМаркет», D-02 — предполагаемую аренду у ИП «Северный склад». D-01 связан с техническим заданием и формой акта; D-02 — с условной моделью объекта. Ни один документ не является заключённым договором; адрес, стоимость, срок и исполнение не подтверждены.'),
('11. Объект', 'Для привязки процессов построена условная модель OBJ-01: участок сорок на тридцать метров и блок восемнадцать на двенадцать метров, двести шестнадцать квадратных метров. Адрес и аренда не установлены. Это схема учебного сценария, а не обмер, строительный проект или утверждённое решение по пожарной безопасности.'),
('12. Помещения', 'В блоке показаны помещения 101–109: приёмная, работа с заказами, координация, комплектация, архив, склад, коридор, зона персонала и инженерная точка. Номера увязаны с экспликацией и проёмами. Помещение 109 — только условная точка связи, а не серверная; реальные габариты и оснащение не подтверждены.'),
('13. Активы', 'Реестр содержит информационные категории A-001—A-011, логическую систему S-001, проектные коды оборудования EQ-001—EQ-007 и материальную модель MAT-001. Для категорий указаны владельцы, процессы, жизненный цикл и предполагаемое использование. Это не реальные клиентские записи и не инвентаризация закупленного оборудования.'),
('14. Критичность К/Ц/Д', 'Пример A-003 — маршруты и статусы доставки — оценён как три, три, три по конфиденциальности, целостности и доступности. Раскрытие маршрута затрагивает сведения о доставке; подмена данных может направить отправление неправильно; отсутствие статуса задерживает процесс. Шкала от одного до трёх учебная и не является юридической классификацией или результатом аудита.'),
('15. Прослеживаемость', 'Связь можно проследить от P-03 к активу A-003 и минимальным данным заказа A-001, затем к комнате координации и назначенному маршруту. Владелец — POS-06, курьер POS-07 использует только назначенные сведения. Потеря маршрута задержит доставку; избыточная копия может раскрыть информацию. Мобильное устройство EQ-007 — только проектное допущение.'),
('16. Личный вклад и ИИ', 'Проект индивидуальный. Ведомость 00-10 фиксирует одиннадцать исходных действий от двадцатого октября. Содержание этапов пять и шесть я разработал самостоятельно; результаты представлены в паспорте объекта, реестрах и планах. Перед выступлением нужно дописать эти действия в 00-10: текущая редакция содержит только исходные записи. ИИ предложил вариант логотипа, который я выбрал; в этой презентации ИИ помог со структурой и визуальным оформлением.'),
('17. Итоги и следующий шаг', 'К рубежу подготовлены документы по шести этапам, но наличие файлов не означает приёмку. G1 и G2 не отмечены как пройденные; G2 также зависит от последующих материалов по автоматизированной системе и сети. Перед выступлением я дополню ведомость личного вклада, а затем продолжу проектированием АС УСКЛ и сетевой архитектуры на этапах семь и восемь.'),
]

doc = Document()
sec=doc.sections[0]
sec.top_margin=DocInches(.65); sec.bottom_margin=DocInches(.65); sec.left_margin=DocInches(.8); sec.right_margin=DocInches(.8)
normal=doc.styles['Normal']; normal.font.name='Arial'; normal.font.size=DocPt(11); normal.font.color.rgb=DocRGB(32,34,51)
normal.paragraph_format.space_after=DocPt(5)
for name in ('Title','Heading 1','Heading 2'):
    st=doc.styles[name]; st.font.name='Arial'; st.font.color.rgb=DocRGB(30,16,64)

title=doc.add_paragraph(); title.alignment=WD_ALIGN_PARAGRAPH.CENTER
r=title.add_run('Сценарий выступления\nООО «КорсаЛогик»'); r.bold=True; r.font.name='Arial'; r.font.size=DocPt(22); r.font.color.rgb=DocRGB(30,16,64)
p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER
r=p.add_run('Контрольный рубеж ОИБАС · этапы 1–6 · целевое время 7–10 минут'); r.font.name='Arial'; r.font.size=DocPt(11); r.font.color.rgb=DocRGB(98,106,122)
p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER
r=p.add_run('Ситников Артём Денисович · 11ОБ-397 · 9 ноября 2026'); r.font.name='Arial'; r.font.size=DocPt(10); r.font.color.rgb=DocRGB(98,106,122)
doc.add_paragraph('Материалы для устного рассказа. Не читать дословно: показывать документ или схему, на которые опирается тезис.')
for heading,body in notes:
    h=doc.add_paragraph(style='Heading 2'); h.paragraph_format.space_before=DocPt(8); h.paragraph_format.space_after=DocPt(2)
    h.add_run(heading)
    p=doc.add_paragraph(body)
    p.paragraph_format.line_spacing=1.08
# Mention the important evidence gap without hiding it.
p=doc.add_paragraph()
r=p.add_run('Перед выступлением: '); r.bold=True; r.font.color.rgb=DocRGB(140,92,10)
p.add_run('актуализировать 00-10, добавив подтверждённые автором действия по этапам 5–6; не заявлять прохождение G1/G2.')
cp=doc.core_properties
for attr in ('author','title','subject','keywords','comments','last_modified_by'):
    try: setattr(cp,attr,'')
    except Exception: pass
doc.save(SCRIPT_OUT)

# Print a compact build summary for QA.
word_count=sum(len(body.split()) for _,body in notes)
print({'pptx':str(OUT),'slides':len(prs.slides),'speaker_script':str(SCRIPT_OUT),'spoken_words':word_count})
