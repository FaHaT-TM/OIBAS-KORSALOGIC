# -*- coding: utf-8 -*-
"""
Сборка презентации «ОИБАС — КорсаЛогик: контрольный рубеж G2»
по образцу /home/user/uploads/Aetheris G2.pdf (15 слайдов).

Стиль эталона:
  фон #FFFFFF; kicker 14 pt #546575 (Arial, разрядка);
  заголовок 25 pt bold #142B45; подзаголовок 17 pt;
  карточки #E8F0FA без рамок; акцентный блок #2268A3;
  таблицы — линии #D8D4D4, шапка #F5F5F5, 1-я колонка bold;
  футер 12.5 pt #546575.
Геометрия эталона 960×540 pt → 13.333×7.5 in (10 pt = 1/72 in).
"""
from pptx import Presentation
from pptx.util import Pt, Emu, Inches
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
import copy

# ---------- палитра и константы эталона ----------
NAVY = RGBColor(0x14, 0x2B, 0x45)      # заголовки, основной текст
GREY = RGBColor(0x54, 0x65, 0x75)      # kicker, футер, подписи
CARD = RGBColor(0xE8, 0xF0, 0xFA)      # карточки и акцентные блоки-заливки
BLUE = RGBColor(0x22, 0x68, 0xA3)      # синий акцент (стрелки, «FW-01»)
LINE = RGBColor(0xD8, 0xD4, 0xD4)      # линии таблиц
HDR = RGBColor(0xF5, 0xF5, 0xF5)       # шапка таблицы
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
FONT = "Arial"

PT = 12700          # EMU в пункте
def P(v):           # «пункты эталона» → EMU
    return Emu(int(round(v * PT)))

W, H = 960, 540     # размер эталона в пунктах

prs = Presentation()
prs.slide_width = P(W)
prs.slide_height = P(H)
BLANK = prs.slide_layouts[6]


# ---------- базовые помощники ----------
def strip_style(shp):
    """Убрать p:style — иначе LibreOffice/PowerPoint добавляют тень темы."""
    el = shp._element
    for st in el.findall(qn('p:style')):
        el.remove(st)
    return shp


def new_slide():
    s = prs.slides.add_slide(BLANK)
    bg = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, P(W), P(H))
    bg.fill.solid(); bg.fill.fore_color.rgb = WHITE
    bg.line.fill.background(); bg.shadow.inherit = False
    strip_style(bg)
    return s


def txbox(s, x, y, w, h, *, wrap=True, anchor=MSO_ANCHOR.TOP):
    tb = s.shapes.add_textbox(P(x), P(y), P(w), P(h))
    tf = tb.text_frame
    tf.word_wrap = wrap
    tf.vertical_anchor = anchor
    tf.margin_left = 0; tf.margin_right = 0
    tf.margin_top = 0; tf.margin_bottom = 0
    return tf


def para(tf, text, *, size=17, bold=False, color=NAVY, first=False,
         space_before=0, space_after=0, line=None, align=PP_ALIGN.LEFT,
         spacing=None, italic=False):
    p = tf.paragraphs[0] if first else tf.add_paragraph()
    p.alignment = align
    if space_before: p.space_before = Pt(space_before)
    if space_after: p.space_after = Pt(space_after)
    if line: p.line_spacing = line
    r = p.add_run(); r.text = text
    f = r.font
    f.name = FONT; f.size = Pt(size); f.bold = bold; f.italic = italic
    f.color.rgb = color
    if spacing is not None:          # разрядка как в kicker эталона
        r.font._rPr.set('spc', str(int(spacing * 100)))
    return p


def kicker(s, text, x=40, y=26):
    tf = txbox(s, x, y, 700, 26)
    para(tf, text, size=14, color=GREY, first=True, spacing=1.2)


def doc_kicker(s, code, x=36, y=20):
    """«ДОКУМЕНТ 05-01» — kicker с разрядкой."""
    tf = txbox(s, x, y, 600, 26)
    p = tf.paragraphs[0]
    r1 = p.add_run(); r1.text = "ДОКУМЕНТ "
    r1.font.name = FONT; r1.font.size = Pt(14); r1.font.color.rgb = GREY
    r1.font._rPr.set('spc', '120')
    r2 = p.add_run(); r2.text = code
    r2.font.name = FONT; r2.font.size = Pt(14); r2.font.color.rgb = GREY
    r2.font._rPr.set('spc', '120')


def title(s, text, x=36, y=43, w=888, size=25):
    tf = txbox(s, x, y, w, 52)
    para(tf, text, size=size, bold=True, first=True, line=0.95)


def lead(s, text, x=36, y=91, w=888, size=17):
    tf = txbox(s, x, y, w, 46)
    para(tf, text, size=size, first=True, line=1.18)


def footer(s, text, x=40, y=507):
    tf = txbox(s, x, y, 820, 22)
    para(tf, text, size=12.5, color=GREY, first=True)


def card(s, x, y, w, h, *, fill=CARD, line_color=None, line_w=1.0, radius=None):
    shp = s.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE if radius else MSO_SHAPE.RECTANGLE,
        P(x), P(y), P(w), P(h))
    if radius:
        shp.adjustments[0] = radius
    if fill is None:
        shp.fill.background()
    else:
        shp.fill.solid(); shp.fill.fore_color.rgb = fill
    if line_color is None:
        shp.line.fill.background()
    else:
        shp.line.color.rgb = line_color; shp.line.width = Pt(line_w)
    shp.shadow.inherit = False
    strip_style(shp)
    return shp


def card_text(s, x, y, w, h, *, head=None, body=None, head_size=19.5,
              body_size=17, head_color=NAVY, body_color=NAVY,
              pad_l=20, pad_t=18, space=10, line=1.16):
    tf = txbox(s, x + pad_l, y + pad_t, w - 2 * pad_l, h - 2 * pad_t)
    first = True
    if head:
        para(tf, head, size=head_size, color=head_color, first=True, line=1.05)
        first = False
    if body:
        para(tf, body, size=body_size, color=body_color, first=first,
             space_before=space, line=line)
    return tf


def rule(s, x=36, y=78, w=293, h=3, color=GREY):
    """Короткая линия под заголовком (слайды 7, 12, 14, 15 эталона)."""
    shp = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, P(x), P(y), P(w), P(h))
    shp.fill.solid(); shp.fill.fore_color.rgb = color
    shp.line.fill.background(); shp.shadow.inherit = False
    strip_style(shp)
    return shp


def rule_title(s, text, *, x=36, y=13, w=888, rule_w=293):
    tf = txbox(s, x, y, w, 48)
    para(tf, text, size=25, first=True)
    rule(s, x, y + 57, rule_w, 3)


def hline(s, x1, y, x2, color=LINE, w=1.0):
    shp = s.shapes.add_connector(1, P(x1), P(y), P(x2), P(y))
    shp.line.color.rgb = color; shp.line.width = Pt(w)
    strip_style(shp)


def vline(s, x, y1, y2, color=LINE, w=1.0):
    shp = s.shapes.add_connector(1, P(x), P(y1), P(x), P(y2))
    shp.line.color.rgb = color; shp.line.width = Pt(w)
    strip_style(shp)


def arrow(s, x1, y1, x2, y2, color=NAVY, w=1.0):
    shp = s.shapes.add_connector(1, P(x1), P(y1), P(x2), P(y2))
    shp.line.color.rgb = color; shp.line.width = Pt(w)
    ln = shp.line._get_or_add_ln()
    tail = ln.makeelement(qn('a:tailEnd'), {'type': 'triangle', 'w': 'med', 'len': 'med'})
    ln.append(tail)
    strip_style(shp)


def table(s, x, y, w, col_w, rows, *, header=True, row_h=34, fs=14.5,
          head_fs=14.5, first_bold=True, pad=13, head_pad=None,
          header_fill=None):
    """Таблица «как в эталоне»: серые линии, шапка #F5F5F5, 1-я колонка bold."""
    n_rows, n_cols = len(rows), len(col_w)
    gt = s.shapes.add_table(n_rows, n_cols, P(x), P(y), P(w), P(row_h * (n_rows - 1) + 34))
    tbl = gt.table
    # отключить «полосатость» темы Office
    tblPr = tbl._tbl.tblPr
    tblPr.set('bandRow', '0'); tblPr.set('firstRow', '0')
    total = sum(col_w)
    for i, cw in enumerate(col_w):
        tbl.columns[i].width = P(w * cw / total)
    for ri, row in enumerate(rows):
        tbl.rows[ri].height = P(34 if (ri == 0 and header) else row_h)
        for ci, val in enumerate(row):
            cell = tbl.cell(ri, ci)
            cell.margin_left = P(pad); cell.margin_right = P(pad)
            cell.margin_top = P(7); cell.margin_bottom = P(7)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.fill.solid()
            if ri == 0 and header:
                cell.fill.fore_color.rgb = header_fill or HDR
            else:
                cell.fill.fore_color.rgb = WHITE
            tf = cell.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            r = p.add_run(); r.text = str(val)
            r.font.name = FONT
            r.font.size = Pt(head_fs if (ri == 0 and header) else fs)
            r.font.color.rgb = NAVY
            r.font.bold = bool(ri == 0 and header) or (first_bold and ci == 0)
    _table_borders(tbl, n_rows, n_cols)
    return gt


def _table_borders(tbl, n_rows, n_cols):
    """Тонкие горизонтальные линии #D8D4D4, без вертикальных (как в эталоне)."""
    for ri in range(n_rows):
        for ci in range(n_cols):
            tc = tbl.cell(ri, ci)._tc
            tcPr = tc.get_or_add_tcPr()
            for tag in ('a:lnL', 'a:lnR'):
                for el in tcPr.findall(qn(tag)):
                    tcPr.remove(el)
            for tag in ('a:lnT', 'a:lnB'):
                for el in tcPr.findall(qn(tag)):
                    tcPr.remove(el)
            for tag in ('a:lnL', 'a:lnR'):
                ln = tcPr.makeelement(qn(tag), {'w': '0', 'cap': 'flat', 'cmpd': 'sng', 'algn': 'ctr'})
                nofill = ln.makeelement(qn('a:noFill'), {})
                ln.append(nofill)
                tcPr.append(ln)


def styled_table(s, x, y, w, col_w, rows, *, header_row_bg=HDR, row_h=34,
                 fs=14.5, head_fs=14.5, pad=13):
    gt = table(s, x, y, w, col_w, rows, row_h=row_h, fs=fs, head_fs=head_fs, pad=pad,
               header_fill=header_row_bg)
    tbl = gt.table
    # нижняя линия под каждой строкой + верхняя под шапкой
    for ri in range(len(rows)):
        for ci in range(len(col_w)):
            tc = tbl.cell(ri, ci)._tc
            tcPr = tc.get_or_add_tcPr()
            for tag in ('a:lnT', 'a:lnB'):
                for el in tcPr.findall(qn(tag)):
                    tcPr.remove(el)
            for tag, wpt in (('a:lnT', '6350' if ri <= 1 else '6350'), ('a:lnB', '6350')):
                ln = tcPr.makeelement(qn(tag), {'w': wpt, 'cap': 'flat', 'cmpd': 'sng', 'algn': 'ctr'})
                fill = ln.makeelement(qn('a:solidFill'), {})
                clr = fill.makeelement(qn('a:srgbClr'), {'val': 'D8D4D4'})
                fill.append(clr); ln.append(fill)
                tcPr.append(ln)
    return gt


def bullet_list(s, x, y, w, items, *, size=17, gap=9, marker="•", color=NAVY,
                indent=16):
    tf = txbox(s, x, y, w, 20 + 26 * len(items))
    first = True
    for it in items:
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        p.space_before = Pt(0 if first else gap)
        p.line_spacing = 1.16
        r1 = p.add_run(); r1.text = marker + "\u2002"
        r1.font.name = FONT; r1.font.size = Pt(size); r1.font.color.rgb = color
        r2 = p.add_run(); r2.text = it
        r2.font.name = FONT; r2.font.size = Pt(size); r2.font.color.rgb = color
    return tf


def vlabel(s, x, y, w, h, text, *, size=12.5, color=GREY, spacing=1.2):
    tf = txbox(s, x, y, w, h)
    para(tf, text, size=size, color=color, first=True, spacing=spacing)


def place(png):
    return f"/home/user/deck_assets/{png}"


# =====================================================================
# СЛАЙД 1 — титул (эталон, стр. 1)
# =====================================================================
s = new_slide()
kicker(s, "КОНТРОЛЬНЫЙ РУБЕЖ G2  ·  ОИБАС", 40, 26)
tf = txbox(s, 40, 49, 620, 96)
para(tf, "ОИБАС — КорсаЛогик: контрольный", size=31.5, bold=True, first=True, line=1.06)
para(tf, "рубеж G2", size=31.5, bold=True, line=1.06)
tf = txbox(s, 40, 138, 570, 62)
para(tf, "Архитектура защиты учебной автоматизированной", size=19.5, first=True, line=1.16)
para(tf, "системы складской и курьерской логистики", size=19.5, line=1.16)

card(s, 40, 206, 264, 174)
vlabel(s, 56, 224, 220, 22, "ОБЪЕКТ ЗАЩИТЫ", size=12.5)
tf = txbox(s, 56, 246, 230, 120)
para(tf, "Система ", size=17, first=True, line=1.2)
tf.paragraphs[0].runs[0].text = ""
p = tf.paragraphs[0]
r = p.add_run(); r.text = "Система АС УСКЛ"
r.font.name = FONT; r.font.size = Pt(17); r.font.bold = True; r.font.color.rgb = NAVY
r = p.add_run(); r.text = ": заказы, склад, маршруты, расчёты и обращения."
r.font.name = FONT; r.font.size = Pt(17); r.font.color.rgb = NAVY
p.line_spacing = 1.2

card(s, 316, 206, 264, 174)
vlabel(s, 332, 224, 220, 22, "СТАТУС ПРОЕКТА", size=12.5)
tf = txbox(s, 332, 246, 230, 120)
p = tf.paragraphs[0]
p.line_spacing = 1.2
r = p.add_run(); r.text = "Контрольный рубеж G2"
r.font.name = FONT; r.font.size = Pt(17); r.font.bold = True; r.font.color.rgb = NAVY
r = p.add_run(); r.text = ": фиксация границ, топологии, VLAN, ролей и сетевых ACL."
r.font.name = FONT; r.font.size = Pt(17); r.font.color.rgb = NAVY

s.shapes.add_picture(place('ill_hero.png'), P(620), P(100), P(255), P(341))
# логотип проекта в правом нижнем углу — вместо знака эталона
s.shapes.add_picture("/home/user/OIBAS_KORSALOGIC_T1/01_Организация/ЛОГО/"
                     "korsalogic_horizontal_color_on-white.png",
                     P(802), P(500), P(118), P(33.7))
footer(s, "Учебная защита проектных решений  ·  Документы 05-01 — 05-10", 40, 484)


# =====================================================================
# СЛАЙД 2 — назначение системы (эталон, стр. 2)
# =====================================================================
s = new_slide()
s.shapes.add_picture(place('ill_object.png'), P(36), P(100), P(255), P(340))
kicker(s, "НАЗНАЧЕНИЕ СИСТЕМЫ", 376, 22)
tf = txbox(s, 376, 46, 540, 62)
para(tf, "АС УСКЛ: учебная система", size=25, bold=True, first=True, line=1.1)
para(tf, "учёта заказов и логистики", size=25, bold=True, line=1.1)
tf = txbox(s, 376, 122, 500, 80)
para(tf, "Комплекс предназначен для регистрации заказов, складского учёта, "
         "комплектации, маршрутов и статусов доставки, расчётов и обращений.",
     size=17, first=True, line=1.2)

card(s, 376, 214, 548, 105)
card_text(s, 376, 214, 548, 105, head="Физическая инфраструктура комплекса",
          body="Площадка B-01: комнаты 101–109, техническое помещение 109 со шкафом CAB-01, "
               "рабочие места и склад.", pad_l=16, pad_t=16, space=8)
card(s, 376, 331, 548, 105)
card_text(s, 376, 331, 548, 105, head="Характер решаемых задач",
          body="Учебная модель оператора логистики: до 300 отправлений в месяц, до 120 позиций "
               "справочника; не реальные перевозки.", pad_l=16, pad_t=16, space=8)

tf = txbox(s, 376, 452, 500, 60)
para(tf, "Учебный характер исключает обработку реальных данных клиентов и "
         "действительные перевозки.", size=12.5, color=NAVY, first=True, line=1.25)


# =====================================================================
# СЛАЙД 3 — активы и требования ИБ (эталон, стр. 3)
# =====================================================================
s = new_slide()
kicker(s, "АКТИВЫ И ТРЕБОВАНИЯ ИБ", 40, 34)
tf = txbox(s, 40, 55, 640, 48)
para(tf, "Основные информационные активы", size=25, bold=True, first=True)
tf = txbox(s, 40, 104, 600, 56)
para(tf, "Триада защиты ключевых ресурсов: конфиденциальность, целостность и "
         "доступность.", size=17, first=True, line=1.2)

BLOCKS = [
    ("A-001: Заказ и сведения получателя",
     "Заказная запись, адрес доставки и статусы — главный охраняемый актив; "
     "К/Ц/Д = 3/3/3, владелец POS-11."),
    ("A-003 и A-004: маршруты, договоры, расчёты",
     "Маршруты и назначения курьеров, договорные и сверочные документы, "
     "агрегаты для расчётов."),
    ("A-007 / A-008 / A-009: конфигурации, журналы, копии",
     "Учётные записи и настройки АС, журнал событий ИБ, резервные копии "
     "на NAS-01 и трёх носителях."),
]
y = 174
for head, body in BLOCKS:
    card(s, 40, y, 646, 105)
    tf = txbox(s, 56, y + 18, 610, 30)
    para(tf, head, size=19.5, first=True, line=1.05)
    tf = txbox(s, 56, y + 52, 610, 40)
    para(tf, body, size=17, first=True, line=1.16)
    y += 117

s.shapes.add_picture(place('ill_assets.png'), P(722), P(175), P(190), P(190))


# =====================================================================
# СЛАЙД 4 — 05-01 границы АС (эталон, стр. 4)
# =====================================================================
s = new_slide()
doc_kicker(s, "05-01")
title(s, "Границы автоматизированной системы — 05-01")
lead(s, "Контролируемый периметр разделяет доверенную среду выполнения и внешние "
        "недоверенные сети.")

# левый блок «Внешняя среда»
card(s, 36, 140, 190, 208, fill=None, line_color=RGBColor(0x8F, 0x9A, 0xA5), line_w=1.0)
tf = txbox(s, 50, 152, 165, 48)
para(tf, "Внешняя среда", size=16.5, bold=True, first=True, line=1.1)
para(tf, "(Недоверенная)", size=16.5, bold=True, line=1.1)
for i, item in enumerate(["Интернет", "Удалённые\nподключения", "Недоверенные\nустройства"]):
    vline(s, 52, 214 + i * 46, 244 + i * 46, color=RGBColor(0xB9, 0xCC, 0xDB), w=1.5)
    tf = txbox(s, 62, 214 + i * 46, 155, 34)
    para(tf, item, size=15, first=True, line=1.1)

# синий блок периметра
card(s, 234, 140, 120, 200, fill=BLUE)
tf = txbox(s, 242, 152, 104, 70)
para(tf, "FW-01 /", size=15, bold=True, color=WHITE, first=True, line=1.1,
     align=PP_ALIGN.CENTER)
para(tf, "Периметр ИБ", size=15, bold=True, color=WHITE, line=1.1, align=PP_ALIGN.CENTER)
tf = txbox(s, 242, 214, 104, 70)
para(tf, "(Контроль", size=13, color=WHITE, first=True, line=1.15, align=PP_ALIGN.CENTER)
para(tf, "доступа,", size=13, color=WHITE, line=1.15, align=PP_ALIGN.CENTER)
para(tf, "инспекция сессий)", size=13, color=WHITE, line=1.15, align=PP_ALIGN.CENTER)
tf = txbox(s, 238, 312, 112, 22)
para(tf, "Строгий контроль", size=13, color=WHITE, first=True, align=PP_ALIGN.CENTER)

# контур АС
card(s, 384, 140, 500, 208, fill=None, line_color=RGBColor(0x8F, 0x9A, 0xA5), line_w=1.0)
tf = txbox(s, 398, 152, 470, 24)
para(tf, "Контур АС УСКЛ (доверенный периметр)", size=14.5, bold=True, first=True)
ZS = [("Пользовательский контур", ["WS-01…WS-09", "АРМ 102/103/104/106", "Приёмная 101"]),
      ("Серверный сегмент", ["SRV-01, SRV-02", "DB-01 (ВМ)", "NAS-01"]),
      ("Управление", ["WKS-ADM (103)", "VLAN 10", "FW-01 / SW-01"])]
zx = 398
for name, items in ZS:
    card(s, zx, 182, 152, 150, fill=None, line_color=RGBColor(0xB9, 0xCC, 0xDB), line_w=1.0)
    tf = txbox(s, zx + 10, 192, 132, 40)
    para(tf, name, size=13, bold=True, first=True, line=1.1)
    tf = txbox(s, zx + 10, 232, 132, 90)
    first = True
    for it in items:
        para(tf, it, size=12, first=first, line=1.12, space_before=0 if first else 6)
        first = False
    zx += 164

arrow(s, 226, 356, 384, 356, color=NAVY, w=1.0)

# подписи под схемой
vlabel(s, 36, 368, 400, 22, "ВНУТРИ ДОВЕРЕННОГО ПЕРИМЕТРА", size=12.5)
tf = txbox(s, 36, 394, 420, 90)
para(tf, "Серверы, рабочие места, учётные записи (A-007) и журналы (A-008); "
         "локальный хостинг в шкафу CAB-01 помещения 109, внешнее облако не используется.",
     size=17, first=True, line=1.2)
vlabel(s, 492, 368, 420, 22, "СНАРУЖИ И НА ГРАНИЦЕ", size=12.5)
tf = txbox(s, 492, 394, 432, 90)
para(tf, "Заказчик, получатель, провайдер «Сибнет-Телеком», внешняя почта через SMTP-шлюз "
         "и подрядчик-курьер. Передача — только в минимальном объёме, каждый канал имеет "
         "владельца и основание.", size=17, first=True, line=1.2)


# =====================================================================
# СЛАЙД 5 — 05-02 DFD (эталон, стр. 5)
# =====================================================================
s = new_slide()
doc_kicker(s, "05-02")
title(s, "Путь заказа: от заявки до акта — 05-02")
lead(s, "Для каждого шага определены источник, получатель, хранимый актив и основание передачи.")

STEPS = [
    ("ico_doc", "Приём и регистрация", "Клиент → P-01: заявка, позиции, адрес. "
     "Хранение в A-001, основание — договор D-01."),
    ("ico_box", "Комплектация", "P-01 → P-02: позиции и остатки; ведомость "
     "комплектации в A-002 (склад, POS-13)."),
    ("ico_route", "Маршрут и вручение", "P-03 → D-02: маршрут и статус в A-003; "
     "курьер POS-16 видит только назначенное."),
    ("ico_archive", "Сверка и архив", "P-04 → A-004: акт и архив в 105; выгрузка "
     "агрегатов для расчётов — POS-19."),
]
POS = [(87, 118), (537, 118), (87, 232), (537, 232)]
for (ic, head, body), (bx, by) in zip(STEPS, POS):
    s.shapes.add_picture(place(f"icons/{ic}.png"), P(bx - 36), P(by + 2), P(22), P(22))
    tf = txbox(s, bx, by, 300, 30)
    para(tf, head, size=19.5, first=True)
    tf = txbox(s, bx, by + 36, 305, 80)
    para(tf, body, size=16, first=True, line=1.2)

card(s, 36, 373, 888, 95)
tf = txbox(s, 52, 389, 840, 24)
para(tf, "РЕГЛАМЕНТ ПОТОКОВ ДАННЫХ", size=12.5, first=True, spacing=1.2)
tf = txbox(s, 52, 416, 848, 46)
para(tf, "Данные за пределы границы передаются только в минимальном объёме (ID, адрес, статус); "
         "DFD отвечает на вопрос «куда идёт информация», а адреса и порты описаны в 05-03 и 05-04.",
     size=16, first=True, line=1.2)


# =====================================================================
# СЛАЙД 6 — 05-05 узлы и сервисы (эталон, стр. 6, 8 карточек 2×4)
# =====================================================================
s = new_slide()
doc_kicker(s, "05-05")
title(s, "Сервисные функции разделены по узлам — 05-05", size=24)
lead(s, "Изоляция сервисов по отдельным узлам не даёт инциденту на одном сервисе "
        "остановить всю систему.", size=16.5)

NODES = [
    ("SRV-01", "сервер приложений: CRM, регистрация заказов, учётные записи; 10.40.30.11."),
    ("SRV-02", "склад, маршруты и отчёты; ведомости комплектации; 10.40.30.12."),
    ("DB-01", "база данных заказов, PostgreSQL на ВМ; отдельное копирование; 10.40.30.21."),
    ("NAS-01", "хранилище резервных копий 4 ТБ; отдельный VLAN 50; 10.40.50.10."),
    ("WKS-ADM", "АРМ администрирования в 103; только VLAN 10, без выхода в интернет."),
    ("WS-01…WS-09", "рабочие места операторов, координации и склада; 9 АРМ в VLAN 20."),
    ("MED-01…MED-03", "носители копий: сейф 105 (MED-01, MED-02) и холодный диск вне площадки."),
    ("FW-01 / SW-01", "межсетевой экран и коммутатор ядра; шкаф CAB-01 в помещении 109."),
]
x0, y0 = 36, 160
cw, ch = 438, 90
for i, (head, body) in enumerate(NODES):
    cx = x0 + (i % 2) * 450
    cy = y0 + (i // 2) * ch
    card(s, cx, cy, cw, ch - 2)
    tf = txbox(s, cx + 14, cy + 13, cw - 28, ch - 20)
    p = tf.paragraphs[0]; p.line_spacing = 1.16
    r = p.add_run(); r.text = head + " — "
    r.font.name = FONT; r.font.size = Pt(15); r.font.bold = True; r.font.color.rgb = NAVY
    r = p.add_run(); r.text = body
    r.font.name = FONT; r.font.size = Pt(15); r.font.color.rgb = NAVY


# =====================================================================
# СЛАЙД 7 — 05-03 топология (эталон, стр. 7)
# =====================================================================
s = new_slide()
doc_kicker(s, "05-03")
title(s, "Топология соединяет рабочие зоны и сервисы — 05-03")
lead(s, "Иерархическая сеть: граничный контроль, центральная коммутация, "
        "сегментированные рабочие зоны и зона копий.")

# схема: Интернет → FW-01 → SW-01 → 5 VLAN
def node(cx, cy, w, h, text, *, sub=None, fill=WHITE, line_color=NAVY, tcolor=NAVY,
         size=13, bold=True):
    shp = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, P(cx - w / 2), P(cy - h / 2), P(w), P(h))
    shp.adjustments[0] = 0.12
    shp.fill.solid(); shp.fill.fore_color.rgb = fill
    shp.line.color.rgb = line_color; shp.line.width = Pt(1.0)
    shp.shadow.inherit = False
    strip_style(shp)
    tf = shp.text_frame
    tf.word_wrap = True
    tf.margin_left = P(4); tf.margin_right = P(4); tf.margin_top = 0; tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
    r = p.add_run(); r.text = text
    r.font.name = FONT; r.font.size = Pt(size); r.font.bold = bold; r.font.color.rgb = tcolor
    if sub:
        p2 = tf.add_paragraph(); p2.alignment = PP_ALIGN.CENTER
        r2 = p2.add_run(); r2.text = sub
        r2.font.name = FONT; r2.font.size = Pt(10); r2.font.color.rgb = GREY
    return shp

node(480, 152, 180, 40, "ИНТЕРНЕТ / ПРОВАЙДЕР", sub="оптика 100 Мбит/с + LTE-резерв",
     fill=CARD, size=12)
arrow(s, 480, 172, 480, 196)
node(480, 216, 200, 42, "FW-01 · межсетевой экран",
     sub="NAT, ACL, VPN, журнал соединений", fill=RGBColor(0xDD, 0xE8, 0xF4))
arrow(s, 480, 237, 480, 258)
node(480, 278, 200, 40, "SW-01 · коммутатор ядра",
     sub="802.1Q, VLAN 10/20/30/40/50", fill=RGBColor(0xE3, 0xEC, 0xF6))

VLAN = [("VLAN 10", "Управление", "10.40.10.0/24"),
        ("VLAN 20", "Рабочие места", "10.40.20.0/24"),
        ("VLAN 30", "Серверы", "10.40.30.0/24"),
        ("VLAN 40", "Гости", "10.40.40.0/24"),
        ("VLAN 50", "Копии", "10.40.50.0/24")]
bx = 36
bw = 168
gap = 12
y_bar = 320
for i, (v, name, net) in enumerate(VLAN):
    x = bx + i * (bw + gap)
    vline(s, x + bw / 2, 298, y_bar)
    shp = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, P(x), P(y_bar), P(bw), P(58))
    shp.adjustments[0] = 0.12
    shp.fill.solid(); shp.fill.fore_color.rgb = CARD
    shp.line.color.rgb = RGBColor(0xB9, 0xCC, 0xDB); shp.line.width = Pt(1.0)
    shp.shadow.inherit = False
    strip_style(shp)
    tf = shp.text_frame; tf.word_wrap = True
    tf.margin_left = P(6); tf.margin_right = P(6); tf.margin_top = P(4); tf.margin_bottom = P(4)
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
    r = p.add_run(); r.text = f"{v} · {name}"
    r.font.name = FONT; r.font.size = Pt(12.5); r.font.bold = True; r.font.color.rgb = NAVY
    p2 = tf.add_paragraph(); p2.alignment = PP_ALIGN.CENTER
    r2 = p2.add_run(); r2.text = net
    r2.font.name = FONT; r2.font.size = Pt(10.5); r2.font.color.rgb = GREY
# горизонтальная шина
hline(s, 36 + bw / 2, 298, 924 - bw / 2, color=RGBColor(0xB9, 0xCC, 0xDB))

COLS = [("Периметр", "Межсетевой экран FW-01 инспектирует трафик, отделяет интернет "
                     "от внутренних сетей и ведёт журнал соединений."),
        ("Ядро коммутации", "Коммутатор SW-01 держит VLAN 10/20/30/40/50; тестовый VLAN 70 "
                            "включается только на проверку. Маршрутизация — через FW-01."),
        ("Изоляция зон", "Рабочие места, серверы, гости и копии разнесены по разным "
                         "сегментам: гость не видит серверы, копии — не видны из VLAN 20.")]
for i, (head, body) in enumerate(COLS):
    x = 36 + i * 304
    tf = txbox(s, x, 400, 280, 30)
    para(tf, head, size=19.5, first=True)
    tf = txbox(s, x, 436, 288, 70)
    para(tf, body, size=12.5, first=True, line=1.25)


# =====================================================================
# СЛАЙД 8 — 05-04 VLAN (эталон, стр. 8, две таблицы)
# =====================================================================
s = new_slide()
doc_kicker(s, "05-04")
title(s, "Шесть VLAN разделяют сеть по назначению — 05-04", size=24)
lead(s, "Адресное пространство 10.40.0.0/16 разбито на подсети /24 с отдельной политикой "
        "доступа для каждого сегмента.")

left = [["VLAN · подсеть", "Назначение и состав узлов"],
        ["10 · Управление\n10.40.10.0/24", "FW-01, SW-01, WKS-ADM; только администрирование, статические адреса"],
        ["20 · Рабочие места\n10.40.20.0/24", "WS-01…WS-09; CRM, склад и маршруты по HTTPS; DHCP-пул"],
        ["30 · Серверы и АС\n10.40.30.0/24", "SRV-01, SRV-02, DB-01; сервисы и база заказов, DHCP нет"],
        ["40 · Гости\n10.40.40.0/24", "Гостевые устройства; только интернет, внутренние сети запрещены"]]
right = [["VLAN · подсеть", "Назначение и состав узлов"],
         ["50 · Резерв и копии\n10.40.50.0/24", "NAS-01; копирование по расписанию, доступ из VLAN 30"],
         ["70 · Стенд\n10.40.70.0/24", "ВМ восстановления SRV-01/SRV-02; изолирован, только на время проверки"]]
styled_table(s, 36, 158, 438, [40, 60], left, row_h=62, fs=12.5, head_fs=12.5, pad=10)
styled_table(s, 486, 158, 438, [40, 60], right, row_h=62, fs=12.5, head_fs=12.5, pad=10)

tf = txbox(s, 36, 440, 888, 60)
para(tf, "Шлюз — первый адрес подсети; маршрутизация между VLAN только через FW-01. "
         "VLAN 70 добавлен для учебного восстановления (05-09), 10.40.60.0/24 — свободный пул развития.",
     size=13, color=GREY, first=True, line=1.25)


# =====================================================================
# СЛАЙД 9 — 05-06 ролевая матрица (эталон, стр. 9, RBAC-таблица)
# =====================================================================
s = new_slide()
doc_kicker(s, "05-06")
title(s, "Права определяются служебными обязанностями — 05-06", size=24)
lead(s, "Ролевая модель RBAC построена на принципе наименьших привилегий: роль в системе "
        "не шире служебной обязанности.", size=16.5)

rows = [["Роль", "Доступ к данным", "Системный доступ", "Ограничения безопасности"],
        ["Руководитель заказов\nPOS-11", "Заказы A-001 — чтение и запись", "Веб-клиент CRM (HTTPS 443)",
         "Склад — только статус; договоры — нет доступа"],
        ["Специалист по заказам\nPOS-12", "Только назначенные заказы", "Веб-клиент CRM (HTTPS 443)",
         "Нет доступа к чужим заказам и к БД"],
        ["Кладовщик-оператор\nPOS-14", "Склад A-002 в своей зоне", "Терминал склада, VLAN 20",
         "Заказы — только ID задания, без адресов"],
        ["Курьер\nPOS-16", "Только назначенный заказ", "Мобильное устройство EQ-007",
         "Личные каналы запрещены; маршрут не копируется"],
        ["Администратор ИТ\nPOS-25", "Нет доступа к содержимому заказов", "Администрирование с WKS-ADM, VLAN 10",
         "Администрирование не даёт права читать данные"],
        ["Специалист ИБ\nPOS-27", "Чтение по основанию; журнал ИБ A-008", "Просмотр журналов, контроль прав",
         "Проверяет права, но не администрирует систему"]]
styled_table(s, 36, 158, 888, [23, 26, 25, 26], rows, row_h=44, fs=12.5, head_fs=13, pad=10)

tf = txbox(s, 36, 470, 888, 40)
para(tf, "Ключевое правило: технический администратор обслуживает узлы, но не имеет полномочий "
         "на просмотр заказов клиентов; POS-27 проверяет права, но не администрирует систему.",
     size=14, bold=True, first=True, line=1.2)


# =====================================================================
# СЛАЙД 10 — 05-07 ACL (эталон, стр. 10)
# =====================================================================
s = new_slide()
doc_kicker(s, "05-07")
title(s, "ACL разрешают только обоснованные соединения — 05-07", size=24)
lead(s, "Политика «запрещено всё, что явно не разрешено»: несанкционированное межсегментное "
        "взаимодействие блокируется по умолчанию.", size=16.5)

rows = [["Соединение", "Правило доступа"],
        ["Рабочие места → приложения", "VLAN 20 → SRV-01/SRV-02: только HTTPS (443/tcp). "
                                       "Прямой доступ к DB-01 (5432/tcp) запрещён."],
        ["Рабочие места → сеть управления", "VLAN 20 → VLAN 10 — запрещено: рабочие места не управляют сетью."],
        ["Администрирование → серверы", "VLAN 10 → SRV-01/SRV-02 (22, 443) и FW-01/SW-01 — только с WKS-ADM, "
                                        "с журналированием."],
        ["Серверы → рабочие места", "VLAN 30 → VLAN 20 — запрещено: серверы не инициируют соединения к АРМ."],
        ["Гостевой сегмент (VLAN 40)", "Только выход в интернет через NAT; доступ к внутренним VLAN — DENY."]]
styled_table(s, 36, 156, 888, [30, 70], rows, row_h=42, fs=13, head_fs=13.5, pad=11)

card(s, 36, 418, 888, 95)
vlabel(s, 52, 432, 400, 22, "ИТОГ РУБЕЖА G2", size=12.5)
tf = txbox(s, 52, 456, 848, 46)
para(tf, "Комплект 05-01 — 05-10 фиксирует границы, потоки, узлы, сеть, права, ACL и "
         "восстановление: это целостная основа для развёртывания АС УСКЛ.", size=16,
     first=True, line=1.2)


# =====================================================================
# СЛАЙД 11 — 05-08 учётные записи (эталон, стр. 11, 7 карточек)
# =====================================================================
s = new_slide()
rule_title(s, "Управление учётными записями — 05-08", y=13)
STEPS = ["Заявка руководителя", "Согласование владельцем ресурса", "Проверка необходимости доступа",
         "Создание учётной записи", "Проверка прав по 05-06", "Периодический пересмотр",
         "Отзыв при увольнении или изменении обязанностей"]
rects = [(36, 107, 213, 122), (261, 107, 213, 122), (486, 107, 213, 122), (711, 107, 213, 122),
         (36, 240, 288, 100), (336, 240, 288, 100), (636, 240, 288, 100)]
for i, (txt, (x, y, w, h)) in enumerate(zip(STEPS, rects), start=1):
    card(s, x, y, w, h, fill=None, line_color=RGBColor(0xC7, 0xCC, 0xD0), line_w=1.0, radius=0.06)
    tf = txbox(s, x + 15, y + 13, w - 30, 22)
    para(tf, str(i), size=17, color=GREY, first=True)
    tf = txbox(s, x + 15, y + 43, w - 30, h - 52)
    para(tf, txt, size=17, first=True, line=1.18)
tf = txbox(s, 36, 356, 700, 30)
para(tf, "Действия фиксируются в журналах", size=18, bold=True, first=True)
tf = txbox(s, 36, 400, 888, 90)
para(tf, "Критические права (VLAN 10, доступ к A-007) выдаются на срок до 30 дней; общие учётные записи "
         "запрещены, а при увольнении доступ закрывается в день увольнения. Реальные логины, пароли "
         "и ключи в учебном комплекте не создаются.", size=15, first=True, line=1.25)


# =====================================================================
# СЛАЙД 12 — 05-09 резервирование (эталон, стр. 12)
# =====================================================================
s = new_slide()
tf = txbox(s, 36, 13, 430, 90)
para(tf, "Резервирование и восстановление — 05-09", size=25, first=True, line=1.1)
rule(s, 36, 104, 177, 3)

tf = txbox(s, 36, 139, 400, 30)
para(tf, "Объекты резервирования", size=20, first=True)
bullet_list(s, 36, 182, 420, [
    "база заказов DB-01 — ежедневная копия на NAS-01, полная по воскресеньям;",
    "конфигурации SRV-01 и сетевого оборудования, ведомости SRV-02;",
    "критические документы A-004 — бумажный архив в 105;",
    "журналы ИБ и резервные копии A-001…A-009 с учётом сроков хранения.",
], size=16, gap=8)

tf = txbox(s, 498, 15, 400, 30)
para(tf, "Проектные цели", size=20, first=True)
tf = txbox(s, 498, 53, 420, 40)
para(tf, "RPO — 24 часа", size=28, bold=True, first=True)
tf = txbox(s, 498, 110, 420, 40)
para(tf, "RTO — 4 часа", size=28, bold=True, first=True)
tf = txbox(s, 498, 178, 420, 62)
para(tf, "Ответственный: POS-28, инженер по резервному копированию; решение о восстановлении — POS-01.",
     size=16, first=True, line=1.2)
tf = txbox(s, 498, 252, 430, 96)
para(tf, "Три линии копий: сейф 105 (MED-01 недельная и MED-02 месячная в опечатанном конверте) и "
         "холодный диск MED-03 вне площадки у POS-28; ключи хранятся отдельно от носителя.",
     size=16, first=True, line=1.22)
tf = txbox(s, 498, 356, 430, 72)
para(tf, "Результат восстановления проверяется ежемесячно учебным восстановлением на стенд "
         "10.40.70.0/24 с записью в журнале.", size=16, first=True, line=1.22)


# =====================================================================
# СЛАЙД 13 — 05-10 спецификация (эталон, стр. 13)
# =====================================================================
s = new_slide()
rule_title(s, "Спецификация оборудования — 05-10", y=13, rule_w=293)
rows = [["Позиция", "Функция на топологии", "Помещение"],
        ["FW-01", "межсетевой экран: сегментация, NAT, VPN", "109"],
        ["SW-01", "управляемый коммутатор: VLAN 10/20/30/40/50", "109"],
        ["SRV-01, SRV-02, DB-01", "прикладные функции, склад и база заказов", "109"],
        ["NAS-01", "резервное хранилище копий", "109"],
        ["MED-01…MED-03", "недельная, месячная и холодная копии", "105 / вне площадки"],
        ["WS-01…WS-09, WKS-ADM", "рабочие места и АРМ администрирования", "102, 103, 104, 106"],
        ["CAB-01, UPS-01", "запираемый шкаф 19\" и ИБП: питание и физический контроль", "109"]]
styled_table(s, 36, 103, 888, [30, 52, 18], rows, row_h=34, fs=14, head_fs=14.5, pad=13)
tf = txbox(s, 36, 396, 888, 24)
para(tf, "Каждая позиция связана с функцией на топологии", size=16, first=True)
tf = txbox(s, 36, 430, 888, 70)
para(tf, "Тринадцать позиций; закупка не подтверждена — состав обоснован только нагрузкой "
         "учебной модели (до 300 отправлений в месяц, 9 рабочих мест).",
     size=14, color=GREY, first=True, line=1.25)


# =====================================================================
# СЛАЙД 14 — согласованность документации (эталон, стр. 14)
# =====================================================================
s = new_slide()
rule_title(s, "Согласованность документации", y=17, rule_w=293)
left = ["03 — помещения и объект", "04 — информационные активы", "02 — сотрудники и роли",
        "05-01 / 05-02 — границы и потоки", "05-03 / 05-04 — топология и адреса"]
right = ["05-05 — сервисы и серверы", "05-06 / 05-07 — права и ACL",
         "05-08 — жизненный цикл доступа", "05-09 — восстановление",
         "05-10 — оборудование"]
bullet_list(s, 36, 98, 420, left, size=17, gap=14)
bullet_list(s, 504, 98, 420, right, size=17, gap=14)
tf = txbox(s, 36, 330, 888, 120)
para(tf, "Проверка сквозной цепочки: процесс P-03 → актив A-003 → помещение 103 → сервис SRV-02 → "
         "VLAN 30 → право POS-15. Ни один элемент не существует сам по себе: адрес узла есть в 05-03, "
         "05-04 и 05-10, роль — в 02-01, 05-06 и 05-08.", size=15, first=True, line=1.3)


# =====================================================================
# СЛАЙД 15 — итог G2 (эталон, стр. 15)
# =====================================================================
s = new_slide()
tf = txbox(s, 36, 27, 600, 50)
para(tf, "Итог G2", size=25, first=True)
rule(s, 36, 91, 293, 3)
tf = txbox(s, 36, 124, 900, 40)
para(tf, "Процесс → Информация → Помещение → Сервис → Сеть → Доступ → Восстановление",
     size=22, first=True)
tf = txbox(s, 36, 384, 860, 90)
para(tf, "КорсаЛогик — согласованная модель", size=30, first=True, line=1.1)
para(tf, "автоматизированной системы", size=30, line=1.1)
tf = txbox(s, 36, 476, 860, 30)
para(tf, "Результат: архитектурная основа для модели защиты информации и следующего рубежа G3",
     size=18, color=GREY, first=True)


# =====================================================================
# ЗАМЕТКИ ДОКЛАДЧИКА (совпадают с файлом доклада)
# =====================================================================
NOTES = [
"Добрый день. Это ООО «КорсаЛогик» — учебная логистическая компания: приём заказов, склад, комплектация, доставка и работа с возвратами. Сегодня — контрольный рубеж G2. Я показываю не отдельные документы, а одну согласованную картину: что защищаем, где это лежит, через какие узлы идёт информация, кто имеет право доступа и как система восстанавливается после отказа. Всё, что вы увидите, — учебная модель; адреса, адресация и оборудование являются проектными допущениями.",
"АС УСКЛ — учебная автоматизированная система учёта заказов и логистических операций: регистрация заказа, складской учёт, комплектация, маршруты и статусы доставки, расчёты и обращения. Физическая основа — площадка B-01 площадью 216 м²: девять помещений 101–109, в техническом 109 стоит запираемый шкаф CAB-01. Масштаб по ТЗ: до 300 отправлений в месяц и до 120 позиций справочника. Это модель, а не действующая перевозка.",
"Защищаем конкретные активы с владельцем и местом. Главный — A-001, заказная запись и минимальные сведения получателя: К/Ц/Д = 3/3/3, владелец POS-11. Второй блок — A-003 и A-004: маршруты, назначения курьеров, договорные и сверочные документы. Третий — служебные активы: A-007 конфигурации, A-008 журнал ИБ, A-009 копии. Без настроек, журналов и копий любая защита остаётся декларацией.",
"05-01 отвечает на вопрос «где кончается система». Внутри границы — серверы, рабочие места, учётные записи и журналы; хостинг локальный, в CAB-01 помещения 109, внешнее облако не используется. Снаружи — заказчик, получатель, провайдер «Сибнет-Телеком», внешняя почта и подрядчик-курьер; у каждого канала есть основание и владелец. За пределы границы уходит минимум: идентификатор, адрес, статус.",
"DFD показывает путь данных одного заказа и не заменяет топологию: здесь нет ни адресов, ни портов. Приём → A-001 по договору D-01. Комплектация → ведомость в A-002, владелец POS-13. Маршрут и вручение → A-003, курьер POS-16 видит только назначенное. Сверка и архив → A-004 и бумажный архив в 105, агрегаты для расчётов получает POS-19.",
"Сервисные функции разделены по узлам. SRV-01 — приложения, CRM и учётные записи, 10.40.30.11. SRV-02 — склад, маршруты и отчёты, 10.40.30.12. DB-01 — база заказов на PostgreSQL, отдельная ВМ 10.40.30.21. NAS-01 — хранилище копий в отдельном VLAN 50. WKS-ADM — АРМ администрирования в 103, только VLAN 10. Девять рабочих мест — в VLAN 20. Носители MED-01…MED-03 вынесены из шкафа.",
"Сеть иерархическая: интернет оптикой 100 Мбит/с от учебного оператора, резерв — LTE на порту WAN. Первый рубеж — FW-01: NAT, фильтрация, VPN, журнал соединений. Второй — SW-01 с 802.1Q: держит VLAN 10/20/30/40/50, маршрутизация только через межсетевой экран. Рабочие места, серверы, гости и копии разнесены по сегментам. Честно про слабое место: FW-01 и SW-01 — единая точка отказа.",
"Частная сеть 10.40.0.0/16 разбита на подсети /24. VLAN 10 — управление, VLAN 20 — рабочие места с DHCP, VLAN 30 — серверы и база без DHCP, VLAN 40 — гости (только интернет), VLAN 50 — резерв и копии, VLAN 70 — изолированный стенд восстановления. Шлюз — первый адрес подсети; 10.40.60.0/24 — свободный пул развития.",
"Права определяются служебной обязанностью. POS-11 читает и изменяет заказы, но не видит склад, маршруты и договоры. POS-12 — только назначенные заказы. POS-14 — склад в своей зоне и никаких адресов. POS-16 — только назначенный заказ. Ключевое правило: администратор ИТ POS-25 обслуживает узлы, но не читает заказы; POS-27 проверяет права, но не администрирует систему.",
"Политика ACL — «запрещено всё, что явно не разрешено»: одиннадцать правил, у каждого обоснование и согласующие POS-24 и POS-27. Рабочим местам — только HTTPS к SRV-01/SRV-02; прямой доступ к базе 5432/tcp запрещён; из VLAN 20 в VLAN 10 нельзя; администрирование только с WKS-ADM и с журналированием; серверы не инициируют соединения к АРМ; гостям — только интернет.",
"Доступ выдаётся по процедуре: заявка руководителя, согласование владельцем ресурса и ИБ, создание учётной записи, проверка прав по 05-06, отзыв при увольнении или смене роли. Пересмотр — не реже раза в квартал, отзыв — в день увольнения. Критические права выдаются до 30 дней. Реальных логинов, паролей и ключей в учебном комплекте нет.",
"Копия — это ещё не восстановление. DB-01 копируется ежедневно на NAS-01, полная копия — по воскресеньям; конфигурации — после каждого изменения; документы A-004 имеют бумажный архив в 105. RPO — 24 часа, RTO — 4 часа. Ответственный за копии — POS-28, решение о восстановлении — POS-01. Три линии копий: сейф 105 (MED-01, MED-02) и холодный диск MED-03 вне площадки; проверка восстановления — ежемесячно на стенде 10.40.70.0/24.",
"Спецификация — расшифровка топологии: 13 позиций, каждая связана с функцией в сети. FW-01 — сегментация, NAT, VPN; SW-01 — 802.1Q и ACL; SRV-01, SRV-02, DB-01 — прикладные функции, склад и база; NAS-01 — копии; MED-01…MED-03 — три линии; девять АРМ и WKS-ADM; CAB-01 и UPS-01. Закупка не подтверждена, состав обоснован нагрузкой учебной модели.",
"Рубеж проверяет стыки между документами: 03 — помещения, 04 — активы, 02 — роли, 05-01/05-02 — границы и потоки, 05-03/05-04 — топология и адреса, 05-05 — сервисы, 05-06/05-07 — права и ACL, 05-08 — жизненный цикл доступа, 05-09 — восстановление, 05-10 — оборудование. Сквозная цепочка: P-03 → A-003 → 103 → SRV-02 → VLAN 30 → POS-15.",
"Итог рубежа — цепочка без разрывов: процесс → информация → помещение → сервис → сеть → доступ → восстановление. Модель нарушителя и реестр угроз уже описывают 13 сценариев, шесть из них высокие. Следующий рубеж G3 — меры технической защиты по этим сценариям. Спасибо, готов показать любой файл и ответить на вопросы.",
]
for sl, note in zip(prs.slides, NOTES):
    sl.notes_slide.notes_text_frame.text = note


prs.save('/home/user/Презентация_КорсаЛогик_G2_19-11-2026.pptx')
print('saved', len(prs.slides.__iter__.__self__._sldIdLst), 'slides')
