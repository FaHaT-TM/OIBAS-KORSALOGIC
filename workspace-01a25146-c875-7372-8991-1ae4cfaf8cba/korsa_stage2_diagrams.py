# -*- coding: utf-8 -*-
"""Схемы для этапов 2 и 7–9: дерево оргструктуры, топология ЛВС, контекст АС, DFD.

Все схемы — учебные. Размеры, адреса и оборудование являются проектными допущениями.
"""
from pathlib import Path
import cairosvg

from korsa_stage2_data import POSITIONS, DEPARTMENTS

OUT = Path('/home/user/OIBAS_KORSALOGIC_T1')
ORG = OUT / '01_Организация'
S5 = ORG / '05_АС_ЛВС_права'
W, H = 1600, 1132
INK = '#1E1040'; PURPLE = '#8B5CF6'; MUTED = '#5F6878'; LINE = '#D9D5E4'
PALE = '#F7F6FB'; WHITE = '#FFFFFF'; TEAL = '#0A8A83'; BLUE = '#2E6FB7'; AMBER = '#B57900'
DEP_COLORS = {'DEP-00': '#F1EBFF', 'DEP-01': '#FCEAF3', 'DEP-02': '#E6F5F4', 'DEP-03': '#FFF4D9',
              'DEP-04': '#EAF2FF', 'DEP-05': '#F3F0FF', 'DEP-06': '#EFF7EC'}


def esc(t):
    return (str(t).replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;'))


def txt(x, y, s, size=14, color=INK, weight=400, anchor='start', spacing=0):
    return (f'<text x="{x}" y="{y}" font-family="DejaVu Sans, sans-serif" font-size="{size}" '
            f'font-weight="{weight}" fill="{color}" text-anchor="{anchor}" letter-spacing="{spacing}">{esc(s)}</text>')


def wrap(s, width):
    words = str(s).split()
    lines, cur = [], ''
    for w in words:
        cand = (cur + ' ' + w).strip()
        if len(cand) <= width:
            cur = cand
        else:
            if cur:
                lines.append(cur)
            cur = w
    if cur:
        lines.append(cur)
    return lines


def block(x, y, lines, size=11, color=INK, line=13.5, weight=500, anchor='middle'):
    out, cy = [], y
    for ln in lines:
        out.append(txt(x, cy, ln, size, color, weight, anchor))
        cy += line
    return ''.join(out)


def svg_wrap(body, title, subtitle, footer):
    return (f'<svg xmlns="http://www.w3.org/2000/svg" width="420mm" height="297mm" viewBox="0 0 1600 1132">'
            f'<rect width="1600" height="1132" fill="#F7F6FB"/>'
            f'<rect x="0" y="0" width="1600" height="120" fill="#1E1040"/>'
            + txt(52, 52, title, 26, '#FFFFFF', 700)
            + txt(52, 86, subtitle, 14, '#D9CEF7', 400)
            + txt(1548, 86, 'ООО «КорсаЛогик» · ОИБАС · учебная модель', 12, '#BFB2E6', 500, 'end')
            + body
            + f'<line x1="52" y1="1062" x2="1548" y2="1062" stroke="{LINE}" stroke-width="2"/>'
            + txt(52, 1092, footer, 13, '#5F6878', 600)
            + '</svg>')


def org_tree():
    """Полное дерево: 37 должностей, 7 подразделений, 3 уровня."""
    body = []
    cx = 800
    body.append(f'<rect x="{cx-250}" y="146" width="500" height="60" rx="10" fill="{INK}"/>')
    body.append(txt(cx, 170, 'POS-01 · ГЕНЕРАЛЬНЫЙ ДИРЕКТОР', 17, '#FFFFFF', 700, 'middle'))
    body.append(txt(cx, 193, '1 ед. · высшее решение, договоры, эскалации', 12, '#CFC4EE', 500, 'middle'))
    lvl2 = [('POS-02', 'Коммерческий директор', 'выручка · тарифы · клиенты'),
            ('POS-03', 'Административный директор', 'учёт · кадры · документы'),
            ('POS-05', 'Операционный директор', 'заказы · склад · доставка')]
    bw, gap = 330, 24
    x0 = 104
    body.append(f'<line x1="{cx}" y1="206" x2="{cx}" y2="228" stroke="{PURPLE}" stroke-width="2.2"/>')
    for i, (code, title, sub) in enumerate(lvl2):
        x = x0 + i*(bw+gap)
        body.append(f'<line x1="{x+bw/2}" y1="228" x2="{cx}" y2="228" stroke="{PURPLE}" stroke-width="2.2"/>')
        body.append(f'<line x1="{x+bw/2}" y1="228" x2="{x+bw/2}" y2="244" stroke="{PURPLE}" stroke-width="2.2"/>')
        body.append(f'<rect x="{x}" y="244" width="{bw}" height="56" rx="8" fill="#FFFFFF" stroke="{PURPLE}" stroke-width="2"/>')
        body.append(txt(x+bw/2, 267, f'{code} · {title}', 13.5, INK, 700, 'middle'))
        body.append(txt(x+bw/2, 287, sub, 10.5, MUTED, 500, 'middle'))
    xr = x0 + 3*(bw+gap)
    body.append(f'<rect x="{xr}" y="244" width="{bw}" height="56" rx="8" fill="#EAF2FF" stroke="{BLUE}" stroke-width="2" stroke-dasharray="6 4"/>')
    body.append(txt(xr+bw/2, 264, 'ПРЯМО У POS-01', 10, BLUE, 700, 'middle'))
    body.append(txt(xr+bw/2, 281, 'POS-27 ИБ · POS-30 качество · POS-32 аудит', 9.8, INK, 600, 'middle'))
    body.append(txt(xr+bw/2, 295, 'независимы от ИТ и операций', 9, MUTED, 500, 'middle'))

    deps = [d for d in DEPARTMENTS if d[0] != 'DEP-00']
    colw, cgap = 236, 16
    left = 52
    top = 316
    body.append(f'<path d="M{left+colw/2} {top} L{left+5*(colw+cgap)+colw/2} {top}" stroke="{LINE}" stroke-width="2" fill="none"/>')
    body.append(f'<line x1="{cx}" y1="300" x2="{cx}" y2="{top}" stroke="{LINE}" stroke-width="2"/>')
    for i, (dep, name, head, func) in enumerate(deps):
        x = left + i*(colw+cgap)
        positions = [p for p in POSITIONS if p['dep'] == dep]
        people = sum(p['units'] for p in positions)
        body.append(f'<line x1="{x+colw/2}" y1="{top}" x2="{x+colw/2}" y2="{top+18}" stroke="{LINE}" stroke-width="2"/>')
        body.append(f'<rect x="{x}" y="{top+18}" width="{colw}" height="80" rx="8" fill="{DEP_COLORS[dep]}" stroke="{INK}" stroke-width="1.6"/>')
        body.append(txt(x+10, top+36, dep, 9.5, MUTED, 700))
        yy = top + 52
        nm = name.upper().replace('АДМИНИСТРАТИВНО-ФИНАНСОВЫЙ', 'АДМИН.-ФИНАНСОВЫЙ')
        for ln in wrap(nm, 17)[:2]:
            body.append(txt(x+10, yy, ln, 10.8, INK, 700)); yy += 13
        body.append(txt(x+10, top+18+70, f'{len(positions)} должн. · {people} ед.', 10, PURPLE, 700))
        y = top + 106
        for p in positions:
            head_mark = p['code'] == head
            tl = wrap(p['title'], 31)
            h = 30 + 12.2*len(tl) + 14
            fill = '#FFFDF2' if head_mark else '#FFFFFF'
            stroke = INK if head_mark else LINE
            body.append(f'<rect x="{x}" y="{y}" width="{colw}" height="{h}" rx="7" fill="{fill}" stroke="{stroke}" stroke-width="{1.6 if head_mark else 1}"/>')
            body.append(txt(x+8, y+15, p['code'] + ('  ★' if head_mark else ''), 9, PURPLE, 700))
            yy = y + 29
            for ln in tl:
                body.append(txt(x+8, yy, ln, 9.6, INK, 600)); yy += 12.2
            body.append(txt(x+8, y+h-6, f"{p['units']} ед. · зам. {p['substitute']}", 8.2, MUTED, 500))
            y += h + 5
    body.append(txt(52, 1010, '★ — руководитель подразделения. Порядок замещения первого лица: POS-01 → POS-02 → POS-05 → POS-33 → POS-13 (см. 02-09).', 11.5, MUTED, 600))
    body.append(txt(52, 1032, 'Схема — учебная модель; подчинение и замещение заданы документами 02-01 и 02-09, а не фактической организацией.', 11.5, MUTED, 600))
    footer = 'УЧЕБНАЯ МОДЕЛЬ · 37 должностей / 48 условных единиц · подчинение по 02-01, замещение по 02-09'
    return svg_wrap(''.join(body), '01-03 · ОРГАНИЗАЦИОННАЯ СТРУКТУРА (ДЕРЕВО)',
                    'Три уровня: первый руководитель → директора → подразделения и должности', footer)


def org_levels():
    """Схема для слайда: два уровня, численность и подразделения (без обрезки)."""
    body = []
    cx = 800
    body.append(f'<rect x="{cx-300}" y="150" width="600" height="78" rx="12" fill="{INK}"/>')
    body.append(txt(cx, 182, 'POS-01 · Генеральный директор', 22, '#FFFFFF', 700, 'middle'))
    body.append(txt(cx, 210, 'первое лицо · 1 ед. · утверждает тарифы и договоры', 13, '#CFC4EE', 500, 'middle'))
    lvl2 = [('POS-02', 'Коммерческий директор', '5 должн. · 6 ед.'), ('POS-03', 'Административный директор', '5 должн. · 5 ед.'),
            ('POS-05', 'Операционный директор', '8 должн. · 16 ед.'), ('ПРЯМОЙ КОНТРОЛЬ', 'ИБ · качество · аудит', '3 должн. · 3 ед.')]
    bw, gap = 360, 14
    x0 = cx - (4*bw + 3*gap)/2
    for i, (code, title, sub) in enumerate(lvl2):
        x = x0 + i*(bw+gap)
        body.append(f'<line x1="{cx}" y1="228" x2="{cx}" y2="254" stroke="{PURPLE}" stroke-width="3"/>')
        body.append(f'<line x1="{x+bw/2}" y1="254" x2="{cx}" y2="254" stroke="{PURPLE}" stroke-width="3"/>')
        body.append(f'<line x1="{x+bw/2}" y1="254" x2="{x+bw/2}" y2="276" stroke="{PURPLE}" stroke-width="3"/>')
        body.append(f'<rect x="{x}" y="276" width="{bw}" height="92" rx="10" fill="#FFFFFF" stroke="{PURPLE}" stroke-width="2.4"/>')
        body.append(txt(x+16, 302, code, 11, PURPLE, 700))
        body.append(txt(x+16, 328, title, 15.5, INK, 700))
        body.append(txt(x+16, 352, sub, 11, MUTED, 600))
    body.append(txt(cx, 402, 'Шесть подразделений · 32 должности на третьем уровне · всего 37 должностей / 48 единиц', 14.5, PURPLE, 700, 'middle'))
    deps = [(d[1], d[2], len([p for p in POSITIONS if p['dep'] == d[0]]), sum(p['units'] for p in POSITIONS if p['dep'] == d[0])) for d in DEPARTMENTS if d[0] != 'DEP-00']
    body.append(f'<line x1="120" y1="442" x2="1480" y2="442" stroke="{LINE}" stroke-width="2"/>')
    colw, cgap = 214, 12
    x0 = (1600 - (6*colw + 5*cgap))/2
    for i, (name, head, cnt, units) in enumerate(deps):
        x = x0 + i*(colw+cgap)
        body.append(f'<line x1="{x+colw/2}" y1="442" x2="{x+colw/2}" y2="474" stroke="{LINE}" stroke-width="2"/>')
        body.append(f'<rect x="{x}" y="474" width="{colw}" height="196" rx="10" fill="{DEP_COLORS[list(DEP_COLORS)[i+1]]}" stroke="{INK}" stroke-width="1.6"/>')
        yy = 504
        for ln in wrap(name, 16)[:2]:
            body.append(txt(x+12, yy, ln, 13.5, INK, 700)); yy += 17
        body.append(txt(x+12, 596, f'{cnt} должн.', 13.5, PURPLE, 700))
        body.append(txt(x+12, 620, f'{units} ед.', 13.5, PURPLE, 700))
        body.append(txt(x+12, 650, f'рук. {head}', 10.5, MUTED, 600))
    body.append(txt(52, 716, 'Замещение первого лица: POS-01 → POS-02 (коммерческий) → POS-05 (операционный) → POS-33 (площадка B-01) → POS-13 (склад).', 12.5, INK, 600))
    footer = 'УЧЕБНАЯ МОДЕЛЬ · полное дерево — 01-03 и 02-01, порядок замещения — 02-09'
    return svg_wrap(''.join(body), 'ОРГАНИЗАЦИОННАЯ СТРУКТУРА · УРОВНИ',
                    'Кто кому подчиняется и кто принимает управление при отсутствии руководителя', footer)


def _node(x, y, w, h, title, sub='', fill='#FFFFFF', stroke=INK, size=14, sub_size=11, dash=None):
    d = f' stroke-dasharray="{dash}"' if dash else ''
    out = [f'<rect x="{x}" y="{y}" width="{w}" height="{h}" rx="9" fill="{fill}" stroke="{stroke}" stroke-width="2"{d}/>']
    tl = wrap(title, int(w/9.2))
    yy = y + h/2 - (len(tl)-1)*9 + 5
    for ln in tl:
        out.append(txt(x+w/2, yy, ln, size, INK, 700, 'middle'))
        yy += size + 4
    if sub:
        out.append(txt(x+w/2, yy+2, sub, sub_size, MUTED, 500, 'middle'))
    return ''.join(out)


def context_diagram():
    body = []
    body.append(f'<rect x="330" y="210" width="940" height="620" rx="18" fill="#FFFFFF" stroke="{PURPLE}" stroke-width="2.5" stroke-dasharray="10 6"/>')
    body.append(txt(346, 240, 'ГРАНИЦА АС УСКЛ (S-001)', 14, PURPLE, 700))
    body.append(_node(560, 300, 480, 90, 'АС УСКЛ · S-001', 'CRM, заказы, склад, маршруты, расчёты', fill='#F1EBFF', size=18))
    services = [('SRV-01', 'CRM и заказы', '10.40.20.11'), ('SRV-02', 'Склад и маршруты', '10.40.20.12'),
                ('DB-01', 'База заказов', '10.40.20.21'), ('NAS-01', 'Резервные копии', '10.40.20.31')]
    for i, (c, n, ip) in enumerate(services):
        x = 380 + i*225
        body.append(_node(x, 460, 205, 78, f'{c} · {n}', ip, size=12.5, sub_size=10.5, stroke=TEAL))
        body.append(f'<line x1="{x+102}" y1="460" x2="{x+102}" y2="420" stroke="{TEAL}" stroke-width="1.6" stroke-dasharray="5 4"/>')
    body.append(_node(380, 640, 205, 74, 'WS-01…WS-05', 'АРМ операторов · VLAN 20', size=12.5, sub_size=10.5, stroke=BLUE))
    body.append(_node(610, 640, 205, 74, 'WS-06 / WS-07', 'АРМ координации и учёта', size=12.5, sub_size=10.5, stroke=BLUE))
    body.append(_node(840, 640, 205, 74, 'MED-01 / MED-02', 'Копии и архив (целевые)', size=12.5, sub_size=10.5, stroke=AMBER))
    # внешние участники
    body.append(_node(40, 300, 240, 92, 'ЗАКАЗЧИК', 'ООО «ТехноМаркет» · заявки', fill='#FFF4D9', size=14))
    body.append(_node(40, 460, 240, 92, 'ПОЛУЧАТЕЛЬ', 'адрес и статус доставки', fill='#FFF4D9', size=14))
    body.append(_node(1320, 300, 240, 92, 'ПРОВАЙДЕР', 'канал связи, без доступа к данным', fill='#EAF2FF', size=12.5))
    body.append(_node(1320, 460, 240, 92, 'ОБЛАЧНАЯ ПОЧТА', 'уведомления (сервис не выбран)', fill='#EAF2FF', size=12.5))
    body.append(_node(1320, 620, 240, 92, 'ПОДРЯДЧИК-КУРЬЕР', 'только назначенный маршрут', fill='#EAF2FF', size=12.5))
    body.append(f'<line x1="280" y1="346" x2="560" y2="346" stroke="{INK}" stroke-width="2" marker-end="url(#a)"/>')
    body.append(txt(300, 336, 'заказ, позиции, адрес', 10.5, MUTED, 600))
    body.append(f'<line x1="280" y1="486" x2="560" y2="470" stroke="{INK}" stroke-width="2" marker-end="url(#a)"/>')
    body.append(txt(300, 520, 'статус вручения', 10.5, MUTED, 600))
    body.append(f'<line x1="1040" y1="346" x2="1320" y2="346" stroke="{INK}" stroke-width="2" marker-end="url(#a)"/>')
    body.append(txt(1060, 336, 'трафик, журналы', 10.5, MUTED, 600))
    body.append(f'<line x1="1040" y1="500" x2="1320" y2="500" stroke="{INK}" stroke-width="2" marker-end="url(#a)"/>')
    body.append(txt(1060, 490, 'уведомления', 10.5, MUTED, 600))
    body.append(f'<line x1="1040" y1="650" x2="1320" y2="660" stroke="{INK}" stroke-width="2" marker-end="url(#a)"/>')
    body.append(txt(1060, 640, 'маршрутный лист', 10.5, MUTED, 600))
    body.append(txt(52, 900, 'Внутри границы — только роли, сервисы и хранилища модели. Вне границы — заказчик, получатель, провайдер, почта и подрядчик-курьер.', 12.5, MUTED, 600))
    body.append(txt(52, 926, 'Приватные адреса 10.40.* — учебный план, не реальная сеть. Данные соответствуют активам A-001…A-009 из 04-01.', 12.5, MUTED, 600))
    defs = ('<defs><marker id="a" markerWidth="10" markerHeight="10" refX="8" refY="5" orient="auto">'
            f'<path d="M0,0 L10,5 L0,10 z" fill="{INK}"/></marker></defs>')
    footer = 'УЧЕБНАЯ МОДЕЛЬ · 05-01 · границы АС и внешние точки обмена'
    return svg_wrap(defs + ''.join(body), '05-01 · ГРАНИЦЫ АС И КОНТЕКСТНАЯ СХЕМА',
                    'Кто создаёт данные, где они обрабатываются и что выходит за границу', footer)


def dfd_diagram():
    body = []
    steps = [('КЛИЕНТ', 'заявка', 'участник'), ('P-01', 'проверка и ID', 'процесс'), ('D-01', 'карточка заказа', 'хранилище'),
             ('P-02', 'комплектация', 'процесс'), ('P-03', 'маршрут', 'процесс'), ('D-02', 'статус доставки', 'хранилище'),
             ('P-04', 'сверка и счёт', 'процесс')]
    colors = {'участник': '#FFF4D9', 'процесс': '#F1EBFF', 'хранилище': '#E6F5F4'}
    bw, gap, y = 190, 34, 320
    x = 52
    for i, (code, name, kind) in enumerate(steps):
        body.append(_node(x, y, bw, 90, f'{code} · {name}', '', fill=colors[kind], size=15))
        body.append(txt(x+bw/2, y+95+18, {'участник': 'внешний участник', 'процесс': 'процесс', 'хранилище': 'хранилище'}[kind], 10, MUTED, 600, 'middle'))
        if i < len(steps)-1:
            body.append(f'<line x1="{x+bw}" y1="{y+45}" x2="{x+bw+gap}" y2="{y+45}" stroke="{INK}" stroke-width="2.2" marker-end="url(#a)"/>')
        x += bw + gap
    labels = ['A-001', 'A-001 → A-002', 'A-002', 'A-003', 'A-003', 'A-004']
    x = 52
    for i, lab in enumerate(labels):
        body.append(txt(x+bw+gap/2, 300, lab, 10.5, PURPLE, 700, 'middle'))
        x += bw + gap
    body.append(txt(52, 470, 'Поток заказа: A-001 (заказ) → A-002 (комплектация) → A-003 (маршрут, статус) → A-004 (сверка и документы).', 14, INK, 600))
    body.append(txt(52, 500, 'На каждой стрелке — данные, отправитель, получатель и основание передачи (договор D-01, роль по 05-06).', 12.5, MUTED, 500))
    rows = [('Шаг 1', 'Клиент передаёт заказ', 'A-001', 'P-01 · POS-12'),
            ('Шаг 2', 'Проверка полей и присвоение ID', 'A-001', 'P-01 · POS-11'),
            ('Шаг 3', 'Резерв и комплектация', 'A-002', 'P-02 · POS-14'),
            ('Шаг 4', 'Маршрут и передача курьеру', 'A-003', 'P-03 · POS-15'),
            ('Шаг 5', 'Статус вручения или исключения', 'A-003', 'P-03 · POS-16'),
            ('Шаг 6', 'Сверка, акт, архив', 'A-004', 'P-04 · POS-19')]
    body.append(f'<rect x="52" y="540" width="1496" height="330" rx="12" fill="#FFFFFF" stroke="{LINE}" stroke-width="1.6"/>')
    body.append(txt(76, 578, 'КТО И ГДЕ ОБРАБАТЫВАЕТ ДАННЫЕ', 13, PURPLE, 700))
    body.append(txt(300, 606, 'СОБЫТИЕ', 11, MUTED, 700)); body.append(txt(760, 606, 'АКТИВ', 11, MUTED, 700)); body.append(txt(980, 606, 'ПРОЦЕСС · РОЛЬ', 11, MUTED, 700))
    yy = 634
    for a, b, c, d in rows:
        body.append(txt(76, yy, a, 11.5, INK, 700)); body.append(txt(300, yy, b, 11.5, INK, 500))
        body.append(txt(760, yy, c, 11.5, PURPLE, 700)); body.append(txt(980, yy, d, 11.5, MUTED, 600))
        body.append(f'<line x1="76" y1="{yy+12}" x2="1524" y2="{yy+12}" stroke="{LINE}" stroke-width="1"/>')
        yy += 40
    defs = ('<defs><marker id="a" markerWidth="10" markerHeight="10" refX="8" refY="5" orient="auto">'
            f'<path d="M0,0 L10,5 L0,10 z" fill="{INK}"/></marker></defs>')
    return svg_wrap(defs + ''.join(body), '05-02 · DFD: ПУТЬ ОДНОГО ЗАКАЗА',
                    'От заявки клиента до сверки и архива — с указанием актива, процесса и роли', 'УЧЕБНАЯ МОДЕЛЬ · 05-02 · данные синтетические, DFD не заменяет топологию')


def topology():
    body = []
    body.append(_node(650, 160, 300, 74, 'ИНТЕРНЕТ / ПРОВАЙДЕР', 'канал 100 Мбит/с (условно)', fill='#EAF2FF', size=14, sub_size=11))
    body.append(f'<line x1="800" y1="234" x2="800" y2="280" stroke="{INK}" stroke-width="2.4"/>')
    body.append(_node(650, 280, 300, 74, 'FW-01 · МЕЖСЕТЕВОЙ ЭКРАН', 'NAT, ACL, VPN', fill='#FDE8E7', size=13.5, sub_size=11))
    body.append(f'<line x1="800" y1="354" x2="800" y2="400" stroke="{INK}" stroke-width="2.4"/>')
    body.append(_node(600, 400, 400, 74, 'SW-01 · КОММУТАТОР ЯДРА', '802.1Q · VLAN 10/20/30/40/50', fill='#F1EBFF', size=13.5, sub_size=11))
    vlans = [('VLAN 10', 'Управление', '10.40.10.0/24', '#F3F0FF'), ('VLAN 20', 'Рабочие места', '10.40.20.0/24', '#EAF2FF'),
             ('VLAN 30', 'Серверы и АС', '10.40.30.0/24', '#E6F5F4'), ('VLAN 40', 'Гости', '10.40.40.0/24', '#FFF4D9'),
             ('VLAN 50', 'Резерв и копии', '10.40.50.0/24', '#FCEAF3')]
    bw, gap = 280, 22
    x0 = 800 - (5*bw + 4*gap)/2
    for i, (v, n, sub, fill) in enumerate(vlans):
        x = x0 + i*(bw+gap)
        body.append(f'<path d="M800 474 L800 500 L{x+bw/2} 500 L{x+bw/2} 520" stroke="{INK}" stroke-width="2" fill="none"/>')
        body.append(_node(x, 520, bw, 92, f'{v} · {n}', sub, fill=fill, size=13, sub_size=10.5))
    services = [('SRV-01', 'CRM / заказы', '10.40.30.11'), ('SRV-02', 'склад / маршруты', '10.40.30.12'),
                ('DB-01', 'база заказов', '10.40.30.21'), ('NAS-01', 'копии', '10.40.50.10'),
                ('WS-01…05', 'АРМ операторов', 'VLAN 20'), ('WKS-ADM', 'АРМ администрирования', 'VLAN 10')]
    bw2 = 232
    x0 = 800 - (6*bw2 + 5*10)/2
    for i, (c, n, ip) in enumerate(services):
        x = x0 + i*(bw2+10)
        body.append(f'<line x1="{x+bw2/2}" y1="612" x2="{x+bw2/2}" y2="650" stroke="{LINE}" stroke-width="1.6" stroke-dasharray="5 4"/>')
        body.append(_node(x, 650, bw2, 86, f'{c} · {n}', ip, fill='#FFFFFF', size=11.5, sub_size=10))
    body.append(f'<rect x="52" y="780" width="1496" height="230" rx="12" fill="#FFFFFF" stroke="{LINE}" stroke-width="1.6"/>')
    body.append(txt(76, 812, 'ПРАВИЛА СЕГМЕНТАЦИИ (05-07)', 13, PURPLE, 700))
    rules = ['VLAN 20 → SRV-01/SRV-02 по HTTPS 443 — разрешено: работа операторов с заказами.',
             'VLAN 20 → DB-01 напрямую — запрещено: доступ только через сервисный слой.',
             'VLAN 10 → SW-01/FW-01 по SSH — разрешено только с WKS-ADM, журналируется.',
             'VLAN 40 (гости) → любые внутренние сегменты — запрещено полностью.',
             'VLAN 50 → NAS-01 только из VLAN 30/10 по расписанию копирования.']
    yy = 844
    for r in rules:
        body.append(f'<circle cx="84" cy="{yy-4}" r="4" fill="{PURPLE}"/>')
        body.append(txt(100, yy, r, 12, INK, 500))
        yy += 32
    return svg_wrap(''.join(body), '05-03 · ТОПОЛОГИЯ ЛВС', 'FW-01 → SW-01 → пять VLAN → сервисы и рабочие места',
                    'УЧЕБНАЯ МОДЕЛЬ · 05-03 · оборудование проектное, адреса условные')


def org_slide_compact():
    """Компактная схема под слайд 16:9 — крупный текст, без обрезки."""
    Wc, Hc = 1200, 660
    b = []
    def T(x, y, t, size=18, color=INK, weight=400, anchor='start'):
        return (f'<text x="{x}" y="{y}" font-family="DejaVu Sans, sans-serif" font-size="{size}" '
                f'font-weight="{weight}" fill="{color}" text-anchor="{anchor}">{esc(t)}</text>')
    b.append(f'<rect x="330" y="20" width="540" height="82" rx="12" fill="{INK}"/>')
    b.append(T(600, 58, 'POS-01 · ГЕНЕРАЛЬНЫЙ ДИРЕКТОР', 25, '#FFFFFF', 700, 'middle'))
    b.append(T(600, 86, 'первое лицо · 1 ед.', 17, '#CFC4EE', 500, 'middle'))
    lvl2 = [('POS-02 Коммерческий', 'блок: 5 должн. · 6 ед.'), ('POS-03 Административный', 'блок: 5 должн. · 5 ед.'),
            ('POS-05 Операционный', 'блок: 8 должн. · 16 ед.'), ('ИБ · качество · аудит', 'прямой контроль: 3 ед.')]
    bw, gap = 268, 16
    x0 = (Wc - (4*bw + 3*gap))/2
    for i, (t, sub) in enumerate(lvl2):
        x = x0 + i*(bw+gap)
        b.append(f'<line x1="600" y1="102" x2="600" y2="124" stroke="{PURPLE}" stroke-width="3"/>')
        b.append(f'<line x1="{x+bw/2}" y1="124" x2="600" y2="124" stroke="{PURPLE}" stroke-width="3"/>')
        b.append(f'<line x1="{x+bw/2}" y1="124" x2="{x+bw/2}" y2="142" stroke="{PURPLE}" stroke-width="3"/>')
        b.append(f'<rect x="{x}" y="142" width="{bw}" height="86" rx="10" fill="#FFFFFF" stroke="{PURPLE}" stroke-width="2.6"/>')
        lines = wrap(t, 19)
        yy = 170
        for ln in lines[:2]:
            b.append(T(x+bw/2, yy, ln, 16, INK, 700, 'middle')); yy += 20
        b.append(T(x+bw/2, yy+8, sub, 14, MUTED, 600, 'middle'))
    b.append(T(600, 258, 'Шесть подразделений · 32 должности блока · всего 37 / 48', 17, PURPLE, 700, 'middle'))
    deps = [(d[1], d[2], len([p for p in POSITIONS if p['dep'] == d[0]]), sum(p['units'] for p in POSITIONS if p['dep'] == d[0]), d[0]) for d in DEPARTMENTS if d[0] != 'DEP-00']
    colw, cgap = 172, 12
    x0 = (Wc - (6*colw + 5*cgap))/2
    for i, (name, head, cnt, units, dep) in enumerate(deps):
        x = x0 + i*(colw+cgap)
        b.append(f'<line x1="600" y1="272" x2="600" y2="290" stroke="{LINE}" stroke-width="2"/>')
        b.append(f'<line x1="{x0+colw/2}" y1="290" x2="{x0+5*(colw+cgap)+colw/2}" y2="290" stroke="{LINE}" stroke-width="2"/>')
        b.append(f'<line x1="{x+colw/2}" y1="290" x2="{x+colw/2}" y2="306" stroke="{LINE}" stroke-width="2"/>')
        b.append(f'<rect x="{x}" y="306" width="{colw}" height="150" rx="9" fill="{DEP_COLORS[dep]}" stroke="{INK}" stroke-width="1.8"/>')
        yy = 332
        short = name.replace('Административно-финансовый', 'Админ.-фин.').replace('ИТ и информационная безопасность', 'ИТ и ИБ').replace('Качество, риски и непрерывность', 'Качество и риски').replace('Площадка B-01 (терминал)', 'Площадка B-01').replace('Операционный блок', 'Операц. блок').replace('Коммерческий блок', 'Коммерч. блок')
        for ln in wrap(short, 12)[:3]:
            b.append(T(x+10, yy, ln, 14, INK, 700)); yy += 17
        b.append(T(x+10, 412, f'{cnt} должн.', 15, PURPLE, 700))
        b.append(T(x+10, 434, f'{units} ед.', 15, PURPLE, 700))
    b.append(T(600, 508, 'Замещение первого лица: POS-01 → POS-02 → POS-05 → POS-33 → POS-13', 16, INK, 600, 'middle'))
    b.append(T(600, 538, 'Порядок установлен документом 02-09; заместитель не утверждает собственные решения.', 14, MUTED, 500, 'middle'))
    svg = (f'<svg xmlns="http://www.w3.org/2000/svg" width="1200" height="660" viewBox="0 0 1200 660">'
           f'<rect width="1200" height="660" fill="#FFFFFF"/>' + ''.join(b) + '</svg>')
    base = ORG / '01-03_Схема_структуры_для_слайда_v2'
    base.with_suffix('.svg').write_text(svg, encoding='utf-8')
    cairosvg.svg2png(bytestring=svg.encode('utf-8'), write_to=str(base.with_suffix('.png')), output_width=1800, output_height=990)
    return str(base.with_suffix('.png'))


def render_all():
    S5.mkdir(parents=True, exist_ok=True)
    jobs = [(org_tree(), ORG / '01-03_Организационная_структура_v2'),
            (org_levels(), ORG / '01-03_Схема_уровней_для_слайда_v2'),

            (context_diagram(), S5 / '05-01_Границы_и_контекст_АС_v1.0'),
            (dfd_diagram(), S5 / '05-02_DFD_поток_заказа_v1.0'),
            (topology(), S5 / '05-03_Топология_ЛВС_v1.0')]
    made = []
    org_slide_compact()
    for svg, base in jobs:
        base.with_suffix('.svg').write_text(svg, encoding='utf-8')
        cairosvg.svg2png(bytestring=svg.encode('utf-8'), write_to=str(base.with_suffix('.png')), output_width=1600, output_height=1132)
        cairosvg.svg2pdf(bytestring=svg.encode('utf-8'), write_to=str(base.with_suffix('.pdf')))
        made.append(str(base.with_suffix('.png')))
    return made


if __name__ == '__main__':
    for m in render_all():
        print(m)
