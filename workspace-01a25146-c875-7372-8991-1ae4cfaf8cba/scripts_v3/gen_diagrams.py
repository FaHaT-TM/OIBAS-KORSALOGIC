# -*- coding: utf-8 -*-
"""Генератор инженерных планов и схем для ООО «КорсаЛогик» (этапы 5, 8, 10, 11, 12, 13).

Стиль: сдержанный учебный чертёжный лист формата A4-альбом, белый фон, тонкие линии,
чёткие подписи без наложений, легенда справа, штамп студента внизу.
Экспорт каждого чертежа в .svg, .png (200 dpi) и .pdf.
"""
from __future__ import annotations

from pathlib import Path
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.patches as patches
from matplotlib.patches import FancyBboxPatch, Polygon, Wedge, Circle

plt.rcParams["font.family"] = "DejaVu Sans"
plt.rcParams["svg.fonttype"] = "none"

INK = "#1B263B"
NAVY = "#1F3864"
LIGHT_BG = "#FFFFFF"
PANEL_BG = "#F8F9FA"
WALL_COLOR = "#1B263B"

ROOMS = [
    (0.0, 5.5, 4.0, 6.5, "104", "Комплектация\nи выдача\n(26 м²)", "#EDF6F9"),
    (4.0, 5.5, 2.0, 6.5, "105", "Архив\n(13 м²)", "#FFF8E7"),
    (6.0, 5.5, 12.0, 6.5, "106", "Склад / хранение и подбор\n(78 м²)", "#EDF6F9"),
    (0.0, 3.5, 18.0, 2.0, "107", "Внутренний коридор (36 м²)", "#F1F3F5"),
    (0.0, 0.0, 3.0, 3.5, "101", "Приёмная\n(10,5 м²)", "#FDECEF"),
    (3.0, 0.0, 5.0, 3.5, "102", "Клиенты / заказы\n(17,5 м²)", "#EEF2FB"),
    (8.0, 0.0, 4.0, 3.5, "103", "Координация\nи учёт (14 м²)", "#EEF2FB"),
    (12.0, 0.0, 3.0, 3.5, "108", "Персонал\n(10,5 м²)", "#F3F4F6"),
    (15.0, 0.0, 3.0, 3.5, "109", "Инженерия /\nCAB-01 (10,5 м²)", "#FFF1E0"),
]

INT_DOORS = [
    (2.0, 5.5, "Д-104", "up"),
    (5.0, 5.5, "Д-105", "up"),
    (12.0, 5.5, "Д-106", "up"),
    (1.5, 3.5, "Д-101", "down"),
    (5.5, 3.5, "Д-102", "down"),
    (10.0, 3.5, "Д-103", "down"),
    (13.5, 3.5, "Д-108", "down"),
    (16.5, 3.5, "Д-109", "down"),
]

WINDOWS = [
    (2.35, 0.0, 0.55, "О-101"),
    (5.5, 0.0, 1.3, "О-102"),
    (10.0, 0.0, 1.3, "О-103"),
    (13.5, 0.0, 1.3, "О-108"),
]


def _setup_canvas(title: str, subtitle: str, doc_code: str):
    fig = plt.figure(figsize=(14.4, 9.5), dpi=180, facecolor=LIGHT_BG)
    ax_plan = fig.add_axes([0.035, 0.11, 0.595, 0.75], facecolor=LIGHT_BG)
    ax_leg = fig.add_axes([0.648, 0.11, 0.325, 0.75], facecolor=PANEL_BG)

    fig.text(0.035, 0.945, f"{doc_code} · {title}", fontsize=15.5, fontweight="bold", color=NAVY)
    fig.text(0.035, 0.912, subtitle, fontsize=10.0, color="#495057")
    fig.add_artist(plt.Line2D([0.035, 0.973], [0.892, 0.892], color="#CED4DA", linewidth=1.2, transform=fig.transFigure))

    fig.add_artist(plt.Line2D([0.035, 0.973], [0.078, 0.078], color="#CED4DA", linewidth=1.0, transform=fig.transFigure))
    fig.text(0.035, 0.048,
             "УЧЕБНАЯ МОДЕЛЬ · параметры условные (не является строительным/монтажным проектом)",
             fontsize=8.8, color="#555555")
    fig.text(0.973, 0.048,
             "ООО «КорсаЛогик» · ОИБАС · Ситников А. Д., гр. 11ОБ-397",
             fontsize=8.8, color="#555555", ha="right")

    ax_leg.set_xlim(0, 10)
    ax_leg.set_ylim(0, 10)
    ax_leg.set_xticks([])
    ax_leg.set_yticks([])
    for sp in ax_leg.spines.values():
        sp.set_edgecolor("#CED4DA")
        sp.set_linewidth(1.0)
    return fig, ax_plan, ax_leg


def _draw_base_plan(ax, *, room_tints: dict[str, str] | None = None,
                    room_alpha: float = 0.85, show_room_dims: bool = True,
                    dim_color: str = "#555555", show_north: bool = True) -> None:
    ax.set_xlim(-1.4, 19.6)
    ax.set_ylim(-1.85, 13.7)
    ax.set_aspect("equal")
    ax.axis("off")

    for rx, ry, rw, rh, code, name, default_tint in ROOMS:
        tint = room_tints.get(code, default_tint) if room_tints else default_tint
        rect = patches.Rectangle((rx, ry), rw, rh, facecolor=tint, edgecolor="none", alpha=room_alpha, zorder=1)
        ax.add_patch(rect)

    lw_in = 2.0
    ax.plot([4.0, 4.0], [5.5, 12.0], color=WALL_COLOR, lw=lw_in, zorder=3)
    ax.plot([6.0, 6.0], [5.5, 12.0], color=WALL_COLOR, lw=lw_in, zorder=3)
    ax.plot([0.0, 18.0], [5.5, 5.5], color=WALL_COLOR, lw=lw_in, zorder=3)
    ax.plot([0.0, 18.0], [3.5, 3.5], color=WALL_COLOR, lw=lw_in, zorder=3)
    for vx in (3.0, 8.0, 12.0, 15.0):
        ax.plot([vx, vx], [0.0, 3.5], color=WALL_COLOR, lw=lw_in, zorder=3)

    outer = patches.Rectangle((0.0, 0.0), 18.0, 12.0, fill=False, edgecolor=WALL_COLOR, lw=3.2, zorder=4)
    ax.add_patch(outer)

    for dx, dy, lbl, sw in INT_DOORS:
        ax.plot([dx - 0.45, dx + 0.45], [dy, dy], color="#FFFFFF", lw=3.6, zorder=5)
        leaf_y = dy + (0.60 if sw == "up" else -0.60)
        ax.plot([dx - 0.45, dx - 0.45], [dy, leaf_y], color="#343A40", lw=1.5, zorder=6)
        ax.plot([dx - 0.45, dx + 0.45], [dy, dy], color="#6C757D", lw=0.8, ls=":", zorder=6)
        ly = dy - 0.36 if sw == "up" else dy + 0.36
        ax.text(dx, ly, lbl, fontsize=7.5, fontweight="bold", color=INK, ha="center", va="center", zorder=7)

    # ВХ-01
    ax.plot([0.9, 1.85], [0.0, 0.0], color="#FFFFFF", lw=4.5, zorder=5)
    ax.plot([0.9, 0.9], [0.0, -0.72], color=NAVY, lw=2.0, zorder=6)
    ax.text(1.15, -1.02, "ВХ-01", fontsize=8.3, fontweight="bold", color=NAVY, ha="center", va="center", zorder=7)

    # ВХ-02
    ax.plot([18.0, 18.0], [7.8, 9.1], color="#FFFFFF", lw=4.5, zorder=5)
    ax.plot([18.0, 18.75], [9.1, 9.1], color="#6F42C1", lw=2.0, zorder=6)
    ax.text(17.15, 8.45, "ВХ-02", fontsize=8.3, fontweight="bold", color="#5A32A3", ha="right", va="center", zorder=7)

    # ЭВ-01
    ax.plot([18.0, 18.0], [3.95, 5.05], color="#FFFFFF", lw=4.5, zorder=5)
    ax.plot([18.0, 18.75], [5.05, 5.05], color="#198754", lw=2.0, zorder=6)
    ax.text(17.15, 4.5, "ЭВ-01", fontsize=8.3, fontweight="bold", color="#146C43", ha="right", va="center", zorder=7)

    for wx, wy, ww, wlbl in WINDOWS:
        ax.plot([wx - ww / 2, wx + ww / 2], [wy, wy], color="#FFFFFF", lw=4.5, zorder=5)
        ax.plot([wx - ww / 2, wx + ww / 2], [wy - 0.07, wy - 0.07], color="#1C7ED6", lw=1.6, zorder=6)
        ax.plot([wx - ww / 2, wx + ww / 2], [wy + 0.07, wy + 0.07], color="#1C7ED6", lw=1.6, zorder=6)
        ax.text(wx, -0.66, wlbl, fontsize=7.5, fontweight="bold", color="#1864AB", ha="center", va="center", zorder=7)

    for rx, ry, rw, rh, code, name, _ in ROOMS:
        cx, cy = rx + rw / 2, ry + rh / 2
        if code == "107":
            ax.text(cx, cy, f"{code} · {name}", fontsize=8.4, fontweight="bold", color=INK, ha="center", va="center", zorder=6)
        elif code == "105":
            ax.text(cx, cy + (0.6 if show_room_dims else 0.0), code, fontsize=8.8, fontweight="bold", color=INK, ha="center", va="center", zorder=6)
            if show_room_dims:
                ax.text(cx, cy - 0.35, "Архив\n2×6,5 м\n13 м²", fontsize=7.0, color="#343A40", ha="center", va="center", zorder=6)
        else:
            fs = 9.0 if rw >= 4.0 else 8.2
            ax.text(cx, cy + (0.4 if show_room_dims else 0.0), f"{code}", fontsize=fs + 0.5, fontweight="bold", color=INK, ha="center", va="center", zorder=6)
            if show_room_dims:
                ax.text(cx, cy - 0.55, name, fontsize=fs - 1.2, color="#343A40", ha="center", va="center", zorder=6)

    ax.plot([0.0, 18.0], [12.75, 12.75], color=dim_color, lw=1.1, zorder=4)
    ax.plot([0.0, 0.0], [12.55, 12.95], color=dim_color, lw=1.1, zorder=4)
    ax.plot([18.0, 18.0], [12.55, 12.95], color=dim_color, lw=1.1, zorder=4)
    ax.text(9.0, 13.1, "18,0 м (учебное допущение)", fontsize=8.6, fontweight="bold", color=dim_color, ha="center")

    ax.plot([-0.7, -0.7], [0.0, 12.0], color=dim_color, lw=1.1, zorder=4)
    ax.plot([-0.9, -0.5], [0.0, 0.0], color=dim_color, lw=1.1, zorder=4)
    ax.plot([-0.9, -0.5], [12.0, 12.0], color=dim_color, lw=1.1, zorder=4)
    ax.text(-1.05, 6.0, "12,0 м", fontsize=8.6, fontweight="bold", color=dim_color, ha="center", va="center", rotation=90)

    if show_north:
        ax.annotate("", xy=(19.1, 13.3), xytext=(19.1, 12.0),
                    arrowprops=dict(arrowstyle="-|>", color=NAVY, lw=1.8), zorder=8)
        ax.text(19.1, 13.45, "С", fontsize=9.2, fontweight="bold", color=NAVY, ha="center")


def _draw_legend_block(ax_leg, title: str, items: list[tuple[str, str, str]], note_lines: list[str]) -> None:
    ax_leg.text(0.38, 9.52, title, fontsize=10.5, fontweight="bold", color=NAVY, va="top")
    y = 9.02
    for badge, color, desc in items:
        rect = FancyBboxPatch((0.38, y - 0.38), 2.35, 0.44, boxstyle="round,pad=0.04,rounding_size=0.08",
                              facecolor=color, edgecolor="#495057", linewidth=0.8)
        ax_leg.add_patch(rect)
        txt_col = "#FFFFFF" if color.lower() in {"#1f3864", "#c92a2a", "#d9480f", "#2b8a3e", "#5f3dc4", "#0c8599", "#343a40", "#1864ab", "#198754"} else "#111111"
        bfs = 7.0 if len(badge) > 10 else 7.6
        ax_leg.text(1.55, y - 0.16, badge, fontsize=bfs, fontweight="bold", color=txt_col, ha="center", va="center")
        ax_leg.text(2.92, y - 0.16, desc, fontsize=7.6, color="#212529", va="center", ha="left")
        y -= 0.72

    y = min(y - 0.18, 3.35)
    ax_leg.plot([0.38, 9.62], [y + 0.16, y + 0.16], color="#CED4DA", lw=0.9)
    ax_leg.text(0.38, y - 0.04, "Примечания и ограничения:", fontsize=8.8, fontweight="bold", color=NAVY, va="top")
    y -= 0.44
    for ln in note_lines:
        ax_leg.text(0.38, y, f"• {ln}", fontsize=7.5, color="#343A40", va="top")
        y -= 0.45


def _scrub_svg(path: Path) -> None:
    import re
    txt = path.read_text(encoding="utf-8")
    txt = re.sub(r"<metadata>[\s\S]*?</metadata>", "", txt, flags=re.IGNORECASE)
    txt = re.sub(r"<!--[\s\S]*?-->", "", txt)
    txt = txt.replace('id="matplotlib.axis_', 'id="axis_')
    path.write_text(txt, encoding="utf-8")


def _scrub_pdf(path: Path) -> None:
    from pypdf import PdfReader, PdfWriter
    reader = PdfReader(str(path))
    writer = PdfWriter()
    for page in reader.pages:
        writer.add_page(page)
    writer.add_metadata({"/Title": path.stem, "/Author": "Ситников А. Д."})
    with open(path, "wb") as fh:
        writer.write(fh)


def _save_all(fig, base_path: Path) -> None:
    base_path.parent.mkdir(parents=True, exist_ok=True)
    for ext in (".png", ".svg", ".pdf"):
        p = Path(f"{base_path}{ext}")
        fig.savefig(str(p), dpi=200 if ext == ".png" else None)
        if ext == ".svg":
            _scrub_svg(p)
        elif ext == ".pdf":
            _scrub_pdf(p)
    plt.close(fig)


def make_03_03(root: Path) -> None:
    fig, ax, leg = _setup_canvas(
        "План первого уровня B-01 (исправленная редакция)",
        "Номера помещений 101–109, проёмы ВХ/ЭВ/Д/О и габариты · площадь 216 м² (учебное допущение)",
        "03-03",
    )
    _draw_base_plan(ax)
    _draw_legend_block(
        leg,
        "УСЛОВНЫЕ ОБОЗНАЧЕНИЯ",
        [
            ("ВХ-01", "#1F3864", "Главный вход (приёмная 101)"),
            ("ВХ-02", "#5F3DC4", "Товарный проём 106 (не эвакуационный)"),
            ("ЭВ-01", "#2B8A3E", "Эвакуационный выход из коридора 107"),
            ("Д-101…109", "#E9EDF4", "Внутренние двери в коридор 107"),
            ("О-101…108", "#D0EBFF", "Четыре окна по южной стене"),
            ("105", "#FFF8E7", "Архив документов и сейф MED-01/02"),
            ("109", "#FFF1E0", "Техпомещение и шкаф CAB-01"),
        ],
        [
            "Площадь уровня B-01: 18 × 12 м = 216 м².",
            "В 109 размещён проектный шкаф CAB-01\n  (FW-01, SW-01, SRV-01/02, NAS-01, UPS-01).",
            "Сверить с реестрами 03-04, 03-05 и 04-07.",
            "План учебный; не является чертежом БТИ.",
        ],
    )
    _save_all(fig, root / "01_Организация/03_Объект/03-03_План_этажа_B-01_v1.1")


def make_05_03(root: Path) -> None:
    fig = plt.figure(figsize=(14.4, 9.2), dpi=180, facecolor=LIGHT_BG)
    ax = fig.add_axes([0.035, 0.11, 0.93, 0.76], facecolor=LIGHT_BG)
    ax.set_xlim(0, 102)
    ax.set_ylim(0, 68)
    ax.axis("off")

    fig.text(0.035, 0.945, "05-03 · Топология локальной вычислительной сети (ЛВС)", fontsize=15.5, fontweight="bold", color=NAVY)
    fig.text(0.035, 0.912, "Ядро FW-01 / SW-01 и сегментация VLAN 10, 20, 30, 40, 50, 70 · согласовано с 05-04 и 05-07", fontsize=10.0, color="#495057")
    fig.add_artist(plt.Line2D([0.035, 0.965], [0.892, 0.892], color="#CED4DA", linewidth=1.2, transform=fig.transFigure))
    fig.add_artist(plt.Line2D([0.035, 0.965], [0.078, 0.078], color="#CED4DA", linewidth=1.0, transform=fig.transFigure))
    fig.text(0.035, 0.048, "УЧЕБНАЯ МОДЕЛЬ · адресация 10.40.0.0/16 · оборудование проектное", fontsize=8.8, color="#555555")
    fig.text(0.965, 0.048, "ООО «КорсаЛогик» · ОИБАС · Ситников А. Д., гр. 11ОБ-397", fontsize=8.8, color="#555555", ha="right")

    def box(cx, cy, w, h, title, sub, fill="#F8F9FA", edge=NAVY, lw=1.3, tfs=8.0, sfs=7.0):
        b = FancyBboxPatch((cx - w / 2, cy - h / 2), w, h, boxstyle="round,pad=0.25,rounding_size=0.7",
                           facecolor=fill, edgecolor=edge, linewidth=lw, zorder=3)
        ax.add_patch(b)
        ax.text(cx, cy + h * 0.18, title, fontsize=tfs, fontweight="bold", color=NAVY, ha="center", va="center", zorder=4)
        ax.text(cx, cy - h * 0.20, sub, fontsize=sfs, color="#343A40", ha="center", va="center", zorder=4)

    box(51, 62.5, 30, 6.5, "ИНТЕРНЕТ / ПРОВАЙДЕР", "«Сибнет-Телеком», 100 Мбит/с + LTE", "#EDF2FF", tfs=9.0, sfs=7.8)
    box(51, 52.5, 32, 6.5, "FW-01 · Межсетевой экран", "10.40.10.11 · NAT, ACL, VPN · пом. 109", "#FFF0F0", edge="#A61E4D", tfs=9.0, sfs=7.8)
    box(51, 42.5, 36, 6.5, "SW-01 · Коммутатор ядра L2+", "10.40.10.10 · 802.1Q, 24 порта · пом. 109", "#EDF6F9", tfs=9.0, sfs=7.8)
    ax.plot([51, 51], [59.2, 55.8], color=INK, lw=1.6, zorder=2)
    ax.plot([51, 51], [49.2, 45.8], color=INK, lw=1.6, zorder=2)

    vlans = [
        (9.2,  "VLAN 10 ·\nУправление", "10.40.10.0/24", "#EEF2FB",
         "WKS-ADM (.21, 103)", "Админ. SSH/HTTPS\nИнтернет закрыт"),
        (25.9, "VLAN 20 ·\nРабочие места", "10.40.20.0/24", "#EDF6F9",
         "WS-01…WS-09 (.21–29)", "Помещ. 101–104, 106\nТолько HTTPS 443"),
        (42.6, "VLAN 30 ·\nСерверы АС", "10.40.30.0/24", "#E6FCF5",
         "SRV-01/02, DB-01", "10.40.30.11/12/21\nПрямая БД закрыта"),
        (59.3, "VLAN 40 ·\nГости (Wi-Fi)", "10.40.40.0/24", "#FFF9DB",
         "Гостевые устройст.", "DHCP .100–200\nВнутри сети: DENY"),
        (76.0, "VLAN 50 ·\nРезервные копии", "10.40.50.0/24", "#FDECEF",
         "NAS-01 (4 ТБ)", "10.40.50.10\nТолько копии из 30/10"),
        (92.7, "VLAN 70 ·\nТестовый стенд", "10.40.70.0/24", "#F3F0FF",
         "ВМ проверки копий", "Изоляция от 20/30\nВход с WKS-ADM"),
    ]
    ax.plot([51, 51], [39.2, 36.2], color=INK, lw=1.5, zorder=2)
    ax.plot([9.2, 92.7], [36.2, 36.2], color=INK, lw=1.5, zorder=2)

    for vx, vtitle, vsub, vfill, n_top, n_bot in vlans:
        ax.plot([vx, vx], [36.2, 33.4], color=INK, lw=1.4, zorder=2)
        box(vx, 29.8, 14.8, 6.8, vtitle, vsub, fill=vfill, tfs=7.6, sfs=6.9)
        ax.plot([vx, vx], [26.4, 23.8], color="#6C757D", lw=1.2, ls="--", zorder=2)
        box(vx, 18.8, 14.8, 9.6, n_top, n_bot, fill="#FFFFFF", edge="#868E96", lw=1.1, tfs=7.5, sfs=6.8)

    rules = FancyBboxPatch((1.8, 1.8), 98.4, 9.8, boxstyle="round,pad=0.3,rounding_size=0.7",
                           facecolor="#F8F9FA", edgecolor="#CED4DA", linewidth=1.0, zorder=2)
    ax.add_patch(rules)
    ax.text(3.3, 9.8, "Ключевые правила разграничения трафика (05-07 и увязка с ИТСФЗ этапа 13):",
            fontsize=9.2, fontweight="bold", color=NAVY)
    ax.text(3.3, 7.4, "• VLAN 20 → SRV-01/SRV-02: разрешён только порт 443/tcp (HTTPS); прямой доступ с АРМ к БД DB-01 (5432/tcp) запрещён.", fontsize=8.1, color="#212529")
    ax.text(3.3, 5.2, "• VLAN 40 (Гости) полностью изолирован от всех внутренних VLAN (10, 20, 30, 50, 70); разрешён только выход в Интернет через NAT.", fontsize=8.1, color="#212529")
    ax.text(3.3, 3.0, "• СКУД и IP-камеры с регистратором NVR-01 (07-06/07-07) подключаются к выделенному сегменту безопасности без доступа из VLAN 20/40.", fontsize=8.1, color="#212529")

    _save_all(fig, root / "01_Организация/05_АС_ЛВС_права/05-03_Топология_ЛВС_v1.1")


def make_06_05(root: Path) -> None:
    fig, ax, leg = _setup_canvas(
        "Карта опасных точек утечки и технических каналов (ТЗИ)",
        "Привязка точек TP-01…TP-06 к помещениям 101–109, окнам, дверям и трассам связи B-01",
        "06-05",
    )
    _draw_base_plan(ax, show_room_dims=False)

    ax.plot([16.5, 16.5, 2.0], [2.2, 4.7, 4.7], color="#D9480F", lw=2.0, ls="--", zorder=6)
    ax.plot([5.5, 5.5], [4.7, 2.7], color="#D9480F", lw=1.5, ls="--", zorder=6)
    ax.plot([10.0, 10.0], [4.7, 2.7], color="#D9480F", lw=1.5, ls="--", zorder=6)
    ax.text(14.95, 5.12, "Трасса ЛВС от 109 (L-01)", fontsize=7.2, color="#D9480F", fontweight="bold", ha="center")

    wifi = patches.Arc((2.6, 0.0), 6.2, 2.8, angle=0, theta1=195, theta2=345, color="#E67700", lw=1.5, ls="-.", zorder=6)
    ax.add_patch(wifi)

    points = [
        (5.5, 0.72,  "TP-01", "#C92A2A"),
        (10.0, 0.65, "TP-01", "#C92A2A"),
        (5.5, 2.75,  "TP-02", "#D9480F"),
        (1.5, 0.88,  "TP-03", "#5F3DC4"),
        (16.5, 0.88, "TP-04", "#0C8599"),
        (2.8, -1.30, "TP-05", "#E67700"),
        (9.15, 2.45, "TP-06", "#495057"),
    ]
    for px, py, tag, col in points:
        circ = Circle((px, py), 0.50, facecolor=col, edgecolor="#FFFFFF", lw=1.4, zorder=9)
        ax.add_patch(circ)
        ax.text(px, py, tag, fontsize=6.6, fontweight="bold", color="#FFFFFF", ha="center", va="center", zorder=10)

    _draw_legend_block(
        leg,
        "ОПАСНЫЕ ТОЧКИ ТЗИ",
        [
            ("TP-01", "#C92A2A", "Окна О-101…О-103 (визуальный обзор)"),
            ("TP-02", "#D9480F", "Двери Д-102/103/105 (акустич. канал)"),
            ("TP-03", "#5F3DC4", "Приёмная 101 и Д-101 (бумаги/проход)"),
            ("TP-04", "#0C8599", "Шкаф CAB-01 (109) и трасса ЛВС 107"),
            ("TP-05", "#E67700", "Зона Wi-Fi VLAN 40 и выезд EQ-007"),
            ("TP-06", "#495057", "Техника 102/103/109 (ПЭМИН — усл. низк.)"),
        ],
        [
            "Связь с реестром каналов 06-04 (TC-01…TC-06).",
            "Инструментальные замеры не проводились (06-07).",
            "Меры защиты M-01…M-06 заданы в 06-08.",
            "План не заменяет аттестацию объекта.",
        ],
    )
    _save_all(fig, root / "01_Организация/06_Угрозы_ТЗИ/06-05_Карта_опасных_точек_v1.0")


def make_07_01(root: Path) -> None:
    fig, ax, leg = _setup_canvas(
        "План охранных и контролируемых зон объекта B-01",
        "Разделение помещений на зоны Z1 (приёмная), Z2 (служебная) и Z3 (ограниченного доступа)",
        "07-01",
    )
    tints = {
        "101": "#D0EBFF",
        "102": "#EBFBEE", "103": "#EBFBEE", "104": "#EBFBEE", "106": "#EBFBEE", "107": "#EBFBEE", "108": "#EBFBEE",
        "105": "#FFE3E3", "109": "#FFE3E3",
    }
    _draw_base_plan(ax, room_tints=tints, room_alpha=0.95)

    for zx, zy, zt, col in [
        (0.55, 2.95, "Z1", "#1864AB"),
        (3.50, 4.50, "Z2", "#2B8A3E"),
        (5.0, 11.2, "Z3", "#C92A2A"),
        (16.5, 2.95, "Z3", "#C92A2A"),
    ]:
        b = FancyBboxPatch((zx - 0.45, zy - 0.30), 0.9, 0.56, boxstyle="round,pad=0.05,rounding_size=0.1",
                           facecolor=col, edgecolor="#FFFFFF", lw=1.2, zorder=8)
        ax.add_patch(b)
        ax.text(zx, zy - 0.02, zt, fontsize=8.4, fontweight="bold", color="#FFFFFF", ha="center", va="center", zorder=9)

    _draw_legend_block(
        leg,
        "ЗОНИРОВАНИЕ B-01",
        [
            ("Z1 (101)", "#1864AB", "Зона приёма посетителей (до стойки)"),
            ("Z2 (102–108)", "#2B8A3E", "Служебная: 102, 103, 104, 106, 107, 108"),
            ("Z3 (105)", "#C92A2A", "Архив A-004 и сейф MED-01/02"),
            ("Z3 (109)", "#C92A2A", "Техпомещение и шкаф CAB-01 (ИТ/АС)"),
        ],
        [
            "Посетители допускаются только в Z1 (101).",
            "В Z2 — сотрудники по роли; гости в сопровожд.",
            "В Z3 — закрытый список POS (см. 07-03 и 07-08).",
            "Проём ВХ-02 открывается только при отгрузке.",
        ],
    )
    _save_all(fig, root / "07_ИТСФЗ/07-01_План_охранных_зон_v1.0")


def make_07_02(root: Path) -> None:
    fig, ax, leg = _setup_canvas(
        "Схема рубежей защиты и маршрутов движения людей",
        "Рубежи Р-01…Р-03 и маршруты: посетители, сотрудники, товар/курьер, админ/подрядчик, эвакуация",
        "07-02",
    )
    _draw_base_plan(ax, show_room_dims=False)

    ax.plot([0.0, 18.0, 18.0, 0.0, 0.0], [0.0, 0.0, 12.0, 12.0, 0.0], color="#1864AB", lw=3.0, ls=(0, (6, 3)), zorder=6)
    ax.text(9.0, -1.45, "Р-01 · Внешний периметр (ВХ-01, ВХ-02, ЭВ-01, О-101…108)", fontsize=7.8, fontweight="bold", color="#1864AB", ha="center")

    ax.plot([0.6, 2.4], [3.5, 3.5], color="#2B8A3E", lw=4.5, zorder=7)
    ax.text(2.45, 3.05, "Р-02", fontsize=7.8, fontweight="bold", color="#2B8A3E", ha="right")

    ax.plot([4.3, 5.7], [5.5, 5.5], color="#C92A2A", lw=4.5, zorder=7)
    ax.text(6.15, 5.15, "Р-03", fontsize=7.8, fontweight="bold", color="#C92A2A")
    ax.plot([15.7, 17.3], [3.5, 3.5], color="#C92A2A", lw=4.5, zorder=7)
    ax.text(15.65, 3.05, "Р-03", fontsize=7.8, fontweight="bold", color="#C92A2A", ha="center")

    ax.annotate("", xy=(1.5, 1.32), xytext=(1.35, -0.85),
                arrowprops=dict(arrowstyle="-|>", color="#1864AB", lw=2.2), zorder=8)
    ax.plot([1.5, 1.5, 10.0, 10.0], [2.2, 4.3, 4.3, 2.2], color="#2B8A3E", lw=2.0, zorder=7)
    ax.plot([5.5, 5.5], [4.3, 2.2], color="#2B8A3E", lw=2.0, zorder=7)
    ax.plot([18.6, 12.0, 12.0, 2.0, 2.0], [7.25, 7.25, 4.7, 4.7, 7.5], color="#5F3DC4", lw=2.0, ls="-.", zorder=7)
    ax.plot([1.8, 16.0, 16.0], [4.0, 4.0, 2.2], color="#D9480F", lw=1.8, ls=":", zorder=7)
    ax.annotate("", xy=(18.9, 5.12), xytext=(14.5, 5.12),
                arrowprops=dict(arrowstyle="-|>", color="#198754", lw=2.5), zorder=8)

    _draw_legend_block(
        leg,
        "РУБЕЖИ И МАРШРУТЫ",
        [
            ("Р-01 (синий)", "#1864AB", "Внешний периметр (стены, окна, ВХ)"),
            ("Р-02 (зелёный)", "#2B8A3E", "Переход Z1 → Z2 на двери Д-101"),
            ("Р-03 (красный)", "#C92A2A", "Двери в Z3: Д-105 и Д-109"),
            ("Посетитель", "#1864AB", "Вход ВХ-01 → только 101 до стойки"),
            ("Персонал", "#2B8A3E", "ВХ-01 → Д-101 → 107 → 102/103/108"),
            ("Товар/подряд", "#5F3DC4", "ВХ-02 ↔ 106 ↔ 104; админ → 109"),
            ("Эвакуация", "#198754", "Свободный выход 107 → ЭВ-01 и ВХ-01"),
        ],
        [
            "Эвакуационные проходы не запираются изнутри.",
            "Подрядчик в 109 — в сопровождении POS-25.",
            "Курьеры получают отправления у 101/104.",
            "Порядок пропусков и ключей — в 07-03.",
        ],
    )
    _save_all(fig, root / "07_ИТСФЗ/07-02_Схема_рубежей_и_маршрутов_v1.0")


def make_07_04(root: Path) -> None:
    fig, ax, leg = _setup_canvas(
        "План инженерного укрепления проёмов и строительных преград",
        "Меры E-01…E-07 по дверям ВХ-01/02, ЭВ-01, Д-101…109, окнам О-101…108 и кабельному вводу L-01",
        "07-04",
    )
    _draw_base_plan(ax, show_room_dims=False)

    ax.plot([16.0, 16.0, 2.0], [2.2, 4.88, 4.88], color="#0C8599", lw=2.3, zorder=6)

    markers = [
        (0.65, 0.55,  "E-01", "#1F3864"),  # ВХ-01
        (18.6, 4.5,   "E-01", "#198754"),  # ЭВ-01 антипаника
        (18.6, 8.45,  "E-02", "#5F3DC4"),  # ВХ-02
        (5.0,  6.25,  "E-03", "#C92A2A"),  # Д-105 (внутри 105, не задевая Д-105)
        (16.5, 2.65,  "E-04", "#C92A2A"),  # Д-109 + CAB-01
        (1.5,  2.65,  "E-05", "#D9480F"),  # Д-101
        (5.5,  2.65,  "E-05", "#D9480F"),  # Д-102
        (10.0, 2.65,  "E-05", "#D9480F"),  # Д-103
        (5.5,  0.60,  "E-06", "#1864AB"),  # О-101..108
        (10.0, 0.60,  "E-06", "#1864AB"),
        (13.5, 0.60,  "E-06", "#1864AB"),
        (16.5, 0.90,  "E-07", "#0C8599"),  # Ввод L-01 и короб
    ]
    for mx, my, tag, col in markers:
        box = FancyBboxPatch((mx - 0.52, my - 0.27), 1.04, 0.54, boxstyle="round,pad=0.04,rounding_size=0.08",
                             facecolor=col, edgecolor="#FFFFFF", lw=1.1, zorder=9)
        ax.add_patch(box)
        ax.text(mx, my, tag, fontsize=7.0, fontweight="bold", color="#FFFFFF", ha="center", va="center", zorder=10)

    _draw_legend_block(
        leg,
        "МЕРЫ УКРЕПЛЕНИЯ E-01…E-07",
        [
            ("E-01", "#1F3864", "ВХ-01 (метал., доводчик) и ЭВ-01 (антипан.)"),
            ("E-02", "#5F3DC4", "ВХ-02 (усилен. створка, внутрен. засов)"),
            ("E-03", "#C92A2A", "Д-105 (архив: усилен., замок + сейф EQ-004)"),
            ("E-04", "#C92A2A", "Д-109 (противопожарная, шкаф CAB-01)"),
            ("E-05", "#D9480F", "Д-101…104, Д-106, Д-108 (доводчики)"),
            ("E-06", "#1864AB", "Окна О-101…108 (защ. плёнка, жалюзи)"),
            ("E-07", "#0C8599", "Ввод L-01 и трассы (метал. короб, пломба)"),
        ],
        [
            "Окна сверены с 03-05: 4 проёма (не 6).",
            "Классы защиты уточняются при монтаже (07-04).",
            "Эвакуационный выход ЭВ-01 всегда открыт.",
        ],
    )
    _save_all(fig, root / "07_ИТСФЗ/07-04_План_инженерного_укрепления_v1.0")


def make_07_05(root: Path) -> None:
    fig, ax, leg = _setup_canvas(
        "Схема датчиков и охранной сигнализации (проектируется)",
        "СМК (S-01…S-10), ИК (S-11…S-13), t°/дым (S-14), КТС (S-15), разбитие (S-16, S-17) и ППК-01",
        "07-05",
    )
    _draw_base_plan(ax, show_room_dims=False)

    ppk = FancyBboxPatch((15.85, 0.55), 1.65, 0.85, boxstyle="round,pad=0.05", facecolor="#1F3864", edgecolor="#FFFFFF", lw=1.2, zorder=9)
    ax.add_patch(ppk)
    ax.text(16.67, 0.97, "ППК-01", fontsize=7.3, fontweight="bold", color="#FFFFFF", ha="center", va="center", zorder=10)

    sensors = [
        (0.75, 0.55,  "S-01", "#2B8A3E"),  # ВХ-01
        (17.45, 9.25, "S-02", "#2B8A3E"),  # ВХ-02
        (17.45, 5.15, "S-03", "#2B8A3E"),  # ЭВ-01
        (2.48, 3.92,  "S-04", "#2B8A3E"),  # Д-101
        (5.0,  6.20,  "S-05", "#2B8A3E"),  # Д-105
        (16.5, 2.82,  "S-06", "#2B8A3E"),  # Д-109
        (2.45, 0.55,  "S-07", "#1864AB"),  # О-101
        (5.5,  0.55,  "S-08", "#1864AB"),  # О-102
        (10.0, 0.55,  "S-09", "#1864AB"),  # О-103
        (13.5, 0.55,  "S-10", "#1864AB"),  # О-108
        (8.8,  5.02,  "S-11", "#D9480F"),  # ИК коридор 107
        (5.0,  7.60,  "S-12", "#D9480F"),  # ИК архив 105
        (12.0, 7.60,  "S-13", "#D9480F"),  # ИК склад 106
        (16.5, 1.95,  "S-14", "#D9480F"),  # t°/дым 109 (CAB-01)
        (0.80, 2.05,  "S-15", "#C92A2A"),  # КТС в 101
    ]
    for sx, sy, tag, col in sensors:
        circ = Circle((sx, sy), 0.40, facecolor=col, edgecolor="#FFFFFF", lw=1.2, zorder=9)
        ax.add_patch(circ)
        ax.text(sx, sy, tag, fontsize=6.2, fontweight="bold", color="#FFFFFF", ha="center", va="center", zorder=10)

    for axx, tag in [(3.9, "S-16"), (11.35, "S-17")]:
        tri = Polygon([[axx - 0.42, 0.80], [axx + 0.42, 0.80], [axx, 1.48]], facecolor="#5F3DC4", edgecolor="#FFFFFF", lw=1.0, zorder=9)
        ax.add_patch(tri)
        ax.text(axx, 1.02, tag, fontsize=5.6, fontweight="bold", color="#FFFFFF", ha="center", va="center", zorder=10)

    _draw_legend_block(
        leg,
        "ДАТЧИКИ ОС (ПРОЕКТИРУЮТСЯ)",
        [
            ("S-01…S-06", "#2B8A3E", "СМК дверей: ВХ-01/02, ЭВ-01, Д-101/105/109"),
            ("S-07…S-10", "#1864AB", "СМК окон: О-101, О-102, О-103, О-108 (4 шт.)"),
            ("S-11…S-14", "#D9480F", "ИК: 107, 105, 106 (3 шт.) + t°/дым 109 (1 шт.)"),
            ("S-15 (КТС)", "#C92A2A", "Тревожная кнопка на месте 101"),
            ("S-16, S-17", "#5F3DC4", "Акустические датчики разбития (юг)"),
            ("ППК-01", "#1F3864", "Панель ОС в 109 + АКБ 24 ч + пульт в 101"),
        ],
        [
            "Все датчики в статусе «Проектируются».",
            "Реагирование: дежурный 101 → POS-33 / POS-27.",
            "В 108 (отдых) ИК в раб. время отключены.",
            "СКУД и видео показаны на 07-06 и 07-07.",
        ],
    )
    _save_all(fig, root / "07_ИТСФЗ/07-05_Схема_датчиков_и_сигнализации_v1.0")


def make_07_06(root: Path) -> None:
    fig, ax, leg = _setup_canvas(
        "Схема системы контроля и управления доступом (СКУД)",
        "Контроллеры ACS-CTRL-01/02 (в 109), точки прохода ВХ-01, Д-101, Д-105, Д-109 и режимы отказа",
        "07-06",
    )
    _draw_base_plan(ax, show_room_dims=False)

    ctrl = FancyBboxPatch((15.35, 0.45), 2.45, 1.05, boxstyle="round,pad=0.05", facecolor="#1F3864", edgecolor="#FFFFFF", lw=1.2, zorder=9)
    ax.add_patch(ctrl)
    ax.text(16.57, 0.98, "ACS-CTRL-01/02\n(ИБП + MIFARE)", fontsize=6.6, fontweight="bold", color="#FFFFFF", ha="center", va="center", zorder=10)

    ax.plot([16.5, 16.5, 1.5, 1.5], [1.5, 4.4, 4.4, 0.6], color="#0C8599", lw=2.0, ls="-", zorder=6)
    ax.plot([5.0, 5.0], [4.4, 6.2], color="#0C8599", lw=2.0, zorder=6)

    pts = [
        (1.40, 0.65, "СКУД-1\nВХ-01", "#1864AB"),
        (1.50, 2.62, "СКУД-2\nД-101", "#2B8A3E"),
        (5.00, 6.28, "СКУД-3\nД-105", "#C92A2A"),
        (16.5, 2.62, "СКУД-4\nД-109", "#C92A2A"),
    ]
    for px, py, tag, col in pts:
        b = FancyBboxPatch((px - 0.68, py - 0.36), 1.36, 0.72, boxstyle="round,pad=0.04,rounding_size=0.1",
                           facecolor=col, edgecolor="#FFFFFF", lw=1.2, zorder=9)
        ax.add_patch(b)
        ax.text(px, py, tag, fontsize=6.5, fontweight="bold", color="#FFFFFF", ha="center", va="center", zorder=10)

    eb = FancyBboxPatch((17.85, 5.15), 1.55, 0.50, boxstyle="round,pad=0.03", facecolor="#198754", edgecolor="#FFFFFF", lw=1.0, zorder=9)
    ax.add_patch(eb)
    ax.text(18.62, 5.40, "ЭВ-01 (своб.)", fontsize=6.0, fontweight="bold", color="#FFFFFF", ha="center", va="center", zorder=10)

    _draw_legend_block(
        leg,
        "ТОЧКИ СКУД И ОТКАЗЫ",
        [
            ("СКУД-1 (ВХ-01)", "#1864AB", "Карта + доводчик; днём открыта в Z1"),
            ("СКУД-2 (Д-101)", "#2B8A3E", "Вход Z1 → Z2: карта + кнопка выхода"),
            ("СКУД-3 (Д-105)", "#C92A2A", "Архив Z3: карта + ключ POS-21"),
            ("СКУД-4 (Д-109)", "#C92A2A", "Серверная Z3: карта + ключ POS-25"),
            ("ЭВ-01 (выход)", "#198754", "Свободный выход «антипаника»"),
            ("ACS-CTRL-01/02", "#1F3864", "2 контроллера MIFARE в 109 + АКБ"),
        ],
        [
            "Отказ 220В: работа от АКБ 12 ч; при полном",
            "  разряде ВХ-01/Д-101/ЭВ-01 открываются.",
            "Д-105 и Д-109 изнутри открываются ручкой,",
            "  снаружи остаются запертыми (защита Z3).",
        ],
    )
    _save_all(fig, root / "07_ИТСФЗ/07-06_Схема_СКУД_v1.0")


def make_07_07(root: Path) -> None:
    fig, ax, leg = _setup_canvas(
        "План видеонаблюдения объекта B-01 (6 IP-камер)",
        "Сектора обзора камер К-01…К-06, регистратор NVR-01 (архив 30 сут), слепые зоны и запрет съёмки в 108",
        "07-07",
    )
    _draw_base_plan(ax, show_room_dims=False)

    # Сектора с аккуратным обрезанием по геометрии помещений/коридора (clip_path)
    clip_101 = patches.Rectangle((0.0, 0.0), 3.0, 3.5, transform=ax.transData)
    clip_107 = patches.Rectangle((0.0, 3.5), 18.0, 2.0, transform=ax.transData)
    clip_104 = patches.Rectangle((0.0, 5.5), 4.0, 6.5, transform=ax.transData)

    cams = [
        (0.25, -0.15, 2.2, 250, 325, "К-01", "#1864AB", None,      (-0.15, -0.95)),
        (18.15, 9.8,  5.5, 270, 312, "К-02", "#1864AB", None,      (18.75, 10.2)),
        (0.25, 3.25,  2.9, 280, 355, "К-03", "#0C8599", clip_101,  (0.65, 2.82)),
        (0.25, 4.5,   8.2, 342, 18,  "К-04", "#2B8A3E", clip_107,  (0.85, 5.05)),
        (17.75, 4.5,  8.5, 162, 198, "К-05", "#2B8A3E", clip_107,  (17.0, 5.05)),
        (3.80, 11.75, 5.6, 200, 275, "К-06", "#5F3DC4", clip_104,  (3.35, 11.35)),
    ]
    for cx, cy, r, t1, t2, tag, col, clip_rect, (lx, ly) in cams:
        w = Wedge((cx, cy), r, t1, t2, facecolor=col, edgecolor=col, alpha=0.20, lw=1.1, zorder=5)
        ax.add_patch(w)
        if clip_rect is not None:
            w.set_clip_path(clip_rect)
        ax.plot(cx, cy, marker="o", markersize=7.5, color=col, markeredgecolor="#FFFFFF", zorder=9)
        b = FancyBboxPatch((lx - 0.45, ly - 0.24), 0.9, 0.48, boxstyle="round,pad=0.02",
                           facecolor=col, edgecolor="#FFFFFF", lw=1.0, zorder=10)
        ax.add_patch(b)
        ax.text(lx, ly, tag, fontsize=6.8, fontweight="bold", color="#FFFFFF", ha="center", va="center", zorder=11)

    blind = patches.Rectangle((7.8, 7.5), 8.6, 3.6, facecolor="none", edgecolor="#868E96", hatch="///", lw=0.8, zorder=4)
    ax.add_patch(blind)
    ax.text(12.1, 10.6, "Слепая зона между стеллажами 106", fontsize=7.4, color="#495057",
            bbox=dict(boxstyle="round,pad=0.2", facecolor="#FFFFFF", edgecolor="#CED4DA"), ha="center", zorder=7)
    ax.text(13.5, 1.35, "Без камер\n(приватность)", fontsize=7.0, color="#C92A2A", fontweight="bold",
            bbox=dict(boxstyle="round,pad=0.18", facecolor="#FFF5F5", edgecolor="#FFA8A8"), ha="center", zorder=7)

    nvr = FancyBboxPatch((15.40, 0.55), 2.25, 0.80, boxstyle="round,pad=0.04", facecolor="#1F3864", edgecolor="#FFFFFF", lw=1.2, zorder=9)
    ax.add_patch(nvr)
    ax.text(16.52, 0.95, "NVR-01 (30 сут)", fontsize=6.4, fontweight="bold", color="#FFFFFF", ha="center", va="center", zorder=10)

    _draw_legend_block(
        leg,
        "КАМЕРЫ И АРХИВ (6 ШТ.)",
        [
            ("К-01 (внеш.)", "#1864AB", "Наружный вход ВХ-01 и южный подход"),
            ("К-02 (внеш.)", "#1864AB", "Товарный проём ВХ-02, ЭВ-01, восток"),
            ("К-03 (внутр.)", "#0C8599", "Приёмная 101 (стойка, ВХ-01, Д-101)"),
            ("К-04 (внутр.)", "#2B8A3E", "Коридор 107 запад (Д-101/102/104/105)"),
            ("К-05 (внутр.)", "#2B8A3E", "Коридор 107 восток (Д-103/106/109/ЭВ-01)"),
            ("К-06 (внутр.)", "#5F3DC4", "Зона комплектации и выдачи 104"),
            ("NVR-01 (109)", "#1F3864", "Регистратор в CAB-01, 4 ТБ (30 сут)"),
        ],
        [
            "Соответствует 03-01: 4 внутр. + 2 внеш. камеры.",
            "В комнате персонала 108 камер НЕТ (приватность).",
            "В 102/103 камер нет (экраны не пишутся).",
            "Слепые зоны 106 компенсируются учётом ТСД.",
        ],
    )
    _save_all(fig, root / "07_ИТСФЗ/07-07_План_видеонаблюдения_v1.0")


def generate_all(root: Path) -> None:
    make_03_03(root)
    make_05_03(root)
    make_06_05(root)
    make_07_01(root)
    make_07_02(root)
    make_07_04(root)
    make_07_05(root)
    make_07_06(root)
    make_07_07(root)
    print("Regenerated all 9 crisp engineering diagrams (SVG/PNG/PDF).")


if __name__ == "__main__":
    generate_all(Path("/home/user/OIBAS-KORSALOGIC/OIBAS_KORSALOGIC_T1"))
