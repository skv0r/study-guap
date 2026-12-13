#!/usr/bin/env python3
"""Практическая работа № 5. Основы бизнеса: два инвестиционных проекта ООО «Жар-короб»."""

from __future__ import annotations

import shutil
import subprocess
from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION_START
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Emu, Mm, Pt, RGBColor

BASE = Path(__file__).resolve().parent
BLANK = Path(r"C:\Users\skvor\OneDrive\Desktop\GitHub\study-guap\7_semester\_титулы\ТИТУЛ_ОБ_ПР1.docx")
OUT = BASE / "ПР5_Отчет_Буренков_ОБ.docx"
PDF = BASE / "ПР5_Отчет_Буренков_ОБ.pdf"
FIG = BASE / "figures"
FIG_SWOT1 = FIG / "swot_crm.png"
FIG_SWOT2 = FIG / "swot_med.png"
FIG_SENS = FIG / "npv_sensitivity.png"

BODY = 12
TBL = 10

TOC_DEF = [
    ("ВВЕДЕНИЕ", "intro", 0),
    ("1 Цель работы", "s1", 0),
    ("2 Описание проектов", "s2", 0),
    ("3 Денежные потоки", "s3", 0),
    ("4 Чистая приведённая стоимость, внутренняя норма и окупаемость", "s4", 0),
    ("5 SWOT-анализ", "s5", 0),
    ("6 Нефинансовые критерии", "s6", 0),
    ("7 Анализ чувствительности", "s7", 0),
    ("8 Выбор проекта при ограниченном бюджете", "s8", 0),
    ("9 Резюме для генерального директора", "s9", 0),
    ("ЗАКЛЮЧЕНИЕ", "conc", 0),
]

SEARCH = {key: title for title, key, _ in TOC_DEF}


def set_run_font(run, size=BODY, bold=False, name="Times New Roman", italic=False):
    run.font.name = name
    run._element.rPr.rFonts.set(qn("w:eastAsia"), name)
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    run.font.color.rgb = RGBColor(0, 0, 0)


def format_paragraph(
    p,
    *,
    first_indent=True,
    align="justify",
    space_after=0,
    space_before=0,
    left_indent=0,
    line_spacing=1.5,
):
    pf = p.paragraph_format
    pf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
    pf.line_spacing = line_spacing
    pf.space_after = Pt(space_after)
    pf.space_before = Pt(space_before)
    pf.first_line_indent = Cm(1.25 if first_indent else 0)
    pf.left_indent = Cm(left_indent)
    p.alignment = {
        "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
        "center": WD_ALIGN_PARAGRAPH.CENTER,
        "left": WD_ALIGN_PARAGRAPH.LEFT,
        "right": WD_ALIGN_PARAGRAPH.RIGHT,
    }[align]


def add_body(doc, text):
    p = doc.add_paragraph()
    format_paragraph(p)
    set_run_font(p.add_run(text))
    return p


def add_struct(doc, text, *, new_page=True):
    if new_page:
        doc.add_page_break()
    p = doc.add_paragraph()
    format_paragraph(p, first_indent=False, align="center", space_after=12)
    p.paragraph_format.keep_with_next = True
    set_run_font(p.add_run(text), bold=True)


def add_section_h(doc, text, *, new_page=True):
    if new_page:
        doc.add_page_break()
    p = doc.add_paragraph()
    format_paragraph(p, first_indent=True, align="left", space_before=0, space_after=6)
    p.paragraph_format.keep_with_next = True
    set_run_font(p.add_run(text), bold=True)


def add_caption_table(doc, text):
    p = doc.add_paragraph()
    format_paragraph(p, first_indent=False, align="left", space_before=8, space_after=2, line_spacing=1.0)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.keep_with_next = True
    set_run_font(p.add_run(text))


def add_figure(doc, path, caption, w=17.5):
    p = doc.add_paragraph()
    format_paragraph(p, first_indent=False, align="center", space_before=8)
    p.paragraph_format.keep_with_next = True
    p.add_run().add_picture(str(path), width=Cm(w))
    c = doc.add_paragraph()
    format_paragraph(c, first_indent=False, align="center", space_before=6, space_after=8)
    set_run_font(c.add_run(caption))


def add_toc_line(doc, title, page, *, indent=0):
    p = doc.add_paragraph()
    format_paragraph(p, first_indent=False, align="left", left_indent=0.75 * indent)
    p.paragraph_format.tab_stops.add_tab_stop(Cm(17.5), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
    set_run_font(p.add_run(title))
    p.add_run("\t")
    set_run_font(p.add_run(str(page)))


def _set_cell_border(cell):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcBorders = OxmlElement("w:tcBorders")
    for edge in ("top", "left", "bottom", "right"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), "4")
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), "000000")
        tcBorders.append(el)
    tcPr.append(tcBorders)


def set_cell_shading(cell, fill="D9D9D9"):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill)
    tcPr.append(shd)


def add_table(doc, headers, rows, widths_cm=None, size=TBL):
    t = doc.add_table(rows=1 + len(rows), cols=len(headers))
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    usable = Cm(18.4)
    if widths_cm:
        total = sum(widths_cm)
        widths = [int(usable * (w / total)) for w in widths_cm]
    else:
        widths = [int(usable / len(headers))] * len(headers)
    grid = t._tbl.tblGrid
    for i, child in enumerate(list(grid)):
        if i < len(widths):
            child.set("w", str(widths[i]))
    for row in t.rows:
        trPr = row._tr.get_or_add_trPr()
        cant = OxmlElement("w:cantSplit")
        trPr.append(cant)
        for cell in row.cells:
            _set_cell_border(cell)
            for i, w in enumerate(widths):
                if cell._tc is row.cells[i]._tc:
                    cell.width = Emu(w)
    for j, h in enumerate(headers):
        cell = t.rows[0].cells[j]
        cell.text = ""
        set_cell_shading(cell)
        p = cell.paragraphs[0]
        format_paragraph(p, first_indent=False, align="center", line_spacing=1.0)
        set_run_font(p.add_run(h), bold=True, size=size)
    for i, row in enumerate(rows):
        for j, v in enumerate(row):
            cell = t.rows[i + 1].cells[j]
            cell.text = ""
            p = cell.paragraphs[0]
            align = "center" if j > 0 else "left"
            format_paragraph(p, first_indent=False, align=align, line_spacing=1.0)
            last = i == len(rows) - 1 and ("Итого" in str(row[0]) or "Сводный" in str(row[0]))
            set_run_font(p.add_run(v), size=size, bold=last)
    spacer = doc.add_paragraph()
    format_paragraph(spacer, first_indent=False, line_spacing=1.0, space_after=4)
    return t


def add_page_field(paragraph):
    run = paragraph.add_run()
    for kind, val in [("begin", None), ("instr", " PAGE "), ("end", None)]:
        if kind == "instr":
            el = OxmlElement("w:instrText")
            el.set(qn("xml:space"), "preserve")
            el.text = val
        else:
            el = OxmlElement("w:fldChar")
            el.set(qn("w:fldCharType"), kind)
        run._r.append(el)
    set_run_font(run)


def fill_title(doc: Document):
    t_work = doc.tables[1]
    t_work.rows[0].cells[0].paragraphs[0].runs[0].text = "ОТЧЕТ О ПРАКТИЧЕСКОЙ РАБОТЕ № 5"
    t_work.rows[1].cells[0].paragraphs[0].runs[0].text = (
        "Оценка двух инвестиционных проектов ООО «Жар-короб»"
    )


def setup_body_section(doc: Document):
    doc.add_section(WD_SECTION_START.NEW_PAGE)
    title_sec, body_sec = doc.sections[0], doc.sections[1]
    title_sec.page_width, title_sec.page_height = Mm(210), Mm(297)
    title_sec.left_margin, title_sec.right_margin = Mm(30), Mm(10)
    title_sec.top_margin, title_sec.bottom_margin = Mm(20), Mm(20)
    body_sec.page_width, body_sec.page_height = Mm(210), Mm(297)
    body_sec.left_margin = Mm(12.7)
    body_sec.right_margin = Mm(12.7)
    body_sec.top_margin = Mm(12.7)
    body_sec.bottom_margin = Mm(16)
    title_sec.footer.is_linked_to_previous = False
    for p in title_sec.footer.paragraphs:
        p.clear()
    body_sec.footer.is_linked_to_previous = False
    body_sec.header.is_linked_to_previous = False
    sect_pr = body_sec._sectPr
    for old in sect_pr.findall(qn("w:pgNumType")):
        sect_pr.remove(old)
    pg = OxmlElement("w:pgNumType")
    pg.set(qn("w:start"), "2")
    sect_pr.append(pg)
    fp = body_sec.footer.paragraphs[0]
    fp.clear()
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    add_page_field(fp)


def make_figures():
    import matplotlib.pyplot as plt
    from matplotlib.patches import FancyBboxPatch

    FIG.mkdir(parents=True, exist_ok=True)
    plt.rcParams["font.family"] = "DejaVu Sans"

    def swot(path, title, blocks):
        fig, ax = plt.subplots(figsize=(11.6, 8.2), dpi=160)
        ax.set_xlim(0, 10)
        ax.set_ylim(0, 10)
        ax.axis("off")
        ax.set_title(title, fontsize=12, pad=8)
        boxes = [
            (0.15, 5.15, "#d9ead3", "Сильные стороны", blocks[0]),
            (5.05, 5.15, "#fce5cd", "Слабые стороны", blocks[1]),
            (0.15, 0.2, "#cfe2f3", "Возможности", blocks[2]),
            (5.05, 0.2, "#f4cccc", "Угрозы", blocks[3]),
        ]
        for x, y, color, head, lines in boxes:
            ax.add_patch(
                FancyBboxPatch(
                    (x, y),
                    4.8,
                    4.7,
                    boxstyle="round,pad=0.02,rounding_size=0.08",
                    facecolor=color,
                    edgecolor="black",
                    linewidth=0.8,
                )
            )
            ax.text(x + 2.4, y + 4.35, head, ha="center", va="top", fontsize=10, fontweight="bold")
            ax.text(
                x + 0.18,
                y + 4.05,
                "\n".join(f"• {t}" for t in lines),
                ha="left",
                va="top",
                fontsize=7.4,
                wrap=True,
            )
        fig.tight_layout()
        fig.savefig(path, bbox_inches="tight", facecolor="white")
        plt.close(fig)

    swot(
        FIG_SWOT1,
        "SWOT проекта 1. CRM и автоматизация заявок",
        [
            [
                "Снимает задержку ответа клиенту до 3 дней",
                "Не требует нового цеха и сертификации",
                "Капитальные затраты 580 000 ₽",
                "Эффект виден в первый год",
                "Система работает при смене менеджера",
                "Остаток бюджета 1 060 000 ₽",
                "Согласуется с планом CRM из оргструктуры",
            ],
            [
                "Зависит от качества миграции из таблиц",
                "Лицензии нужно платить каждый год",
                "Не увеличивает мощность раскроя",
                "Не выводит на аптечный сегмент",
                "Требует дисциплины заполнения карточек",
                "Первый год дороже по сопровождению",
            ],
            [
                "Маркетплейсы и повторные заказы служб доставки",
                "Связка с рейтингом поставщика листа",
                "Данные для плана смен из работы № 4",
                "Снижение нагрузки на директора по заявкам",
                "Позже можно купить аптечную линию из потока",
                "Стандартизация коммерческих условий",
            ],
            [
                "Потеря базы при сбое миграции",
                "Отказ менеджеров вести карточки",
                "Рост цены лицензии",
                "Конкурент с более дешёвым коробом",
                "Срыв внедрения из-за обучения",
                "Дублирование учёта, если Excel останется",
            ],
        ],
    )
    swot(
        FIG_SWOT2,
        "SWOT проекта 2. Линия коробов для лекарств и биоматериалов",
        [
            [
                "Цена изделия около 12 000 ₽",
                "Дифференциация от короба для еды",
                "Усиливает бренд надёжности контура",
                "Использует тот же лист ППЭ",
                "Выручка 3-го года 8 900 000 ₽",
                "Меньше зависимости от сезона пикника",
                "Контракты лабораторий длиннее разовых",
            ],
            [
                "Капитальные затраты 1 640 000 ₽",
                "Нужна сертификация контура",
                "Нужен сборщик с допуском к медзаказам",
                "Сложность внедрения высокая",
                "Разгон спроса два года",
                "Операционные расходы растут с выпуском",
                "Забирает весь лимит бюджета",
            ],
            [
                "Рост доставки проб и льготных лекарств",
                "Контракты аптечных сетей Санкт-Петербурга",
                "Совмещение с мощностью двух смен",
                "Премия за температурный журнал",
                "Выход из ценовой войны по коробам для еды",
                "Повторные закупки расходных вкладышей",
            ],
            [
                "Отказ в сертификате останавливает продажи",
                "Брак контура — риск для пациента и штрафы",
                "Конкурент с готовым медкоробом",
                "Срыв поставки специального ППЭ",
                "Увольнение сборщика с допуском",
                "Задержка оснастки пресса",
            ],
        ],
    )

    fig, ax = plt.subplots(figsize=(10.4, 5.2), dpi=160)
    names = ["Проект 1\nбазовый", "Проект 1\nвыручка −15 %", "Проект 2\nбазовый", "Проект 2\nвыручка −15 %"]
    vals = [5.230611, 3.795489, 3.628930, 1.541128]
    colors = ["#a8c4a8", "#c5d5c5", "#f2e2b8", "#e8d5a3"]
    bars = ax.bar(names, vals, color=colors, edgecolor="black", width=0.62)
    ax.set_ylabel("NPV, млн ₽")
    ax.set_ylim(0, 6.2)
    for bar, v in zip(bars, vals):
        ax.text(bar.get_x() + bar.get_width() / 2, v + 0.12, f"{v:.2f}", ha="center", fontsize=9)
    ax.axhline(0, color="black", linewidth=0.6)
    for spine in ("top", "right"):
        ax.spines[spine].set_visible(False)
    fig.tight_layout()
    fig.savefig(FIG_SENS, bbox_inches="tight", facecolor="white")
    plt.close(fig)


def build_body(doc: Document, toc_pages: dict):
    add_struct(doc, "СОДЕРЖАНИЕ", new_page=False)
    for title, key, ind in TOC_DEF:
        add_toc_line(doc, title, toc_pages.get(key, "…"), indent=ind)

    add_struct(doc, "ВВЕДЕНИЕ")
    add_body(
        doc,
        "ООО «Жар-короб» шьёт двухконтурные термокороба. В работах № 1–4 зафиксированы "
        "организационно-правовая форма, поставщик листа вспененного полиэтилена, "
        "организационная структура и сценарий расширения мощности: раскройный комплекс "
        "и две смены. Годовая выручка 38 400 000 рублей при 4 800 коробах и цене "
        "8 000 рублей. На очереди выбор, какой инвестиционный проект запускать первым "
        "при ограниченном бюджете.",
    )
    add_body(
        doc,
        "Сравниваются два проекта. Первый — внедрение системы управления клиентами и "
        "автоматизации заявок: снимает задержку ответа до трёх дней, отмеченную при "
        "диагностике структуры. Второй — линия термокоробов для доставки лекарств и "
        "биоматериалов: новый сегмент с более высокой ценой изделия. Методы оценки: "
        "денежный поток, чистая приведённая стоимость, внутренняя норма доходности, "
        "простой и дисконтированный сроки окупаемости, SWOT, балльные нефинансовые "
        "критерии и проверка на падение выручки на 15 процентов.",
    )

    add_section_h(doc, "1 Цель работы")
    add_body(
        doc,
        "Цель — выбрать приоритетный инвестиционный проект ООО «Жар-короб» при бюджете "
        "1 640 000 рублей по чистой приведённой стоимости, внутренней норме доходности, "
        "срокам окупаемости и нефинансовым критериям.",
    )
    add_body(doc, "Задачи работы:")
    add_body(doc, "1) задать капитальные затраты, выручку и операционные расходы двух проектов на три года;")
    add_body(doc, "2) рассчитать денежные потоки, чистую приведённую стоимость при ставке 18 процентов и внутреннюю норму доходности;")
    add_body(doc, "3) рассчитать простой и дисконтированный сроки окупаемости;")
    add_body(doc, "4) провести SWOT-анализ каждого проекта;")
    add_body(doc, "5) оценить нефинансовые критерии по десятибалльной шкале;")
    add_body(doc, "6) проверить устойчивость чистой приведённой стоимости при падении выручки на 15 процентов и сформулировать рекомендацию директору.")

    add_section_h(doc, "2 Описание проектов")
    add_body(
        doc,
        "Проект 1. Внедрение CRM и автоматизации обработки заявок. Капитальные затраты "
        "580 000 рублей в начале: лицензия 240 000, настройка и обучение 180 000, "
        "рабочие места менеджеров 90 000, перенос клиентской базы из таблиц 70 000. "
        "Проверка: 240 000 + 180 000 + 90 000 + 70 000 = 580 000. Дополнительная выручка "
        "идёт от сокращения потерянных заявок и повторных заказов служб доставки еды и точек выдачи: "
        "год 1 — 3 200 000 рублей (около 8 процентов от 38 400 000), год 2 — 4 800 000, "
        "год 3 — 5 600 000. Операционные расходы: лицензии, сопровождение и обучение "
        "2 150 000 / 1 550 000 / 1 350 000 рублей. Срок жизни в расчёте — три года.",
    )
    add_body(
        doc,
        "Проект 2. Запуск линии термокоробов для доставки лекарств и биоматериалов. "
        "Капитальные затраты 1 640 000 рублей: вакуумный пресс контура 980 000, оснастка "
        "310 000, сертификация 210 000, обучение сборщика 140 000. Проверка: "
        "980 000 + 310 000 + 210 000 + 140 000 = 1 640 000. Цена такого короба около "
        "12 000 рублей. Выручка: год 1 — 4 100 000 (около 340 изделий), год 2 — 7 000 000, "
        "год 3 — 8 900 000. Операционные расходы растут с выпуском: хладоэлементы, "
        "утолщённый лист, входной контроль 3 050 000 / 4 250 000 / 4 950 000 рублей.",
    )
    add_body(
        doc,
        "Нефинансовые различия. CRM опирается на уже нанятого специалиста по заявкам "
        "и не требует нового допуска. Аптечная линия зависит от сертификации и от "
        "сборщика с допуском к заказам лабораторий. Бюджет ограничен 1 640 000 рублей: "
        "это капитальные затраты второго проекта. Оба проекта по отдельности укладываются "
        "в лимит, сумма 580 000 + 1 640 000 = 2 220 000 лимит превышает, одновременно "
        "запускать нельзя.",
    )
    add_caption_table(doc, "Таблица 1 — Исходные данные проектов, рублей")
    add_table(
        doc,
        ["Показатель", "Проект 1. CRM", "Проект 2. Аптечная линия"],
        [
            ["Капитальные затраты", "580 000", "1 640 000"],
            ["Выручка, год 1", "3 200 000", "4 100 000"],
            ["Выручка, год 2", "4 800 000", "7 000 000"],
            ["Выручка, год 3", "5 600 000", "8 900 000"],
            ["Операционные расходы, год 1", "2 150 000", "3 050 000"],
            ["Операционные расходы, год 2", "1 550 000", "4 250 000"],
            ["Операционные расходы, год 3", "1 350 000", "4 950 000"],
        ],
        widths_cm=[7.2, 5.6, 5.6],
    )

    add_section_h(doc, "3 Денежные потоки")
    add_body(
        doc,
        "Денежный поток года 0 равен капитальным затратам со знаком минус. "
        "Денежный поток года t равен дополнительной выручке минус дополнительные "
        "операционные расходы. Амортизация в этом задании в потоки не выделяется: "
        "капитальные затраты уже стоят в году 0 целиком, повторно вычитать износ "
        "из кассы нельзя.",
    )
    add_body(
        doc,
        "Проект 1. Год 1: 3 200 000 − 2 150 000 = 1 050 000. Год 2: 4 800 000 − 1 550 000 "
        "= 3 250 000. Год 3: 5 600 000 − 1 350 000 = 4 250 000. Год 0: −580 000.",
    )
    add_body(
        doc,
        "Проект 2. Год 1: 4 100 000 − 3 050 000 = 1 050 000. Год 2: 7 000 000 − 4 250 000 "
        "= 2 750 000. Год 3: 8 900 000 − 4 950 000 = 3 950 000. Год 0: −1 640 000.",
    )
    add_caption_table(doc, "Таблица 2 — Денежные потоки, рублей")
    add_table(
        doc,
        ["Год", "Проект 1", "Проект 2"],
        [
            ["0", "−580 000", "−1 640 000"],
            ["1", "1 050 000", "1 050 000"],
            ["2", "3 250 000", "2 750 000"],
            ["3", "4 250 000", "3 950 000"],
        ],
        widths_cm=[4.0, 7.2, 7.2],
    )

    add_section_h(doc, "4 Чистая приведённая стоимость, внутренняя норма и окупаемость")
    add_body(
        doc,
        "Ставка дисконтирования 18 процентов годовых. Коэффициент года t равен "
        "1 / (1,18)^t. Год 1: 1 / 1,18 = 0,847458. Год 2: 1 / 1,3924 = 0,718184. "
        "Год 3: 1 / 1,643032 = 0,608631. Чистая приведённая стоимость = поток года 0 "
        "плюс сумма потоков годов 1–3, умноженных на эти коэффициенты. Внутренняя "
        "норма доходности — ставка r, при которой чистая приведённая стоимость равна нулю.",
    )
    add_body(
        doc,
        "Проект 1. 1 050 000 × 0,847458 = 889 831. 3 250 000 × 0,718184 = 2 334 099. "
        "4 250 000 × 0,608631 = 2 586 681. Сумма приведённых поступлений 5 810 611. "
        "5 810 611 − 580 000 = 5 230 611 рублей.",
    )
    add_body(
        doc,
        "Проект 2. 1 050 000 × 0,847458 = 889 831. 2 750 000 × 0,718184 = 1 975 007. "
        "3 950 000 × 0,608631 = 2 404 092. Сумма 5 268 930. 5 268 930 − 1 640 000 = "
        "3 628 930 рублей.",
    )
    add_body(
        doc,
        "Внутренняя норма проекта 1 равна 279,5 процента: при такой ставке уравнение "
        "потоков обращается в ноль. У проекта 2 внутренняя норма 104,0 процента. "
        "Обе величины выше 18 процентов, оба проекта приемлемы по ставке отсечения. "
        "Индекс прибыльности равен сумме приведённых поступлений, делённой на капитальные "
        "затраты. Проект 1: 5 810 611 / 580 000 = 10,02. Проект 2: 5 268 930 / 1 640 000 = 3,21.",
    )
    add_body(
        doc,
        "Простой срок окупаемости. Если поток года 1 уже покрывает вложение, срок равен "
        "вложению, делённому на этот поток. Проект 1: 580 000 / 1 050 000 = 0,552 года, "
        "0,552 × 12 ≈ 6,6 месяца. Проект 2: 1 050 000 меньше 1 640 000, остаток "
        "1 640 000 − 1 050 000 = 590 000 закрывается во втором году: "
        "1 + 590 000 / 2 750 000 = 1,215 года, около 14,6 месяца.",
    )
    add_body(
        doc,
        "Дисконтированный срок окупаемости считает те же накопления, но по приведённым "
        "потокам. Проект 1: приведённый поток года 1 равен 889 831 и уже больше 580 000, "
        "срок 580 000 / 889 831 = 0,652 года, около 7,8 месяца. Проект 2: после года 1 "
        "остаток 1 640 000 − 889 831 = 750 169, приведённый поток года 2 равен 1 975 007, "
        "срок 1 + 750 169 / 1 975 007 = 1,380 года, около 16,6 месяца.",
    )
    add_caption_table(doc, "Таблица 3 — Показатели эффективности")
    add_table(
        doc,
        ["Показатель", "Проект 1", "Проект 2"],
        [
            ["NPV, ₽", "5 230 611", "3 628 930"],
            ["IRR", "279,5 %", "104,0 %"],
            ["Простой срок окупаемости", "0,552 года", "1,215 года"],
            ["Дисконтированный срок", "0,652 года", "1,380 года"],
            ["Индекс прибыльности", "10,02", "3,21"],
        ],
        widths_cm=[7.2, 5.6, 5.6],
    )
    add_body(
        doc,
        "По всем денежным показателям лидирует проект 1: выше чистая приведённая стоимость, "
        "выше внутренняя норма, короче оба срока окупаемости, выше индекс прибыльности. "
        "Это следствие меньшего вложения при сопоставимом потоке первого года и более "
        "быстром росте потока без пропорционального роста расходов.",
    )

    add_section_h(doc, "5 SWOT-анализ")
    add_body(
        doc,
        "Для проекта CRM сильны малое вложение и скорость учёта заявок, слабы "
        "зависимость от переноса базы и отсутствие прироста мощности. Возможности — "
        "маркетплейсы и оплата аптечной линии из потока; угрозы — сбой миграции и "
        "отказ менеджеров вести карточки. Для аптечной линии сильны цена 12 000 рублей "
        "и выход из сезона пикника, слабы полный расход бюджета и допуск сборщика. "
        "Возможности — контракты лабораторий; угрозы — отказ в сертификате и брак контура.",
    )
    add_figure(doc, FIG_SWOT1, "Рисунок 1 — SWOT проекта 1")
    add_body(
        doc,
        "У проекта 1 сильная сторона — малое вложение и скорость: директор получает "
        "инструмент учёта заявок, не дожидаясь сертификации. Слабая сторона — CRM "
        "не добавляет коробов в смену. Возможность — позже оплатить аптечную линию "
        "из потока первого проекта. Угроза — потеря базы при переносе из таблиц.",
    )
    add_figure(doc, FIG_SWOT2, "Рисунок 2 — SWOT проекта 2")
    add_body(
        doc,
        "У проекта 2 сильная сторона — цена 12 000 рублей и выход из сезона пикника. "
        "Слабая сторона — весь бюджет и зависимость от допуска сборщика. Возможность — "
        "контракты лабораторий. Угроза — отказ в сертификате обнуляет выручку, тогда как "
        "капитальные затраты уже понесены.",
    )

    add_section_h(doc, "6 Нефинансовые критерии")
    add_body(
        doc,
        "Шкала баллов от 1 до 10, где 10 — лучшее значение для предприятия. "
        "«Простота внедрения» высокая, если проект проще. «Независимость от узких "
        "специалистов» высокая, если система не встаёт при увольнении одного человека. "
        "«Сохранность данных и качество» высокая, если ниже риск потери базы или брака "
        "контура. Сумма весов 0,25 + 0,15 + 0,20 + 0,15 + 0,15 + 0,10 = 1,00.",
    )
    add_body(
        doc,
        "Сводный балл проекта 1: 9 × 0,25 + 7 × 0,15 + 8 × 0,20 + 6 × 0,15 + 7 × 0,15 + "
        "9 × 0,10 = 2,25 + 1,05 + 1,60 + 0,90 + 1,05 + 0,90 = 7,75.",
    )
    add_body(
        doc,
        "Сводный балл проекта 2: 7 × 0,25 + 4 × 0,15 + 4 × 0,20 + 9 × 0,15 + 5 × 0,15 + "
        "5 × 0,10 = 1,75 + 0,60 + 0,80 + 1,35 + 0,75 + 0,50 = 5,75.",
    )
    add_caption_table(doc, "Таблица 4 — Нефинансовые критерии")
    add_table(
        doc,
        ["Критерий", "Вес", "Балл 1", "Балл 2", "Взвеш. 1", "Взвеш. 2"],
        [
            ["Соответствие стратегии", "0,25", "9", "7", "2,25", "1,75"],
            ["Простота внедрения", "0,15", "7", "4", "1,05", "0,60"],
            ["Независимость от узких специалистов", "0,20", "8", "4", "1,60", "0,80"],
            ["Влияние на бренд", "0,15", "6", "9", "0,90", "1,35"],
            ["Сохранность данных и качество", "0,15", "7", "5", "1,05", "0,75"],
            ["Скорость появления эффекта", "0,10", "9", "5", "0,90", "0,50"],
            ["Сводный балл", "1,00", "—", "—", "7,75", "5,75"],
        ],
        widths_cm=[5.6, 1.8, 2.2, 2.2, 2.4, 2.4],
        size=9,
    )
    add_body(
        doc,
        "Проект 2 выигрывает только по влиянию на бренд: аптечный короб заметнее на рынке, "
        "чем учётная система. По остальным критериям и по сводному баллу лидирует проект 1. "
        "Совпадение денежного и нефинансового рейтинга снижает риск ошибки выбора.",
    )

    add_section_h(doc, "7 Анализ чувствительности")
    add_body(
        doc,
        "Проверка: дополнительная выручка каждого года умножается на 0,85, операционные "
        "расходы и капитальные затраты не меняются. Это падение спроса или цены на "
        "15 процентов без экономии на лицензиях и материале.",
    )
    add_body(
        doc,
        "Проект 1. Потоки: 3 200 000 × 0,85 − 2 150 000 = 570 000; "
        "4 800 000 × 0,85 − 1 550 000 = 2 530 000; "
        "5 600 000 × 0,85 − 1 350 000 = 3 410 000. "
        "570 000 × 0,847458 = 483 051; 2 530 000 × 0,718184 = 1 817 007; "
        "3 410 000 × 0,608631 = 2 075 432. Сумма 4 375 490. "
        "4 375 490 − 580 000 = 3 795 490 рублей.",
    )
    add_body(
        doc,
        "Проект 2. Потоки: 4 100 000 × 0,85 − 3 050 000 = 435 000; "
        "7 000 000 × 0,85 − 4 250 000 = 1 700 000; "
        "8 900 000 × 0,85 − 4 950 000 = 2 615 000. "
        "435 000 × 0,847458 = 368 644; 1 700 000 × 0,718184 = 1 220 913; "
        "2 615 000 × 0,608631 = 1 591 570. Сумма 3 181 127. "
        "3 181 127 − 1 640 000 = 1 541 127 рублей.",
    )
    add_caption_table(doc, "Таблица 5 — NPV при падении выручки на 15 процентов")
    add_table(
        doc,
        ["Показатель", "Проект 1", "Проект 2"],
        [
            ["NPV базовый, ₽", "5 230 611", "3 628 930"],
            ["NPV при выручке −15 %, ₽", "3 795 490", "1 541 127"],
            ["Снижение NPV, ₽", "1 435 121", "2 087 803"],
        ],
        widths_cm=[7.2, 5.6, 5.6],
    )
    add_figure(doc, FIG_SENS, "Рисунок 3 — Чистая приведённая стоимость, млн ₽")
    add_body(
        doc,
        "Оба проекта остаются с положительной чистой приведённой стоимостью. "
        "Проект 2 теряет 2 087 803 рубля против 1 435 121 у проекта 1: выше операционный "
        "рычаг, потому что расходы растут вместе с выпуском и не падают автоматически "
        "при снижении выручки. Запас прочности у CRM больше.",
    )

    add_section_h(doc, "8 Выбор проекта при ограниченном бюджете")
    add_body(
        doc,
        "Лимит 1 640 000 рублей. Проект 1 стоит 580 000, проект 2 стоит 1 640 000, "
        "сумма 2 220 000. Одновременно оба проекта не финансируются. Выбирать нужно "
        "порядок, а не смесь долей.",
    )
    add_body(
        doc,
        "Первым запускается проект 1. Чистая приведённая стоимость выше на "
        "5 230 611 − 3 628 930 = 1 601 681 рубль. Внутренняя норма 279,5 процента "
        "против 104,0. Окупаемость короче. Сводный нефинансовый балл 7,75 против 5,75. "
        "После падения выручки на 15 процентов запас NPV остаётся 3 795 490 против "
        "1 541 127. В бюджете остаётся 1 640 000 − 580 000 = 1 060 000 рублей как "
        "резерв оборотных средств, а не как недофинансированная оснастка пресса.",
    )
    add_body(
        doc,
        "Аптечную линию целесообразно рассматривать вторым этапом: поток года 1 "
        "проекта 1 равен 1 050 000 и вместе с остатком бюджета уже близок к 1 640 000. "
        "К концу года 2 накопленных средств хватает на пресс без отказа от CRM. "
        "Обратный порядок хуже: аптечная линия забирает весь лимит, CRM откладывается, "
        "задержка ответа клиенту из диагностики структуры сохраняется.",
    )

    add_section_h(doc, "9 Резюме для генерального директора")
    add_body(
        doc,
        "Рекомендация: в пределах бюджета 1 640 000 рублей первым реализовать проект "
        "внедрения CRM и автоматизации заявок. Линию коробов для лекарств и биоматериалов "
        "не отклонять, а поставить вторым этапом после появления денежного потока CRM.",
    )
    add_body(
        doc,
        "Аргумент 1. Чистая приведённая стоимость CRM 5 230 611 рублей, аптечной линии — "
        "3 628 930 рублей при ставке 18 процентов и горизонте три года. Разница "
        "1 601 681 рубль в пользу CRM. На рубль вложений CRM возвращает 10,02 приведённых "
        "рубля поступлений, линия — 3,21.",
    )
    add_body(
        doc,
        "Аргумент 2. Простой срок окупаемости CRM 6,6 месяца, дисконтированный 7,8 месяца. "
        "У линии 14,6 и 16,6 месяца. Внутренняя норма 279,5 процента против 104,0. "
        "Оба проекта выше ставки отсечения, но CRM быстрее высвобождает кассу.",
    )
    add_body(
        doc,
        "Аргумент 3. Нефинансовый сводный балл 7,75 против 5,75. CRM снимает задержку "
        "ответа клиенту, не зависит от одного сборщика с допуском и оставляет в бюджете "
        "1 060 000 рублей. При падении выручки на 15 процентов NPV CRM остаётся "
        "3 795 490 рублей.",
    )
    add_body(
        doc,
        "Главные риски CRM: потеря клиентской базы при переносе из таблиц и отказ "
        "менеджеров вести карточки. Меры: полная копия таблиц до переноса, параллельный "
        "учёт две недели, приказ о запрете продаж вне карточки. Главный риск отложенной "
        "аптечной линии — уход окна сертификации и появление готового медкороба у "
        "конкурента. Мера: в первый год CRM параллельно собрать пакет документов на "
        "сертификат, не оплачивая пресс до решения по кассе года 1.",
    )

    add_struct(doc, "ЗАКЛЮЧЕНИЕ")
    add_body(
        doc,
        "При ставке 18 процентов и горизонте три года проект CRM даёт чистую приведённую "
        "стоимость 5 230 611 рублей, внутреннюю норму 279,5 процента, окупаемость менее "
        "восьми месяцев. Проект аптечной линии даёт 3 628 930 рублей, 104,0 процента и "
        "окупаемость около полутора лет. При падении выручки на 15 процентов оба проекта "
        "остаются прибыльными. Бюджет 1 640 000 рублей не покрывает одновременный запуск. "
        "Первым принимается проект CRM; аптечная линия планируется вторым этапом.",
    )


def build(toc_pages: dict) -> Path:
    make_figures()
    shutil.copy(BLANK, OUT)
    doc = Document(str(OUT))
    fill_title(doc)
    setup_body_section(doc)
    build_body(doc, toc_pages)
    doc.save(str(OUT))
    return OUT


def convert():
    src = str(OUT.resolve()).replace("'", "''")
    dst = str(PDF.resolve()).replace("'", "''")
    ps = f"""
$ErrorActionPreference = 'Stop'
$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
foreach ($d in @($word.Documents)) {{ $d.Close([ref]0) }}
$doc = $word.Documents.Open('{src}')
$wdFormatPDF = 17
$doc.SaveAs([ref] '{dst}', [ref]$wdFormatPDF)
$doc.Close([ref]0)
$word.Quit()
[System.Runtime.Interopservices.Marshal]::ReleaseComObject($word) | Out-Null
"""
    subprocess.run(["powershell", "-NoProfile", "-Command", ps], check=True)


def measure() -> dict[str, int]:
    from pypdf import PdfReader

    reader = PdfReader(str(PDF))
    pages: dict[str, int] = {}
    for i, page in enumerate(reader.pages):
        if i < 2:
            continue
        text = page.extract_text() or ""
        printed = i + 1
        for key, needle in SEARCH.items():
            if key not in pages and needle in text:
                pages[key] = printed
    return pages


def main():
    build({k: "…" for k in SEARCH})
    try:
        convert()
        pages = measure()
        print("pass1", pages)
        from pypdf import PdfReader

        print("PDF pages", len(PdfReader(str(PDF)).pages))
        if pages:
            build(pages)
            convert()
            print("pass2", measure())
            print("PDF pages", len(PdfReader(str(PDF)).pages))
    except Exception as exc:
        print("PDF skipped:", exc)
    print(OUT)


if __name__ == "__main__":
    main()
