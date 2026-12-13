#!/usr/bin/env python3
"""Финансовая модель ПР5: NPV, IRR, окупаемость, чувствительность — формулы Excel."""

from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

OUT = Path(__file__).resolve().parent / "ПР5_Расчет_проекты_Жар-короб.xlsx"


def style_range(ws, rows, cols, font, thin, fill=None, wrap=None):
    for r in range(1, rows + 1):
        for c in range(1, cols + 1):
            cell = ws.cell(r, c)
            cell.font = font if r == 1 else Font(name="Times New Roman", size=11)
            if r == 1:
                cell.font = Font(name="Times New Roman", bold=True, size=11)
                if fill:
                    cell.fill = fill
            cell.border = thin
            if wrap:
                cell.alignment = wrap


def main():
    wb = Workbook()
    thin = Border(
        left=Side(style="thin"),
        right=Side(style="thin"),
        top=Side(style="thin"),
        bottom=Side(style="thin"),
    )
    fill_h = PatternFill("solid", fgColor="D9D9D9")
    wrap = Alignment(wrap_text=True, vertical="center")
    font_n = Font(name="Times New Roman", size=11)

    wp = wb.active
    wp.title = "Параметры"
    wp.append(["Показатель", "Значение", "Пояснение"])
    rows = [
        ["Ставка дисконтирования", 0.18, "18 % годовых"],
        ["Горизонт, лет", 3, "срок жизни проектов"],
        ["Капитальные затраты проекта 1, ₽", 580000, "CRM и рабочие места"],
        ["Капитальные затраты проекта 2, ₽", 1640000, "пресс, оснастка, сертификация"],
        ["Выручка проекта 1, год 1, ₽", 3200000, "снятие задержки ответа по заявкам"],
        ["Выручка проекта 1, год 2, ₽", 4800000, "маркетплейсы и повторные заказы"],
        ["Выручка проекта 1, год 3, ₽", 5600000, "накопленная база в CRM"],
        ["Операционные расходы проекта 1, год 1, ₽", 2150000, "лицензии, обучение, поддержка"],
        ["Операционные расходы проекта 1, год 2, ₽", 1550000, "подписка и сопровождение"],
        ["Операционные расходы проекта 1, год 3, ₽", 1350000, "сопровождение без обучения"],
        ["Выручка проекта 2, год 1, ₽", 4100000, "около 340 коробов × 12 000 ₽"],
        ["Выручка проекта 2, год 2, ₽", 7000000, "разгон аптечных контрактов"],
        ["Выручка проекта 2, год 3, ₽", 8900000, "лаборатории и биоматериалы"],
        ["Операционные расходы проекта 2, год 1, ₽", 3050000, "ППЭ, хладоэлементы, контроль"],
        ["Операционные расходы проекта 2, год 2, ₽", 4250000, "рост выпуска"],
        ["Операционные расходы проекта 2, год 3, ₽", 4950000, "рост выпуска"],
        ["Коэффициент чувствительности выручки", 0.85, "падение выручки на 15 %"],
        ["Лимит бюджета, ₽", 1640000, "не больше капитальных затрат проекта 2"],
    ]
    for row in rows:
        wp.append(row)
    wp["B2"].number_format = "0%"
    wp["B18"].number_format = "0%"
    for col, w in enumerate([46, 16, 48], start=1):
        wp.column_dimensions[get_column_letter(col)].width = w
    for r in range(1, 20):
        for c in range(1, 4):
            cell = wp.cell(r, c)
            cell.font = Font(name="Times New Roman", bold=True, size=11) if r == 1 else font_n
            cell.border = thin
            cell.alignment = wrap
            if r == 1:
                cell.fill = fill_h

    wf = wb.create_sheet("Потоки")
    wf.append(
        [
            "Показатель",
            "Проект 1. CRM",
            "Проект 2. Аптечная линия",
        ]
    )
    labels = [
        "Капитальные затраты (год 0)",
        "Выручка год 1",
        "Выручка год 2",
        "Выручка год 3",
        "Операционные расходы год 1",
        "Операционные расходы год 2",
        "Операционные расходы год 3",
        "Денежный поток год 0",
        "Денежный поток год 1",
        "Денежный поток год 2",
        "Денежный поток год 3",
        "NPV",
        "IRR",
        "Простой срок окупаемости, лет",
        "Дисконтированный срок окупаемости, лет",
        "Индекс прибыльности PI",
    ]
    for lab in labels:
        wf.append([lab])
    wf["B2"] = "=Параметры!B4"
    wf["C2"] = "=Параметры!B5"
    wf["B3"] = "=Параметры!B6"
    wf["B4"] = "=Параметры!B7"
    wf["B5"] = "=Параметры!B8"
    wf["C3"] = "=Параметры!B12"
    wf["C4"] = "=Параметры!B13"
    wf["C5"] = "=Параметры!B14"
    wf["B6"] = "=Параметры!B9"
    wf["B7"] = "=Параметры!B10"
    wf["B8"] = "=Параметры!B11"
    wf["C6"] = "=Параметры!B15"
    wf["C7"] = "=Параметры!B16"
    wf["C8"] = "=Параметры!B17"
    wf["B9"] = "=-B2"
    wf["C9"] = "=-C2"
    wf["B10"] = "=B3-B6"
    wf["B11"] = "=B4-B7"
    wf["B12"] = "=B5-B8"
    wf["C10"] = "=C3-C6"
    wf["C11"] = "=C4-C7"
    wf["C12"] = "=C5-C8"
    wf["B13"] = "=B9+NPV(Параметры!B2,B10:B12)"
    wf["C13"] = "=C9+NPV(Параметры!B2,C10:C12)"
    wf["B14"] = "=IRR(B9:B12)"
    wf["C14"] = "=IRR(C9:C12)"
    # простой PP: если CF1>=I0 то I0/CF1 иначе 1+(I0-CF1)/CF2 или 2+...
    for col in ("B", "C"):
        wf[f"{col}15"] = (
            f'=IF({col}10>={col}2,{col}2/{col}10,'
            f'IF({col}10+{col}11>={col}2,1+({col}2-{col}10)/{col}11,'
            f'2+({col}2-{col}10-{col}11)/{col}12))'
        )
        wf[f"{col}16"] = (
            f'=IF(NPV(Параметры!B2,{col}10)>={col}2,{col}2/NPV(Параметры!B2,{col}10),'
            f'IF(NPV(Параметры!B2,{col}10:{col}11)>={col}2,'
            f'1+({col}2-NPV(Параметры!B2,{col}10))/({col}11/(1+Параметры!B2)^2),'
            f'2+({col}2-NPV(Параметры!B2,{col}10:{col}11))/({col}12/(1+Параметры!B2)^3)))'
        )
        wf[f"{col}17"] = f"=NPV(Параметры!B2,{col}10:{col}12)/{col}2"
    wf["B14"].number_format = "0.0%"
    wf["C14"].number_format = "0.0%"
    for col in ("B", "C"):
        for r in range(2, 14):
            wf.cell(r, ord(col) - 64).number_format = "#,##0"
        wf[f"{col}15"].number_format = "0.000"
        wf[f"{col}16"].number_format = "0.000"
        wf[f"{col}17"].number_format = "0.00"
    for col, w in enumerate([42, 28, 32], start=1):
        wf.column_dimensions[get_column_letter(col)].width = w
    for r in range(1, 18):
        for c in range(1, 4):
            cell = wf.cell(r, c)
            cell.font = Font(name="Times New Roman", bold=True, size=11) if r == 1 else font_n
            cell.border = thin
            cell.alignment = wrap
            if r == 1:
                cell.fill = fill_h

    ws = wb.create_sheet("Чувствительность")
    ws.append(
        [
            "Показатель",
            "Проект 1 при выручке −15 %",
            "Проект 2 при выручке −15 %",
        ]
    )
    for lab in [
        "Выручка год 1",
        "Выручка год 2",
        "Выручка год 3",
        "Операционные расходы год 1",
        "Операционные расходы год 2",
        "Операционные расходы год 3",
        "Денежный поток год 0",
        "Денежный поток год 1",
        "Денежный поток год 2",
        "Денежный поток год 3",
        "NPV",
        "Снижение NPV к базовому",
    ]:
        ws.append([lab])
    ws["B2"] = "=Параметры!B6*Параметры!B18"
    ws["B3"] = "=Параметры!B7*Параметры!B18"
    ws["B4"] = "=Параметры!B8*Параметры!B18"
    ws["C2"] = "=Параметры!B12*Параметры!B18"
    ws["C3"] = "=Параметры!B13*Параметры!B18"
    ws["C4"] = "=Параметры!B14*Параметры!B18"
    ws["B5"] = "=Параметры!B9"
    ws["B6"] = "=Параметры!B10"
    ws["B7"] = "=Параметры!B11"
    ws["C5"] = "=Параметры!B15"
    ws["C6"] = "=Параметры!B16"
    ws["C7"] = "=Параметры!B17"
    ws["B8"] = "=-Параметры!B4"
    ws["C8"] = "=-Параметры!B5"
    ws["B9"] = "=B2-B5"
    ws["B10"] = "=B3-B6"
    ws["B11"] = "=B4-B7"
    ws["C9"] = "=C2-C5"
    ws["C10"] = "=C3-C6"
    ws["C11"] = "=C4-C7"
    ws["B12"] = "=B8+NPV(Параметры!B2,B9:B11)"
    ws["C12"] = "=C8+NPV(Параметры!B2,C9:C11)"
    ws["B13"] = "=Потоки!B13-B12"
    ws["C13"] = "=Потоки!C13-C12"
    for col in ("B", "C"):
        for r in range(2, 14):
            ws.cell(r, ord(col) - 64).number_format = "#,##0"
    for col, w in enumerate([42, 32, 32], start=1):
        ws.column_dimensions[get_column_letter(col)].width = w
    for r in range(1, 14):
        for c in range(1, 4):
            cell = ws.cell(r, c)
            cell.font = Font(name="Times New Roman", bold=True, size=11) if r == 1 else font_n
            cell.border = thin
            cell.alignment = wrap
            if r == 1:
                cell.fill = fill_h

    wn = wb.create_sheet("Нефинансовые")
    wn.append(["Критерий", "Вес", "Балл проекта 1", "Балл проекта 2", "Взвешенный 1", "Взвешенный 2"])
    crit = [
        ("Соответствие стратегии", 0.25, 9, 7),
        ("Простота внедрения", 0.15, 7, 4),
        ("Независимость от узких специалистов", 0.20, 8, 4),
        ("Влияние на бренд", 0.15, 6, 9),
        ("Сохранность данных и качество", 0.15, 7, 5),
        ("Скорость появления эффекта", 0.10, 9, 5),
    ]
    for i, (name, w, b1, b2) in enumerate(crit, start=2):
        wn.cell(i, 1, name)
        wn.cell(i, 2, w)
        wn.cell(i, 3, b1)
        wn.cell(i, 4, b2)
        wn.cell(i, 5, f"=B{i}*C{i}")
        wn.cell(i, 6, f"=B{i}*D{i}")
        wn.cell(i, 2).number_format = "0%"
        wn.cell(i, 5).number_format = "0.00"
        wn.cell(i, 6).number_format = "0.00"
    wn.append(
        [
            "Сводный балл",
            "=SUM(B2:B7)",
            "",
            "",
            "=SUM(E2:E7)",
            "=SUM(F2:F7)",
        ]
    )
    wn["B8"].number_format = "0%"
    wn["E8"].number_format = "0.00"
    wn["F8"].number_format = "0.00"
    for col, w in enumerate([44, 10, 16, 16, 16, 16], start=1):
        wn.column_dimensions[get_column_letter(col)].width = w
    for r in range(1, 9):
        for c in range(1, 7):
            cell = wn.cell(r, c)
            cell.font = Font(name="Times New Roman", bold=True, size=11) if r in (1, 8) else font_n
            cell.border = thin
            cell.alignment = wrap
            if r == 1:
                cell.fill = fill_h

    wb.save(OUT)
    print(OUT)


if __name__ == "__main__":
    main()
