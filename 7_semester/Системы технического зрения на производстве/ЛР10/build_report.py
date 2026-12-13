# -*- coding: utf-8 -*-
"""Build the LR10 report from measured CSV files and unretouched overlays."""
from __future__ import annotations

import csv
import importlib.util
from math import hypot
from pathlib import Path
from PIL import Image, ImageDraw

from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn

ROOT = Path(__file__).resolve().parent
DATA = ROOT / "source" / "LR10_2D"
RESULT = DATA / "result"
PREVIOUS = ROOT.parent / "ЛР9" / "build_report.py"
spec = importlib.util.spec_from_file_location("stz9_format", PREVIOUS)
fmt = importlib.util.module_from_spec(spec)
assert spec.loader
spec.loader.exec_module(fmt)


def row(name: str) -> dict[str, float | str]:
    with (RESULT / name / "measurements.csv").open(encoding="utf-8-sig", newline="") as f:
        value = next(csv.DictReader(f, delimiter=";"))
    return {k: (float(v) if v and k not in {"shape", "object_id"} else v) for k, v in value.items()}


def rows(name: str) -> list[dict[str, float | str]]:
    with (RESULT / name / "measurements.csv").open(encoding="utf-8-sig", newline="") as f:
        values = list(csv.DictReader(f, delimiter=";"))
    return [{k: (float(v) if v and k not in {"shape", "object_id"} else v) for k, v in a.items()} for a in values]


def n(v: float, digits=2) -> str:
    return f"{v:.{digits}f}".replace(".", ",")


def para(doc, text):
    return fmt.paragraph(doc, text)


def title(doc, text):
    p = fmt.heading(doc, text, page=False)
    p.paragraph_format.page_break_before = True


def tab(doc, caption, headers, data, widths):
    fmt.table(doc, caption, headers, data, widths)


def fig(doc, path, caption, width=14):
    fmt.picture(doc, path, caption, width=width)
    doc.paragraphs[-2].paragraph_format.keep_with_next = True


def pair_image(name):
    top = Image.open(RESULT/name/"top_measurement.png").convert("RGB")
    side = Image.open(RESULT/name/"side_measurement.png").convert("RGB")
    out = Image.new("RGB", (top.width+side.width, max(top.height,side.height)+36), "white")
    out.paste(top,(0,36)); out.paste(side,(top.width,36))
    draw = ImageDraw.Draw(out)
    draw.text((10,10),"TOP",fill="black"); draw.text((top.width+10,10),"SIDE",fill="black")
    path = RESULT/name/"two_views.png"
    out.save(path)
    return path


def make():
    doc = fmt.fresh()
    replacements = {
        "ОТЧЕТ О ЛАБОРАТОРНОЙ РАБОТЕ № 9": "ОТЧЕТ О ЛАБОРАТОРНОЙ РАБОТЕ № 10",
        "Машинное чтение кодов и распознавание текста": "Бесконтактный контроль размеров продукции и измерение параметров на конвейере",
    }
    found = set()
    for node in doc.element.body.iter(qn("w:t")):
        if node.text in replacements:
            found.add(node.text)
            node.text = replacements[node.text]
    assert found == set(replacements), found

    ball, cyl, cyl135 = rows("balls"), rows("cylinders"), rows("cylinders_135")
    plate = row("plate")
    bench = {k: row(k) for k in ("box_a", "box_b", "cylinder_a", "cylinder_b")}
    refs = {}
    with (DATA / "data/reference/bench_reference.csv").open(encoding="utf-8-sig", newline="") as f:
        refs = {r["sample"]: r for r in csv.DictReader(f, delimiter=";")}

    fmt.heading(doc, "СОДЕРЖАНИЕ", centered=True)
    for label, page in [("ВВЕДЕНИЕ",3),("1 Задание и данные",4),("2 Измерения по одной камере",5),("3 Пластина с отверстиями",7),("4 Измерения по двум камерам",8),("5 Координаты в системе робота и точность",9),("ЗАКЛЮЧЕНИЕ",10)]:
        fmt.add_toc(doc, label, str(page))

    fmt.heading(doc, "ВВЕДЕНИЕ", centered=True, page=False).paragraph_format.page_break_before = True
    para(doc, "Цель работы — по оптическим изображениям определить положение и геометрические параметры изделий на конвейере. Оценка по одной камере даёт двумерный контур; боковой ракурс добавляет высоту. Полученные величины переводятся из пикселей в миллиметры по масштабным меткам и сопоставляются с эталоном.")
    para(doc, "Для шариков и лежащих цилиндрических деталей использованы реальные кадры открытых наборов Tablesort, приложенные преподавателем. Пластина и пары видов коробки и тары являются синтетическими учебными изображениями с известной геометрией. Штатные программы архива сохраняют таблицы результатов и изображения с контурами.")

    title(doc, "1 Задание и данные")
    para(doc, "На реальном кадре требуется найти четыре шарика и четыре цилиндрические детали, определить рамку, центр, площадь, периметр и модельный объём. Для цилиндров дополнительно определяют направление длинной оси и оценивают влияние порога бинаризации. На пластине измеряют два отверстия и расстояние между их центрами. По четырём парам верхнего и бокового видов определяют размеры, объём, центр верхней грани, координаты и угол в системе робота.")
    tab(doc,"Таблица 1 — Исходные группы изображений и калибровка",["Объект","Кадры","Масштаб"],[
        ["Шарики и лежащие цилиндры","Tablesort, 4 объекта каждого вида","0,056 мм/пикс. (приближённо)"],
        ["Пластина с отверстиями","Верхний вид и масштабный кадр","80 мм / 320 пикс. = 0,25 мм/пикс."],
        ["Коробка a/b","Верхний и боковой виды","верх: 80/300; 80/270; бок: 60/240; 60/250"],
        ["Тара a/b","Верхний и боковой виды","верх: 80/360; 80/350; бок: 60/240; 60/260"],
    ],[2450,3000,3800])
    para(doc, "Открытые кадры: T. Hornberger и соавт., Images of Balls Transported on a Conveyor Belt (DOI 10.5281/zenodo.5095500) и Images of Cylinders Transported on a Conveyor Belt (DOI 10.5281/zenodo.5141471), лицензия CC BY 4.0. Масштаб из описания серии Tablesort приближённый, поэтому миллиметровые величины также приближённые. Для синтетических кадров масштабы вычислены по центрам синих крестов. Верхнюю и боковую камеры калибруют отдельно.")

    title(doc, "2 Измерения по одной камере")
    para(doc, "Сначала выделена маска изделия по яркости, затем найден контур. Прямоугольная рамка даёт положение; повёрнутый прямоугольник — длину, диаметр и направление вытянутой детали. При пороге 120 результаты для всех восьми объектов приведены в таблице 2. Площадь и периметр относятся к проекции, объём вычислен по модели сферы или цилиндра.")
    tab(doc,"Таблица 2 — Результаты для открытых кадров при пороге 120",["Объект","Центр (u; v), пикс.","Размеры, мм","A, мм²","P, мм","Угол, °","V, мм³"],[
        *[[f"Шар {i+1}",f"{n(x['uc_px'],1)}; {n(x['vc_px'],1)}",f"D={n(x['diameter_mm'])}",n(x['area_mm2']),n(x['perimeter_mm']),"—",n(x['volume_mm3'])] for i,x in enumerate(ball)],
        *[[f"Цил. {i+1}",f"{n(x['uc_px'],1)}; {n(x['vc_px'],1)}",f"L={n(x['length_mm'])}; D={n(x['diameter_mm'])}",n(x['area_mm2']),n(x['perimeter_mm']),n(x['angle_deg']),n(x['volume_mm3'])] for i,x in enumerate(cyl)],
    ],[900,1700,2000,1100,1100,1000,1200])
    para(doc, f"Для шарика 1 рамка ({n(ball[0]['u1_px'],0)}; {n(ball[0]['v1_px'],0)})—({n(ball[0]['u2_px'],0)}; {n(ball[0]['v2_px'],0)}). Ручная проверка центра: u = (1414 + 1485)/2 = 1449,5; v = (328 + 401)/2 = 364,5 пикс. Для цилиндра 1 рамка (474; 107)—(557; 238); центр: u = (474 + 557)/2 = 515,5; v = (107 + 238)/2 = 172,5 пикс. Угол его оси +66,80°: длинная сторона идёт вправо и вниз в координатах кадра.")
    fig(doc, RESULT/"balls/balls_1.png", "Рисунок 1 — Шарик 1: контур, рамка и центр", 7)
    fig(doc, RESULT/"cylinders/cylinders_1.png", "Рисунок 2 — Цилиндрическая деталь 1: контур, ось и центр", 7)
    para(doc, "Для цилиндров повторено выделение при пороге 135. Таблица 3 показывает, насколько выбор порога меняет площадь, периметр и расчётный объём; это изменение границы маски, а не физического размера детали.")
    tab(doc,"Таблица 3 — Сравнение порогов 120 и 135 для цилиндров",["№","A120 → A135, мм²","P120 → P135, мм","V120 → V135, мм³"],[
        [str(i+1),f"{n(a['area_mm2'])} → {n(b['area_mm2'])}",f"{n(a['perimeter_mm'])} → {n(b['perimeter_mm'])}",f"{n(a['volume_mm3'])} → {n(b['volume_mm3'])}"] for i,(a,b) in enumerate(zip(cyl,cyl135))
    ],[900,2800,2800,2800])

    title(doc, "3 Пластина с отверстиями")
    para(doc, "По масштабной паре 80 мм соответствует 320 пикселям, поэтому s = 0,25 мм/пикс. Измерительный повёрнутый прямоугольник описывает внешний контур пластины. Светлые внутренние области дают отдельные маски двух отверстий, диаметры которых рассчитаны как диаметры равновеликих кругов.")
    fig(doc, RESULT/"plate/plate_measurement.png", "Рисунок 3 — Контур пластины и центры отверстий", 13)
    plate_values = [('Длина, мм','length_mm',126),('Ширина, мм','width_mm',62),('Угол, °','angle_deg',18),('Диаметр 1, мм','hole1_d_mm',18),('Диаметр 2, мм','hole2_d_mm',14),('C, мм','center_distance_mm',62)]
    tab(doc,"Таблица 4 — Пластина и сравнение с эталоном",["Параметр","Измерено","Эталон","|Δ|","δ, %"],[
        [label,n(plate[key]),n(reference,0),n(abs(plate[key]-reference)),(n(100*abs(plate[key]-reference)/reference,3) if key != 'angle_deg' else '—')]
        for label,key,reference in plate_values
    ],[2600,1450,1300,1450,1400])
    check = .25*hypot(plate['hole2_u_px']-plate['hole1_u_px'],plate['hole2_v_px']-plate['hole1_v_px'])
    para(doc, f"Ручная проверка: C = 0,25·√[({n(plate['hole2_u_px'])} − {n(plate['hole1_u_px'])})² + ({n(plate['hole2_v_px'])} − {n(plate['hole1_v_px'])})²] = {n(check)} мм. Отклонение от 62 мм равно {n(abs(check-62),3)} мм ({n(abs(check-62)/62*100,3)} %).")

    title(doc, "4 Измерения по двум камерам")
    para(doc, "Для каждого изделия сопоставлены верхний и боковой виды с индексом a или b. Верхний вид даёт L и W коробки либо D тары, боковой — высоту H. Внешний объём рассчитан как LWH/1000 для коробки и πD²H/4000 для цилиндрической тары, в см³. В таблице 5 оба положения каждого изделия сопоставлены с эталоном.")
    tab(doc,"Таблица 5 — Размеры и объём по двум видам",["Изделие","sв / sб, мм/пикс.","Габариты, мм","Vизм / Vэт, см³","|ΔV|, см³"],[
        [k.replace('_',' '),f"{n(x['top_scale_mm_px'],5)} / {n(x['side_scale_mm_px'],5)}",(f"L {n(x['length_mm'])}; W {n(x['width_mm'])}; H {n(x['height_mm'])}" if k.startswith('box') else f"D {n(x['diameter_mm'])}; H {n(x['height_mm'])}"),f"{n(x['volume_cm3'])} / {n(float(refs[k]['volume_cm3']))}",n(abs(x['volume_cm3']-float(refs[k]['volume_cm3'])))] for k,x in bench.items()
    ],[1150,2100,2600,2050,1450])
    para(doc, "На рисунках 4 и 5 показаны границы коробки и тары по двум ракурсам. Для коробки угол длинной стороны верхней проекции составил +22,05° в положении a и −33,02° в положении b. Для вертикальной цилиндрической тары угол вокруг вертикальной оси по круглому силуэту не определяется.")
    fig(doc, pair_image("box_a"), "Рисунок 4 — Коробка a: верхний и боковой виды с измерительными границами", 15)
    fig(doc, pair_image("cylinder_a"), "Рисунок 5 — Цилиндрическая тара a: верхний и боковой виды", 15)

    title(doc, "5 Координаты в системе робота и точность")
    para(doc, "Начало рабочей системы соответствует пикселю (330; 225). Оси X и Y направлены вправо и вверх, Z — от ленты. Для точки в центре верхней грани X = sв(uc − 330), Y = sв(225 − vc), Z = H. Система робота повернута на +90° вокруг Z и перенесена на (500; 150; 20) мм: Xр = 500 − Y, Yр = 150 + X, Zр = 20 + Z.")
    tab(doc,"Таблица 6 — Координаты точки и объём для четырёх комплектов",["Комплект","(uc; vc), пикс.","(X; Y; Z), мм","(Xр; Yр; Zр), мм","Угол кадр / робот, °"],[
        [k.replace('_',' '),f"{n(x['uc_px'],1)}; {n(x['vc_px'],1)}",'; '.join(n(x[a]) for a in ('x_mm','y_mm','z_mm')),'; '.join(n(x[a]) for a in ('xr_mm','yr_mm','zr_mm')),(f"{n(x['angle_deg'])} / {n(x['theta_robot_deg'])}" if k.startswith('box') else '—')] for k,x in bench.items()
    ],[1150,1650,2200,2400,1900])
    a = bench['box_a']
    para(doc, f"Ручной расчёт для коробки a: X = (300 − 330)·(80/300) = −8,00 мм; Y = (225 − 230)·(80/300) = −1,33 мм; Z = 46,00 мм. Далее Xр = 500 − (−1,33) = 501,33 мм, Yр = 150 − 8 = 142,00 мм, Zр = 20 + 46 = 66,00 мм. Угол: θкадр = {n(a['angle_deg'])}°, θраб = −{n(a['angle_deg'])}°, θроб = {n(a['theta_robot_deg'])}°. Знак меняется из-за противоположного направления осей v и Y.")
    tab(doc,"Таблица 7 — Отклонения от эталона",["Комплект","|ΔV|, см³ / δV, %","|ΔXр|, мм","|ΔYр|, мм","|ΔZр|, мм"],[
        [k.replace('_',' '),f"{n(abs(x['volume_cm3']-float(refs[k]['volume_cm3'])))} / {n(100*abs(x['volume_cm3']-float(refs[k]['volume_cm3']))/float(refs[k]['volume_cm3']))}",*[n(abs(x[q]-float(refs[k][q]))) for q in ('xr_mm','yr_mm','zr_mm')]] for k,x in bench.items()
    ],[1300,2600,1650,1650,1650])
    dimension_notes = []
    for k,x in bench.items():
        fields = [('length_mm','L'),('width_mm','W'),('height_mm','H')] if k.startswith('box') else [('diameter_mm','D'),('height_mm','H')]
        comparisons = []
        for field,label in fields:
            reference = float(refs[k][field])
            delta = abs(x[field]-reference)
            comparisons.append(f"{label}: Δ={n(delta,3)} мм, δ={n(100*delta/reference,3)} %")
        dimension_notes.append(f"{k.replace('_',' ')}: " + '; '.join(comparisons))
    para(doc, "Отклонения размеров от эталона (абсолютное и относительное): " + '. '.join(dimension_notes) + ".")
    para(doc, "Для коробки a угол робота 67,95° при эталоне 68,00° (Δ=0,05°); для b −56,98° при эталоне −57,00° (Δ=0,02°). Дискретность контура и масштаб влияют на результат; максимальное отклонение объёма коробки — 4,34 см³ (1,24 %).")

    fmt.heading(doc, "ЗАКЛЮЧЕНИЕ", centered=True, page=False).paragraph_format.page_break_before = True
    para(doc, "По одному верхнему изображению определены положение, площадь проекции, габариты, ориентация вытянутой детали и модельный объём шариков и лежащих цилиндров. Для пластины отдельно измерены два отверстия: расстояние между центрами отличается от эталона 62 мм на 0,043 мм. Боковой ракурс понадобился для измерения высоты коробки и вертикальной тары и, следовательно, внешнего объёма по двум проекциям.")
    para(doc, "Переход из кадра в рабочую систему меняет знак угла, поскольку ось v направлена вниз, а Y — вверх. Поворот системы робота добавляет 90° к рабочему углу. Порог выделения изменяет контур и вычисленные величины, поэтому для сравнения деталей настройка сегментации должна быть одинаковой.")
    out = ROOT / "ЛР10_Отчет_Буренков_СТЗ.docx"
    doc.save(out)
    print(out)


if __name__ == "__main__":
    make()
