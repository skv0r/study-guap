# -*- coding: utf-8 -*-
"""LR11 report from actual validation/test CSV files and their overlays."""
import csv
import importlib.util
from pathlib import Path
from PIL import Image, ImageDraw
from docx.oxml.ns import qn

ROOT = Path(__file__).resolve().parent
SRC = ROOT / "source" / "LR11_materials"
R = SRC / "results"
spec = importlib.util.spec_from_file_location("stz10_report", ROOT.parent/"ЛР10"/"build_report.py")
u = importlib.util.module_from_spec(spec); spec.loader.exec_module(u)


def csvrows(path):
    with path.open(encoding="utf-8-sig", newline="") as f:
        return list(csv.DictReader(f))


def panel(name, items):
    images = []
    for label, path in items:
        im = Image.open(path).convert("RGB").resize((320,224))
        images.append((label,im))
    out = Image.new("RGB", (640,496),"white")
    d = ImageDraw.Draw(out)
    for i,(label,im) in enumerate(images):
        x,y = (i%2)*320,(i//2)*248
        d.text((x+5,y+4),label,fill="black")
        out.paste(im,(x,y+24))
    target=ROOT/name; out.save(target); return target


def make():
    doc=u.fmt.fresh()
    rep={"ОТЧЕТ О ЛАБОРАТОРНОЙ РАБОТЕ № 9":"ОТЧЕТ О ЛАБОРАТОРНОЙ РАБОТЕ № 11",
         "Машинное чтение кодов и распознавание текста":"Выявление дефектов изделий, локализация и интеллектуальный анализ"}
    found=set()
    for node in doc.element.body.iter(qn("w:t")):
        if node.text in rep: found.add(node.text); node.text=rep[node.text]
    assert found==set(rep)
    u.fmt.heading(doc,"СОДЕРЖАНИЕ",centered=True)
    for title,page in [("ВВЕДЕНИЕ",3),("1 Задание и данные",4),("2 Подбор порога на val",5),("3 Контрольная выборка",7),("4 Локализация, сортировка и ошибки",8),("ЗАКЛЮЧЕНИЕ",10)]: u.fmt.add_toc(doc,title,str(page))
    u.fmt.heading(doc,"ВВЕДЕНИЕ",centered=True,page=False).paragraph_format.page_break_before=True
    u.para(doc,"Цель работы — найти поверхностные дефекты пластины на изображениях, определить размеры и классы найденных областей, а затем принять решение о сортировке. Результат обнаружения и классификации оценивается на раздельных выборках. Применяется опорное изображение исправной детали и маска внутренней зоны контроля.")
    u.title(doc,"1 Задание и данные")
    u.para(doc,"Набор преподавателя содержит 108 синтетических кадров 320 × 224 пикселя: train — 48, val — 24, test — 36. Внутри зоны контроля из текущей яркости вычитают опорную; медиана разности компенсирует общий сдвиг освещения. После сглаживания и порога T оставляют связные области не меньше 12 пикселей. Масштаб равен 0,20 мм/пиксель. Модель случайного леса обучена на сопоставленных областях train при T = 24 и затем не переобучается для каждого проверочного порога.")
    u.para(doc,"Области сравнивают с эталонными масками при IoU ≥ 0,50, каждую область используют максимум в одной паре. TP — сопоставленный дефект, FP — лишняя найденная область, FN — пропущенный эталон. Precision = TP/(TP+FP), Recall = TP/(TP+FN), F1 = 2TP/(2TP+FP+FN). Классы: scratch — царапина, pit — раковина, stain — пятно.")
    u.title(doc,"2 Подбор порога на val")
    runs=[("12, да","val_12"),("24, да","val_24"),("36, да","val_36"),("24, нет","val_raw")]
    data=[(label,csvrows(R/name/"metrics.csv")[0]) for label,name in runs]
    u.para(doc,"Проверены три порога при компенсации яркости и порог 24 без неё. Таблица 1 построена по отдельным прогонам на одних и тех же 24 кадрах. Лучшее F1 среди вариантов с компенсацией — у T = 12: 0,9231 при TP = 18, FP = 3, FN = 0.")
    u.tab(doc,"Таблица 1 — Подбор порога по проверочной выборке",["T, компенсация","TP","FP","FN","P","R","F1","Ложные тревоги на исправных"],[
        [label,*[m[k] for k in ("tp","fp","fn","precision","recall","f1","false_alarm_frames")]] for label,m in data
    ],[1650,700,700,700,1000,1000,1000,2400])
    u.para(doc,"При T = 24 без компенсации FP выросло с 3 до 7, а число исправных кадров с ложной тревогой — с 1 до 2. Для кадра val_011.png со сдвигом яркости компенсация дала один TP без FP; без неё эталонная область пропущена, а найдены две лишние. На рисунке 1 показаны исходное изображение, обе маски и результат с компенсацией.")
    u.fig(doc,panel("val_offset_comparison.png",[("input",SRC/"data/images/val_011.png"),("raw mask",R/"val_raw/mask/val_011.png"),("normalized mask",R/"val_24/mask/val_011.png"),("normalized overlay",R/"val_24/overlay/val_011.png")]),"Рисунок 1 — Кадр со сдвигом яркости: без компенсации и с ней",12)
    u.para(doc,"Кадр val_006.png содержит локальный блик. При T = 24 найдены одна верная область и одна ложная: компенсация общего сдвига не убирает локально яркий участок. На рисунке 2 можно сверить эталонную и выходную маски.")
    u.fig(doc,panel("val_glare.png",[("input",SRC/"data/images/val_006.png"),("reference mask",SRC/"data/masks/val_006.png"),("detected mask",R/"val_24/mask/val_006.png"),("overlay",R/"val_24/overlay/val_006.png")]),"Рисунок 2 — Локальный блик и ложная область",12)
    u.title(doc,"3 Контрольная выборка")
    m=csvrows(R/"test_12/metrics.csv")[0]
    u.para(doc,f"С выбранным T = 12 на независимых 36 кадрах получены TP = {m['tp']}, FP = {m['fp']}, FN = {m['fn']}; Precision = {m['precision']}, Recall = {m['recall']}, F1 = {m['f1']}. Восемь исправных кадров не вызвали ни одной ложной тревоги. Классификация оценивается только среди {m['tp']} сопоставленных областей: она верна для 31, то есть 31/32 = 0,9688. Эти две оценки отвечают на разные вопросы: найдена ли область и правильно ли назван её вид.")
    confusion=csvrows(R/"test_12/confusion.csv")
    u.tab(doc,"Таблица 2 — Матрица ошибок класса на сопоставленных областях",["Эталон / прогноз","scratch","pit","stain"],[[r["reference_class"],r["scratch"],r["pit"],r["stain"]] for r in confusion],[3200,1800,1800,1800])
    u.title(doc,"4 Локализация, сортировка и ошибки")
    defect=[x for x in csvrows(R/"test_12/defects.csv") if x["image"]=="test_008.png"]
    u.para(doc,"Кадр test_008.png содержит две эталонные раковины; обе сопоставлены с найденными областями. Рисунок 3 совмещает исходное изображение, эталон и результат локализации. Маска зоны контроля исключает штатные отверстия и кромки, которые нельзя принимать за дефект.")
    u.fig(doc,panel("test_two_defects.png",[("input",SRC/"data/images/test_008.png"),("reference",SRC/"data/masks/test_008.png"),("detected",R/"test_12/mask/test_008.png"),("overlay",R/"test_12/overlay/test_008.png")]),"Рисунок 3 — Два дефекта test_008: эталон и результат",12)
    u.tab(doc,"Таблица 3 — Области test_008.png",["№","Рамка (u1,v1,u2,v2)","Центр (u;v)","A, мм²","L, мм","IoU","Класс"],[
        [x['id'],', '.join(x[k] for k in ('u1','v1','u2','v2')),f"{x['uc']}; {x['vc']}",x['area_mm2'],x['length_mm'],x['iou'],x['predicted_class']] for x in defect
    ],[550,2400,1900,1100,1000,900,1100])
    u.para(doc,"Для области 1: A = 38·0,20² = 1,52 мм²; L = 9,03·0,20 = 1,81 мм. У области 2 A = 7,44 мм² и L = 3,25 мм. Обе ниже предела 8,0 мм²; царапин длиной от 8,0 мм нет. Решение для кадра — REVIEW: области обнаружены, но оснований для браковки по учебному правилу нет.")
    u.para(doc,"Пример ошибки классификации — test_010.png. На рисунке 4 видны исходный кадр, эталонная и найденная маски.")
    u.fig(doc,panel("test_class_error.png",[("input",SRC/"data/images/test_010.png"),("reference",SRC/"data/masks/test_010.png"),("detected",R/"test_12/mask/test_010.png"),("overlay",R/"test_12/overlay/test_010.png")]),"Рисунок 4 — test_010: верная область, ошибочный класс",12)
    u.para(doc,"В test_010 эталонный класс pit, прогноз stain при IoU = 1,00. Локализация верна, ошибка возникла при определении класса. Площадь 2,68 мм² и длина 2,20 мм; решение REVIEW осталось тем же, поскольку оба значения ниже порогов браковки.")
    u.fmt.heading(doc,"ЗАКЛЮЧЕНИЕ",centered=True,page=False).paragraph_format.page_break_before=True
    u.para(doc,"Компенсация общего сдвига яркости уменьшила число ложных областей на val при T = 24 с 7 до 3; локальный блик при этом сохранился как источник FP. Порог T = 12 выбран только по val и дал на test F1 = 0,9275 при пяти лишних областях и без пропусков. Среди верно сопоставленных областей 31 из 32 классифицирована правильно. Решение о браковке следует перепроверять при блике, смещении детали относительно эталона и около пределов площади и длины.")
    out=ROOT/"ЛР11_Отчет_Буренков_СТЗ.docx"; doc.save(out); print(out)

if __name__=="__main__": make()
