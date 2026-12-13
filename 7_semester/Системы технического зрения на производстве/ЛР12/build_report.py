# -*- coding: utf-8 -*-
"""LR12 report from the actual PCB comparisons, metrics and image masks."""
import importlib.util
import json
from pathlib import Path
from PIL import Image, ImageDraw
from docx.oxml.ns import qn
ROOT=Path(__file__).resolve().parent
SRC=ROOT/"source"/"LR12_PCB"
R=SRC/"results"
spec=importlib.util.spec_from_file_location("stz10_report",ROOT.parent/"ЛР10"/"build_report.py")
u=importlib.util.module_from_spec(spec); spec.loader.exec_module(u)


def metrics(name): return json.loads((R/name/"metrics.json").read_text(encoding="utf-8"))


def mask_examples():
    base=SRC/"data/tune/00041000/test.jpg"
    results=R/"tune_a1_t0/00041000"
    areas=[("break / input",base,(525,245,605,330)),("missing copper",results/"missing_copper.png",(525,245,605,330)),
           ("bridge / input",base,(440,285,510,410)),("extra copper",results/"extra_copper.png",(440,285,510,410))]
    out=Image.new("RGB",(800,850),"white"); draw=ImageDraw.Draw(out)
    for i,(label,path,box) in enumerate(areas):
        im=Image.open(path).convert("RGB").crop(box).resize((390,390))
        x,y=(i%2)*400,(i//2)*425
        draw.text((x+8,y+7),label,fill="black"); out.paste(im,(x,y+30))
    target=ROOT/"directed_masks.png"; out.save(target); return target


def compare(name):
    a=Image.open(R/"test_a60_t2"/name/"comparison.png").convert("RGB")
    b=Image.open(SRC/"data/test"/name/"test.jpg").convert("RGB")
    out=Image.new("RGB",(1280,665),"white"); d=ImageDraw.Draw(out)
    d.text((10,7),"INPUT",fill="black"); d.text((650,7),"CYAN: reference / ORANGE: detected",fill="black")
    out.paste(b,(0,25)); out.paste(a,(640,25))
    target=ROOT/f"test_{name}.png"; out.save(target); return target


def shift_panel():
    shifted=Image.open(R/"shift/shifted.png").convert("RGB")
    corrected=Image.open(R/"shift/corrected.png").convert("RGB")
    width,height=shifted.size
    out=Image.new("RGB",(width*2,height+30),"white"); draw=ImageDraw.Draw(out)
    draw.text((10,8),"SHIFTED: 24 BOXES",fill="black")
    draw.text((width+10,8),"CORRECTED: 0 BOXES",fill="black")
    out.paste(shifted,(0,30)); out.paste(corrected,(width,30))
    target=ROOT/"shift_comparison.png"; out.save(target); return target


def make():
    doc=u.fmt.fresh()
    repl={"ОТЧЕТ О ЛАБОРАТОРНОЙ РАБОТЕ № 9":"ОТЧЕТ О ЛАБОРАТОРНОЙ РАБОТЕ № 12",
          "Машинное чтение кодов и распознавание текста":"Автоматический контроль качества изготовления печатных плат"}
    found=set()
    for node in doc.element.body.iter(qn("w:t")):
        if node.text in repl: found.add(node.text); node.text=repl[node.text]
    assert found==set(repl)
    u.fmt.heading(doc,"СОДЕРЖАНИЕ",centered=True)
    for title,page in [("ВВЕДЕНИЕ",3),("1 Задание и данные",4),("2 Направленные маски меди",5),("3 Подбор параметров",6),("4 Проверка и анализ ошибок",7),("5 Опыт со смещением",9),("ЗАКЛЮЧЕНИЕ",10)]: u.fmt.add_toc(doc,title,str(page))
    u.fmt.heading(doc,"ВВЕДЕНИЕ",centered=True,page=False).paragraph_format.page_break_before=True
    u.para(doc,"Цель работы — выявлять видимые отклонения проводящего рисунка платы от совмещённого эталона и оценить влияние площади связной области и допуска расхождения границ. Выход алгоритма — рамки отклонений и решение по изображению. Настройки выбираются на наборе tune, затем один раз сравниваются на отдельном test.")
    u.title(doc,"1 Задание и данные")
    u.para(doc,"В архиве находятся пары изображений 640 × 640 пикселей: temp.jpg — эталон, test.jpg — проверяемая плата, labels.txt — рамки с кодом класса. На tune и test по восемь размеченных пар и по две совпадающие контрольные пары. Фрагменты происходят из набора DeepPCB; часть дефектов добавлена авторами набора. Контрольные пары имеют пустую разметку. Исходные группы tune и test различны.")
    u.para(doc,"В паре 00041000 по разметке видны, среди прочего, разрыв дорожки класса 1 (539, 259)—(592, 316) и перемычка класса 2 (454, 300)—(493, 396). Чёрная медь превращается в белые пиксели бинарной маски при пороге 127. Связные области разности отбираются по площади, их рамка расширяется на 8 пикселей и сравнивается с эталонной при IoU > 0,33. Рамки сопоставляются по убыванию IoU без повторного использования.")
    u.para(doc,"Данные и исходный алгоритм получены из материалов преподавателя; исходные изображения DeepPCB: Tang et al., GitHub, ревизия 08e98c4, лицензия указана в DeepPCB_LICENSE.txt архива.")
    u.title(doc,"2 Направленные маски меди")
    u.para(doc,"Абсолютная разность показывает любое изменение, но не его направление. Чтобы отличить избыток меди от её недостатка, для двух бинарных масок вычислены две направленные разности. Фрагмент функции приведён ниже; результаты показаны на рисунке 1.")
    u.fmt.listing(doc,"Листинг 1 — Направленные разности бинарных масок",[
        "def additional_masks(reference, inspected):",
        "    return {",
        "        'extra_copper': cv2.subtract(inspected, reference),",
        "        'missing_copper': cv2.subtract(reference, inspected),",
        "    }",
    ])
    u.fig(doc,mask_examples(),"Рисунок 1 — Разрыв в маске недостатка и перемычка в маске избытка меди",12)
    u.para(doc,"Разрыв удаляет часть проводника и преимущественно появляется в missing_copper; перемычка соединяет ранее раздельные проводники и преимущественно проявляется в extra_copper. На JPEG-паре у перемычки есть также небольшие пиксельные расхождения обратного знака по краям, поэтому направленная маска не равна безошибочной классификации типа дефекта.")
    u.title(doc,"3 Подбор параметров")
    variants=[(1,0,"tune_a1_t0"),(12,1,"tune_a12_t1"),(25,1,"tune_a25_t1"),(25,2,"tune_a25_t2"),(60,2,"tune_a60_t2")]
    u.para(doc,"В таблице 1 сопоставлены пять заданных опытов на tune. При минимальной площади 1 пиксель алгоритм принимает тысячи мелких разностных компонентов за отдельные дефекты. Увеличение площади и допуска снижает число FP, но может скрыть узкие реальные дефекты.")
    u.tab(doc,"Таблица 1 — Настройка на tune",["Площадь","Допуск","TP","FP","FN","P","R","F1"],[
        [str(area),str(tol),str(m['tp']),str(m['fp']),str(m['fn']),u.n(m['precision'],3),u.n(m['recall'],3),u.n(m['f1'],3)] for area,tol,name in variants for m in [metrics(name)]
    ],[1150,1150,950,950,950,1300,1300,1300])
    u.para(doc,"Наибольшее F1 = 0,436 у настройки площадь ≥ 60 пикселей, допуск 2 пикселя (TP 24, FP 24, FN 38). По правилу методички она выбрана для test, хотя полнота на tune только 0,387: настройка снижает ложные рамки ценой пропусков. Выбор делался без просмотра test.")
    u.title(doc,"4 Проверка и анализ ошибок")
    runs=[("Исходный 1;0","test_a1_t0"),("Выбранный 60;2","test_a60_t2")]
    u.tab(doc,"Таблица 2 — Результаты на test",["Вариант","TP","FP","FN","P","R","F1","Ложные тревоги на контроле"],[
        [label,str(m['tp']),str(m['fp']),str(m['fn']),u.n(m['precision'],3),u.n(m['recall'],3),u.n(m['f1'],3),str(m['controls_with_false_alarms'])] for label,name in runs for m in [metrics(name)]
    ],[1850,700,700,700,950,950,950,2450])
    u.para(doc,"На test выбранный вариант дал TP 23, FP 29, FN 40, F1 = 0,400 против F1 = 0,037 исходного варианта. На обеих совпадающих контрольных парах ложных тревог нет; ни одна из восьми дефектных пар не осталась совсем без обнаружений. Это не означает полного обнаружения дефектов внутри пар: FN = 40.")
    u.para(doc,"На рисунке 2 показан test/12100001. Из 7 размеченных отклонений 3 рамки совпали (TP), 4 не найдены (FN), FP = 0. Оранжевые рамки алгоритма пересекаются с голубыми рамками разметки у отдельных разрывов и пустот. Пропущенные небольшие области могли исчезнуть при минимальной площади 60 и допуске 2 пикселя.")
    u.fig(doc,compare("12100001"),"Рисунок 2 — Пример верной локализации и пропусков на test/12100001",15)
    u.para(doc,"На рисунке 3 показан test/12100003: TP 5, FP 22, FN 2. Слева отмечены совпавшие дефекты, справа вдоль длинных дорожек видно много оранжевых рамок без пар в разметке. Вероятная причина ложных срабатываний — локальные расхождения краёв после бинаризации и несоответствие контура JPEG-изображений; две размеченные области остались без рамки с IoU > 0,33. Таким образом, один кадр показывает и FP, и FN.")
    u.fig(doc,compare("12100003"),"Рисунок 3 — Ложные рамки вдоль дорожек и пропуски на test/12100003",15)
    u.title(doc,"5 Опыт со смещением")
    u.para(doc,"На контрольной паре копия эталона смещена на 5 пикселей вправо и 3 вниз. При нулевом допуске по общей внутренней области до обратного совмещения найдено 24 рамки, после — 0. Разностные полосы вдоль проводников возникали из-за геометрического смещения, хотя дефектов на плате не было.")
    u.fig(doc,shift_panel(),"Рисунок 4 — Сдвинутая и совмещённая контрольные пары: 24 и 0 рамок",15)
    u.para(doc,"Результат показывает необходимость геометрической регистрации пары до расчёта разности. Иначе несовпадение кромок дорожек выдаётся за множество локальных дефектов даже на исправной контрольной плате.")
    u.fmt.heading(doc,"ЗАКЛЮЧЕНИЕ",centered=True,page=False).paragraph_format.page_break_before=True
    u.para(doc,"Сравнение с эталоном выявило часть видимых разрывов, перемычек и локальных изменений меди. Подбор площади и допуска уменьшил FP на test с 1900 до 29, но оставил 40 FN; полученное F1 = 0,400 не даёт оснований считать контроль надёжным для реальной отбраковки. Точность совмещения снимков существенна: известный сдвиг создал 24 ложные рамки, коррекция убрала их. По снимку поверхности можно судить о видимых локальных отклонениях рисунка, но не об электрической работоспособности и скрытых дефектах платы.")
    out=ROOT/"ЛР12_Отчет_Буренков_СТЗ.docx"; doc.save(out); print(out)

if __name__=="__main__": make()
