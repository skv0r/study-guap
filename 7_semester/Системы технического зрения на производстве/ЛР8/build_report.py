from pathlib import Path
import importlib.util
import json
import re
import statistics
import sys
from docx.shared import Cm, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH as Align
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from PIL import Image, ImageDraw, ImageFont

ROOT = Path(__file__).resolve().parent
E = ROOT / "evidence"
spec = importlib.util.spec_from_file_location("guap_layout", ROOT.parent / "ЛР9" / "build_report.py")
layout = importlib.util.module_from_spec(spec)
spec.loader.exec_module(layout)
doc = layout.fresh()
for node in doc.element.body.iter(qn("w:t")):
    if node.text == "ОТЧЕТ О ЛАБОРАТОРНОЙ РАБОТЕ № 9":
        node.text = "ОТЧЕТ О ЛАБОРАТОРНОЙ РАБОТЕ № 8"
    elif node.text == "Машинное чтение кодов и распознавание текста":
        node.text = "Анализ, выбор и подключение аппаратно-вычислительной платформы для системы технического зрения"

titles = ["1 Задание и исходные требования", "2 Выбор вычислительной платформы",
          "3 Проект аппаратного стенда", "4 Виртуальная среда",
          "5 Испытания на учебном видео", "6 Сравнение разрешений",
          "7 Захват с USB-камеры", "8 Проверка требований и комплект результатов",
          "ЗАКЛЮЧЕНИЕ", "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ"]
pages = json.loads((ROOT / "toc-pages.json").read_text(encoding="utf-8-sig")) if (ROOT / "toc-pages.json").exists() else {}
def p(text, keep=False):
    paragraph = layout.paragraph(doc, text)
    if keep:
        paragraph.paragraph_format.keep_with_next = True
    return paragraph
def h(i):
    return layout.heading(doc, titles[i], centered=i >= 8, page=True)
def tab(n, title, columns, rows, widths):
    t = layout.table(doc, f"Таблица {n} — {title}", columns, rows, widths)
    doc.paragraphs[-1].paragraph_format.space_after = Pt(6)
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        border = OxmlElement("w:" + edge)
        border.set(qn("w:val"), "single")
        border.set(qn("w:sz"), "4")
        border.set(qn("w:color"), "707070")
        borders.append(border)
    t._tbl.tblPr.append(borders)
    for idx, width in enumerate(widths):
        t.columns[idx].width = Cm(width / 567)
    header = OxmlElement("w:tblHeader")
    t.rows[0]._tr.get_or_add_trPr().append(header)
    for row in t.rows:
        row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
    return t
def fig(path, title, width=15.8):
    layout.picture(doc, path, title, width)
    doc.paragraphs[-2].paragraph_format.keep_with_next = True
def num(value, digits=2):
    return f"{value:.{digits}f}".replace(".", ",")
def run(name):
    data = json.loads((E / "runs" / name / "summary.json").read_text(encoding="utf-8"))
    if not data["completed"]:
        raise ValueError(f"{name}: experiment incomplete")
    return data
def range_text(values):
    return f"{num(min(values))}–{num(max(values))}"

def scheme(path, labels):
    im = Image.new("RGB", (1480, 325), "white")
    d = ImageDraw.Draw(im)
    font = ImageFont.truetype("C:/Windows/Fonts/times.ttf", 31)
    strong = ImageFont.truetype("C:/Windows/Fonts/timesbd.ttf", 33)
    for j,(top, bottom) in enumerate(labels):
        x = 20 + j * 492
        d.rounded_rectangle((x,68,x+455,266), radius=17, outline="#1c3550", width=4, fill="#f3f6fa")
        d.text((x+227,110), top, font=strong, anchor="mm", fill="#16293b")
        d.multiline_text((x+227,189),bottom, font=font, anchor="mm", align="center", fill="#16293b", spacing=8)
        if j < 2:
            d.line((x+455,166,x+489,166),fill="#1c3550",width=4)
            d.polygon([(x+489,166),(x+475,157),(x+475,175)],fill="#1c3550")
    im.save(path)

def stand_diagram(path, boxes, connections):
    im = Image.new("RGB", (1480, 390), "white")
    d = ImageDraw.Draw(im)
    font = ImageFont.truetype("C:/Windows/Fonts/times.ttf", 28)
    name = ImageFont.truetype("C:/Windows/Fonts/timesbd.ttf", 30)
    for (x,y,w,h), lines in boxes:
        d.rounded_rectangle((x,y,x+w,y+h), radius=13, outline="#1c3550", width=3, fill="#f3f6fa")
        for i,line in enumerate(lines):
            d.text((x+w/2,y+27+34*i),line,anchor="mm",font=name if i==0 else font,fill="#16293b")
    for points, color in connections:
        d.line(points, fill=color, width=4)
        (x0,y0),(x,y)=points[-2:]
        dx=(x>x0)-(x<x0); dy=(y>y0)-(y<y0)
        d.polygon([(x,y),(x-14*dx+8*dy,y-14*dy+8*dx),(x-14*dx-8*dy,y-14*dy-8*dx)],fill=color)
    im.save(path)

def compare_panel(path):
    im = Image.new("RGB", (1320,565), "white")
    d = ImageDraw.Draw(im)
    font = ImageFont.truetype("C:/Windows/Fonts/timesbd.ttf",32)
    for i, (name, label) in enumerate([("v1_A_r1","640 × 480"),("v1_B_r1","320 × 240")]):
        x = 12 + i * 660
        raw = Image.open(E / "runs" / name / "sample_processed.png").convert("RGB")
        image = raw.resize((640,480),Image.Resampling.NEAREST)
        im.paste(image,(x,55))
        d.text((x+320,28),label,font=font,anchor="mm",fill="black")
    im.save(path)

layout.heading(doc, "СОДЕРЖАНИЕ", centered=True)
for i,t in enumerate(titles):
    layout.add_toc(doc,t,str(pages.get(t, 3+i)))
h(0)
p("Цель работы — выбрать аппаратную платформу для контроля деталей на конвейере и проверить получение и обработку кадров в виртуальной среде. Вариант 1 продолжает ЛР 5–7. Контролируемые классы: зубчатая деталь (gear), шайба (washer) и гайка (nut). Проектируемая система должна определить класс детали и её положение в кадре. Результат с низкой уверенностью передаётся оператору на проверку.")
p("В таблице 1 заданы учебные проектные условия. Исходные размеры линии в задании отсутствуют, поэтому для предварительного расчёта принято поле зрения 160 × 120 мм. При 640 × 480 это 4 пикселя на миллиметр. Признак шириной 3 мм займёт около 12 пикселей. При 320 × 240 для того же поля зрения останется около 6 пикселей.")
tab(1,"Исходные требования",["Параметр","Условие и основание"],[
["Съёмка","Камера над лентой, постоянное освещение, детали на контрастном фоне."],
["Темп и задержка","Учебный сценарий: до 2 деталей/с, подача кадров 30 кадр/с, решение до 100 мс после получения кадра. Подтверждение на физическом стенде."],
["Алгоритм","Проектная модель YOLOv8n из ЛР 6–7. Для замеров ЛР8 используется выданная контрольная обработка OpenCV."],
["Интерфейсы","Камера по CSI или USB, Ethernet для результатов, фиксация камеры, охлаждение и стабильное питание."],
["Виртуальный опыт","Один ролик, 3 × 60 с и 600 с. Для варианта 1 два разрешения, по три запуска fast."]],[2450,6905])

h(1)
p("В таблице 2 сопоставлены три платы по официальной документации [1–5]. Для проекта требуется не менее 4 ГБ ОЗУ, поддерживаемая ARM-среда и интерфейс камеры. Для вычислений рассматривается запуск модели на CPU. Производительность выбранной модели измеряется отдельно на собранном стенде.")
tab(2,"Сравнение одноплатных компьютеров",["Критерий","Pi 4 Model B, 4 ГБ [1]","Pi 5, 4 ГБ [2]","Pi Zero 2 W, 512 МБ [3]"],[
["SoC и CPU","BCM2711, 4 × Cortex-A72, ARM64","BCM2712, 4 × Cortex-A76, ARM64","BCM2710A1 в SiP RP3A0, 4 × Cortex-A53, ARM64"],
["GPU и NPU","VideoCore VI, встроенный NPU не указан","VideoCore VII, встроенный NPU не указан","VideoCore IV, встроенный NPU не указан"],
["Камера и сеть","CSI, USB 3.0, Gigabit Ethernet","2 × MIPI, USB 3.0, Gigabit Ethernet","CSI-2, USB OTG, Wi-Fi"],
["ОС и носитель","Raspberry Pi OS, microSD","Raspberry Pi OS, microSD или SSD через адаптер","Raspberry Pi OS, microSD"],
["Camera Module 3 [4]","CSI, стандартный шлейф, libcamera","CSI, шлейф Standard–Mini, libcamera","CSI, шлейф Standard–Mini, libcamera"],
["Питание","USB-C, 5 В / 3 А","USB-C PD, 5 В / 5 А","micro-USB, 5 В / 2,5 А"],
["Охлаждение и габариты","Радиатор или вентилятор под нагрузкой, 85 × 56 мм","Активный кулер, 85 × 56 мм","Учитывать нагрев корпуса, 65 × 30 мм"]],[1750,2500,2555,2550])
p("Для аппаратного стенда выбрана Raspberry Pi 5 с 4 ГБ. Она удовлетворяет принятому минимуму памяти и поддерживает выбранный модуль камеры. Cortex-A76 даёт основание предпочесть эту модель Pi 4 для последующего эксперимента с YOLOv8n. Gigabit Ethernet подходит для передачи кадров и журналов. Pi 4 остаётся пригодной для прототипа при подтверждении задержки, а 512 МБ у Pi Zero 2 W ниже проектного минимума. Критерий 100 мс подтверждается измерением всей цепочки на выбранной плате.")

h(2)
p("На рисунке 1 показаны связи проектируемого физического стенда, а в таблице 3 приведены его компоненты. Источник питания выбран по паспортному профилю [6]. Камера расположена над лентой и направлена перпендикулярно поверхности. Фактическое поле зрения проверяется линейкой после закрепления камеры.")
p("Начальное расстояние от камеры до ленты — около 165 мм. Оно рассчитано для центрального кадрирования 16:9 до 4:3 при паспортном горизонтальном угле 66°. Кадр 4:3 масштабируется до 640 × 480. При принятой скорости ленты 0,2 м/с и выдержке 1 мс смаз составит около 0,2 мм, то есть 0,8 пикселя. Отдельно проверяется искажение от построчного считывания. Если точка отбраковки находится через 40 мм, деталь дойдёт до неё за 200 мс. Половина этого времени отведена на решение, остальное — на передачу команды и привод.")
stand_diagram(E/"hardware-diagram.png", [
    ((12,145,295,116),("Зона контроля","Лента и LED-осветитель")),
    ((358,145,310,116),("Camera Module 3","CSI: 15 ↔ 22 контакта")),
    ((720,145,332,116),("Raspberry Pi 5","microSD, Active Cooler")),
    ((1111,145,350,116),("ПК оператора","Gigabit Ethernet")),
    ((12,300,295,70),("БП осветителя, 12 В",)),
    ((720,300,332,70),("USB-C PD, 5 В / 5 А",)),
], [([(307,198),(358,198)],"#1c3550"), ([(668,198),(720,198)],"#1c3550"),
    ([(1052,198),(1111,198)],"#1c3550"), ([(158,300),(158,261)],"#9a3828"),
    ([(882,300),(882,261)],"#9a3828")])
fig(E/"hardware-diagram.png","Рисунок 1 — Схема проектируемого аппаратного стенда")
tab(3,"Спецификация аппаратного стенда",["Узел","Выбранный компонент и совместимость"],[
["Вычислитель","Raspberry Pi 5 Model B, 4 ГБ, MIPI CAM/DISP, USB 3.0 и Gigabit Ethernet. Ревизия экземпляра уточняется при закупке [2]."],
["Камера и оптика","Raspberry Pi Camera Module 3 Standard, IMX708, штатный объектив с автофокусом. Кабель Standard–Mini. Проектный режим 640 × 480 при 30 кадр/с, область кадра и фокус подтверждаются при монтаже [4]."],
["ОС и накопитель","Raspberry Pi OS 64-bit, SanDisk Extreme microSDXC 64 ГБ A2 (SDSQXA2-064G-GN6MA). Камерный стек libcamera/Picamera2 [4, 5, 7]."],
["Питание и охлаждение","Raspberry Pi 27 W USB-C Power Supply, профиль 5 В / 5 А. Raspberry Pi Active Cooler на штатном разъёме вентилятора [2, 6]."],
["Периферия и монтаж","Ethernet до ПК оператора, стойка с креплением камеры и фиксацией шлейфа, рассеянный LED-осветитель с отдельным БП 12 В."]],[2200,7155])

h(3)
p("Испытания прошли на ПК с Windows 11 Pro, сборка 26300, AMD Ryzen 5 5600X и 16 ГБ ОЗУ. VirtualBox 7.2.22 запускает гостевую Debian 13 x86-64 с XFCE. ВМ создана локально по уточнению преподавателя. Назначены 2 vCPU, 4096 МБ ОЗУ, динамический VDI 30 ГБ, NAT и USB xHCI. Схема приведена на рисунке 2 [8].")
stand_diagram(E/"virtual-diagram.png", [
    ((10,69,388,101),("Файл common_test.avi","На диске гостя VDI")),
    ((10,234,388,101),("UVC-камера","Windows → xHCI → /dev/video0")),
    ((493,125,440,140),("STZ8-Debian","VirtualBox 7.2.22, Windows 11","video_check.py, OpenCV")),
    ((1027,125,440,140),("Результаты на VDI","runs/: CSV, JSON, PNG","Таблицы и контрольные кадры")),
], [([(398,120),(445,120),(445,165),(493,165)],"#1c3550"),
    ([(398,285),(445,285),(445,220),(493,220)],"#1c3550"),
    ([(933,195),(1027,195)],"#1c3550")])
fig(E/"virtual-diagram.png","Рисунок 2 — Схема фактически использованной виртуальной среды")
p("На рисунке 3 показаны состояние ВМ и параметры процессора и памяти в менеджере VirtualBox. Размер диска подтверждён из Debian командой lsblk: диск sda — 30 ГБ, корневой раздел — 29,9 ГБ.")
with Image.open(E/"vbox-manager-full.jpg") as window:
    window.crop((0,0,window.width,350)).save(E/"vbox-manager.png")
fig(E/"vbox-manager.png","Рисунок 3 — Запущенная STZ8-Debian в менеджере VirtualBox")
p("Рисунок 4 показывает рабочий стол гостя и каталог работы. Установлены Python 3.13.5, OpenCV 4.10.0 и NumPy 2.2.4. Проверка SHA-256 внутри гостя выдала common_test.avi: OK. Версии, исходный образ и хеш ролика приведены в vm_manifest.txt.", keep=True)
fig(E/"vm-desktop.png","Рисунок 4 — Рабочий стол Debian и каталог материалов ЛР8")

h(4)
p("Комплектный common_test.avi — синтетическая сцена, 640 × 480, MJPEG, 600 кадров, 30 кадр/с, 20 с. Программа выполняет прогрев из 30 кадров, затем заново открывает файл. В каждом цикле считывает кадр, при необходимости масштабирует, переводит в серый цвет, сглаживает ядром 5 × 5 и вычисляет среднюю яркость [9]. При достижении конца ролик открывается повторно.")
base = [run(n) for n in ("base_r1","base_r2","base_r3","stability_600")]
def metrics(data):
    return [
        ["Длительность, с", *[num(d["elapsed_s"]) for d in data]],
        ["Успешные кадры", *[d["valid_frames"] for d in data]],
        ["Ошибки чтения / повторы файла", *[f'{d["read_errors"]} / {d["file_restarts"]}' for d in data]],
        ["Эффективный темп, кадр/с", *[num(d["fps_effective"]) for d in data]],
        ["Обработка, медиана / p95, мс", *[num(d["process_median_ms"])+" / "+num(d["process_p95_ms"]) for d in data]],
        ["Цикл, медиана / p95, мс", *[num(d["cycle_median_ms"])+" / "+num(d["cycle_p95_ms"]) for d in data]],
        ["Циклы > 33,33 мс, %", *[num(d["cycles_over_deadline_pct"],3) for d in data]],
        ["CPU процесса, %", *[num(d["process_cpu_percent"]) for d in data]],
        ["Пиковая RSS, КиБ", *[d["process_peak_rss_kib_linux"] for d in data]],
    ]
p("Результаты базового режима приведены в таблице 4. Для всех запусков заданы 640 × 480, один поток OpenCV и программный темп 30 кадр/с. Ожидание темпа входит в полную длительность опыта, а в cycle_ms входят чтение и обработка кадра.")
tab(4,"Базовые прогоны и проверка устойчивости",["Показатель","60 с № 1","60 с № 2","60 с № 3","600 с"],metrics(base),[3180,1500,1500,1500,1675])
obs=(E/"observations.txt").read_text(encoding="utf-8",errors="replace")
idle=[100-float(x) for x in re.findall(r"([0-9.]+) id",obs)][1:]
mem=[float(x) for x in re.findall(r"([0-9.]+) used,",obs)][1:]
p(f"Во время опыта 600 с команда top снимала состояние гостя каждые 15 с. После исключения первого отсчёта суммарная активность vCPU как 100 % минус idle составила {range_text(idle)} %, занятая память гостя — {range_text(mem)} МиБ. Опыт завершён штатно. Показатели CPU и RSS в таблице относятся к одному процессу программы.")
p("Все четыре запуска завершены с completed=true. Общая загрузка гостевой ОС регистрировалась только в опыте 600 с. Превышение опорного интервала само по себе не означает потери кадра.")

h(5)
a=[run(f"v1_A_r{i}") for i in range(1,4)]
b=[run(f"v1_B_r{i}") for i in range(1,4)]
p("Для варианта 1 выполнены два режима по три повтора. Менялось только разрешение обработки. Источник, blur 5 × 5, один поток и опорная частота 30 кадр/с одинаковы. В режиме fast программа читает ролик без искусственной паузы. Замеры приведены в таблице 5.")
tab(5,"Три повтора для каждого разрешения",["Показатель","640 № 1","640 № 2","640 № 3","320 № 1","320 № 2","320 № 3"],
    metrics(a+b),[2425,1155,1155,1155,1155,1155,1155])
af=[d["fps_effective"] for d in a]; bf=[d["fps_effective"] for d in b]
ap=[d["cycle_p95_ms"] for d in a]; bp=[d["cycle_p95_ms"] for d in b]
p(f"Медиана эффективного темпа для 640 × 480 составила {num(statistics.median(af))} кадр/с, диапазон {range_text(af)}. Для 320 × 240 получено {num(statistics.median(bf))} кадр/с, диапазон {range_text(bf)}. Медианы p95 цикла по трём повторам равны {num(statistics.median(ap))} и {num(statistics.median(bp))} мс. Диапазоны p95 — {range_text(ap)} и {range_text(bp)} мс соответственно. Все шесть опытов завершены. Скорости характеризуют обработку файла в данной ВМ.")
p("На рисунке 5 сопоставлен один и тот же первый кадр. Мелкие штрихи шкалы и полосы маркировки после обработки 320 × 240 хуже разделяются. Для сохранения деталей целесообразно начать испытания с 640 × 480.", keep=True)
compare_panel(E/"variant-frames.png")
fig(E/"variant-frames.png","Рисунок 5 — Первый кадр после обработки в двух разрешениях")

h(6)
u=run("usb_r1")
p("Камера Jieli USB Camera передана в гостевую Debian через виртуальный контроллер xHCI. В Linux устройство 4c4a:4a55 зарегистрировалось как /dev/video0 и /dev/video1. Для видеозахвата использован /dev/video0. v4l2-ctl подтвердил режим MJPG 640 × 480 с частотой 25 кадр/с.")
p("Рисунки 6 и 7 — снимки экрана гостя, сделанные средствами VirtualBox при живом захвате. В кадре № 99 время гостя 23:13:44, в кадре № 222 — 23:13:48. На обоих снимках видны имя stz8, результат определения виртуализации oracle, Linux x86_64, устройство /dev/video0, V4L2 и USB ID. За демонстрацию программа получила 748 кадров без ошибок. Этот запуск проведён после измерений.")
fig(E/"usb-live-1.png","Рисунок 6 — Живой кадр USB-камеры в гостевой Linux, первый снимок")
fig(E/"usb-live-2.png","Рисунок 7 — Продолжение захвата в той же виртуальной машине")
p(f"Отдельный минутный опыт выполнен на ПК Г.В. Буренкова. Программа video_check.py завершилась через {num(u['elapsed_s'],3)} с. Получено {u['valid_frames']} кадров 640 × 480, ошибок чтения {u['read_errors']}. Драйвер сообщил 25 кадр/с, темп чтения программой составил {num(u['fps_effective'])} кадр/с. Причина расхождения не установлена. Для проверки частоты камеры нужны временные метки буферов V4L2. В файле usb-live-device.txt сохранена привязка узла к USB-устройству, а в каталоге usb_r1 — построчный журнал минутного опыта.")
p("На рисунке 8 показан сохранённый первый кадр этого минутного опыта и результат обработки того же кадра. Применены перевод в серый цвет и гауссово сглаживание.", keep=True)
fig(E/"usb-saved-guest.png","Рисунок 8 — Кадр минутного опыта и результат обработки на рабочем столе Debian")

h(7)
p("Таблица 6 связывает исходные условия с подтверждёнными результатами лабораторной работы.")
tab(6,"Статусы требований",["Требование","Статус и основание"],[
["Загрузка ВМ, ресурсы, файлы и библиотеки","Проверено в ВМ. Паспорт среды, контрольная сумма и рабочий стол."],
["10 минут обработки и изменение разрешения","Проверено в ВМ. Прогоны completed=true, журналы и контрольные кадры предоставлены."],
["Захват с подключённой камеры","Проверено в ВМ. UVC через USB, минутный журнал и две иллюстрации живого потока."],
["Состав и совместимость аппаратного стенда","Обосновано документацией. Выбраны модели платы, камеры, питания и охлаждения."],
["Поле зрения 160 × 120 мм и признак 3 мм","Не проверено. Есть расчёт масштаба, поле и фокус проверяются после монтажа."],
["Темп 2 детали/с и решение за 100 мс","Не проверено. Требуется измерение на конвейере с YOLOv8n и исполнительным устройством."],
["Подача 30 кадр/с","Проверено в ВМ для учебного ролика. Режим 30 кадр/с у проектной CSI-камеры отдельно проверяется."],
["Три класса и YOLOv8n","Не проверено в ЛР8. Требуются проверка распознавания на ленте и замер задержки модели."],
["Питание и нагрев платы","Не проверено. Требуются замеры на физическом стенде."]],[3200,6155])
p("К отчёту приложены equipment.txt, system.txt, vm_manifest.txt, observations.txt и перечень режимов камеры camera_capabilities.txt. Каталог runs содержит по одному набору результатов на каждый опыт: timings.csv, summary.json и кадры PNG. Основная программа video_check.py использована в выданной редакции. Два режима варианта запускались с разными параметрами ширины и высоты.")

h(8)
p(f"Создана и проверена ВМ Debian с OpenCV и доступом к USB-камере. На общем ролике выполнены три базовых опыта по 60 с и непрерывный опыт {num(base[3]['elapsed_s'],1)} с. Сравнение режимов показало изменение пропускной способности и снижение различимости мелких элементов при обработке 320 × 240. Для начала аппаратных испытаний выбран режим 640 × 480.")
p("Для контроля деталей выбран проектный стенд на Raspberry Pi 5 и Camera Module 3. Результаты подтверждают работу программы и захват через USB в VirtualBox. Задержку YOLOv8n, параметры оптики, температуру и питание следует измерить на физическом стенде.")

h(9)
for i,(title,url) in enumerate([
("Raspberry Pi 4 Model B. Характеристики","https://www.raspberrypi.com/products/raspberry-pi-4-model-b/"),
("Raspberry Pi 5. Характеристики и документация","https://www.raspberrypi.com/products/raspberry-pi-5/"),
("Raspberry Pi. Документация плат Zero","https://www.raspberrypi.com/documentation/computers/zero.html"),
("Raspberry Pi. Документация камер","https://www.raspberrypi.com/documentation/accessories/camera.html"),
("Raspberry Pi OS. Поддерживаемые платы и образы","https://www.raspberrypi.com/software/operating-systems/"),
("Raspberry Pi 27 W USB-C Power Supply","https://www.raspberrypi.com/products/27w-power-supply/"),
("SanDisk Extreme microSDXC UHS-I. Характеристики","https://www.sandisk.com/en-sg/products/memory-cards/microsd-cards/sandisk-extreme-uhs-i-microsd-160-mbps"),
("Oracle VirtualBox 7.2. Руководство пользователя","https://docs.oracle.com/en/virtualization/virtualbox/7.2/user/"),
("OpenCV. Чтение видео и захват кадров","https://docs.opencv.org/4.x/dd/d43/tutorial_py_video_display.html"),
], 1):
    p(f"{i} {title}. — URL: {url} (дата обращения: 07.12.2026).")
doc.save(ROOT / "ЛР8_Отчет_Буренков_СТЗ.docx")

