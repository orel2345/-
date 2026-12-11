#!/usr/bin/env python3
"""Build Orlov VKR defense presentation."""
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from PIL import Image
import os

OUT = os.path.join(os.path.dirname(__file__), "orlov_defense.pptx")
ASSETS = "/tmp/pres-assets"

TITLE_FULL = (
    "ИССЛЕДОВАНИЕ ХАРАКТЕРИСТИК МАКЕТОВ КОРРЕЛЯЦИОННОГО И МОДУЛЯЦИОННОГО "
    "РАДИОМЕТРОВ ДЛЯ ИЗМЕРЕНИЙ ПАРАМЕТРОВ КРУПНОГАБАРИТНЫХ ЗЕРКАЛЬНЫХ "
    "АНТЕНН КОСМИЧЕСКОЙ СВЯЗИ"
)

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)

NAVY = RGBColor(0x0B, 0x2A, 0x4A)
TEAL = RGBColor(0x1F, 0x6F, 0x8B)
ACCENT = RGBColor(0xC4, 0x7A, 0x2C)
LIGHT = RGBColor(0xF3, 0xF5, 0xF7)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
DARK = RGBColor(0x14, 0x18, 0x1C)
GRAY = RGBColor(0x3D, 0x47, 0x54)
MUTED = RGBColor(0x6B, 0x73, 0x80)
TOTAL = 15


def set_run(run, size=18, bold=False, color=DARK, font="Calibri"):
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    run.font.name = font


def add_bg(slide, color=LIGHT):
    shape = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.fill.background()
    spTree = slide.shapes._spTree
    sp = shape._element
    spTree.remove(sp)
    spTree.insert(2, sp)


def add_top_bar(slide, title):
    bar = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, Inches(0.88)
    )
    bar.fill.solid()
    bar.fill.fore_color.rgb = NAVY
    bar.line.fill.background()
    strip = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, 0, Inches(0.88), prs.slide_width, Inches(0.07)
    )
    strip.fill.solid()
    strip.fill.fore_color.rgb = ACCENT
    strip.line.fill.background()
    tb = slide.shapes.add_textbox(Inches(0.4), Inches(0.18), Inches(12.5), Inches(0.6))
    r = tb.text_frame.paragraphs[0].add_run()
    r.text = title
    set_run(r, 24, True, WHITE)


def add_footer(slide, num):
    tb = slide.shapes.add_textbox(Inches(11.7), Inches(7.12), Inches(1.4), Inches(0.28))
    p = tb.text_frame.paragraphs[0]
    p.alignment = PP_ALIGN.RIGHT
    r = p.add_run()
    r.text = f"{num} / {TOTAL}"
    set_run(r, 12, False, MUTED)
    tb2 = slide.shapes.add_textbox(Inches(0.4), Inches(7.12), Inches(9), Inches(0.28))
    r2 = tb2.text_frame.paragraphs[0].add_run()
    r2.text = "ВКР · Орлов М.С. · ННГУ · Радиофизический факультет"
    set_run(r2, 11, False, MUTED)


def add_card(slide, left, top, width, height, fill=WHITE):
    sh = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height
    )
    sh.fill.solid()
    sh.fill.fore_color.rgb = fill
    sh.line.color.rgb = RGBColor(0xC9, 0xD1, 0xD9)
    sh.line.width = Pt(1)
    return sh


def add_caption(slide, left, top, width, text, size=12):
    tb = slide.shapes.add_textbox(left, top, width, Inches(0.38))
    p = tb.text_frame.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = text
    set_run(r, size, False, GRAY)


def bullets(tf, lines, size=14, space=6):
    first = True
    for t in lines:
        if t is None or t == "":
            continue
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        p.space_after = Pt(space)
        r = p.add_run()
        if t.startswith("!"):
            r.text = t[1:]
            set_run(r, size + 1, True, NAVY)
        else:
            r.text = "•  " + t
            set_run(r, size, False, DARK)


def fit_picture(slide, path, left, top, max_w, max_h):
    """Place image scaled to fit box, centered horizontally in box."""
    with Image.open(path) as im:
        w, h = im.size
    max_w_px = max_w  # already Inches
    # compute inches keeping aspect
    aspect = w / h
    box_aspect = max_w / max_h
    if aspect > box_aspect:
        width = max_w
        height = max_w / aspect
    else:
        height = max_h
        width = max_h * aspect
    x = left + (max_w - width) / 2
    y = top + (max_h - height) / 2
    return slide.shapes.add_picture(path, x, y, width=width, height=height)


# ===================== SLIDES =====================

# 1 Title
s = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(s, NAVY)
line = s.shapes.add_shape(
    MSO_SHAPE.RECTANGLE, Inches(0.55), Inches(1.85), Inches(2.0), Inches(0.07)
)
line.fill.solid()
line.fill.fore_color.rgb = ACCENT
line.line.fill.background()
tb = s.shapes.add_textbox(Inches(0.55), Inches(0.7), Inches(12.2), Inches(0.9))
tf = tb.text_frame
tf.word_wrap = True
r = tf.paragraphs[0].add_run()
r.text = "Министерство науки и высшего образования РФ\nННГУ им. Н.И. Лобачевского · Радиофизический факультет"
set_run(r, 13, False, RGBColor(0xB8, 0xC5, 0xD4))
tb = s.shapes.add_textbox(Inches(0.55), Inches(1.55), Inches(12.2), Inches(0.35))
r = tb.text_frame.paragraphs[0].add_run()
r.text = "ВЫПУСКНАЯ КВАЛИФИКАЦИОННАЯ РАБОТА"
set_run(r, 14, True, ACCENT)
tb = s.shapes.add_textbox(Inches(0.55), Inches(2.1), Inches(12.2), Inches(2.4))
tf = tb.text_frame
tf.word_wrap = True
r = tf.paragraphs[0].add_run()
r.text = TITLE_FULL
set_run(r, 24, True, WHITE)
tb = s.shapes.add_textbox(Inches(0.55), Inches(4.8), Inches(12.2), Inches(1.8))
tf = tb.text_frame
tf.word_wrap = True
for i, line_t in enumerate(
    [
        "Специальность 10.05.02 «Информационная безопасность телекоммуникационных систем»",
        "Студент: Орлов М.С.    Научный руководитель: д.т.н. Калинин А.В.",
        "Рецензент: д.ф.–м.н. Дугин Н.А.    Нижний Новгород, 2027",
    ]
):
    p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
    r = p.add_run()
    r.text = line_t
    set_run(r, 15, False, RGBColor(0xC5, 0xD0, 0xDC))
add_footer(s, 1)

# 2 Актуальность — формулировки из диплома
s = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(s)
add_top_bar(s, "Актуальность")
add_card(s, Inches(0.35), Inches(1.15), Inches(12.6), Inches(5.7))
tb = s.shapes.add_textbox(Inches(0.55), Inches(1.3), Inches(12.2), Inches(5.4))
tf = tb.text_frame
tf.word_wrap = True
bullets(
    tf,
    [
        "Актуальность работы обусловлена проводимыми в настоящее время на отечественных наземных пунктах космической связи работами по модернизации действующих и созданию новых крупногабаритных антенн…",
        "Общая тенденция — использование всё более высокочастотных диапазонов, включая Ка (17–21 ГГц «борт–земля», 27–31 ГГц «земля–борт»), а в отдельных случаях ~50 ГГц.",
        "Необходим периодический контроль КУ, ДН, шумовой температуры на местах установки; в верхней части СВЧ, как правило, требуется дополнительная юстировка зеркальных и облучающих систем.",
        "Применяются радиоастрономические методы (естественные внеземные источники, передатчики ИСЗ) → нужны высокочувствительные радиометры (модуляционный; для радиоголографии — корреляционный).",
        "ПК7 — до 17,4 ГГц, ~50 лет, морально и физически устарели. Корреляционные серийно не выпускались. Сейчас подобные приёмники не выпускаются ни отечественной, ни зарубежной промышленностью.",
        "Анализаторы спектра / измерители мощности непригодны: недостаточная чувствительность и необходимость выноса ВЧ-блоков на облучатели.",
        "На кафедре РРВ и РА — хоздоговорные работы в интересах Роскосмоса и МО РФ (в т.ч. 70-м антенна П-2500); идёт подготовка к новым работам.",
    ],
    size=14,
    space=7,
)
add_footer(s, 2)

# 3 Цель и задачи — дословно
s = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(s)
add_top_bar(s, "Цель и задачи")
add_card(s, Inches(0.35), Inches(1.12), Inches(12.6), Inches(1.55))
tb = s.shapes.add_textbox(Inches(0.55), Inches(1.22), Inches(12.2), Inches(1.35))
tf = tb.text_frame
tf.word_wrap = True
p = tf.paragraphs[0]
r = p.add_run()
r.text = "Цель: "
set_run(r, 15, True, ACCENT)
r = p.add_run()
r.text = (
    "исследование основных характеристик макетов модуляционного и корреляционного "
    "радиометров, разрабатываемых на кафедре распространения радиоволн и радиоастрономии "
    "ННГУ для измерений по сигналам внеземных источников излучения радиотехнических "
    "характеристик крупногабаритных антенн космической связи на пунктах их эксплуатации."
)
set_run(r, 14, False, DARK)

add_card(s, Inches(0.35), Inches(2.85), Inches(12.6), Inches(4.0))
tb = s.shapes.add_textbox(Inches(0.55), Inches(2.95), Inches(12.2), Inches(3.8))
tf = tb.text_frame
tf.word_wrap = True
bullets(
    tf,
    [
        "!В работе решались следующие основные задачи:",
        "Ознакомление с типами и конструкциями антенн, используемыми для наземно-космической связи в СВЧ диапазоне.",
        "Ознакомление с методами антенных измерений, областями применения радиоастрономического и радиоголографического методов, характеристиками антенн, измеряемыми этими методами.",
        "Изучение принципов, схем построения и возможностей использования модуляционных и корреляционных радиометров для антенных измерений.",
        "Исследование в лабораторных условиях характеристик основных узлов создаваемого на кафедре макета нового модуляционного радиометра (серийные сменные конвертеры 1–50 ГГц + общая цифровая часть до 2 ГГц по ПЧ).",
        "Исследование в лабораторных условиях основных характеристик макета двухканального корреляционного радиометра (малобазовый радиоинтерферометр; выносные СВЧ конвертеры с общим гетеродином; ЦОС до 125 МГц).",
    ],
    size=13,
    space=5,
)
add_footer(s, 3)

# 4 Антенны ДКС — фото
s = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(s)
add_top_bar(s, "Крупногабаритные антенны космической связи")
ants = [
    ("image1.jpg", "Рис. 1. АДУ-1000, Евпатория"),
    ("image3.jpg", "Рис. 3. РТ-64, Медвежьи Озёра"),
    ("image5.jpg", "Рис. 5. П-2500 (РТ-70), Уссурийск"),
    ("image2.jpg", "Рис. 2. П-400 и АДУ-1000"),
    ("image4.jpg", "Рис. 4. DSS-14, 70 м, NASA"),
    ("image6.jpg", "Рис. 6. Конструкция РТ-70"),
]
for i, (fn, cap) in enumerate(ants):
    col = i % 3
    row = i // 3
    left = Inches(0.35 + col * 4.3)
    top = Inches(1.1 + row * 2.95)
    add_card(s, left, top, Inches(4.1), Inches(2.75))
    fit_picture(
        s,
        os.path.join(ASSETS, fn),
        left + Inches(0.12),
        top + Inches(0.1),
        Inches(3.85),
        Inches(2.15),
    )
    add_caption(s, left, top + Inches(2.3), Inches(4.1), cap, 11)
add_footer(s, 4)

# 5 Метод
s = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(s)
add_top_bar(s, "Постановка: радиоастрономический метод")
cards = [
    ("Вышка", "Дальняя зона недостижима\nR ~ 10…10² км для крупной\nантенны Ka"),
    ("Ближняя зона", "Сканер размером с апертуру;\nна штатной позиции\nне применим"),
    ("Облёт", "Дорого, погода,\nсложная траектория"),
    ("Радиоастрономия", "Источник «на ∞»;\nработа на штатной позиции;\nнужен радиометр"),
]
for i, (title, body) in enumerate(cards):
    x = Inches(0.35 + i * 3.25)
    add_card(s, x, Inches(1.2), Inches(3.1), Inches(2.5))
    tb = s.shapes.add_textbox(x + Inches(0.15), Inches(1.35), Inches(2.8), Inches(2.2))
    tf = tb.text_frame
    tf.word_wrap = True
    r = tf.paragraphs[0].add_run()
    r.text = title
    set_run(r, 16, True, TEAL if i < 3 else ACCENT)
    for line in body.split("\n"):
        p = tf.add_paragraph()
        p.space_before = Pt(4)
        r = p.add_run()
        r.text = line
        set_run(r, 13, False, DARK)
add_card(s, Inches(0.35), Inches(3.95), Inches(12.6), Inches(2.75))
tb = s.shapes.add_textbox(Inches(0.55), Inches(4.1), Inches(12.2), Inches(2.45))
tf = tb.text_frame
tf.word_wrap = True
bullets(
    tf,
    [
        "!Из диплома",
        "Для измерения КУ, ДН, Tш крупногабаритных антенн применяются радиоастрономические методы (звёзды, ИСЗ).",
        "Из-за слабости сигналов нужны радиометры; наиболее распространён модуляционный (КУ, ДН, Tш).",
        "Для дополнительной юстировки и повышения КУ — радиоголография → двухканальный корреляционный радиометр (комплексная ДН).",
        "Задача практического значения — создание высокочувствительных приёмников до ~50 ГГц.",
    ],
    size=14,
    space=5,
)
add_footer(s, 5)

# 6 Mod scheme
s = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(s)
add_top_bar(s, "Модуляционный радиометр — структурная схема")
fit_picture(
    s, os.path.join(ASSETS, "fig08.png"), Inches(0.25), Inches(1.1), Inches(8.2), Inches(5.6)
)
add_card(s, Inches(8.55), Inches(1.15), Inches(4.4), Inches(5.55))
tb = s.shapes.add_textbox(Inches(8.7), Inches(1.3), Inches(4.1), Inches(5.25))
tf = tb.text_frame
tf.word_wrap = True
bullets(
    tf,
    [
        "!Ключевые черты",
        "Модулятор → МШУ → конвертор → ПЛИС",
        "Вход 17,7–21,2 ГГц",
        "Серийные сменные ВЧ-головки",
        "Свой гетеродин у каждой головки",
        "АЦП до 4 ГГц; децимация / фильтр",
        "Вынос ВЧ-части к облучателю",
        "Задача: ДН, КУ, Tш",
        "ПК7 эту полосу Ka не покрывал",
    ],
    size=14,
    space=7,
)
add_caption(
    s,
    Inches(0.25),
    Inches(6.7),
    Inches(8.2),
    "Рис. 8. Структурная схема макета модуляционного радиометра 17–21 ГГц",
)
add_footer(s, 6)

# 7 Corr scheme
s = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(s)
add_top_bar(s, "Корреляционный радиометр — структурная схема")
fit_picture(
    s, os.path.join(ASSETS, "fig11.png"), Inches(0.25), Inches(1.1), Inches(8.2), Inches(5.6)
)
add_card(s, Inches(8.55), Inches(1.15), Inches(4.4), Inches(5.55))
tb = s.shapes.add_textbox(Inches(8.7), Inches(1.3), Inches(4.1), Inches(5.25))
tf = tb.text_frame
tf.word_wrap = True
bullets(
    tf,
    [
        "!Ключевые черты",
        "Два тракта: опора + измерение",
        "Конверторы «Салют», общий Гет.",
        "ПЧ ~75 МГц; АЦП ≈500 МГц",
        "Задержка, I/Q, накопление",
        "Полосы 8 / 12 / 50 / 100 МГц",
        "Малобазовый интерферометр",
        "Задача: радиоголография, фаза",
        "Серийных приборов нет",
    ],
    size=14,
    space=7,
)
add_caption(
    s,
    Inches(0.25),
    Inches(6.7),
    Inches(8.2),
    "Рис. 11. Структурная схема макета корреляционного радиометра 17–21 ГГц",
)
add_footer(s, 7)

# 8 Comparison
s = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(s)
add_top_bar(s, "В чём разница макетов")
rows = [
    ("Что даёт", "Мощность: ДН, КУ, Tш", "Комплексная ДН, фаза, поле в апертуре"),
    ("ВЧ-часть", "Сменные конверторы, свой Гет.", "«Салют», общий гетеродин 2 каналов"),
    ("АЦП / ЦОС", "До 4 ГГц; десятки…сотни МГц", "≈500 МГц; полосы 8…100 МГц"),
    ("Чувствительность", "Устойчив к 1/f; хуже идеала ≈×2", "ΔT_ч ≈ 0,6 K (100 МГц)"),
    ("Промышленность", "ПК7 до 17,4 ГГц; Ka — нет", "Не выпускаются"),
    ("База", "Отдельная платформа", "Отдельная (общей базы нет)"),
]
add_card(s, Inches(0.35), Inches(1.15), Inches(12.6), Inches(0.5), NAVY)
for i, h in enumerate(["Параметр", "Модуляционный", "Корреляционный"]):
    tb = s.shapes.add_textbox(Inches(0.5 + i * 4.15), Inches(1.25), Inches(4.0), Inches(0.35))
    r = tb.text_frame.paragraphs[0].add_run()
    r.text = h
    set_run(r, 15, True, WHITE)
for ri, row in enumerate(rows):
    y = Inches(1.75 + ri * 0.8)
    fill = WHITE if ri % 2 == 0 else RGBColor(0xE7, 0xED, 0xF3)
    add_card(s, Inches(0.35), y, Inches(12.6), Inches(0.72), fill)
    for ci, cell in enumerate(row):
        tb = s.shapes.add_textbox(
            Inches(0.5 + ci * 4.15), y + Inches(0.15), Inches(4.0), Inches(0.5)
        )
        tf = tb.text_frame
        tf.word_wrap = True
        r = tf.paragraphs[0].add_run()
        r.text = cell
        set_run(r, 14, ci == 0, NAVY if ci == 0 else DARK)
add_footer(s, 8)

# 9 Corr setup photos
s = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(s)
add_top_bar(s, "Корреляционный радиометр — лабораторная установка")
add_card(s, Inches(0.3), Inches(1.1), Inches(6.35), Inches(5.7))
fit_picture(
    s,
    os.path.join(ASSETS, "image25.jpg"),
    Inches(0.45),
    Inches(1.25),
    Inches(6.05),
    Inches(4.9),
)
add_caption(s, Inches(0.3), Inches(6.25), Inches(6.35), "Рис. 25а. Общий вид стенда", 13)
add_card(s, Inches(6.8), Inches(1.1), Inches(6.2), Inches(5.7))
fit_picture(
    s,
    os.path.join(ASSETS, "image26.jpg"),
    Inches(6.95),
    Inches(1.25),
    Inches(5.9),
    Inches(4.9),
)
add_caption(
    s,
    Inches(6.8),
    Inches(6.25),
    Inches(6.2),
    "Рис. 25б. Аттенюатор Д3-35А и входной тракт",
    13,
)
add_footer(s, 9)

# 10 Mod DD + ACH
s = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(s)
add_top_bar(s, "Модуляционный: динамический диапазон и АЧХ")
fit_picture(
    s, os.path.join(ASSETS, "fig12.png"), Inches(0.3), Inches(1.1), Inches(6.2), Inches(3.6)
)
fit_picture(
    s, os.path.join(ASSETS, "fig13.png"), Inches(6.7), Inches(1.1), Inches(6.3), Inches(3.6)
)
add_caption(s, Inches(0.3), Inches(4.7), Inches(6.2), "Рис. 12. Отклонение от линейности (ДД)", 12)
add_caption(s, Inches(6.7), Inches(4.7), Inches(6.3), "Рис. 13. АЧХ: fs = 1000 МГц, D = 4", 12)
add_card(s, Inches(0.35), Inches(5.15), Inches(12.6), Inches(1.7))
tb = s.shapes.add_textbox(Inches(0.55), Inches(5.25), Inches(12.2), Inches(1.5))
tf = tb.text_frame
tf.word_wrap = True
bullets(
    tf,
    [
        "Линейность ≈ 50 дБ по мощности (0…−50 дБ); к −60 дБ линейность теряется.",
        "Полоса управляется децимацией и fs (1000 и 4000 МГц); центр частоты перестраивается.",
        "Широкая полоса — слабые естественные источники; узкая — ствол ИСЗ.",
    ],
    size=14,
    space=4,
)
add_footer(s, 10)

# 11 Mod sens
s = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(s)
add_top_bar(s, "Модуляционный: полосы, чувствительность, серийные конверторы")
add_card(s, Inches(0.35), Inches(1.15), Inches(6.1), Inches(5.6))
tb = s.shapes.add_textbox(Inches(0.55), Inches(1.3), Inches(5.7), Inches(5.3))
tf = tb.text_frame
tf.word_wrap = True
bullets(
    tf,
    [
        "!Управление полосой",
        "D=4: ~250 МГц (fs=1 ГГц) / аналог >800 МГц (fs=4 ГГц)",
        "D=10: ~100 МГц / ~400 МГц",
        "D=32: ~35 МГц / ~200 МГц",
        "!Идея конструкции (из задачи работы)",
        "Серийно выпускаемые сменные конвертеры частотных диапазонов от 1 до 50 ГГц и общая низкочастотная цифровая часть (ПЧ до 2 ГГц).",
        "!Чувствительность (рис. 50)",
        "18 ГГц, полоса 100 МГц, τ = 4 с; A = 25 дБ → ΔT ≈ 2,8 K.",
        "Для слабых источников чувствительность пока ниже требуемой → макет на доработку.",
    ],
    size=13,
    space=5,
)
fit_picture(
    s,
    os.path.join(ASSETS, "fig50_legend.png"),
    Inches(6.7),
    Inches(1.15),
    Inches(6.2),
    Inches(5.4),
)
add_footer(s, 11)

# 12 Corr examples
s = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(s)
add_top_bar(s, "Корреляционный: примеры характеристик")
fit_picture(
    s, os.path.join(ASSETS, "fig30.png"), Inches(0.25), Inches(1.05), Inches(6.35), Inches(3.7)
)
fit_picture(
    s, os.path.join(ASSETS, "fig35.png"), Inches(6.75), Inches(1.05), Inches(6.25), Inches(3.7)
)
add_caption(
    s, Inches(0.25), Inches(4.75), Inches(6.35), "Рис. 30. Корреляционная функция, 19 ГГц", 12
)
add_caption(
    s, Inches(6.75), Inches(4.75), Inches(6.25), "Рис. 35. АЧХ, режим «8 МГц», 19 ГГц", 12
)
add_card(s, Inches(0.35), Inches(5.2), Inches(12.6), Inches(1.65))
tb = s.shapes.add_textbox(Inches(0.55), Inches(5.3), Inches(12.2), Inches(1.45))
tf = tb.text_frame
tf.word_wrap = True
bullets(
    tf,
    [
        "КФ по гармонике: амплитуда и фаза по задержке — основа радиоголографии.",
        "АЧХ в режимах 8 / 12 / 50 / 100 МГц; проверено подавление зеркального канала.",
        "ДД по ГСС и ГШ — контроль линейности квадратурного выхода.",
    ],
    size=14,
    space=4,
)
add_footer(s, 12)

# 13 Corr sensitivity
s = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(s)
add_top_bar(s, "Корреляционный: чувствительность")
fit_picture(
    s, os.path.join(ASSETS, "fig46.png"), Inches(0.3), Inches(1.1), Inches(8.0), Inches(5.5)
)
add_card(s, Inches(8.5), Inches(1.15), Inches(4.45), Inches(5.55))
tb = s.shapes.add_textbox(Inches(8.65), Inches(1.3), Inches(4.15), Inches(5.25))
tf = tb.text_frame
tf.word_wrap = True
bullets(
    tf,
    [
        "!Оценка ΔT_ч",
        "18 ГГц, ГШ ENR = 4,91 дБ",
        "Ступенька «выкл→вкл→выкл»",
        "Полоса 100 МГц, A = 0 дБ",
        "!Надёжная оценка: ΔT_ч ≈ 0,6 K",
        "Достаточно для радиоголографии по сильному стволу ГСО",
        "ДД, КФ, АЧХ, ΔT подтверждают работоспособность макета",
    ],
    size=14,
    space=7,
)
add_caption(
    s,
    Inches(0.3),
    Inches(6.65),
    Inches(8.0),
    "Рис. 46. Чувствительность корреляционного радиометра, 100 МГц, A = 0 дБ",
    12,
)
add_footer(s, 13)

# 14 Results
s = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(s)
add_top_bar(s, "Итоги лабораторных исследований")
add_card(s, Inches(0.35), Inches(1.15), Inches(6.2), Inches(5.6))
tb = s.shapes.add_textbox(Inches(0.55), Inches(1.3), Inches(5.8), Inches(5.3))
tf = tb.text_frame
tf.word_wrap = True
bullets(
    tf,
    [
        "!Модуляционный макет",
        "Подтверждена работа со сменным серийным конвертором Ka",
        "Управляемая полоса (децимация + fs до 4 ГГц)",
        "ДД ≈ 50 дБ — достаточно для сечений ДН",
        "Чувствительность требует доработки под слабые источники",
        "Назначение: энергетические измерения на пункте",
    ],
    size=15,
    space=8,
)
add_card(s, Inches(6.8), Inches(1.15), Inches(6.2), Inches(5.6))
tb = s.shapes.add_textbox(Inches(7.0), Inches(1.3), Inches(5.8), Inches(5.3))
tf = tb.text_frame
tf.word_wrap = True
bullets(
    tf,
    [
        "!Корреляционный макет",
        "Двухканальная схема с общим гетеродином подтверждена",
        "КФ, АЧХ, ДД, чувствительность согласованы с задачей",
        "ΔT_ч ≈ 0,6 K на 100 МГц — для голографии по сильному стволу",
        "Готовность к радиоголографическим измерениям",
        "Работы на кафедре будут продолжены",
    ],
    size=15,
    space=8,
)
add_footer(s, 14)

# 15 Conclusion
s = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(s)
add_top_bar(s, "Заключение")
add_card(s, Inches(0.35), Inches(1.15), Inches(12.6), Inches(5.6))
tb = s.shapes.add_textbox(Inches(0.6), Inches(1.35), Inches(12.1), Inches(5.25))
tf = tb.text_frame
tf.word_wrap = True
bullets(
    tf,
    [
        "!Основные положения",
        "Для крупногабаритных антенн Ka на штатной позиции практически единственный способ аттестации в дальней зоне — радиоастрономический метод.",
        "Модуляционный радиометр — энергетические измерения (ДН, КУ, Tш); корреляционный — радиоголография и юстировка.",
        "Серийные ПК7 Ka-полосу 17,7–21,2 ГГц не покрывают; корреляционные приборы не выпускаются — макеты кафедры восполняют пробел.",
        "Лабораторные исследования подтвердили характеристики обоих макетов; модуляционный направлен на модернизацию по чувствительности.",
        "Дальнейшие работы — доработка модуляционного тракта и применение макетов в хоздоговорных измерениях антенн космической связи.",
    ],
    size=15,
    space=9,
)
add_footer(s, 15)

prs.save(OUT)
print("saved", OUT, os.path.getsize(OUT), "slides", len(prs.slides))
