#!/usr/bin/env python3
"""Defense presentation in the style of obrazets_prezentatsii_dlya_zashchity_vkr_2025."""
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

# Widescreen 16:9 — fills modern screens in slideshow
prs = Presentation()
prs.slide_width = Inches(13.333333)
prs.slide_height = Inches(7.5)

# Theme-like colors from sample
BLUE = RGBColor(0x2F, 0x58, 0x97)
ACCENT = RGBColor(0x60, 0x76, 0xB4)
BLACK = RGBColor(0x00, 0x00, 0x00)
DARK = RGBColor(0x1A, 0x1A, 0x1A)
GRAY = RGBColor(0x44, 0x44, 0x44)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
LT = RGBColor(0xE4, 0xE9, 0xEF)

TOTAL = 16
FONT = "Times New Roman"


def run(p, text, size=18, bold=False, color=BLACK, align=None):
    if align is not None:
        p.alignment = align
    r = p.add_run()
    r.text = text
    r.font.name = FONT
    r.font.size = Pt(size)
    r.font.bold = bold
    r.font.color.rgb = color
    return r


def add_page(slide, n):
    tb = slide.shapes.add_textbox(Inches(12.2), Inches(7.05), Inches(0.9), Inches(0.35))
    p = tb.text_frame.paragraphs[0]
    p.alignment = PP_ALIGN.RIGHT
    run(p, str(n), 14, False, GRAY)


def add_title(slide, text, size=28):
    """Top title like sample 'Заголовок и объект'."""
    tb = slide.shapes.add_textbox(Inches(0.45), Inches(0.15), Inches(12.4), Inches(0.95))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    run(p, text, size, True, BLUE)
    # thin accent line under title
    line = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(0.45), Inches(1.05), Inches(2.2), Inches(0.04)
    )
    line.fill.solid()
    line.fill.fore_color.rgb = ACCENT
    line.line.fill.background()
    return tb


def add_body_box(slide, left, top, width, height):
    tb = slide.shapes.add_textbox(left, top, width, height)
    tf = tb.text_frame
    tf.word_wrap = True
    return tf


def para(tf, text, size=16, bold=False, space=6, first=False, bullet=False, color=DARK):
    p = tf.paragraphs[0] if first else tf.add_paragraph()
    p.space_after = Pt(space)
    p.level = 0
    txt = (("• " + text) if bullet else text)
    run(p, txt, size, bold, color)
    return p


def fit_pic(slide, path, left, top, max_w, max_h):
    with Image.open(path) as im:
        w, h = im.size
    aspect = w / float(h)
    box_a = max_w / float(max_h)
    if aspect > box_a:
        width, height = max_w, max_w / aspect
    else:
        height, width = max_h, max_h * aspect
    x = left + (max_w - width) / 2
    y = top + (max_h - height) / 2
    return slide.shapes.add_picture(path, x, y, width=width, height=height)


def caption(slide, left, top, width, text, size=11):
    tb = slide.shapes.add_textbox(left, top, width, Inches(0.35))
    p = tb.text_frame.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    run(p, text, size, False, GRAY)


# ========== 1. Титульный (как в образце) ==========
s = prs.slides.add_slide(prs.slide_layouts[6])
# institution header
tb = s.shapes.add_textbox(Inches(0.4), Inches(0.25), Inches(12.4), Inches(1.15))
tf = tb.text_frame
tf.word_wrap = True
p = tf.paragraphs[0]
p.alignment = PP_ALIGN.CENTER
run(
    p,
    "МИНИСТЕРСТВО НАУКИ И ВЫСШЕГО ОБРАЗОВАНИЯ РОССИЙСКОЙ ФЕДЕРАЦИИ",
    12,
    True,
    BLUE,
)
p = tf.add_paragraph()
p.alignment = PP_ALIGN.CENTER
run(
    p,
    "ФГАОУ ВО «Национальный исследовательский Нижегородский государственный университет им. Н.И. Лобачевского»",
    12,
    False,
    DARK,
)
p = tf.add_paragraph()
p.alignment = PP_ALIGN.CENTER
run(p, "Радиофизический факультет", 12, False, DARK)

tb = s.shapes.add_textbox(Inches(0.5), Inches(1.7), Inches(12.2), Inches(0.4))
p = tb.text_frame.paragraphs[0]
p.alignment = PP_ALIGN.CENTER
run(p, "ВЫПУСКНАЯ КВАЛИФИКАЦИОННАЯ РАБОТА", 18, True, BLUE)

tb = s.shapes.add_textbox(Inches(0.5), Inches(2.25), Inches(12.2), Inches(2.0))
tf = tb.text_frame
tf.word_wrap = True
p = tf.paragraphs[0]
p.alignment = PP_ALIGN.CENTER
run(p, TITLE_FULL, 18, True, BLACK)

tb = s.shapes.add_textbox(Inches(0.7), Inches(4.5), Inches(8.6), Inches(1.8))
tf = tb.text_frame
tf.word_wrap = True
lines = [
    "Специальность 10.05.02 «Информационная безопасность телекоммуникационных систем»",
    "Специализация «Системы подвижной цифровой защищенной связи»",
    "",
    "Автор работы: Орлов Максим Сергеевич, студент 6-го курса",
    "Научный руководитель: д.т.н. Калинин А.В., зав. кафедрой распространения",
    "радиоволн и радиоастрономии",
    "Рецензент: д.ф.–м.н. Дугин Н.А., зав. отделом НИРФИ ННГУ",
]
first = True
for line in lines:
    p = tf.paragraphs[0] if first else tf.add_paragraph()
    first = False
    p.alignment = PP_ALIGN.CENTER
    run(p, line if line else " ", 14, False, DARK)

tb = s.shapes.add_textbox(Inches(0.5), Inches(6.7), Inches(12.2), Inches(0.4))
p = tb.text_frame.paragraphs[0]
p.alignment = PP_ALIGN.CENTER
run(p, "Нижний Новгород, 2027", 16, False, DARK)
add_page(s, 1)

# ========== 2. Актуальность ==========
s = prs.slides.add_slide(prs.slide_layouts[6])
add_title(s, "Актуальность темы исследования", 26)
tf = add_body_box(s, Inches(0.45), Inches(1.25), Inches(12.3), Inches(5.5))
para(
    tf,
    "Актуальность работы обусловлена проводимыми в настоящее время на отечественных наземных пунктах космической связи работами по модернизации действующих и созданию новых крупногабаритных антенн, предназначенных для обеспечения надёжной связи с космическими аппаратами, управления этими аппаратами, радиомониторинга окружающего космического пространства, а также решения некоторых других задач.",
    15,
    True,
    8,
    True,
)
para(
    tf,
    "Общей тенденцией является использование всё более высокочастотных диапазонов, включая Ка диапазон (17–21 ГГц для канала «борт–земля» и 27–31 ГГц для канала «земля–борт»), а в отдельных случаях диапазон около 50 ГГц.",
    15,
    False,
    8,
)
para(
    tf,
    "Необходим периодический контроль КУ, ДН, шумовой температуры на местах установки; в верхней части СВЧ, как правило, требуется дополнительная юстировка зеркальных и облучающих систем.",
    15,
    False,
    8,
)
para(
    tf,
    "Последняя серия модуляционных радиометров ПК7 работала до 17,4 ГГц и устарела. Подобные высокочувствительные приёмники сейчас не выпускаются. Анализаторы спектра и измерители мощности непригодны из-за чувствительности и необходимости выноса ВЧ-блоков на облучатели.",
    15,
    False,
    8,
)
para(
    tf,
    "На кафедре распространения радиоволн и радиоастрономии выполнен ряд хоздоговорных работ в интересах Роскосмоса и МО РФ (в т.ч. 70-м антенна П-2500); ведётся подготовка к новым работам.",
    15,
    False,
    8,
)
add_page(s, 2)

# ========== 3. Цель и задачи ==========
s = prs.slides.add_slide(prs.slide_layouts[6])
add_title(s, "Цель и задачи исследования", 26)
tf = add_body_box(s, Inches(0.4), Inches(1.2), Inches(12.4), Inches(5.7))
para(
    tf,
    "Цель выпускной квалификационной работы — исследование основных характеристик макетов модуляционного и корреляционного радиометров, разрабатываемых на кафедре распространения радиоволн и радиоастрономии ННГУ для измерений по сигналам внеземных источников излучения радиотехнических характеристик крупногабаритных антенн космической связи на пунктах их эксплуатации.",
    14,
    True,
    8,
    True,
)
para(tf, "В работе решались следующие основные задачи:", 14, True, 6)
for t in [
    "Ознакомление с типами и конструкциями антенн, используемыми для наземно-космической связи в СВЧ диапазоне.",
    "Ознакомление с методами антенных измерений, областями применения радиоастрономического и радиоголографического методов, характеристиками антенн, измеряемыми этими методами.",
    "Изучение принципов, схем построения и возможностей использования модуляционных и корреляционных радиометров для антенных измерений.",
    "Исследование в лабораторных условиях характеристик основных узлов макета нового модуляционного радиометра (серийные сменные конвертеры 1–50 ГГц + общая цифровая часть).",
    "Исследование в лабораторных условиях основных характеристик макета двухканального корреляционного радиометра (малобазовый радиоинтерферометр; выносные СВЧ конвертеры с общим гетеродином; ЦОС до 125 МГц).",
]:
    para(tf, t, 13, False, 5, bullet=True)
add_page(s, 3)

# ========== 4. Антенны (фото, как в образце с картинками) ==========
s = prs.slides.add_slide(prs.slide_layouts[6])
add_title(s, "Крупногабаритные антенны космической связи", 24)
ants = [
    ("image1.jpg", "Рис. 1. АДУ-1000"),
    ("image3.jpg", "Рис. 3. РТ-64"),
    ("image5.jpg", "Рис. 5. П-2500"),
    ("image2.jpg", "Рис. 2. П-400"),
    ("image4.jpg", "Рис. 4. DSS-14"),
    ("image6.jpg", "Рис. 6. РТ-70"),
]
for i, (fn, cap) in enumerate(ants):
    col, row = i % 3, i // 3
    left = Inches(0.35 + col * 3.2)
    top = Inches(1.25 + row * 2.85)
    fit_pic(s, os.path.join(ASSETS, fn), left, top, Inches(3.05), Inches(2.25))
    caption(s, left, top + Inches(2.25), Inches(3.05), cap, 11)
add_page(s, 4)

# ========== 5. Постановка / метод ==========
s = prs.slides.add_slide(prs.slide_layouts[6])
add_title(s, "Постановка задачи: радиоастрономический метод", 22)
tf = add_body_box(s, Inches(0.45), Inches(1.25), Inches(12.3), Inches(5.5))
para(
    tf,
    "Для измерения характеристик крупногабаритных антенн применяются радиоастрономические методы, в которых в качестве источников сигналов используются естественные внеземные радиоисточники (звёзды), а также передатчики, установленные на ИСЗ.",
    15,
    True,
    8,
    True,
)
para(
    tf,
    "Методы вышки, ближней зоны и облёта для крупной Ka-антенны на штатной позиции практически неприменимы (база 2D²/λ, сканер размером с апертуру, стоимость и погода).",
    15,
    False,
    8,
)
para(
    tf,
    "Из-за слабости сигналов необходимы высокочувствительные радиометры. Модуляционный радиометр — КУ, ДН, шумовая температура. Для дополнительной юстировки и повышения КУ — радиоголография → двухканальный корреляционный радиометр (комплексная ДН).",
    15,
    False,
    8,
)
para(
    tf,
    "Задача практического значения — разработка и создание высокочувствительных приёмников для измерений характеристик крупногабаритных антенн радиоастрономическими методами в частотных диапазонах до примерно 50 ГГц.",
    15,
    True,
    8,
)
add_page(s, 5)

# ========== 6. Схема модуляционного ==========
s = prs.slides.add_slide(prs.slide_layouts[6])
add_title(s, "Модуляционный радиометр — структурная схема", 22)
fit_pic(s, os.path.join(ASSETS, "fig08.png"), Inches(0.3), Inches(1.2), Inches(6.3), Inches(5.5))
tf = add_body_box(s, Inches(6.7), Inches(1.25), Inches(3.0), Inches(5.4))
para(tf, "Ключевые черты:", 15, True, 6, True)
for t in [
    "Модулятор → МШУ → конвертор → ПЛИС",
    "Вход 17,7–21,2 ГГц",
    "Серийные сменные ВЧ-головки",
    "Свой гетеродин у каждой головки",
    "АЦП до 4 ГГц",
    "Вынос ВЧ-части к облучателю",
    "Задача: ДН, КУ, Tш",
    "ПК7 эту полосу Ka не покрывал",
]:
    para(tf, t, 13, False, 5, bullet=True)
caption(
    s,
    Inches(0.3),
    Inches(6.7),
    Inches(6.3),
    "Рис. 8. Структурная схема макета модуляционного радиометра 17–21 ГГц",
)
add_page(s, 6)

# ========== 7. Схема корреляционного ==========
s = prs.slides.add_slide(prs.slide_layouts[6])
add_title(s, "Корреляционный радиометр — структурная схема", 22)
fit_pic(s, os.path.join(ASSETS, "fig11.png"), Inches(0.3), Inches(1.2), Inches(6.3), Inches(5.5))
tf = add_body_box(s, Inches(6.7), Inches(1.25), Inches(3.0), Inches(5.4))
para(tf, "Ключевые черты:", 15, True, 6, True)
for t in [
    "Два тракта: опора + измерение",
    "Конверторы «Салют», общий Гет.",
    "ПЧ ~75 МГц; АЦП ≈500 МГц",
    "Задержка, I/Q, накопление",
    "Полосы 8 / 12 / 50 / 100 МГц",
    "Малобазовый интерферометр",
    "Задача: радиоголография",
    "Серийных приборов нет",
]:
    para(tf, t, 13, False, 5, bullet=True)
caption(
    s,
    Inches(0.3),
    Inches(6.7),
    Inches(6.3),
    "Рис. 11. Структурная схема макета корреляционного радиометра 17–21 ГГц",
)
add_page(s, 7)

# ========== 8. Сравнение ==========
s = prs.slides.add_slide(prs.slide_layouts[6])
add_title(s, "Сравнение макетов", 26)
# two columns like sample slide 6
box = s.shapes.add_shape(
    MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.35), Inches(1.3), Inches(4.5), Inches(5.5)
)
box.fill.solid()
box.fill.fore_color.rgb = LT
box.line.color.rgb = ACCENT
tf = add_body_box(s, Inches(0.5), Inches(1.45), Inches(4.2), Inches(5.2))
para(tf, "МОДУЛЯЦИОННЫЙ", 16, True, 8, True, color=BLUE)
for t in [
    "Мощность: ДН, КУ, Tш",
    "Сменные конверторы, свой Гет.",
    "АЦП до 4 ГГц",
    "Устойчив к 1/f; хуже идеала ≈×2",
    "ПК7 до 17,4 ГГц; Ka — нет",
]:
    para(tf, t, 14, False, 6, bullet=True)

box = s.shapes.add_shape(
    MSO_SHAPE.ROUNDED_RECTANGLE, Inches(5.15), Inches(1.3), Inches(4.5), Inches(5.5)
)
box.fill.solid()
box.fill.fore_color.rgb = LT
box.line.color.rgb = ACCENT
tf = add_body_box(s, Inches(5.3), Inches(1.45), Inches(4.2), Inches(5.2))
para(tf, "КОРРЕЛЯЦИОННЫЙ", 16, True, 8, True, color=BLUE)
for t in [
    "Комплексная ДН, фаза, поле",
    "«Салют», общий гетеродин",
    "АЦП ≈500 МГц; полосы 8…100 МГц",
    "ΔT_ч ≈ 0,6 K (100 МГц)",
    "Серийно не выпускаются",
]:
    para(tf, t, 14, False, 6, bullet=True)
add_page(s, 8)

# ========== 9. Фото установки корр ==========
s = prs.slides.add_slide(prs.slide_layouts[6])
add_title(s, "Лабораторная установка корреляционного радиометра", 20)
fit_pic(
    s, os.path.join(ASSETS, "image25.jpg"), Inches(0.3), Inches(1.25), Inches(4.6), Inches(5.4)
)
fit_pic(
    s, os.path.join(ASSETS, "image26.jpg"), Inches(5.1), Inches(1.25), Inches(4.6), Inches(5.4)
)
caption(s, Inches(0.3), Inches(6.65), Inches(4.6), "Рис. 25а. Общий вид стенда", 12)
caption(
    s, Inches(5.1), Inches(6.65), Inches(4.6), "Рис. 25б. Аттенюатор Д3-35А и входной тракт", 12
)
add_page(s, 9)

# ========== 10. Результаты мод ==========
s = prs.slides.add_slide(prs.slide_layouts[6])
add_title(s, "Результаты: модуляционный радиометр (ДД и АЧХ)", 20)
fit_pic(s, os.path.join(ASSETS, "fig12.png"), Inches(0.25), Inches(1.2), Inches(4.7), Inches(3.5))
fit_pic(s, os.path.join(ASSETS, "fig13.png"), Inches(5.1), Inches(1.2), Inches(4.7), Inches(3.5))
caption(s, Inches(0.25), Inches(4.7), Inches(4.7), "Рис. 12. Отклонение от линейности", 11)
caption(s, Inches(5.1), Inches(4.7), Inches(4.7), "Рис. 13. АЧХ: fs = 1000 МГц, D = 4", 11)
tf = add_body_box(s, Inches(0.4), Inches(5.15), Inches(12.4), Inches(1.6))
para(
    tf,
    "Линейность ≈ 50 дБ по мощности (0…−50 дБ). Полоса управляется децимацией и fs (1000 и 4000 МГц); центр частоты перестраивается. Широкая полоса — слабые естественные источники; узкая — ствол ИСЗ.",
    14,
    False,
    4,
    True,
)
add_page(s, 10)

# ========== 11. Мод чувствительность ==========
s = prs.slides.add_slide(prs.slide_layouts[6])
add_title(s, "Модуляционный радиометр: чувствительность и конверторы", 18)
tf = add_body_box(s, Inches(0.4), Inches(1.2), Inches(4.5), Inches(5.5))
para(tf, "Идея конструкции:", 15, True, 6, True)
para(
    tf,
    "Серийно выпускаемые сменные конвертеры частотных диапазонов от 1 до 50 ГГц и общая низкочастотная цифровая часть, обрабатывающая сигналы ПЧ в полосе до 2 ГГц.",
    13,
    False,
    8,
)
para(tf, "Управление полосой (ориентир):", 15, True, 6)
for t in [
    "D=4: ~250 МГц (fs=1 ГГц) / >800 МГц (fs=4 ГГц)",
    "D=10: ~100 МГц / ~400 МГц",
    "D=32: ~35 МГц / ~200 МГц",
]:
    para(tf, t, 13, False, 4, bullet=True)
para(tf, "Чувствительность (рис. 50):", 15, True, 6)
para(
    tf,
    "18 ГГц, полоса 100 МГц, τ = 4 с; A = 25 дБ → ΔT ≈ 2,8 K. Для слабых источников чувствительность пока ниже требуемой — макет на доработку.",
    13,
    False,
    4,
)
fit_pic(
    s,
    os.path.join(ASSETS, "fig50_legend.png"),
    Inches(5.0),
    Inches(1.2),
    Inches(4.7),
    Inches(5.5),
)
add_page(s, 11)

# ========== 12. Корр характеристики ==========
s = prs.slides.add_slide(prs.slide_layouts[6])
add_title(s, "Результаты: корреляционный радиометр", 22)
fit_pic(s, os.path.join(ASSETS, "fig30.png"), Inches(0.25), Inches(1.2), Inches(4.7), Inches(3.5))
fit_pic(s, os.path.join(ASSETS, "fig35.png"), Inches(5.1), Inches(1.2), Inches(4.7), Inches(3.5))
caption(s, Inches(0.25), Inches(4.7), Inches(4.7), "Рис. 30. Корреляционная функция, 19 ГГц", 11)
caption(s, Inches(5.1), Inches(4.7), Inches(4.7), "Рис. 35. АЧХ, режим «8 МГц», 19 ГГц", 11)
tf = add_body_box(s, Inches(0.4), Inches(5.15), Inches(12.4), Inches(1.6))
para(
    tf,
    "КФ по гармонике: амплитуда и фаза по задержке — основа радиоголографии. АЧХ в режимах 8 / 12 / 50 / 100 МГц; проверено подавление зеркального канала. ДД по ГСС и ГШ — контроль линейности квадратурного выхода.",
    14,
    False,
    4,
    True,
)
add_page(s, 12)

# ========== 13. Корр чувствительность ==========
s = prs.slides.add_slide(prs.slide_layouts[6])
add_title(s, "Корреляционный радиометр: чувствительность", 22)
fit_pic(s, os.path.join(ASSETS, "fig46.png"), Inches(0.3), Inches(1.2), Inches(6.0), Inches(5.4))
tf = add_body_box(s, Inches(6.5), Inches(1.3), Inches(3.2), Inches(5.3))
para(tf, "Оценка ΔT_ч:", 15, True, 6, True)
for t in [
    "18 ГГц, ГШ ENR = 4,91 дБ",
    "Ступенька «выкл→вкл→выкл»",
    "Полоса 100 МГц, A = 0 дБ",
]:
    para(tf, t, 13, False, 5, bullet=True)
para(tf, "Надёжная оценка:", 15, True, 6)
para(tf, "ΔT_ч ≈ 0,6 K", 18, True, 8, color=BLUE)
para(
    tf,
    "Достаточно для радиоголографии по сильному стволу ГСО. ДД, КФ, АЧХ, ΔT подтверждают работоспособность макета.",
    13,
    False,
    4,
)
caption(
    s,
    Inches(0.3),
    Inches(6.65),
    Inches(6.0),
    "Рис. 46. Чувствительность, 100 МГц, A = 0 дБ",
    11,
)
add_page(s, 13)

# ========== 14. Выводы ==========
s = prs.slides.add_slide(prs.slide_layouts[6])
add_title(s, "ВЫВОДЫ", 28)
tf = add_body_box(s, Inches(0.45), Inches(1.25), Inches(12.3), Inches(5.5))
para(tf, "Модуляционный макет:", 16, True, 6, True, color=BLUE)
for t in [
    "Подтверждена работа со сменным серийным конвертором Ka",
    "Управляемая полоса (децимация + fs до 4 ГГц)",
    "ДД ≈ 50 дБ — достаточно для сечений ДН",
    "Чувствительность требует доработки под слабые источники",
]:
    para(tf, t, 14, False, 4, bullet=True)
para(tf, "Корреляционный макет:", 16, True, 8, color=BLUE)
for t in [
    "Двухканальная схема с общим гетеродином подтверждена",
    "КФ, АЧХ, ДД, чувствительность согласованы с задачей радиоголографии",
    "ΔT_ч ≈ 0,6 K на 100 МГц — для голографии по сильному стволу",
    "Работы на кафедре будут продолжены",
]:
    para(tf, t, 14, False, 4, bullet=True)
add_page(s, 14)

# ========== 15. Заключение ==========
s = prs.slides.add_slide(prs.slide_layouts[6])
add_title(s, "Заключение", 28)
tf = add_body_box(s, Inches(0.45), Inches(1.25), Inches(12.3), Inches(5.5))
para(
    tf,
    "Для крупногабаритных антенн Ka на штатной позиции практически единственный способ аттестации в дальней зоне — радиоастрономический метод.",
    15,
    True,
    10,
    True,
)
para(
    tf,
    "Модуляционный радиометр закрывает энергетические измерения (ДН, КУ, Tш); корреляционный — радиоголографию и юстировку.",
    15,
    False,
    10,
)
para(
    tf,
    "Серийные ПК7 Ka-полосу 17,7–21,2 ГГц не покрывают; корреляционные приборы не выпускаются — макеты кафедры восполняют пробел.",
    15,
    False,
    10,
)
para(
    tf,
    "Лабораторные исследования подтвердили характеристики обоих макетов; модуляционный направлен на модернизацию по чувствительности.",
    15,
    False,
    10,
)
para(
    tf,
    "Дальнейшие работы — доработка модуляционного тракта и применение макетов в хоздоговорных измерениях антенн космической связи.",
    15,
    False,
    10,
)
add_page(s, 15)

# ========== 16. Благодарю (как в образце) ==========
s = prs.slides.add_slide(prs.slide_layouts[6])
tb = s.shapes.add_textbox(Inches(0.5), Inches(2.6), Inches(12.2), Inches(1.5))
p = tb.text_frame.paragraphs[0]
p.alignment = PP_ALIGN.CENTER
run(p, "Благодарю за внимание!", 40, True, BLUE)
tb = s.shapes.add_textbox(Inches(0.5), Inches(4.3), Inches(12.2), Inches(1.0))
tf = tb.text_frame
tf.word_wrap = True
p = tf.paragraphs[0]
p.alignment = PP_ALIGN.CENTER
run(p, "Готов ответить на ваши вопросы", 18, False, DARK)
add_page(s, 16)

prs.save(OUT)
print("saved", OUT, os.path.getsize(OUT), "slides", len(prs.slides))
