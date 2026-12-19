"""Задание 7: презентация report/Презентация.pptx (16:9) с заметками докладчика из доклада.

Запуск из корня репозитория:  python tools/build_slides.py
"""
import os

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
FIG = os.path.join(ROOT, 'figures')
NAVY, INK, MUTED = RGBColor(0x1B, 0x26, 0x3B), RGBColor(0x19, 0x19, 0x19), RGBColor(0x5F, 0x66, 0x70)
BLUE, ORANGE, TINT, WHITE = RGBColor(0x25, 0x7D, 0xE0), RGBColor(0xE8, 0x63, 0x1E), RGBColor(0xEE, 0xF3, 0xFA), \
    RGBColor(0xFF, 0xFF, 0xFF)
HEAD, BODY = 'Cambria', 'Calibri'
FOOT = 'Тахиров Б.И., Чахкиев Б.Р. · группа 231-323 · курсовой проект по NLP, 2026'

prs = Presentation()
prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
BLANK = prs.slide_layouts[6]
SW, SH = 13.333, 7.5


def text(slide, x, y, w, h, s, size=16, bold=False, color=INK, font=BODY, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP,
         italic=False):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = 0
    lines = s if isinstance(s, list) else [s]
    for k, line in enumerate(lines):
        p = tf.paragraphs[0] if k == 0 else tf.add_paragraph()
        p.alignment = align
        p.space_after = Pt(8)
        r = p.add_run()
        r.text = line
        r.font.size = Pt(size)
        r.font.bold = bold
        r.font.italic = italic
        r.font.color.rgb = color
        r.font.name = font
    return tb


def box(slide, x, y, w, h, fill=TINT):
    sh = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    sh.adjustments[0] = 0.08
    sh.fill.solid()
    sh.fill.fore_color.rgb = fill
    sh.line.fill.background()
    sh.shadow.inherit = False
    return sh


def stat(slide, x, y, w, value, label, color=BLUE):
    box(slide, x, y, w, 1.55)
    text(slide, x + 0.25, y + 0.12, w - 0.5, 0.85, value, size=40, bold=True, color=color, font=HEAD)
    text(slide, x + 0.25, y + 0.95, w - 0.5, 0.55, label, size=13, color=MUTED)


def content(title, n, notes):
    s = prs.slides.add_slide(BLANK)
    text(s, 0.6, 0.4, 12.1, 0.9, title, size=32, bold=True, color=NAVY, font=HEAD)
    text(s, 0.6, 7.0, 10, 0.3, FOOT, size=10, color=MUTED)
    text(s, 12.2, 7.0, 0.5, 0.3, str(n), size=10, color=MUTED, align=PP_ALIGN.RIGHT)
    s.notes_slide.notes_text_frame.text = notes
    return s


def picture(slide, name, x, y, w=None, h=None):
    kw = {}
    if w:
        kw['width'] = Inches(w)
    if h:
        kw['height'] = Inches(h)
    return slide.shapes.add_picture(os.path.join(FIG, name), Inches(x), Inches(y), **kw)


def dark(title, sub, notes):
    s = prs.slides.add_slide(BLANK)
    bg = s.background.fill
    bg.solid()
    bg.fore_color.rgb = NAVY
    text(s, 0.9, 1.3, 11.5, 2.8, title, size=38, bold=True, color=WHITE, font=HEAD, anchor=MSO_ANCHOR.BOTTOM)
    text(s, 0.9, 4.3, 11.5, 1.6, sub, size=18, color=RGBColor(0xC9, 0xD6, 0xEA))
    s.notes_slide.notes_text_frame.text = notes
    return s


# 1
dark('Когнитивный эксперимент: обучающие кроссворды по «Проектированию веб-сервисов»',
     ['Курсовой проект по дисциплине «Обработка естественного языка и машинный анализ текстов»',
      'Тахиров Б.И., Чахкиев Б.Р. · группа 231-323 · задания 1–4 и 7'],
     'Здравствуйте. Наш курсовой проект выполнен в исследовательском варианте «Когнитивный эксперимент: разработка '
     'обучающего тематического кроссворда». Мы выполняли его на уровень «удовлетворительно», то есть задания 1–4 и 7.')

# 2
s = content('Когнема – знание курса из пяти компонентов', 2,
            'Основное понятие работы – когнема. Это знание учебного курса, записанное как пять компонентов. В '
            'кроссворде формула смысла становится вопросом, а слово-знак – ответом. Цель – картотека из 50 когнем, '
            'независимая разметка вдвоем и пять обучающих кроссвордов.')
parts = [('Слово-знак', 'ответ кроссворда', 'КЛАСТЕРИЗАЦИЯ'),
         ('Формула смысла', 'вопрос кроссворда', 'Объединение нескольких серверов в одну группу, работающую как '
                                                  'единая система'),
         ('Способ', 'как построен вопрос', 'дефиниция'),
         ('Тема курса', 'референтная область', 'Архитектура веб-сервиса'),
         ('Функция', 'насколько знание распространено', 'профессиональное')]
for k, (name, what, ex) in enumerate(parts):
    x = 0.6 + k * 2.47
    box(s, x, 1.65, 2.27, 3.6)
    text(s, x + 0.2, 1.85, 1.95, 0.5, name, size=16, bold=True, color=NAVY, font=HEAD)
    text(s, x + 0.2, 2.4, 1.9, 0.6, what, size=13, color=MUTED, italic=True)
    text(s, x + 0.2, 3.2, 1.9, 1.9, ex, size=14, color=INK)
text(s, 0.6, 5.65, 12.1, 1.0, 'Цель: картотека из 50 когнем → независимая разметка двумя соавторами → пять '
                              'тематических кроссвордов по 10 слов', size=18, color=INK)

# 3
s = content('50 терминов из курса, который мы прошли сами', 3,
            'Мы выбрали дисциплину «Проектирование веб-сервисов» из 6 семестра. Все восемь лабораторных мы делали '
            'сами. Из лекций и заданий выписали 101 кандидата и вместе отобрали 50 терминов по всем десяти темам. '
            'Половина – многозначные слова вроде КЛИЕНТ, СЕРВЕР, КЛЮЧ.')
stat(s, 0.6, 1.6, 3.6, '101 → 50', 'кандидатов → отобранных терминов')
stat(s, 0.6, 3.35, 3.6, '10 тем', '4 лекции и 8 лабораторных работ')
stat(s, 0.6, 5.1, 3.6, '25 из 50', 'многозначные и «непростые» термины', color=ORANGE)
picture(s, '02_cognemes_by_topic.png', 4.75, 1.55, h=5.2)

# 4
s = content('Вопросы пишем сами, функцию определяем без модели', 4,
            'Вопросы мы поделили поровну. 39 формул написаны самостоятельно, 11 взяты из вариантов языковой модели '
            'Claude Opus 5.5 – это отмечено в картотеке. Использовано восемь способов задания смысла. Функцию '
            'определяли сами: 42 профессиональных, по четыре общеизвестных и узкоспециальных.')
stat(s, 0.6, 1.6, 3.6, '39 / 11', 'самостоятельно / с помощью LLM')
stat(s, 0.6, 3.35, 3.6, '8 способов', 'задания смысла (нужно не меньше 5)')
stat(s, 0.6, 5.1, 3.6, '42 из 50', 'когнем профессиональные', color=ORANGE)
picture(s, '02_sense_methods.png', 4.75, 1.55, h=5.2)

# 5
s = content('Разметили независимо – и получили разные картины', 5,
            'Каждый из нас отдельно разметил все 50 когнем по полноте и определенности. У Чахкиева 44 когнемы '
            'полные однозначные, у Тахирова только 23, зато 19 неоднозначных.')
picture(s, '03_kinds_by_annotator.png', 0.6, 1.5, w=7.6)
box(s, 8.7, 1.6, 4.0, 4.9)
text(s, 8.95, 1.8, 3.5, 4.6,
     ['Полнота: полная / неполная', 'Определенность: однозначная / неоднозначная / неизученная',
      'Неизученных когнем нет: курс излагает устоявшиеся понятия',
      'Тахиров чаще видит неоднозначность – 19 когнем против 6'], size=15)

# 6
s = content('Согласие слабое, расхождения систематические', 6,
            'Вид когнемы совпал у 25 когнем из 50. Каппа Коэна 0,131 по виду, 0,239 по полноте, 0,168 по '
            'определенности – слабое согласие. Почти все расхождения – когнемы, которые один считает полными '
            'однозначными, а другой нет. Расхождения не исправляли. Для 21 когнемы записали базовую формулу смысла.')
stat(s, 0.6, 1.6, 3.3, '25 из 50', 'вид когнемы совпал')
stat(s, 0.6, 3.35, 3.3, 'κ = 0,131', 'каппа Коэна по виду', color=ORANGE)
box(s, 0.6, 5.1, 3.3, 1.55)
text(s, 0.85, 5.22, 2.9, 1.4, ['полнота  κ = 0,239', 'определенность  κ = 0,168'], size=15, color=INK)
picture(s, '03_agreement_matrix.png', 4.4, 1.5, h=5.25)

# 7
s = content('Пять тематических кроссвордов собирает программа', 7,
            'Кроссворды распределены по темам. Раскладку строит наша программа: перебирает положения слов, '
            'проверяет пересечения и отсутствие касаний, выбирает самое компактное поле. Отдельная функция '
            'проверяет готовые кроссворды по всем правилам. Из тех же координат верстаются PDF и JSON.')
picture(s, '04_crossword_3.png', 0.6, 1.5, w=7.4)
text(s, 8.4, 1.6, 4.3, 5.2,
     ['1. Клиент, сервер и запрос', '2. Требования и модели процессов', '3. Архитектура и масштабирование',
      '4. Данные и протокол SOAP', '5. GraphQL, gRPC и тестирование',
      'Поля до 14×14 клеток, все правила проверены программно'], size=16)

# 8
s = content('Разгадали 45 слов из 50', 8,
            'Каждый разгадал кроссворды с вопросами другого. Угадано 45 слов из 50. Неудачные вопросы отсылают к '
            'другому понятию или слишком длинные. Две неугаданные когнемы мы оба считали полными и однозначными.')
stat(s, 0.6, 1.6, 3.6, '45 / 50', 'угадано при проверке')
rows = [('ОЧЕРЕДЬ', 'намек на «писателя» ведет к брокеру Kafka'),
        ('АТОМАРНОСТЬ', 'в вопросе слово «целостность» – ответ другого кроссворда'),
        ('КОНТЕЙНЕР', 'длинный вопрос, опора на нотацию C4'),
        ('НОРМАЛИЗАЦИЯ', 'оба разметили как полную однозначную'),
        ('ПРИЕМКА', 'оба разметили как полную однозначную')]
for k, (w, why) in enumerate(rows):
    y = 1.6 + k * 1.0
    box(s, 4.7, y, 8.0, 0.82)
    text(s, 4.95, y + 0.08, 2.6, 0.7, w, size=16, bold=True, color=NAVY, anchor=MSO_ANCHOR.MIDDLE)
    text(s, 7.6, y + 0.08, 5.0, 0.7, why, size=15, color=INK, anchor=MSO_ANCHOR.MIDDLE)

# 9
dark('Итоги',
     ['Картотека из 50 когнем: 39 вопросов написаны самостоятельно, функция определена без модели',
      'Две независимые разметки: вид совпал у 25 когнем, κ = 0,131',
      'Пять кроссвордов, при проверке угадано 45 слов из 50',
      'Картотека готова для сравнения разметки людей и языковых моделей'],
     'В итоге выполнены задания 1–4 и 7. Картотеку можно использовать дальше – для сравнения нашей разметки '
     'с разметкой языковых моделей. Спасибо за внимание.')

out = os.path.join(ROOT, 'report', 'Презентация.pptx')
prs.save(out)
print('сохранено:', out)
