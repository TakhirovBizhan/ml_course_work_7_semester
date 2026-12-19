"""Таблицы для независимой разметки (задание 3): по одной на каждого соавтора, все 50 когнем.

Берёт когнемы из data/02_cognemes.json. Разметчик видит только слово, тему и вопрос —
функцию, способ и происхождение вопроса не показываем, чтобы не подсказывать.

Запуск из корня репозитория:
  python tools/build_annotation_tables.py           -> файлы с суффиксом _NEW (не затирают заполненные)
  python tools/build_annotation_tables.py --force   -> 04_разметка_Тахиров.xlsx и 04_разметка_Чахкиев.xlsx
"""
import json
import os
import sys

from openpyxl import Workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ANNOTATORS = {'Тахиров': 'Тахиров Б.И.', 'Чахкиев': 'Чахкиев Б.Р.'}

THIN = Side(style='thin', color='999999')
BORDER = Border(top=THIN, bottom=THIN, left=THIN, right=THIN)
GREY = PatternFill('solid', fgColor='DDDDDD')
YELLOW = PatternFill('solid', fgColor='FFF2CC')

# Определения — по презентации kursovoy_krossvord.pdf (слайды 5–7) и методическим рекомендациям (задание 3).
# Примеры взяты из презентации (дисциплина-образец — NLP), чтобы не подсказывать ответы по нашим когнемам.
GUIDE = [
    ('h', 'РАЗМЕТКА КОГНЕМ — {name}'),
    ('', ''),
    ('b', 'ГЛАВНОЕ ПРАВИЛО: каждый размечает сам все 50 когнем, не показывая и не обсуждая ответы с соавтором до сдачи.'),
    ('', 'Расхождения — это не ошибки, а результат эксперимента: их потом не исправляют и не усредняют.'),
    ('', 'Не пушьте таблицу в репозиторий, пока соавтор не закончит свою (репозиторий общий).'),
    ('', ''),
    ('h2', 'ЧТО ОЦЕНИВАЕМ'),
    ('', 'Каждая строка — когнема: слово, тема курса и вопрос кроссворда к нему. Оцениваем знание, которое задаёт ВОПРОС, по двум признакам.'),
    ('', ''),
    ('h2', '1. ПОЛНОТА'),
    ('', '• полная — определение или тема раскрыты как итоговое знание: по формулировке однозначно понятно, о каком термине идёт речь.'),
    ('', '• неполная — дан набор отдельных фактов или общее описание: для понимания нужны дополнительные вводные и уточнения.'),
    ('', ''),
    ('h2', '2. ОПРЕДЕЛЁННОСТЬ'),
    ('', '• однозначная — один верный смысл, и он устойчив (пример: понятие искусственного нейрона).'),
    ('', '• неоднозначная — одновременно верны несколько смыслов, и без контекста выбрать один нельзя.'),
    ('', '     Виды: омонимия (одно слово — разные понятия: «ядро» ОС и «ядро» свёртки); полисемия (связанные значения: «модель» —'),
    ('', '     описание, архитектура, обученные параметры); одно сокращение — несколько расшифровок; разные определения у разных авторов'),
    ('', '     (что такое искусственный интеллект); разные переводы; разные обозначения; нечёткие границы (с какого размера модель «большая»);'),
    ('', '     зависимость от контекста; разный уровень общности (термин в широком и узком смысле).'),
    ('', '• неизученная — истинный ответ один, но он пока неизвестен или может измениться: нерешённые проблемы, прогнозы, неподтверждённые'),
    ('', '     результаты, быстро устаревающие сведения, понятия, которые сейчас активно пересматриваются.'),
    ('', '     Отличие: у неоднозначной верных ответов несколько сразу, у неизученной — один, но неизвестный или меняющийся.'),
    ('', ''),
    ('h2', 'ДОПУСТИМЫЕ СОЧЕТАНИЯ (вид когнемы)'),
    ('', '• полная + однозначная     • неполная + однозначная     • полная + неоднозначная     • неполная + неоднозначная     • неполная + неизученная'),
    ('b', '• полная + неизученная — НЕЛЬЗЯ: неизученное знание всегда неполно. Столбец «Проверка» покажет ошибку.'),
    ('', '• У неоднозначной когнемы полноту оценивают по перечню смыслов: все ли смыслы видны / раскрыты.'),
    ('', ''),
    ('h2', '3. УВЕРЕННОСТЬ'),
    ('', '1 — низкая (сомневаюсь), 2 — средняя, 3 — высокая (уверен). Ставьте честно: это тоже данные эксперимента.'),
    ('', ''),
    ('h2', 'КАК ЗАПОЛНЯТЬ'),
    ('', '1. Вверху листа «Разметка» впишите дату разметки (ГГГГ-ММ-ДД) — она попадёт во все строки.'),
    ('', '2. Для каждой из 50 строк выберите из списков ▼ полноту, определённость и уверенность.'),
    ('', '3. Внизу счётчик: должно быть 50 заполненных строк и 0 ошибок.'),
    ('', '4. Отвечайте по первому впечатлению, примерно 30–60 секунд на строку; к предыдущим строкам лучше не возвращаться.'),
    ('', '5. Сохраните файл и отправьте/запушьте, когда оба закончили. Из него автоматически собирается 03_annotations_1.csv / _2.csv.'),
]


def build(key, cognemes, out):
    name = ANNOTATORS[key]
    wb = Workbook()
    g = wb.active
    g.title = 'Инструкция'
    g.column_dimensions['A'].width = 140
    for i, (kind, text) in enumerate(GUIDE, 1):
        c = g.cell(i, 1, text.format(name=name))
        c.alignment = Alignment(wrap_text=True, vertical='top')
        if kind == 'h':
            c.font = Font(bold=True, size=14)
        elif kind == 'h2':
            c.font = Font(bold=True, size=12)
        elif kind == 'b':
            c.font = Font(bold=True, color='C00000')

    ws = wb.create_sheet('Разметка')
    ws['A1'] = 'Разметчик:'
    ws['C1'] = name
    ws['A2'] = 'Дата разметки:'
    ws['C2'] = ''
    ws['D2'] = '← впишите в формате ГГГГ-ММ-ДД, например 2026-12-20'
    for cell in ('A1', 'A2', 'C1'):
        ws[cell].font = Font(bold=True)
    ws['C2'].fill = YELLOW
    ws['C2'].border = BORDER
    ws['D2'].font = Font(italic=True, color='808080')

    hr = 4
    headers = ['№', 'Слово', 'Тема курса', 'Вопрос (формула смысла)', 'ПОЛНОТА ▼', 'ОПРЕДЕЛЁННОСТЬ ▼', 'УВЕРЕННОСТЬ ▼', 'Проверка']
    widths = [5, 16, 22, 70, 14, 18, 14, 20]
    for i, (h, w) in enumerate(zip(headers, widths), 1):
        c = ws.cell(hr, i, h)
        c.font = Font(bold=True)
        c.fill = GREY
        c.border = BORDER
        c.alignment = Alignment(wrap_text=True, horizontal='center', vertical='center')
        ws.column_dimensions[chr(64 + i)].width = w

    first = hr + 1
    for k, c in enumerate(cognemes):
        r = first + k
        for col, v in enumerate([c['cogneme_id'], c['word'], c['topic'], c['clue']], 1):
            ws.cell(r, col, v)
        ws.cell(r, 8, f'=IF(COUNTA(E{r}:G{r})=0,"",IF(AND(E{r}="полная",F{r}="неизученная"),'
                      f'"⚠ полная+неизученная нельзя",IF(COUNTA(E{r}:G{r})<3,"заполните все три","ок")))')
        for col in range(1, 9):
            x = ws.cell(r, col)
            x.border = BORDER
            x.alignment = Alignment(wrap_text=True, vertical='top',
                                    horizontal='center' if col in (1, 5, 6, 7, 8) else 'left')
        for col in (5, 6, 7):
            ws.cell(r, col).fill = YELLOW
        ws.cell(r, 2).font = Font(bold=True)
    last = first + len(cognemes) - 1

    lists = [(f'E{first}:E{last}', 'полная,неполная'),
             (f'F{first}:F{last}', 'однозначная,неоднозначная,неизученная'),
             (f'G{first}:G{last}', '1,2,3')]
    for rng, vals in lists:
        dv = DataValidation(type='list', formula1=f'"{vals}"', allow_blank=True, showErrorMessage=True,
                            errorTitle='Нет такого значения', error=f'Выберите из списка: {vals.replace(",", ", ")}')
        ws.add_data_validation(dv)
        dv.add(rng)
    ws.conditional_formatting.add(f'H{first}:H{last}', FormulaRule(
        formula=[f'LEFT(H{first},1)="⚠"'], fill=PatternFill('solid', fgColor='F8CBAD')))
    ws.conditional_formatting.add(f'H{first}:H{last}', FormulaRule(
        formula=[f'H{first}="ок"'], fill=PatternFill('solid', fgColor='C6EFCE')))

    s = last + 2
    ws.cell(s, 4, 'Заполнено строк (нужно 50):').font = Font(bold=True)
    ws.cell(s, 5, f'=COUNTIF(H{first}:H{last},"ок")')
    ws.cell(s + 1, 4, 'Ошибок «полная + неизученная» (нужно 0):').font = Font(bold=True)
    ws.cell(s + 1, 5, f'=COUNTIF(H{first}:H{last},"⚠*")')
    for r in (s, s + 1):
        ws.cell(r, 4).alignment = Alignment(horizontal='right')
    ws.freeze_panes = ws.cell(first, 3)
    wb.active = 0
    wb.save(out)


def main():
    cognemes = json.load(open(os.path.join(ROOT, 'data', '02_cognemes.json'), encoding='utf-8'))['cognemes']
    suffix = '' if '--force' in sys.argv else '_NEW'
    for key in ANNOTATORS:
        out = os.path.join(ROOT, f'04_разметка_{key}{suffix}.xlsx')
        build(key, cognemes, out)
        print('сохранено:', out)


if __name__ == '__main__':
    main()
