"""Собирает таблицу для составления вопросов (формул смысла) к 50 выбранным терминам.

Источники:
  данные/выбранные_50_терминов.json  - список [слово, тема, где в материалах]
  tools/clues_data.py                - цитата из курса и вариант вопроса для каждого термина

По умолчанию пишет в 02_вопросы_к_терминам_NEW.xlsx, чтобы не затереть уже заполненную таблицу.
Запуск из корня репозитория:
  python tools/build_questions_table.py            -> 02_вопросы_к_терминам_NEW.xlsx
  python tools/build_questions_table.py --force    -> перезаписать 02_вопросы_к_терминам.xlsx
"""
import json
import os
import sys

from openpyxl import Workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT, 'tools'))
from clues_data import D  # noqa: E402

# Способы задания смысла и примеры - из презентации kursovoy_krossvord.pdf
METHODS = [
    ('дефиниция', 'Родовое понятие и видовые отличия', 'Разбиение текста на минимальные единицы обработки', 'ТОКЕНИЗАЦИЯ'),
    ('дескрипция', 'Перечень признаков без родового понятия', 'У него есть входные веса, смещение и функция активации', 'НЕЙРОН'),
    ('род – вид', 'Названы виды, нужно назвать род (или наоборот)', 'Общее название для стемминга и лемматизации', 'НОРМАЛИЗАЦИЯ'),
    ('часть – целое', 'Указано целое, частью которого является объект', 'Часть трансформера, преобразующая входную последовательность', 'КОДИРОВЩИК'),
    ('назначение', 'Что делают с помощью объекта', 'Им отсекают окончания и суффиксы, оставляя основу слова', 'СТЕММИНГ'),
    ('смена кода', 'Перевод или иная запись термина', 'Русский термин для английского overfitting', 'ПЕРЕОБУЧЕНИЕ'),
    ('перифраза', 'Описательный оборот вместо названия', 'Механизм, позволяющий трансформеру «смотреть» на значимые слова', 'ВНИМАНИЕ'),
    ('расшифровка сокращения', 'Часть сокращения', 'Буква «Т» в названии GPT', 'ТРАНСФОРМЕР'),
    ('множество', 'Перечень разновидностей или примеров', 'Бывает наивным байесовским, логистическим, на опорных векторах', 'КЛАССИФИКАТОР'),
    ('метафора', 'Перенос значения', '«Учитель» в обучении с учителем', 'РАЗМЕТКА'),
    ('персоналия', 'Автор, дата, история создания', 'Модель нейросети, предложенная Ф. Розенблаттом в 1957 г.', 'ПЕРЦЕПТРОН'),
    ('формула', 'Способ вычисления', 'Доля верно найденных объектов среди всех найденных', 'ТОЧНОСТЬ'),
    ('антоним', 'Противоположное понятие', 'Противоположность антониму', 'СИНОНИМ'),
]

HOWTO = [
    'КАК СОСТАВЛЯТЬ ВОПРОСЫ (ФОРМУЛЫ СМЫСЛА)', '',
    '1. Откройте лист «1 Свои вопросы». Для каждого термина там есть цитата из материалов курса.',
    '2. По цитате напишите свой вопрос в жёлтом столбце и выберите способ из списка (описание способов — на листе «Способы»).',
    '3. Лист «2 Варианты LLM» открывайте ПОСЛЕ того, как написали свои вопросы, — для тех терминов, где не получилось.',
    '    Если вопрос взят или переделан из варианта LLM — это «с помощью LLM», а не «самостоятельно». Свой вопрос пишите по цитате, не по варианту.',
    '4. Лист «Итог» собирается сам: где ваш вопрос заполнен — берётся он и пишется «самостоятельно»; где пусто — вариант LLM и «с помощью LLM».',
    '', 'ПРАВИЛА ДЛЯ ВОПРОСА (из методички)',
    '• Вопрос в контексте дисциплины однозначно ведёт к ответу.',
    '• В вопросе нет самого слова-ответа и однокоренных слов (для ТРАНЗАКЦИИ нельзя «транзакционный», для ПРИЕМКИ — «принять»).',
    '• Если у слова несколько значений, в вопросе есть уточнение, о каком речь («В GraphQL — ...», «В модели C4 — ...»).',
    '• Смысл берётся из материалов курса. Формулировка — своими словами, коротко, 5–20 слов.',
    '• Во всей картотеке должно быть не меньше 5 разных способов. Не всё дефиницией: «назначение», «часть – целое», «смена кода», «множество» хорошо подходят.',
    '', 'СКОЛЬКО ПИСАТЬ САМИМ',
    '• Методичка называет самостоятельное составление рекомендуемым вариантом, а LLM — запасным «если составить формулу самостоятельно не удается».',
    '• Рекомендую не меньше 30 своих из 50, лучше 35–40. Счётчик — на листе «Итог».',
    '', 'Подсказка: столбец «Проверка» на листе 1 ругается, если в вашем вопросе встретилось начало слова-ответа.',
]

THIN = Side(style='thin', color='999999')
BORDER = Border(top=THIN, bottom=THIN, left=THIN, right=THIN)
HEAD_FILL = PatternFill('solid', fgColor='DDDDDD')
YELLOW = PatternFill('solid', fgColor='FFF2CC')


def head(ws, headers, widths):
    for i, h in enumerate(headers, 1):
        c = ws.cell(1, i, h)
        c.font = Font(bold=True)
        c.fill = HEAD_FILL
        c.border = BORDER
        c.alignment = Alignment(wrap_text=True, vertical='center', horizontal='center')
    for i, w in enumerate(widths):
        ws.column_dimensions[chr(65 + i)].width = w


def body(ws, last_row, ncol, center=()):
    for r in range(2, last_row + 1):
        for c in range(1, ncol + 1):
            x = ws.cell(r, c)
            x.border = BORDER
            x.alignment = Alignment(wrap_text=True, vertical='top',
                                    horizontal='center' if c in center else 'left')


def main():
    terms = json.load(open(os.path.join(ROOT, 'данные', 'выбранные_50_терминов.json'), encoding='utf-8'))
    n = len(terms)
    last = n + 1
    wb = Workbook()

    ws0 = wb.active
    ws0.title = 'Как работать'
    ws0.column_dimensions['A'].width = 110
    for i, t in enumerate(HOWTO, 1):
        c = ws0.cell(i, 1, t)
        c.alignment = Alignment(wrap_text=True)
        if t.startswith(('КАК', 'ПРАВИЛА', 'СКОЛЬКО')):
            c.font = Font(bold=True, size=12)

    ws1 = wb.create_sheet('1 Свои вопросы')
    head(ws1, ['№', 'Слово-ответ', 'Тема курса', 'Что сказано в материалах курса', 'Где',
               'ВАШ ВОПРОС', 'Способ', 'Проверка'], [5, 17, 22, 60, 14, 55, 20, 18])
    for i, (word, topic, _) in enumerate(terms, 1):
        quote, src, _, _ = D[word]
        r = i + 1
        for c, v in enumerate([i, word, topic, quote, src, '', ''], 1):
            ws1.cell(r, c, v)
        # грубая проверка на однокоренные: ищем начало слова-ответа в вопросе
        stem = (word[:5] if len(word) > 5 else word[:4]).lower()
        ws1.cell(r, 8, f'=IF(F{r}="","",IF(ISNUMBER(SEARCH("{stem}",F{r})),"⚠ есть слово-ответ",'
                       f'IF(G{r}="","укажите способ","ок")))')
        ws1.cell(r, 6).fill = YELLOW
        ws1.cell(r, 7).fill = YELLOW
        ws1.row_dimensions[r].height = 60
    body(ws1, last, 8, center=(1, 7, 8))
    for r in range(2, last + 1):
        ws1.cell(r, 2).font = Font(bold=True)
    dv = DataValidation(type='list', formula1='=Способы!$A$2:$A$14')
    ws1.add_data_validation(dv)
    dv.add(f'G2:G{last}')
    ws1.freeze_panes = 'C2'

    ws2 = wb.create_sheet('2 Варианты LLM')
    head(ws2, ['№', 'Слово-ответ', 'Вариант вопроса (предложен LLM)', 'Способ'], [5, 17, 80, 22])
    for i, (word, _, _) in enumerate(terms, 1):
        _, _, clue, method = D[word]
        for k, v in enumerate([i, word, clue, method], 1):
            ws2.cell(i + 1, k, v)
    body(ws2, last, 4, center=(1,))
    ws2.freeze_panes = 'C2'

    ws3 = wb.create_sheet('Способы')
    head(ws3, ['Способ', 'Как построен вопрос', 'Пример вопроса (из методички)', 'Ответ'], [24, 42, 60, 18])
    for i, row in enumerate(METHODS, 2):
        for k, v in enumerate(row, 1):
            ws3.cell(i, k, v)
    body(ws3, len(METHODS) + 1, 4)

    ws4 = wb.create_sheet('Итог')
    head(ws4, ['№', 'word', 'clue', 'sense_method', 'clue_origin'], [5, 17, 80, 22, 18])
    s1, s2 = "'1 Свои вопросы'", "'2 Варианты LLM'"
    for i in range(1, n + 1):
        r = i + 1
        ws4.cell(r, 1, i)
        ws4.cell(r, 2, f'={s1}!B{r}')
        ws4.cell(r, 3, f'=IF({s1}!F{r}<>"",{s1}!F{r},{s2}!C{r})')
        ws4.cell(r, 4, f'=IF({s1}!F{r}<>"",{s1}!G{r},{s2}!D{r})')
        ws4.cell(r, 5, f'=IF({s1}!F{r}<>"","самостоятельно","с помощью LLM")')
    body(ws4, last, 5, center=(1, 5))
    ws4.conditional_formatting.add(f'E2:E{last}', FormulaRule(
        formula=['E2="самостоятельно"'], fill=PatternFill('solid', fgColor='C6EFCE')))
    ws4.cell(last + 2, 3, 'Написано самостоятельно (рекомендую 30+, лучше 35–40):').font = Font(bold=True)
    ws4.cell(last + 2, 5, f'=COUNTIF(E2:E{last},"самостоятельно")').font = Font(bold=True)
    ws4.cell(last + 3, 3, 'Разных способов (нужно не меньше 5):').font = Font(bold=True)
    ws4.cell(last + 3, 5, f'=SUMPRODUCT((D2:D{last}<>"")/COUNTIF(D2:D{last},D2:D{last}&""))').font = Font(bold=True)
    for r in (last + 2, last + 3):
        ws4.cell(r, 3).alignment = Alignment(horizontal='right')
    ws4.freeze_panes = 'C2'

    name = '02_вопросы_к_терминам.xlsx' if '--force' in sys.argv else '02_вопросы_к_терминам_NEW.xlsx'
    out = os.path.join(ROOT, name)
    wb.save(out)
    print('сохранено:', out)


if __name__ == '__main__':
    main()
