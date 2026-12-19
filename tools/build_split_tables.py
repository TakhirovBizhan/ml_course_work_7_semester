"""Делит работу над вопросами (формулами смысла) на две таблицы: для Тахирова и для Чахкиева.

В каждой таблице для своего термина есть цитата из курса, вариант вопроса от LLM и место под свой вопрос.
Поле «Как составлен» нужно, чтобы честно заполнить clue_origin в картотеке.

Запуск из корня репозитория:
  python tools/build_split_tables.py            -> файлы с суффиксом _NEW (не затирают заполненные)
  python tools/build_split_tables.py --force    -> 02_вопросы_Тахиров.xlsx и 02_вопросы_Чахкиев.xlsx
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
from build_questions_table import METHODS  # noqa: E402
from clues_data import D  # noqa: E402

# Номера терминов (1..50, как в данные/выбранные_50_терминов.json) для каждого соавтора
SPLIT = {
    'Тахиров': {'name': 'Тахиров Б.И.', 'ids': list(range(1, 20)) + list(range(45, 51))},
    'Чахкиев': {'name': 'Чахкиев Б.Р.', 'ids': list(range(20, 45))},
}

HOW = ['сам по цитате', 'переделал вариант LLM', 'взял вариант LLM']

THIN = Side(style='thin', color='999999')
BORDER = Border(top=THIN, bottom=THIN, left=THIN, right=THIN)
HEAD_FILL = PatternFill('solid', fgColor='DDDDDD')
YELLOW = PatternFill('solid', fgColor='FFF2CC')
BLUE = PatternFill('solid', fgColor='DDEBF7')


def howto(person, n):
    return [
        f'ВОПРОСЫ К ТЕРМИНАМ — {person} ({n} терминов)', '',
        'ЧТО ДЕЛАТЬ',
        '1. На листе «Вопросы» для каждого термина есть цитата из курса (что о нём сказано) и вопрос, который предлагаю я (голубые столбцы).',
        '2. В жёлтом столбце «ВАШ ВОПРОС» напишите свой вопрос и выберите способ из списка (описание способов — на листе «Способы»).',
        '3. В столбце «Как составлен» честно выберите одно из трёх:',
        '     • «сам по цитате» — придумали сами по смыслу из курса, а не пересказали мой вариант → в картотеке будет «самостоятельно»;',
        '     • «переделал вариант LLM» — взяли мой вопрос за основу и изменили → «с помощью LLM»;',
        '     • «взял вариант LLM» — мой вопрос подходит как есть (можно просто скопировать) → «с помощью LLM».',
        '   Если жёлтый столбец оставить пустым, в картотеку попадёт мой вариант с пометкой «с помощью LLM».',
        '4. Совет: сначала прочитайте цитату и попробуйте сформулировать сами, и только потом смотрите на мой вариант.',
        '',
        'СКОЛЬКО ПИСАТЬ САМИМ',
        f'• На двоих нужно хотя бы 30 из 50, лучше 35–40. На вас — не меньше 15 из {n}, лучше 18–20. Счётчик внизу листа «Вопросы».',
        '',
        'ПРАВИЛА ДЛЯ ВОПРОСА (из методички)',
        '• Вопрос однозначно ведёт к ответу в контексте дисциплины.',
        '• В вопросе нет самого слова-ответа и однокоренных слов (для ПРИЕМКИ нельзя «принять», для ТРАНЗАКЦИИ — «транзакционный»).',
        '• Если у слова несколько значений, добавьте уточнение: «В GraphQL — …», «В модели C4 — …».',
        '• Смысл — из материалов курса, формулировка — своими словами, 5–20 слов.',
        '• Не всё дефиницией: «назначение», «часть – целое», «множество», «смена кода» тоже хорошо подходят.',
        '',
        'Столбец «Проверка» подскажет, если в вопросе встретилось само слово или не выбран способ.',
        'Готовый файл пришлите обратно — я сведу обе таблицы в картотеку.',
    ]


def build(key, terms, out_path):
    person = SPLIT[key]['name']
    ids = SPLIT[key]['ids']
    wb = Workbook()

    ws0 = wb.active
    ws0.title = 'Как работать'
    ws0.column_dimensions['A'].width = 120
    for i, t in enumerate(howto(person, len(ids)), 1):
        c = ws0.cell(i, 1, t)
        c.alignment = Alignment(wrap_text=True)
        if t.isupper() or t.startswith(('ВОПРОСЫ', 'ЧТО', 'СКОЛЬКО', 'ПРАВИЛА')):
            c.font = Font(bold=True, size=12)

    ws = wb.create_sheet('Вопросы')
    headers = ['№', 'Слово-ответ', 'Тема курса', 'Что сказано в материалах курса', 'Где',
               'Вопрос, который предлагаю я (LLM)', 'Способ (у моего)',
               'ВАШ ВОПРОС', 'Способ (у вашего)', 'Как составлен', 'В картотеку пойдёт', 'Проверка']
    widths = [5, 16, 18, 50, 12, 45, 14, 50, 16, 20, 18, 18]
    for i, (h, w) in enumerate(zip(headers, widths), 1):
        c = ws.cell(1, i, h)
        c.font = Font(bold=True)
        c.fill = HEAD_FILL
        c.border = BORDER
        c.alignment = Alignment(wrap_text=True, vertical='center', horizontal='center')
        ws.column_dimensions[chr(64 + i)].width = w

    for k, cid in enumerate(ids):
        r = k + 2
        word, topic, _ = terms[cid - 1]
        quote, src, clue, method = D[word]
        for c, v in enumerate([cid, word, topic, quote, src, clue, method], 1):
            ws.cell(r, c, v)
        stem = (word[:5] if len(word) > 5 else word[:4]).lower()
        ws.cell(r, 11, f'=IF(H{r}="","с помощью LLM",IF(J{r}="сам по цитате","самостоятельно","с помощью LLM"))')
        ws.cell(r, 12, f'=IF(H{r}="","будет мой вариант",IF(ISNUMBER(SEARCH("{stem}",H{r})),"⚠ есть слово-ответ",'
                       f'IF(I{r}="","укажите способ",IF(J{r}="","укажите, как составлен","ок"))))')
        for c in range(1, 13):
            x = ws.cell(r, c)
            x.border = BORDER
            x.alignment = Alignment(wrap_text=True, vertical='top',
                                    horizontal='center' if c in (1, 7, 9, 10, 11, 12) else 'left')
        for c in (6, 7):
            ws.cell(r, c).fill = BLUE
        for c in (8, 9, 10):
            ws.cell(r, c).fill = YELLOW
        ws.cell(r, 2).font = Font(bold=True)
        ws.row_dimensions[r].height = 75

    last = len(ids) + 1
    dv_m = DataValidation(type='list', formula1='=Способы!$A$2:$A$14')
    dv_h = DataValidation(type='list', formula1='"' + ','.join(HOW) + '"')
    ws.add_data_validation(dv_m)
    ws.add_data_validation(dv_h)
    dv_m.add(f'I2:I{last}')
    dv_h.add(f'J2:J{last}')
    ws.conditional_formatting.add(f'K2:K{last}', FormulaRule(
        formula=['K2="самостоятельно"'], fill=PatternFill('solid', fgColor='C6EFCE')))
    ws.conditional_formatting.add(f'L2:L{last}', FormulaRule(
        formula=['LEFT(L2,1)="⚠"'], fill=PatternFill('solid', fgColor='F8CBAD')))
    ws.cell(last + 2, 8, f'Написано самостоятельно (нужно не меньше 15, лучше 18–20):').font = Font(bold=True)
    ws.cell(last + 2, 11, f'=COUNTIF(K2:K{last},"самостоятельно")').font = Font(bold=True)
    ws.cell(last + 2, 8).alignment = Alignment(horizontal='right')
    ws.freeze_panes = 'C2'

    ws3 = wb.create_sheet('Способы')
    for i, (h, w) in enumerate(zip(['Способ', 'Как построен вопрос', 'Пример вопроса (из методички)', 'Ответ'],
                                   [24, 42, 60, 18]), 1):
        c = ws3.cell(1, i, h)
        c.font = Font(bold=True)
        c.fill = HEAD_FILL
        c.border = BORDER
        ws3.column_dimensions[chr(64 + i)].width = w
    for i, row in enumerate(METHODS, 2):
        for k, v in enumerate(row, 1):
            x = ws3.cell(i, k, v)
            x.border = BORDER
            x.alignment = Alignment(wrap_text=True, vertical='top')

    wb.active = 1
    wb.save(out_path)
    return ws


def main():
    terms = json.load(open(os.path.join(ROOT, 'данные', 'выбранные_50_терминов.json'), encoding='utf-8'))
    suffix = '' if '--force' in sys.argv else '_NEW'
    for key in SPLIT:
        out = os.path.join(ROOT, f'02_вопросы_{key}{suffix}.xlsx')
        build(key, terms, out)
        print('сохранено:', out)


if __name__ == '__main__':
    main()
