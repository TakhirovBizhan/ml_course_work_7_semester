"""Таблицы для поля clue_base (задание 3, п. 5): когнемы, которые хотя бы один разметчик отметил как неоднозначные.

clue_base — формула смысла БЕЗ уточнения контекста (пример из методички: ЯДРО, clue «Функция в методе опорных
векторов…», clue_base «Центральная часть»). Нужна для задания 5; поле clue при этом не меняется.

Делим по авторам вопросов: Тахиров — № 1–19, 45–50, Чахкиев — № 20–44. В таблице: вариант-заготовка (синий)
и место под свой вариант (жёлтый); в картотеку идёт свой, а если его нет — заготовка.

Запуск из корня:  python tools/build_clue_base_tables.py [--force]
"""
import csv
import json
import os
import sys

from openpyxl import Workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SPLIT = {'Тахиров': set(range(1, 20)) | set(range(45, 51)), 'Чахкиев': set(range(20, 45))}

DRAFT = {
    'КЛИЕНТ': 'Тот, кто пользуется чьими-либо услугами',
    'СЕРВЕР': 'Компьютер или программа, обслуживающие запросы других',
    'КЭШИРОВАНИЕ': 'Сохранение копий данных для быстрого повторного доступа',
    'БАЛАНСИРОВКА': 'Приведение в равновесие',
    'ОЧЕРЕДЬ': 'Порядок ожидания, при котором первым обслуживают пришедшего первым',
    'СЕССИЯ': 'Ограниченный по времени период работы или заседаний',
    'СПЕЦИФИКАЦИЯ': 'Подробный перечень требований или характеристик',
    'ЗАКАЗЧИК': 'Тот, для кого выполняют работу и кто её оплачивает',
    'ЦЕЛОСТНОСТЬ': 'Единство и неразделённость, отсутствие повреждений',
    'ДИАГРАММА': 'Графическое изображение данных или связей',
    'АРХИТЕКТУРА': 'Устройство и взаимное расположение частей целого',
    'КЛАСТЕРИЗАЦИЯ': 'Объединение объектов в группы',
    'АТРИБУТ': 'Неотъемлемое свойство или признак',
    'ИНДЕКС': 'Указатель или числовой показатель',
    'КОНВЕРТ': 'Бумажная обёртка для письма',
    'ЗАГОЛОВОК': 'Название, помещённое перед текстом',
    'ИДЕНТИФИКАТОР': 'Признак, позволяющий отличить один объект от других',
    'ЗАПРОС': 'Обращение с просьбой предоставить что-либо',
    'МУТАЦИЯ': 'Видоизменение, перемена',
    'СЕРИАЛИЗАЦИЯ': 'Преобразование объекта в последовательность для передачи или хранения',
    'АВТОМАТИЗАЦИЯ': 'Замена ручного труда работой машин и программ',
    'ВЕРИФИКАЦИЯ': 'Проверка подлинности или соответствия',
    'АРТЕФАКТ': 'Предмет или результат, созданный человеком',
}

THIN = Side(style='thin', color='999999')
BORDER = Border(top=THIN, bottom=THIN, left=THIN, right=THIN)

GUIDE = [
    ('h', 'ПОЛЕ clue_base — {name}'),
    ('', ''),
    ('', 'Что это: вопрос к слову БЕЗ уточнения контекста — самый общий смысл слова, как если бы курса и темы не было.'),
    ('', 'Нужно для когнем, которые хотя бы один из вас отметил как неоднозначные. Остальным ставится null.'),
    ('', 'Поле clue (вопрос в кроссворде) НЕ меняется.'),
    ('', ''),
    ('b', 'Пример из методички: ЯДРО'),
    ('', '   clue        — «Функция в методе опорных векторов, неявно переводящая данные в пространство большей размерности»'),
    ('', '   clue_base — «Центральная часть»'),
    ('', ''),
    ('h2', 'ПРАВИЛА'),
    ('', '• Без уточнений «в веб-сервисах», «в БД», «в SOAP», «в gRPC» и без названий технологий.'),
    ('', '• Должен подходить сразу ко всем смыслам слова (или к самому общему из них) — неоднозначность остаётся.'),
    ('', '• Нельзя само слово и однокоренные слова (столбец «Проверка» подскажет).'),
    ('', '• Коротко: одна фраза.'),
    ('', ''),
    ('h2', 'КАК ЗАПОЛНЯТЬ'),
    ('', 'В синем столбце — мой вариант-заготовка. Если хотите свой — впишите в жёлтый столбец.'),
    ('', 'В картотеку пойдёт ваш вариант, а если жёлтая ячейка пустая — заготовка (столбец «Итог»).'),
]


def build(key, rows, out):
    wb = Workbook()
    g = wb.active
    g.title = 'Инструкция'
    g.column_dimensions['A'].width = 120
    for i, (kind, text) in enumerate(GUIDE, 1):
        c = g.cell(i, 1, text.format(name=key))
        c.font = Font(bold=kind in ('h', 'h2', 'b'), size=14 if kind == 'h' else 12 if kind == 'h2' else 11)
    ws = wb.create_sheet('clue_base')
    headers = ['№', 'Слово', 'Вопрос в кроссворде (clue, не меняется)', 'Тахиров', 'Чахкиев',
               'Мой вариант clue_base', 'ВАШ ВАРИАНТ clue_base', 'Итог (идёт в картотеку)', 'Проверка']
    widths = [5, 16, 50, 15, 15, 40, 40, 40, 18]
    fills = {6: 'DDEBF7', 7: 'FFF2CC'}
    for i, (h, w) in enumerate(zip(headers, widths), 1):
        c = ws.cell(1, i, h)
        c.font = Font(bold=True)
        c.fill = PatternFill('solid', fgColor=fills.get(i, 'DDDDDD'))
        c.border = BORDER
        c.alignment = Alignment(wrap_text=True, horizontal='center', vertical='center')
        ws.column_dimensions[chr(64 + i)].width = w
    for k, (cid, word, clue, d1, d2) in enumerate(rows):
        r = k + 2
        vals = [cid, word, clue, d1, d2, DRAFT[word], None, f'=IF(G{r}="",F{r},G{r})',
                f'=IF(ISNUMBER(SEARCH(LEFT(B{r},IF(LEN(B{r})>5,5,4)),H{r})),"⚠ однокоренное","ок")']
        for col, v in enumerate(vals, 1):
            c = ws.cell(r, col, v)
            c.border = BORDER
            c.alignment = Alignment(wrap_text=True, vertical='top')
            if col in fills:
                c.fill = PatternFill('solid', fgColor=fills[col])
        ws.cell(r, 2).font = Font(bold=True)
    last = len(rows) + 1
    ws.conditional_formatting.add(f'I2:I{last}', FormulaRule(formula=['LEFT(I2,1)="⚠"'],
                                                             fill=PatternFill('solid', fgColor='F8CBAD')))
    ws.freeze_panes = 'C2'
    wb.active = 1
    wb.save(out)


def main():
    cg = json.load(open(os.path.join(ROOT, 'data', '02_cognemes.json'), encoding='utf-8'))['cognemes']
    ann = [{int(r['cogneme_id']): r['definiteness'] for r in
            csv.DictReader(open(os.path.join(ROOT, 'data', f'03_annotations_{n}.csv'), encoding='utf-8'), delimiter=';')}
           for n in (1, 2)]
    suffix = '' if '--force' in sys.argv else '_NEW'
    for key, ids in SPLIT.items():
        rows = [(c['cogneme_id'], c['word'], c['clue'], ann[0][c['cogneme_id']], ann[1][c['cogneme_id']])
                for c in cg if c['cogneme_id'] in ids and 'неоднозначная' in (ann[0][c['cogneme_id']], ann[1][c['cogneme_id']])]
        out = os.path.join(ROOT, f'05_clue_base_{key}{suffix}.xlsx')
        build(key, rows, out)
        print(out, len(rows))


if __name__ == '__main__':
    main()
