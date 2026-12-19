"""Собирает картотеку data/02_cognemes.json (json-1, задание 2) из таблиц 03_функция_*.xlsx и проверяет её
по требованиям методички.

Если data/02_cognemes.json уже есть и в нём заполнено clue_base (задание 3), эти значения сохраняются.

Запуск из корня репозитория:  python tools/build_cognemes.py
"""
import json
import os
import re
import sys
import warnings

import openpyxl

warnings.filterwarnings('ignore')
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, 'data', '02_cognemes.json')

AUTHORS = ['Тахиров Б.И.', 'Чахкиев Б.Р.']
DISCIPLINE = 'Проектирование веб-сервисов'
SOURCES = ['03_функция_Тахиров.xlsx', '03_функция_Чахкиев.xlsx']

METHODS = {'дефиниция', 'дескрипция', 'род – вид', 'часть – целое', 'назначение', 'смена кода', 'перифраза',
           'расшифровка сокращения', 'множество', 'метафора', 'персоналия', 'формула', 'антоним'}
ORIGINS = {'самостоятельно', 'с помощью LLM'}
FUNCTIONS = {'общеизвестное', 'профессиональное', 'узкоспециальное'}


def read_cards():
    cards = {}
    for name in SOURCES:
        ws = openpyxl.load_workbook(os.path.join(ROOT, name))['Картотека']
        for r in range(2, ws.max_row + 1):
            cid = ws.cell(r, 1).value
            if not isinstance(cid, int):
                continue
            cards[cid] = {
                'cogneme_id': cid,
                'word': str(ws.cell(r, 2).value).strip().upper().replace('Ё', 'Е'),
                'topic': str(ws.cell(r, 3).value).strip(),
                'clue': re.sub(r'\s+', ' ', str(ws.cell(r, 4).value)).strip(),
                'clue_base': None,
                'sense_method': ws.cell(r, 5).value,
                'clue_origin': ws.cell(r, 6).value,
                'function': ws.cell(r, 7).value,
            }
    return [cards[i] for i in sorted(cards)]


def check(cards):
    errors = []
    if [c['cogneme_id'] for c in cards] != list(range(1, 51)):
        errors.append('номера когнем должны быть 1..50')
    for c in cards:
        w, cid = c['word'], c['cogneme_id']
        if not re.fullmatch(r'[А-Я]{3,15}', w):
            errors.append(f'{cid} {w}: слово — только кириллица, прописные, 3–15 букв')
        stem = (w[:5] if len(w) > 5 else w[:4]).lower()
        if stem in c['clue'].lower():
            errors.append(f'{cid} {w}: в вопросе есть начало слова-ответа «{stem}»')
        if c['sense_method'] not in METHODS:
            errors.append(f'{cid} {w}: способ «{c["sense_method"]}» не из перечня')
        if c['clue_origin'] not in ORIGINS:
            errors.append(f'{cid} {w}: clue_origin «{c["clue_origin"]}»')
        if c['function'] not in FUNCTIONS:
            errors.append(f'{cid} {w}: функция «{c["function"]}»')
    if len({c['sense_method'] for c in cards}) < 5:
        errors.append('используется меньше 5 разных способов задания смысла')
    if len({c['word'] for c in cards}) != len(cards):
        errors.append('есть повторяющиеся слова')
    return errors


def main():
    cards = read_cards()
    if os.path.exists(OUT):  # не терять clue_base, заполненный в задании 3
        old = {c['cogneme_id']: c.get('clue_base') for c in json.load(open(OUT, encoding='utf-8'))['cognemes']}
        for c in cards:
            c['clue_base'] = old.get(c['cogneme_id'])
    errors = check(cards)
    if errors:
        print('ОШИБКИ:', *errors, sep='\n  ')
        sys.exit(1)
    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    with open(OUT, 'w', encoding='utf-8') as f:
        json.dump({'authors': AUTHORS, 'discipline': DISCIPLINE, 'cognemes': cards}, f, ensure_ascii=False, indent=2)
        f.write('\n')
    from collections import Counter
    print('сохранено:', OUT)
    print('способы:', dict(Counter(c['sense_method'] for c in cards)))
    print('clue_origin:', dict(Counter(c['clue_origin'] for c in cards)))
    print('функция:', dict(Counter(c['function'] for c in cards)))


if __name__ == '__main__':
    main()
