"""Выгружает разметку из 04_разметка_*.xlsx в data/03_annotations_1.csv (Тахиров) и data/03_annotations_2.csv (Чахкиев)
в формате методички: UTF-8, разделитель «;», строка заголовков, 50 строк данных.

Запуск из корня репозитория:  python tools/export_annotations.py
"""
import csv
import datetime
import os
import re
import sys
import warnings

import openpyxl

warnings.filterwarnings('ignore')
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
FILES = [('04_разметка_Тахиров.xlsx', '03_annotations_1.csv'), ('04_разметка_Чахкиев.xlsx', '03_annotations_2.csv')]
HEADER = ['cogneme_id', 'annotator', 'completeness', 'definiteness', 'confidence', 'annotated_at']


def export(src, dst):
    ws = openpyxl.load_workbook(os.path.join(ROOT, src))['Разметка']
    annotator = str(ws['C1'].value).strip()
    date = ws['C2'].value
    if isinstance(date, (datetime.date, datetime.datetime)):
        date = date.strftime('%Y-%m-%d')
    date = str(date or '').strip()
    errors = [] if re.fullmatch(r'\d{4}-\d{2}-\d{2}', date) else [f'дата разметки «{date}» не в формате ГГГГ-ММ-ДД']
    rows = []
    for r in range(5, ws.max_row + 1):
        cid = ws.cell(r, 1).value
        if not isinstance(cid, int):
            continue
        comp, defi, conf = (ws.cell(r, c).value for c in (5, 6, 7))
        conf = str(conf).strip() if conf is not None else ''
        if comp not in ('полная', 'неполная') or defi not in ('однозначная', 'неоднозначная', 'неизученная') \
                or conf not in ('1', '2', '3'):
            errors.append(f'{cid}: не заполнено или недопустимое значение ({comp}, {defi}, {conf})')
        elif comp == 'полная' and defi == 'неизученная':
            errors.append(f'{cid}: сочетание «полная + неизученная» недопустимо')
        rows.append([cid, annotator, comp, defi, conf, date])
    if [r[0] for r in rows] != list(range(1, 51)):
        errors.append('должно быть ровно 50 строк с номерами 1..50')
    if errors:
        print(f'{src}: ОШИБКИ', *errors, sep='\n  ')
        return False
    os.makedirs(os.path.join(ROOT, 'data'), exist_ok=True)
    with open(os.path.join(ROOT, 'data', dst), 'w', encoding='utf-8', newline='') as f:
        w = csv.writer(f, delimiter=';', lineterminator='\n')
        w.writerow(HEADER)
        w.writerows(rows)
    print(f'{src} -> data/{dst}: {len(rows)} строк')
    return True


if __name__ == '__main__':
    ok = all([export(s, d) for s, d in FILES if os.path.exists(os.path.join(ROOT, s))])
    sys.exit(0 if ok else 1)
