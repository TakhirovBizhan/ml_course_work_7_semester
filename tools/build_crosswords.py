"""Задание 4: составляет пять кроссвордов по 10 слов из картотеки, проверяет правила методички,
пишет data/04_crosswords.json (json-2) и верстает data/04_crosswords.pdf (5 без ответов, затем 5 с ответами).

Раскладка слов ищется перебором со случайным порядком: слово ставится только с пересечением по общей букве
и без касаний с соседями; из многих удачных раскладок берётся самая компактная. Seed фиксирован —
повторный запуск даёт те же кроссворды.

Запуск из корня репозитория:  python tools/build_crosswords.py
"""
import json
import os
import random
import sys

import fitz  # PyMuPDF

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
MAX_SIZE = 20
ATTEMPTS = 2500
SEED = 2026

# Распределение когнем по кроссвордам: по темам курса. КЭШ и КЭШИРОВАНИЕ — в разных кроссвордах.
CROSSWORDS = [
    ('Клиент, сервер и запрос', [1, 2, 3, 5, 6, 7, 8, 9, 10, 39]),
    ('Требования и модели процессов', [11, 12, 13, 14, 15, 16, 17, 18, 19, 50]),
    ('Архитектура и масштабирование', [4, 20, 21, 22, 23, 24, 25, 26, 27, 28]),
    ('Данные и протокол SOAP', [29, 30, 31, 32, 33, 34, 35, 36, 37, 38]),
    ('GraphQL, gRPC и тестирование', [40, 41, 42, 43, 44, 45, 46, 47, 48, 49]),
]
STEP = {'across': (0, 1), 'down': (1, 0)}


# ---------- раскладка ----------

def cells(word, r, c, d):
    dr, dc = STEP[d]
    return [(r + i * dr, c + i * dc) for i in range(len(word))]


def can_place(grid, word, r, c, d):
    """Можно ли поставить слово: буквы совпадают на пересечениях, концы и бока ни с чем не соприкасаются."""
    dr, dc = STEP[d]
    if grid.get((r - dr, c - dc)) or grid.get((r + len(word) * dr, c + len(word) * dc)):
        return 0
    crossings = 0
    for i, (y, x) in enumerate(cells(word, r, c, d)):
        cell = grid.get((y, x))
        if cell:
            letter, dirs = cell
            if letter != word[i] or d in dirs:
                return 0
            crossings += 1
        else:  # новая клетка: соседей поперёк быть не должно
            if grid.get((y + dc, x + dr)) or grid.get((y - dc, x - dr)):
                return 0
    return crossings


def put(grid, word, r, c, d):
    for i, (y, x) in enumerate(cells(word, r, c, d)):
        letter, dirs = grid.get((y, x), (word[i], set()))
        grid[(y, x)] = (letter, dirs | {d})


def bbox(grid):
    ys = [y for y, _ in grid]
    xs = [x for _, x in grid]
    return min(ys), min(xs), max(ys) - min(ys) + 1, max(xs) - min(xs) + 1


def try_layout(words, rnd):
    order = sorted(words, key=lambda w: -len(w) + rnd.random() * 4)
    grid, placed = {}, []
    first = order[0]
    d0 = rnd.choice(['across', 'down'])
    put(grid, first, 0, 0, d0)
    placed.append((first, 0, 0, d0))
    pending = order[1:]
    while pending:
        options = []
        for word in pending:
            for (y, x), (letter, dirs) in list(grid.items()):
                for i, ch in enumerate(word):
                    if ch != letter:
                        continue
                    for d in ('across', 'down'):
                        if d in dirs:
                            continue
                        dr, dc = STEP[d]
                        r, c = y - i * dr, x - i * dc
                        k = can_place(grid, word, r, c, d)
                        if not k:
                            continue
                        g2 = dict(grid)
                        put(g2, word, r, c, d)
                        _, _, h, w = bbox(g2)
                        if h > MAX_SIZE or w > MAX_SIZE:
                            continue
                        options.append((max(h, w) * 2 + (h * w) / 50 - k * 3 + rnd.random() * 3, word, r, c, d))
        if not options:
            return None
        options.sort(key=lambda o: o[0])
        _, word, r, c, d = options[0] if rnd.random() < 0.7 else rnd.choice(options[:5])
        put(grid, word, r, c, d)
        placed.append((word, r, c, d))
        pending.remove(word)
    return grid, placed


def best_layout(words, rnd):
    best = None
    for _ in range(ATTEMPTS):
        res = try_layout(words, rnd)
        if not res:
            continue
        grid, placed = res
        _, _, h, w = bbox(grid)
        score = (max(h, w), h * w)
        if best is None or score < best[0]:
            best = (score, grid, placed)
    if best is None:
        sys.exit(f'не удалось разложить слова: {words}')
    return best[1], best[2]


def number_entries(placed, ids_by_word, grid):
    y0, x0, h, w = bbox(grid)
    starts = sorted({(r - y0, c - x0) for _, r, c, _ in placed})
    num = {s: i + 1 for i, s in enumerate(starts)}
    entries = []
    for word, r, c, d in placed:
        rr, cc = r - y0, c - x0
        entries.append({'number': num[(rr, cc)], 'cogneme_id': ids_by_word[word], 'direction': d, 'row': rr, 'col': cc})
    entries.sort(key=lambda e: (e['number'], e['direction']))
    return entries, h, w


# ---------- независимая проверка по правилам методички ----------

def validate(cw, words_by_id):
    errs = []
    rows, cols, entries = cw['rows'], cw['cols'], cw['entries']
    if rows > MAX_SIZE or cols > MAX_SIZE:
        errs.append('поле больше 20×20')
    if len(entries) != 10 or len({e['cogneme_id'] for e in entries}) != 10:
        errs.append('должно быть 10 разных слов')
    owner = {}  # клетка -> {направление: индекс слова}
    letters = {}
    for k, e in enumerate(entries):
        word = words_by_id[e['cogneme_id']]
        for i, (y, x) in enumerate(cells(word, e['row'], e['col'], e['direction'])):
            if not (0 <= y < rows and 0 <= x < cols):
                errs.append(f'{word} выходит за поле')
            if letters.setdefault((y, x), word[i]) != word[i]:
                errs.append(f'{word}: конфликт букв в клетке {(y, x)}')
            if e['direction'] in owner.setdefault((y, x), {}):
                errs.append(f'{word}: наложение слов одного направления')
            owner[(y, x)][e['direction']] = k
    # соседние занятые клетки должны принадлежать одному слову вдоль этой оси (иначе касание)
    for (y, x), o in owner.items():
        for d, (dy, dx) in STEP.items():
            nb = owner.get((y + dy, x + dx))
            if nb and not (d in o and d in nb and o[d] == nb[d]):
                errs.append(f'касание слов у клетки {(y, x)}')
    # каждое слово пересекается, все связаны
    adj = {k: set() for k in range(len(entries))}
    for o in owner.values():
        if len(o) == 2:
            a, b = o.values()
            adj[a].add(b)
            adj[b].add(a)
    for k, nb in adj.items():
        if not nb:
            errs.append(f'{words_by_id[entries[k]["cogneme_id"]]} ни с чем не пересекается')
    seen, stack = {0}, [0]
    while stack:
        for n in adj[stack.pop()] - seen:
            seen.add(n)
            stack.append(n)
    if len(seen) != len(entries):
        errs.append('слова не связаны в одно целое')
    # нумерация: слева направо, сверху вниз; общий номер для общей начальной клетки
    starts = sorted({(e['row'], e['col']) for e in entries})
    for e in entries:
        if e['number'] != starts.index((e['row'], e['col'])) + 1:
            errs.append(f'неверный номер у {words_by_id[e["cogneme_id"]]}')
    return errs


# ---------- PDF ----------

W, H = fitz.paper_size('a4-l')
FONT = os.path.join(os.environ.get('WINDIR', 'C:/Windows'), 'Fonts', 'arial.ttf')
FONT_B = os.path.join(os.environ.get('WINDIR', 'C:/Windows'), 'Fonts', 'arialbd.ttf')
AUTHORS = 'Тахиров Б.И., Чахкиев Б.Р.'
DISCIPLINE = 'Проектирование веб-сервисов'
F_REG, F_BOLD = fitz.Font(fontfile=FONT), fitz.Font(fontfile=FONT_B)


def wrap(text, font, size, width):
    lines, cur = [], ''
    for word in text.split():
        trial = (cur + ' ' + word).strip()
        if font.text_length(trial, size) <= width or not cur:
            cur = trial
        else:
            lines.append(cur)
            cur = word
    if cur:
        lines.append(cur)
    return lines


def text(page, x, y, s, size, bold=False, color=(0, 0, 0)):
    page.insert_text((x, y), s, fontsize=size, fontname='ab' if bold else 'ar', color=color)


def draw_page(doc, cw, cog, with_answers):
    page = doc.new_page(width=W, height=H)
    page.insert_font(fontname='ar', fontfile=FONT)
    page.insert_font(fontname='ab', fontfile=FONT_B)
    m = 36
    no = cw['crossword_no']
    kind = 'с ответами' if with_answers else 'без ответов'
    text(page, m, m + 4, f'ОБУЧАЮЩИЙ ТЕМАТИЧЕСКИЙ КРОССВОРД · {no} ИЗ 5 · {kind.upper()}', 8, True, (0.3, 0.3, 0.3))
    text(page, m, m + 30, f'{cw["title"]} · {no}', 22, True)
    text(page, m, m + 48, f'Дисциплина: {DISCIPLINE} · 10 слов', 10, False, (0.3, 0.3, 0.3))

    # поле
    top, grid_w, grid_h = m + 66, 330, H - (m + 66) - 60
    cell = min(grid_w / cw['cols'], grid_h / cw['rows'], 24)
    letters, starts = {}, {}
    for e in cw['entries']:
        word = cog[e['cogneme_id']]['word']
        for i, yx in enumerate(cells(word, e['row'], e['col'], e['direction'])):
            letters[yx] = word[i]
        starts[(e['row'], e['col'])] = e['number']
    for (y, x), ch in letters.items():
        r = fitz.Rect(m + x * cell, top + y * cell, m + (x + 1) * cell, top + (y + 1) * cell)
        page.draw_rect(r, color=(0, 0, 0), width=0.6)
        if (y, x) in starts:
            text(page, r.x0 + 1.5, r.y0 + 7, str(starts[(y, x)]), 6.5)
        if with_answers:
            size = cell * 0.55
            tw = F_BOLD.text_length(ch, size)
            text(page, r.x0 + (cell - tw) / 2, r.y1 - cell * 0.28, ch, size, True)

    # вопросы: одна колонка, а если не помещается — две
    x0 = m + cw['cols'] * cell + 28
    blocks = []  # (заголовок или None, номер, строки, ответ)
    for d, head in (('across', 'ПО ГОРИЗОНТАЛИ'), ('down', 'ПО ВЕРТИКАЛИ')):
        items = sorted((e for e in cw['entries'] if e['direction'] == d), key=lambda e: e['number'])
        for k, e in enumerate(items):
            c = cog[e['cogneme_id']]
            body = f'{c["clue"]} ({len(c["word"])})' + (f' — {c["word"]}' if with_answers else '')
            blocks.append((head if k == 0 else None, e['number'], body, c['word']))
    size, lead, bottom = 11, 13.2, H - m - 24
    for ncols in (1, 2):
        colw = (W - m - x0 - (ncols - 1) * 16) / ncols
        laid = [(h, n, wrap(body, F_REG, size, colw - 20), word) for h, n, body, word in blocks]
        heights = [(lead + 6 if h else 0) + len(lines) * lead + 4 for h, _, lines, _ in laid]
        if ncols == 1 and top + sum(heights) <= bottom:
            break
        if ncols == 2:
            split, acc = len(laid), 0
            for i, hgt in enumerate(heights):  # первая колонка — пока помещается
                if top + acc + hgt > bottom:
                    split = i
                    break
                acc += hgt
            if top + sum(heights[split:]) > bottom:
                sys.exit(f'кроссворд {no}: вопросы не помещаются на страницу')
    col, y = 0, top + 4
    for i, (head, n, lines, word) in enumerate(laid):
        if ncols == 2 and i == split:
            col, y = 1, top + 4
        cx = x0 + col * (colw + 16)
        if head:
            text(page, cx, y, head, 9, True, (0.3, 0.3, 0.3))
            y += lead + 6
        text(page, cx, y, str(n), size, True)
        for line in lines:
            if with_answers and line.endswith(word):
                pre = line[: -len(word)]
                text(page, cx + 20, y, pre, size)
                text(page, cx + 20 + F_REG.text_length(pre, size), y, word, size, True)
            else:
                text(page, cx + 20, y, line, size)
            y += lead
        y += 4
    page.draw_line((m, H - m - 14), (W - m, H - m - 14), color=(0.6, 0.6, 0.6), width=0.5)
    text(page, m, H - m, f'Авторы: {AUTHORS}', 9, True)


def main():
    cog = {c['cogneme_id']: c for c in json.load(open(os.path.join(ROOT, 'data', '02_cognemes.json'),
                                                       encoding='utf-8'))['cognemes']}
    ids = [i for _, group in CROSSWORDS for i in group]
    assert sorted(ids) == list(range(1, 51)), 'каждая когнема должна входить ровно в один кроссворд'
    words_by_id = {i: c['word'] for i, c in cog.items()}
    rnd = random.Random(SEED)
    result = []
    for no, (title, group) in enumerate(CROSSWORDS, 1):
        ids_by_word = {cog[i]['word']: i for i in group}
        grid, placed = best_layout(list(ids_by_word), rnd)
        entries, h, w = number_entries(placed, ids_by_word, grid)
        cw = {'crossword_no': no, 'title': title, 'rows': h, 'cols': w, 'entries': entries}
        errs = validate(cw, words_by_id)
        if errs:
            sys.exit(f'кроссворд {no}: ' + '; '.join(errs))
        result.append(cw)
        print(f'{no}. {title}: поле {h}×{w}')
    with open(os.path.join(ROOT, 'data', '04_crosswords.json'), 'w', encoding='utf-8') as f:
        json.dump({'crosswords': result}, f, ensure_ascii=False, indent=2)
        f.write('\n')
    doc = fitz.open()
    for with_answers in (False, True):
        for cw in result:
            draw_page(doc, cw, cog, with_answers)
    doc.save(os.path.join(ROOT, 'data', '04_crosswords.pdf'))
    print('сохранено: data/04_crosswords.json, data/04_crosswords.pdf')


if __name__ == '__main__':
    main()
