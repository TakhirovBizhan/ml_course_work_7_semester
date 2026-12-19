"""Рисунки для записки (папка figures) и согласие разметчиков (доля совпадений, каппа Коэна).

Запуск из корня репозитория:  python tools/make_figures.py
"""
import csv
import json
import os
from collections import Counter

import fitz
import matplotlib

matplotlib.use('Agg')
import matplotlib.pyplot as plt  # noqa: E402

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
FIG = os.path.join(ROOT, 'figures')
INK, INK2, GRID = '#191919', '#666666', '#e6e6e6'
S1, S2, S3, S4 = '#257de0', '#f47230', '#00b894', '#f2a600'
KINDS = [('полная', 'однозначная'), ('полная', 'неоднозначная'), ('неполная', 'однозначная'),
         ('неполная', 'неоднозначная'), ('неполная', 'неизученная')]
KIND_LABEL = {k: f'{k[0]} + {k[1]}' for k in KINDS}
KIND_COLOR = dict(zip(KINDS, [S1, S2, S3, S4, '#ee7fac']))

plt.rcParams.update({'font.family': 'Arial', 'font.size': 10, 'axes.edgecolor': INK2, 'axes.labelcolor': INK,
                     'xtick.color': INK2, 'ytick.color': INK2, 'axes.spines.top': False,
                     'axes.spines.right': False, 'figure.dpi': 200})


def load():
    cog = {c['cogneme_id']: c for c in json.load(open(os.path.join(ROOT, 'data', '02_cognemes.json'),
                                                       encoding='utf-8'))['cognemes']}
    ann = [{int(r['cogneme_id']): (r['completeness'], r['definiteness']) for r in
            csv.DictReader(open(os.path.join(ROOT, 'data', f'03_annotations_{n}.csv'), encoding='utf-8'),
                           delimiter=';')} for n in (1, 2)]
    cws = json.load(open(os.path.join(ROOT, 'data', '04_crosswords.json'), encoding='utf-8'))['crosswords']
    return cog, ann, cws


def hbar(counter, order, path, xlabel, color=S1, width=6.3):
    labels = [k for k in order if counter.get(k)]
    vals = [counter[k] for k in labels]
    fig, ax = plt.subplots(figsize=(width, 0.38 * len(labels) + 0.7))
    ax.barh(labels[::-1], vals[::-1], color=color, height=0.6)
    for y, v in enumerate(vals[::-1]):
        ax.text(v + 0.3, y, str(v), va='center', color=INK, fontsize=9)
    ax.set_xlabel(xlabel)
    ax.xaxis.grid(True, color=GRID)
    ax.set_axisbelow(True)
    ax.set_xlim(0, max(vals) * 1.12)
    fig.tight_layout()
    fig.savefig(path)
    plt.close(fig)


def main():
    os.makedirs(FIG, exist_ok=True)
    cog, ann, cws = load()
    topics = list(dict.fromkeys(c['topic'] for c in cog.values()))
    hbar(Counter(c['topic'] for c in cog.values()), topics, os.path.join(FIG, '02_cognemes_by_topic.png'), 'Число когнем')

    # способы задания смысла: самостоятельно / с помощью LLM (сложенные столбцы)
    methods = [m for m, _ in Counter(c['sense_method'] for c in cog.values()).most_common()]
    own = Counter(c['sense_method'] for c in cog.values() if c['clue_origin'] == 'самостоятельно')
    llm = Counter(c['sense_method'] for c in cog.values() if c['clue_origin'] != 'самостоятельно')
    fig, ax = plt.subplots(figsize=(6.3, 0.38 * len(methods) + 1.0))
    ys = list(range(len(methods)))[::-1]
    ax.barh(ys, [own[m] for m in methods], color=S1, height=0.6, label='самостоятельно', edgecolor='white', linewidth=1)
    ax.barh(ys, [llm[m] for m in methods], left=[own[m] for m in methods], color=S2, height=0.6,
            label='с помощью LLM', edgecolor='white', linewidth=1)
    for y, m in zip(ys, methods):
        ax.text(own[m] + llm[m] + 0.3, y, str(own[m] + llm[m]), va='center', color=INK, fontsize=9)
    ax.set_yticks(ys, methods)
    ax.set_xlabel('Число когнем')
    ax.xaxis.grid(True, color=GRID)
    ax.set_axisbelow(True)
    ax.legend(frameon=False, loc='lower right')
    fig.tight_layout()
    fig.savefig(os.path.join(FIG, '02_sense_methods.png'))
    plt.close(fig)

    hbar(Counter(c['function'] for c in cog.values()), ['общеизвестное', 'профессиональное', 'узкоспециальное'],
         os.path.join(FIG, '02_functions.png'), 'Число когнем')

    # виды когнем у разметчиков
    fig, ax = plt.subplots(figsize=(6.3, 2.9))
    kinds = [k for k in KINDS if any(k in a.values() for a in ann)]
    names = ['Тахиров Б.И.', 'Чахкиев Б.Р.']
    w = 0.38
    for j, (a, col) in enumerate(zip(ann, [S1, S2])):
        cnt = Counter(a.values())
        xs = [i + (j - 0.5) * w for i in range(len(kinds))]
        ax.bar(xs, [cnt[k] for k in kinds], width=w - 0.04, color=col, label=names[j])
        for x, k in zip(xs, kinds):
            ax.text(x, cnt[k] + 0.6, str(cnt[k]), ha='center', color=INK, fontsize=9)
    ax.set_xticks(range(len(kinds)), [KIND_LABEL[k].replace(' + ', ' +\n') for k in kinds])
    ax.set_ylabel('Число когнем')
    ax.yaxis.grid(True, color=GRID)
    ax.set_axisbelow(True)
    ax.legend(frameon=False)
    fig.tight_layout()
    fig.savefig(os.path.join(FIG, '03_kinds_by_annotator.png'))
    plt.close(fig)

    # таблица сопряжённости видов
    m = [[sum(1 for i in cog if ann[0][i] == r and ann[1][i] == c) for c in kinds] for r in kinds]
    fig, ax = plt.subplots(figsize=(6.3, 3.6))
    ax.imshow(m, cmap='Blues', vmin=0, vmax=max(max(r) for r in m) * 1.15)
    for r in range(len(kinds)):
        for c in range(len(kinds)):
            v = m[r][c]
            ax.text(c, r, str(v), ha='center', va='center', fontsize=10,
                    color='white' if v > 12 else INK, fontweight='bold' if r == c else 'normal')
    short = [KIND_LABEL[k].replace('неоднозначная', 'неоднозн.').replace('однозначная', 'однозн.') for k in kinds]
    ax.set_xticks(range(len(kinds)), [s.replace(' + ', '\n+ ') for s in short], fontsize=8.5)
    ax.set_yticks(range(len(kinds)), short, fontsize=8.5)
    ax.set_xlabel('Чахкиев Б.Р.')
    ax.set_ylabel('Тахиров Б.И.')
    for s in ax.spines.values():
        s.set_visible(False)
    fig.tight_layout()
    fig.savefig(os.path.join(FIG, '03_agreement_matrix.png'))
    plt.close(fig)

    # виды когнем по кроссвордам (у каждого разметчика)
    fig, axes = plt.subplots(1, 2, figsize=(6.3, 2.9), sharey=True)
    for j, ax in enumerate(axes):
        bottom = [0] * len(cws)
        for k in kinds:
            vals = [sum(1 for e in cw['entries'] if ann[j][e['cogneme_id']] == k) for cw in cws]
            ax.bar(range(1, 6), vals, bottom=bottom, color=KIND_COLOR[k], width=0.6, edgecolor='white',
                   linewidth=1, label=KIND_LABEL[k])
            bottom = [b + v for b, v in zip(bottom, vals)]
        ax.set_title(names[j], fontsize=10, color=INK)
        ax.set_xticks(range(1, 6))
        ax.set_xlabel('Кроссворд')
    axes[0].set_ylabel('Число когнем')
    h, lab = axes[0].get_legend_handles_labels()
    fig.legend(h, lab, loc='lower center', ncol=2, frameon=False, fontsize=8.5)
    fig.tight_layout(rect=(0, 0.17, 1, 1))
    fig.savefig(os.path.join(FIG, '04_kinds_by_crossword.png'))
    plt.close(fig)

    # изображения кроссвордов (вариант с ответами)
    doc = fitz.open(os.path.join(ROOT, 'data', '04_crosswords.pdf'))
    for k in range(5):
        doc[5 + k].get_pixmap(dpi=150).save(os.path.join(FIG, f'04_crossword_{k + 1}.png'))
    print('рисунки сохранены в figures/')
    agreement(cog, ann)


def kappa(x, y):
    n = len(x)
    po = sum(a == b for a, b in zip(x, y)) / n
    cx, cy = Counter(x), Counter(y)
    pe = sum(cx[k] * cy[k] for k in set(x) | set(y)) / n / n
    return po, (po - pe) / (1 - pe) if pe < 1 else 1.0


def agreement(cog, ann):
    ids = sorted(cog)
    for name, f in (('полнота', lambda k: k[0]), ('определённость', lambda k: k[1]), ('вид', lambda k: k)):
        po, k = kappa([f(ann[0][i]) for i in ids], [f(ann[1][i]) for i in ids])
        print(f'{name}: совпадение {po:.3f}, каппа Коэна {k:.3f}')


if __name__ == '__main__':
    main()
