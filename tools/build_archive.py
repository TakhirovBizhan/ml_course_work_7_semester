"""Задание 7: собирает архив единой структуры Тахиров_Чахкиев.zip (README.md, data, code, figures, report).

Программы копируются в code/ под именами с номером задания (требование методички); импорты и пути в них
переписываются под новые имена.

Запуск из корня репозитория:  python tools/build_archive.py
"""
import os
import re
import shutil
import zipfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
NAME = 'Тахиров_Чахкиев'
BUILD = os.path.join(ROOT, 'build', NAME)

CODE = {
    'build_questions_table.py': '02_question_tables.py',
    'build_split_tables.py': '02_split_question_tables.py',
    'clues_data.py': '02_llm_clue_variants.py',
    'build_cognemes.py': '02_build_cognemes.py',
    'build_annotation_tables.py': '03_annotation_tables.py',
    'export_annotations.py': '03_export_annotations.py',
    'build_clue_base_tables.py': '03_clue_base_tables.py',
    'build_crosswords.py': '04_build_crosswords.py',
    'make_figures.py': '07_figures_and_agreement.py',
}
DATA = ['02_cognemes.json', '03_annotations_1.csv', '03_annotations_2.csv', '04_crosswords.json', '04_crosswords.pdf']
REPORT = ['Записка.docx', 'Записка.pdf', 'Доклад.docx', 'Презентация.pptx']

README = """# Когнитивный эксперимент: обучающие кроссворды по дисциплине «Проектирование веб-сервисов»

Курсовой проект по дисциплине «Обработка естественного языка и машинный анализ текстов», 7 семестр, 2026.
Вариант 1 (исследовательский). Уровень выполнения – задания 1–4 и 7 (оценка «удовлетворительно»).

**Авторы:** Тахиров Б.И., Чахкиев Б.Р., группа 231-323, Московский политехнический университет.
**Руководители:** Филиппович Ю.Н., Филиппович В.А.

## Дисциплина и материалы

«Проектирование веб-сервисов»:
- направление 09.03.01 «Информатика и вычислительная техника», 6 семестр;
- курс «ПВС 26 (Веб)» в ЛМС.

Материалы, из которых отбирались термины:
- лекции 1–4: введение в веб-сервисы, сбор и анализ требований, описание бизнес-процессов, диаграммы вариантов использования;
- задания лабораторных работ 1–8: требования, бизнес-процессы и Use Case, архитектура, модель данных, SOAP, GraphQL, gRPC, тестирование.

## Состав архива

```
{name}/
├── README.md
├── data/
│   ├── 02_cognemes.json          картотека 50 когнем с полем clue_base (json-1, задания 2 и 3)
│   ├── 03_annotations_1.csv      разметка Тахирова Б.И. (csv-1, задание 3)
│   ├── 03_annotations_2.csv      разметка Чахкиева Б.Р. (csv-2, задание 3)
│   ├── 04_crosswords.json        расположение слов в 5 кроссвордах (json-2, задание 4)
│   └── 04_crosswords.pdf         5 кроссвордов без ответов, затем 5 с ответами (задание 4)
├── code/
│   ├── 02_question_tables.py     таблица для составления формул смысла (цитаты из курса, варианты модели)
│   ├── 02_split_question_tables.py  та же таблица, разделенная между соавторами
│   ├── 02_llm_clue_variants.py   варианты формул, предложенные моделью, и цитаты из материалов курса
│   ├── 02_build_cognemes.py      сборка data/02_cognemes.json из рабочих таблиц и проверка требований
│   ├── 03_annotation_tables.py   таблицы для независимой разметки
│   ├── 03_export_annotations.py  выгрузка разметки в csv-1 и csv-2 с проверкой
│   ├── 03_clue_base_tables.py    таблицы для базовых формул смысла
│   ├── 04_build_crosswords.py    раскладка, проверка правил, 04_crosswords.json и 04_crosswords.pdf
│   └── 07_figures_and_agreement.py  рисунки и согласие разметчиков (доля совпадений, каппа Коэна)
├── figures/
│   ├── 02_*.png                  темы, способы задания смысла, функции
│   ├── 03_*.png                  виды когнем у разметчиков, таблица сопряженности
│   └── 04_*.png                  кроссворды 1–5, виды когнем по кроссвордам
└── report/
    ├── Записка.docx, Записка.pdf расчетно-пояснительная записка
    ├── Доклад.docx               доклад
    └── Презентация.pptx          презентация
```

## Модели и даты

Языковая модель использовалась только для вариантов формул смысла (вариант 2 методических рекомендаций):
- модель – Claude Opus 5.5 (`claude-opus-5-5`, Anthropic), приложение Claude Code;
- дата обращения – 19.12.2026;
- по 1 варианту формулы на термин;
- использовано для 11 когнем из 50 (`clue_origin = «с помощью LLM»`).

Функция, разметка и базовые формулы смысла определены соавторами без обращения к моделям. Задания 5 и 6 не выполнялись, поэтому файлов `05_llm_classification.csv` и `06_llm_solving.csv` нет.

Даты:
- разметка – 19.12.2026;
- проверка кроссвордов разгадыванием – 19.12.2026.

## Как воспроизвести

Python 3.12, библиотеки openpyxl 3.1.5, PyMuPDF 1.28, matplotlib 3.10. Запуск из корня архива:

```
python code/04_build_crosswords.py        # кроссворды из data/02_cognemes.json
python code/07_figures_and_agreement.py   # рисунки и согласие разметчиков
```

`02_build_cognemes.py`, `03_export_annotations.py` и программы, создающие таблицы, читают рабочие таблицы Excel. Эти таблицы хранятся в репозитории проекта, а в архив не входят: в `data` по требованиям кладутся только итоговые данные.

## Известные ограничения

- Разметку выполняли два человека. Согласие слабое: каппа Коэна по виду когнемы 0,131. Расхождения систематические – разметчики по-разному учитывают значения слова за пределами дисциплины.
- В разметке одного соавтора после выгрузки исправлены две опечатки выбора значения (СПЕЦИФИКАЦИЯ, ДИАГРАММА). Расхождения между соавторами не исправлялись.
- При разгадывании кроссвордов не фиксировалось, угадано слово сразу по вопросу или по буквам пересечений.
- Модель для вариантов формул предлагала по одному варианту на термин, а не несколько.
"""


def copy_code():
    os.makedirs(os.path.join(BUILD, 'code'))
    old_mod = {os.path.splitext(k)[0]: os.path.splitext(v)[0] for k, v in CODE.items()}
    for src, dst in CODE.items():
        s = open(os.path.join(ROOT, 'tools', src), encoding='utf-8').read()
        # модули с цифрой в начале имени импортируются через importlib
        for old, new in old_mod.items():
            s = re.sub(rf'^from {old} import (\w+)(.*)$',
                       rf"\1 = importlib.import_module('{new}').\1\2", s, flags=re.M)
        if 'importlib.import_module' in s and 'import importlib' not in s:
            s = s.replace('import os\n', 'import importlib\nimport os\n', 1)
        pat = '|'.join(re.escape(k) for k in CODE)
        s = re.sub(rf'(?:tools/)?\b({pat})', lambda m: 'code/' * m.group(0).startswith('tools/') + CODE[m.group(1)], s)
        s = s.replace('tools/', 'code/')
        open(os.path.join(BUILD, 'code', dst), 'w', encoding='utf-8').write(s)


def main():
    if os.path.exists(BUILD):
        shutil.rmtree(BUILD)
    os.makedirs(BUILD)
    open(os.path.join(BUILD, 'README.md'), 'w', encoding='utf-8').write(README.replace('{name}', NAME))
    os.makedirs(os.path.join(BUILD, 'data'))
    for f in DATA:
        shutil.copy(os.path.join(ROOT, 'data', f), os.path.join(BUILD, 'data', f))
    copy_code()
    shutil.copytree(os.path.join(ROOT, 'figures'), os.path.join(BUILD, 'figures'))
    os.makedirs(os.path.join(BUILD, 'report'))
    for f in REPORT:
        shutil.copy(os.path.join(ROOT, 'report', f), os.path.join(BUILD, 'report', f))
    out = os.path.join(ROOT, 'build', f'{NAME}.zip')
    with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as z:
        for d, _, files in os.walk(BUILD):
            for f in sorted(files):
                full = os.path.join(d, f)
                z.write(full, os.path.relpath(full, os.path.dirname(BUILD)))
    print('сохранено:', out, f'{os.path.getsize(out) // 1024} КБ')


if __name__ == '__main__':
    main()
