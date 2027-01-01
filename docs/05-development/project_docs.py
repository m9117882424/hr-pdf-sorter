"""Handbook assertions extracted from project sources."""
from freshness import read, require

RULES = {'api': ('ru_decont_fast.py',
         ['add_argument("--excel", required=True)',
          'add_argument("--pdf-dir"',
          'add_argument("--workers", type=int, default=3)'],
         'Для ускоренной сверки укажите `--excel` и при необходимости `--pdf-dir`. Параметр `--workers` '
         'по умолчанию равен 3.',
         ['ru_decont.py', 'docs/SCRIPTS.md']),
 'guides': ('sort_payment_pdfs.py',
            ['"--move"', 'action="store_true"', '"--dir"'],
            'Сначала выполните пробный просмотр с `--dir` на копии данных. Параметр `--move` включает '
            'перемещение файлов.',
            ['docs/SCRIPTS.md']),
 'ops': ('ru_decont_fast.py',
         ['RU_decont_unmatched_report.csv', 'excel_path.with_name('],
         'Проверьте файл `RU_decont_unmatched_report.csv` рядом с книгой Excel. Разберите '
         'несопоставленные PDF вручную.',
         ['ru_decont.py', 'compare_ru_decont.bat'])}


WATCH = {area: [item[0], *item[3]] for area, item in RULES.items()}


def facts():
    blocks = {}
    for area, (path, fragments, paragraph, _) in RULES.items():
        source = read(path)
        for fragment in fragments:
            require(fragment in source, f"{area}: {path} no longer matches {fragment!r}")
        blocks[area] = paragraph
    return blocks
