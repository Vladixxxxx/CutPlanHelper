"""Canonical working-Excel schema, without file, Tk or openpyxl dependencies.

COL uses Python's zero-based indices. Add one only when constructing an Excel
cell address; coordinates retained from source workbooks must not be rewritten.
"""
SCHEMA = 'CutPlanHelper.project-list.v1'
META_SHEET = '_CutPlanMeta'
HEADERS = [
    '№', 'Группа RNS', 'Номенклатура (Материал)', 'Толщина, мм',
    'Формат листа, мм', 'Плёнка', 'ТТИ', 'Файл RNS', 'LR исходный',
    'LR исправленный', 'Извещение', 'Выбранный SYM', 'Количество, шт.',
    'X, мм', 'Y, мм', 'Площадь, мм²', 'Приоритет', 'Ориентация',
    'Статус', 'Замечание', 'Идентификатор позиции', 'Путь SYM', 'Исходные позиции',
]
COL = {name: index for index, name in enumerate(HEADERS)}
