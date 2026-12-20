"""Read-only diagnosis of saved RNS names; never opens SYM/RNS or writes the project."""
import hashlib
import json
from pathlib import Path
import sys

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
import openpyxl
import project_excel
import project_model


def inspect(path):
    path = Path(path).resolve()
    before = hashlib.sha256(path.read_bytes()).hexdigest()
    book = openpyxl.load_workbook(str(path), read_only=False, data_only=False)
    try:
        sheet = book['Перечень']
        headers = [cell.value for cell in sheet[1]]
        name_col, group_col = headers.index('Файл RNS') + 1, headers.index('Группа RNS') + 1
        visible = {}
        for row in sheet.iter_rows(min_row=2):
            label = str(row[group_col - 1].value or '')
            visible.setdefault(label, set()).add(str(row[name_col - 1].value or ''))
        records = [json.loads(row[1].value) for row in book[project_excel.META_SHEET].iter_rows()
                   if row[0].value == 'group']
        workbook = {'sheets': book.sheetnames, 'rows': sheet.max_row, 'columns': sheet.max_column,
                    'merged_ranges': [str(value) for value in sheet.merged_cells.ranges],
                    'formula_cells': [cell.coordinate for row in sheet.iter_rows() for cell in row if cell.data_type == 'f']}
    finally:
        book.close()
    groups, count, launch, meta = project_excel.read_project_excel(str(path))
    entries = []
    for record in records:
        key = record['key']
        info = meta['group_info'][key]
        code = str(info.get('thick') or '0') + project_model.RNS_MATERIAL_SUFFIXES.get(info.get('family'), '')
        old = '%s -%s -%s -%s -%s.rns' % (path.parent.name, code,
                    info.get('sheet_size_text') or 'SIZE-UNKNOWN',
                    'TTI' if info.get('tti') else 'noTTI', 'foil' if info.get('film') else 'nofoil')
        entries.append({'label': record['label'], 'key': key, 'positions': len(groups[key]),
                        'hidden_name': record.get('rns_name'), 'visible_names': sorted(visible.get(str(record['label']), set())),
                        'loaded_name': meta['rns_names'][key], 'matches_old_auto_template': meta['rns_names'][key].casefold() == old.casefold(),
                        'new_suggestion': project_model.default_rns_name(path.parent.name, info),
                        'stored_name_state': record.get('rns_name_state'),
                        'sheet': info.get('sheet_size_text'), 'family': info.get('family'),
                        'thick': info.get('thick'), 'tti': info.get('tti'), 'film': info.get('film')})
    project_model.ensure_rns_names(groups, meta, path.parent.name)
    after = hashlib.sha256(path.read_bytes()).hexdigest()
    assert before == after
    return {'path': str(path), 'sha256': before, 'unchanged': before == after,
            'launch': launch, 'positions': count, 'workbook': workbook, 'groups': entries,
            'names_after_ensure': list(meta['rns_names'].values()),
            'source_file': meta.get('source_file'), 'source_fingerprint': meta.get('source_fingerprint')}


if __name__ == '__main__':
    result = inspect(sys.argv[1])
    if len(sys.argv) > 2:
        Path(sys.argv[2]).write_text(json.dumps(result, ensure_ascii=False, indent=2) + '\n', encoding='utf-8')
    print(json.dumps(result, ensure_ascii=False, indent=2))
