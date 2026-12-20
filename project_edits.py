"""In-memory, atomic drafts for the project editor. No files or Tk are accessed."""
import copy
import ntpath

import lr_duplicates
import project_model
import quantity_validation
from project_schema import COL


def symbol_path(value):
    text = str(value or '').strip()
    if len(text) >= 2 and text[0] == text[-1] == '"':
        text = text[1:-1].strip()
    if not text:
        return ''
    if not ntpath.isabs(text) or ntpath.splitext(text)[1].lower() != '.sym':
        raise ValueError('Укажите полный путь к файлу .sym, не папку и не относительный путь.')
    if '\x00' in text:
        raise ValueError('Путь SYM содержит недопустимый символ.')
    return ntpath.normpath(text)


def path_key(value):
    return ntpath.normcase(ntpath.normpath(value)) if value else ''


def model_signature(groups, meta):
    return (id(groups), id(meta),
            tuple((key, id(rows), tuple(id(item) for item in rows)) for key, rows in groups.items()),
            tuple((key, id(info)) for key, info in meta.get('group_info', {}).items()))


class ProjectEditDraft:
    def __init__(self, groups, meta, project_name):
        self.source_signature = model_signature(groups, meta)
        self.groups, self.meta = copy.deepcopy((groups, meta))
        self.project_name = project_name
        self.original_groups, self.original_meta = copy.deepcopy((groups, meta))
        self.symbol_rows, self.moved_rows, self.sheet_groups = set(), set(), set()
        self._items = {item['row_id']: item for rows in self.groups.values() for item in rows}

    def items(self):
        return self._items

    def position(self, row_id):
        item = self._items.get(row_id)
        if item is None:
            raise ValueError('Позиция больше не существует в списке изменений.')
        return item

    def set_position(self, row_id, qty, path, note='', target=None, confirm_path=False):
        item = self.position(row_id)
        checked = quantity_validation.validate_quantity(qty)
        if not checked['valid']:
            raise ValueError(checked['error'])
        path = symbol_path(path)
        # Validate the entire move before editing any quantity/path/note.
        if target and target != item['group_key']:
            self.move([row_id], target)
        if checked['value'] != str(item.get('qty') or '') or not item.get('qty_valid'):
            sources = item.get('qty_sources') or []
            row = item.get('flat_row') or (sources[0].get('row') if sources else None) or 1
            item.setdefault('original_qty_sources', copy.deepcopy(sources))
            item['qty_sources'] = [{'row': row, 'qty_col': COL['Количество, шт.'] + 1, 'qty_raw': str(qty),
                                    'qty_value': checked['value'], 'qty_valid': True,
                                    'qty_error': '', 'qty_edited': True, 'normalized': True}]
            quantity_validation.refresh_item_quantities([item])
        old_path = item.get('confirmed_path') or item.get('project_path') or item.get('server_path') or ''
        if path_key(path) != path_key(old_path) or confirm_path:
            self.set_symbol(row_id, path)
        item['note'] = str(note or '').strip()
        return item

    def set_symbol(self, row_id, value):
        path = symbol_path(value)
        item = self.position(row_id)
        name = ntpath.splitext(ntpath.basename(path))[0] if path else ''
        if path:
            item.setdefault('_symbol_lookup_before', item.get('lookup_name') or '')
            item.pop('lookup_name', None)
        elif item.get('_symbol_lookup_before'):
            item['lookup_name'] = item['_symbol_lookup_before']
        item.update(confirmed_path=path, project_path=path, confirmed_name=name,
                    server_path='', server_name='', found_path=None,
                    resolution_state='pending', resolution_result={},
                    status='Будет проверен после применения' if path else 'SYM не выбран',
                    attributes={}, attributes_error='', attributes_stamp=None,
                    attributes_stale=True, _manual_link_pending=bool(path))
        # Keep merged provenance: clearing its selection requires a common SYM again.
        self.symbol_rows.add(row_id)
        return item

    def move(self, row_ids, target):
        row_ids = list(row_ids)
        moved = project_model.move_positions(self.groups, self.meta, row_ids, target)
        self.moved_rows.update(item['row_id'] for item in moved)
        for group, _code, members in project_model.duplicate_batches(self.groups):
            if group == target and any(item['row_id'] in row_ids for item in members):
                for item in members:
                    item['duplicate_decision'] = 'pending'
        return moved

    def set_group(self, key, name, x, y, tti, film, name_source=None):
        if key not in self.groups:
            raise ValueError('Группа больше не существует.')
        x = project_model.positive_number(x, 'Сторона X листа')
        y = project_model.positive_number(y, 'Сторона Y листа')
        name = project_model.validate_rns_name(name)
        self._unique_name(key, name)
        if name_source not in (None, 'auto', 'manual'):
            raise ValueError('Неизвестный источник имени RNS.')
        info = self.meta['group_info'][key]
        original = dict(info)
        info.update(sheet_x=max(x, y), sheet_y=min(x, y),
                    sheet_size_found=True, sheet_size_status='found',
                    sheet_size_text=project_model.size_text(max(x, y), min(x, y)),
                    tti=bool(tti), film=bool(film))
        if info != original:
            self.sheet_groups.add(key)
        if name != self.meta['rns_names'].get(key) or name_source is not None:
            self.rename(key, name, name_source or 'manual')
        return info

    def rename(self, key, name, source='manual'):
        if key not in self.groups:
            raise ValueError('Группа больше не существует.')
        name = project_model.validate_rns_name(name)
        state = project_model.make_rns_name_state(name, source)
        self._unique_name(key, name)
        self.meta['rns_names'][key] = name
        self.meta.setdefault('rns_name_state', {})[key] = state
        return name

    def _unique_name(self, key, name):
        for other, existing in self.meta.get('rns_names', {}).items():
            if other != key and ntpath.normcase(existing) == ntpath.normcase(name):
                raise ValueError('Это имя RNS уже назначено другой группе.')

    def subgroup(self, source, x, y, tti, film):
        key = project_model.create_subgroup(self.groups, self.meta, source, x, y, tti, film)
        project_model.ensure_rns_names(self.groups, self.meta, self.project_name)
        return key

    def decide_duplicates(self, row_id, action):
        item = self.position(row_id)
        key, code = item['group_key'], project_model.drawing_code(item['excel_name'])
        members = [other for other in self.groups[key]
                   if project_model.drawing_code(other['excel_name']) == code]
        if len(members) < 2:
            raise ValueError('У выбранной позиции нет повторов в этой группе.')
        stable_id = members[0]['row_id']
        chosen = lr_duplicates.decide(self.groups, key, members, action)
        if action == 'merge':
            merged = chosen[0]
            merged['row_id'] = stable_id
            merged['project_path'] = ''
            merged.pop('lookup_name', None)
            merged.pop('_symbol_lookup_before', None)
            merged.pop('_manual_link_pending', None)
            merged.pop('link_persisted', None)
            self.symbol_rows.add(stable_id)
            self._items = {row['row_id']: row for rows in self.groups.values() for row in rows}
        return chosen

    def changes(self):
        old = {item['row_id']: item for rows in self.original_groups.values() for item in rows}
        new = self.items()
        rows = {row_id for row_id in set(old).union(new) if old.get(row_id) != new.get(row_id)}
        groups = {key for key in set(self.original_groups).union(self.groups)
                  if self.original_groups.get(key) != self.groups.get(key)
                  or self.original_meta.get('group_info', {}).get(key) != self.meta.get('group_info', {}).get(key)
                  or self.original_meta.get('rns_names', {}).get(key) != self.meta.get('rns_names', {}).get(key)
                  or self.original_meta.get('rns_name_state', {}).get(key) != self.meta.get('rns_name_state', {}).get(key)}
        return rows, groups

    def check_rows(self):
        rows = self.symbol_rows | self.moved_rows
        rows.update(item['row_id'] for key in self.sheet_groups for item in self.groups[key])
        return rows.intersection(self.items())

    def validate(self):
        names = [ntpath.normcase(project_model.validate_rns_name(self.meta['rns_names'].get(key))) for key in self.groups]
        if len(set(names)) != len(names):
            raise ValueError('У нескольких групп одинаковое имя RNS.')
        return self.changes()
