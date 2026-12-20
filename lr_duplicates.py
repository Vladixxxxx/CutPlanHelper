"""Explicit, group-local LR decisions. Original quantity sources are never copied away."""
import copy
import project_model
import quantity_validation


def find_batches(groups):
    return project_model.duplicate_batches(groups)


def decide(groups, group, members, action):
    if action not in ('keep', 'merge'):
        raise ValueError('Неизвестное решение повторов.')
    items = groups[group]
    if len(members) < 2 or any(not any(item is current for current in items) for item in members):
        raise ValueError('Объединение разрешено только внутри одной исходной группы.')
    if len({project_model.drawing_code(item.get('excel_name') or item['part_name']) for item in members}) != 1:
        raise ValueError('Разные коды LR нельзя объединить.')
    if action == 'keep':
        for item in members:
            item['duplicate_decision'] = 'keep'
        return members
    quantity_validation.refresh_item_quantities(members)
    if any(not item.get('qty_valid') for item in members):
        raise ValueError('Сначала исправьте количества всех объединяемых строк.')
    merged = copy.copy(members[0])
    merged['qty_sources'] = [source for item in members for source in item.get('qty_sources', [])]
    merged['lr_sources'] = [dict(source) for item in members for source in item.get('lr_sources', [])]
    merged['duplicate_decision'] = 'merge'
    merged['scoped_assignment'] = True
    merged['qty'] = str(sum(int(item['qty']) for item in members))
    for field in ('attributes', 'attributes_error', 'attributes_stamp'):
        merged.pop(field, None)
    merged['note'] = 'Объединены исходные позиции: ' + ', '.join(
        '%s [%s]' % (source['row'], source['name']) for source in merged['lr_sources'])
    # A common SYM must be selected explicitly; never silently inherit the first variant.
    for key in ('confirmed_path', 'confirmed_name', 'server_path', 'server_name', 'resolution_result', 'found_path'):
        merged.pop(key, None)
    merged['resolution_state'] = 'missing'
    merged['status'] = 'Выберите общий SYM'
    merged['requires_common_symbol'] = True
    merged.pop('row_id', None)
    merged['part_name'] = merged.get('excel_name') or merged['part_name']
    index = min(i for i, item in enumerate(items) if any(item is member for member in members))
    groups[group] = [item for item in items if not any(item is member for member in members)]
    groups[group].insert(index, merged)
    quantity_validation.refresh_item_quantities([merged])
    return [merged]
