"""Strict positive quantities and shared Excel-row edits; no file I/O."""
import math
import re
from decimal import Decimal, InvalidOperation


_QUANTITY_TEXT_RE = re.compile(
    r'^[+-]?(?:[0-9]+|[0-9]{1,3}(?:[ \u00a0\u202f][0-9]{3})+)'
    r'(?:[.,][0-9]+)?$')
_GROUP_SPACE_RE = re.compile(r'[ \u00a0\u202f]')


def validate_quantity(raw):
    """Return a canonical positive integer or an explicit Russian error.

    Decimal comma/dot and correctly grouped spaces/NBSP are accepted in text.
    Commas/dots are never guessed to be thousands separators. No default1 and
    no fractional truncation are permitted. The display string stays original.
    """
    result = {'valid': False, 'value': None,
              'raw': '' if raw is None else str(raw), 'error': ''}
    if raw is None or (isinstance(raw, str) and not raw.strip()):
        result['error'] = 'Количество не указано.'
        return result
    if isinstance(raw, bool):
        result['error'] = 'Логическое значение нельзя использовать как количество.'
        return result
    if isinstance(raw, int):
        value = raw
    elif isinstance(raw, float):
        if not math.isfinite(raw):
            result['error'] = 'Количество должно быть конечным числом, не NaN и не бесконечностью.'
            return result
        if not raw.is_integer():
            result['error'] = 'Количество должно быть целым числом, дробная часть недопустима.'
            return result
        value = int(raw)
    elif isinstance(raw, str):
        text = raw.strip()
        if text.casefold() in ('nan', 'inf', '+inf', '-inf', 'infinity', '+infinity', '-infinity'):
            result['error'] = 'Количество должно быть конечным числом, не NaN и не бесконечностью.'
            return result
        if not _QUANTITY_TEXT_RE.fullmatch(text):
            result['error'] = ('Неверный формат количества или группировки тысяч. '
                               'Введите целое число, например 5, 5,0 или 1 000.')
            return result
        try:
            number = Decimal(_GROUP_SPACE_RE.sub('', text).replace(',', '.'))
        except InvalidOperation:
            result['error'] = 'Некорректное числовое количество.'
            return result
        if not number.is_finite():
            result['error'] = 'Количество должно быть конечным числом.'
            return result
        if number != number.to_integral_value():
            result['error'] = 'Количество должно быть целым числом, дробная часть недопустима.'
            return result
        value = int(number)
    else:
        result['error'] = 'Количество должно быть числом или строкой с числом.'
        return result
    if value <= 0:
        result['error'] = 'Количество должно быть больше нуля.'
        return result
    result.update(valid=True, value=str(value), error='')
    return result


def _display(raw):
    text = '' if raw is None else str(raw)
    return text if text.strip() else '—'


def refresh_item_quantities(items):
    """Recompute items in place; repeated source references retain multiplicity.

    Source dictionaries (especially qty_raw) and qty_sources lists are untouched.
    Legacy items without sources are validated strictly too. Return items itself.
    """
    for item in items:
        sources = item.get('qty_sources') or []
        if not sources:
            result = validate_quantity(item.get('qty'))
            item.setdefault('qty_raw', result['raw'])
            item['qty_valid'] = result['valid']
            item['qty_error'] = result['error']
            item['qty'] = result['value'] if result['valid'] else _display(result['raw'])
            continue
        total, errors, invalid_raw, original_raw = 0, [], [], []
        for source in sources:
            raw = source.get('qty_raw', '')
            original_raw.append('' if raw is None else str(raw))
            result = validate_quantity(source.get('qty_value'))
            valid = source.get('qty_valid') is True and result['valid']
            if valid:
                total += int(result['value'])
                continue
            error = source.get('qty_error') or result['error'] or 'Количество не подтверждено.'
            row = source.get('row')
            message = 'Строка %s: %s' % (row, error) if row is not None else error
            if message not in errors:
                errors.append(message)
            invalid_raw.append(_display(raw))
        item['qty_raw'] = ' + '.join(original_raw)
        item['qty_valid'] = not errors and total > 0
        item['qty_error'] = '; '.join(errors)
        item['qty'] = str(total) if item['qty_valid'] else ' + '.join(invalid_raw) or '—'
    return items


def _coordinate(raw, field):
    result = validate_quantity(raw)
    if not result['valid']:
        raise ValueError('Неверный номер %s: %s' % (field, result['error']))
    return int(result['value'])


def apply_quantity_edit(groups, row, value):
    """Validate and edit every shared source for a row; preserve original raw.

    Unknown rows and invalid edits raise before any mutation. Return canonical
    value; callers may ignore it. Previously separate invalid items stay separate.
    """
    row = _coordinate(row, 'строки Excel')
    result = validate_quantity(value)
    if not result['valid']:
        raise ValueError(result['error'])
    items = [item for group in (groups or {}).values() for item in group]
    sources = {}
    for item in items:
        for source in item.get('qty_sources') or []:
            if source.get('row') == row:
                sources[id(source)] = source
    if not sources:
        raise ValueError('Строка Excel %d не найдена в перечне.' % row)
    for source in sources.values():
        source.update(qty_value=result['value'], qty_valid=True, qty_error='', qty_edited=True)
    refresh_item_quantities(items)
    return result['value']


def quantity_corrections(meta):
    """Return only edited row/column corrections; reject inconsistent edits."""
    corrections = {}
    for source in (meta or {}).get('rows') or []:
        if source.get('qty_edited') is not True:
            continue
        row = _coordinate(source.get('row'), 'строки Excel')
        col = _coordinate(source.get('qty_col'), 'столбца количества')
        result = validate_quantity(source.get('qty_value'))
        if source.get('qty_valid') is not True or not result['valid']:
            raise ValueError('Строка %d: %s' % (
                row, source.get('qty_error') or result['error'] or 'Количество не подтверждено.'))
        key = (row, col)
        if key in corrections and corrections[key]['value'] != result['value']:
            raise ValueError('Противоречивые правки количества в строке %d, столбце %d.' % key)
        corrections.setdefault(key, {'row': row, 'col': col, 'value': result['value']})
    return list(corrections.values())
