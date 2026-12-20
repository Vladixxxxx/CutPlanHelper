import os
import re
from decimal import Decimal

from material_rules import material_metadata

DUP_NOTE = "Повтор LS (разные извещения)"

FAMILY_FOLDER_SUFFIX = {
    'fe37': '', 'n304': 'n', 'n316': 'n316', 'n321': 'n321', 'al': 'al',
    'zerk': 'n', 'zn': 'zn', 'sn': 'sn', 'cu': 'cu',
}

FAMILY_RNS_SUFFIX = {
    'fe37': '', 'n304': 'n', 'n316': 'n316', 'n321': 'n321', 'al': 'al',
    'zerk': 'n -ZERK', 'zn': 'zn', 'sn': 'sn', 'cu': 'cu',
}


def append_note(existing, extra):
    existing = (existing or "").strip()
    if not extra:
        return existing
    if extra.lower() in existing.lower():
        return existing
    return (existing + "; " + extra).strip("; ") if existing else extra


def normalize_designation_letters(value):
    """Latin A and Cyrillic А are the same drawing qualifier, not disposable text."""
    return re.sub(r'\b[AАаa]\s*(?=\d)', 'A ', str(value or ''))


def is_lettered_code(value):
    return bool(re.match(r'^A\s*\d', normalize_designation_letters(clean_part_name(value)), re.I))


def display_part_name(value):
    text = normalize_designation_letters(str(value or '').strip())
    if re.match(r'^(?:LS|ЛС)\b', text, re.I):
        return re.sub(r'^ЛС\b', 'LS', text, flags=re.I)
    return clean_part_name(text)


def clean_part_name(raw_name):
    name = normalize_designation_letters(str(raw_name).strip())
    name = name.split(';')[0].strip()
    name = re.sub(r'^(?:LS|ЛС|LR)\s+', '', name, flags=re.I)
    if name.lower().endswith('.sym'):
        name = name[:-4].strip()
    name = re.sub(r'\s+', ' ', name)
    name = re.sub(r'\s*\(', ' (', name)
    while name.endswith(')') and name.count('(') < name.count(')'):
        name = name[:-1].strip()
    return name.strip()


CODE_DIGITS_RE = re.compile(r'\d[\d.\-]*\d|\d')


def digits_code(text):
    text = str(text or '').strip()
    if not text:
        return ''
    m = CODE_DIGITS_RE.search(text)
    if not m:
        return ''
    code = m.group(0).strip('.-')
    return code if re.search(r'\d', code) else ''


def parse_qty(raw):
    try:
        return str(int(float(str(raw).strip().replace(',', '.'))))
    except (ValueError, TypeError):
        return "1"


def is_tti(tech_value):
    val = str(tech_value or "").strip().lower()
    return val.startswith('тти') or '.001' in val


def detect_family(row):
    """Legacy suffix API: unknown materials retain its historical steel fallback."""
    family = material_metadata(row)['family']
    return 'fe37' if family == 'other' else family


def normalize_thick(value):
    value = str(value or '').strip().replace(',', '.')
    return value or '0'


def _code_token(after_prefix):
    qualifier = ''
    for tok in normalize_designation_letters(after_prefix).split():
        tok = tok.strip(' ;,()')
        if tok.upper() == 'A':
            qualifier = 'A '
        elif re.search(r'\d', tok):
            return qualifier + tok
    return ''


def ls_token(cell):
    val = str(cell or '').strip()
    m = re.match(r'\s*(?:ls|лс)\b(.*)', val, re.I)
    return _code_token(m.group(1)) if m else ''


def lr_token(cell):
    val = str(cell or '').strip()
    m = re.match(r'\s*lr\b(.*)', val, re.I)
    return _code_token(m.group(1)) if m else ''


_SHEET_WORD_RE = re.compile(r'\bлист\b', re.I)
_SIZE_NUMBER = r'\d+(?:[.,]\d+)?'
_SIZE_SEPARATOR = r'[xх×*]'
_SHEET_SPEC_RE = re.compile(
    r'(?<![\w.,+])(?P<spec>' + _SIZE_NUMBER +
    r'(?:\s*' + _SIZE_SEPARATOR + r'\s*' + _SIZE_NUMBER + r')+)' +
    r'(?:\s*(?:мм|mm))?(?![\w]|[.,]\d)(?!\s*' + _SIZE_SEPARATOR + r')', re.I)
_THICKNESS_LABEL_RE = re.compile(
    r'\b(?:толщина|толщиной|толщины|толщ\.?|t|s)\s*[:=]?\s*'
    r'(?P<t>' + _SIZE_NUMBER + r')(?:\s*(?:мм|mm))?(?![\w]|[.,]\d)', re.I)
_THICKNESS_MARKER_RE = re.compile(
    r'\b(?P<label>[а-яa-zё][а-яa-zё-]*)\s*[-–]\s*'
    r'(?P<t>' + _SIZE_NUMBER + r')(?:\s*(?:мм|mm))?(?![\w]|[.,]\d)', re.I)
_DECIMAL_THICKNESS_RE = re.compile(
    r'(?<![\w.,+\-])(?P<t>\d+[.,]\d{1,3})(?![\w.,])')
_AUXILIARY_SIZE_RE = re.compile(
    r'(?:пенополистир\w*|пакет\w*|пачк\w*)[^;().\n]*$', re.I)
_EXPLICIT_SIZE_LABEL_RE = re.compile(
    r'\b(?:формат|размер(?:ы)?(?:\s+листа)?|sheet\s+size)\s*[:=\[(]?\s*$', re.I)


def is_material_header(value):
    """A standalone Russian sheet word, not a substring of an instruction."""
    return bool(_SHEET_WORD_RE.search(str(value or '')))


def _size_number(value):
    return Decimal(value.replace(',', '.'))


def _is_thickness(value):
    return value.is_finite() and 0 < value < 100


def _is_sheet_side(value):
    # Retain the old three-to-five-digit millimetre range, accepting .0 too.
    return value.is_finite() and 100 <= value <= 99999


def _sheet_value(value):
    return int(value) if value == value.to_integral_value() else float(value)


def _sheet_text(value):
    text = format(value, 'f')
    return text.rstrip('0').rstrip('.') if '.' in text else text


def _separate_thickness(row, spans):
    # Exclude every dimension expression, including perforation Rv 2.5x4.0.
    chars = list(row)
    for start, end in spans:
        chars[start:end] = ' ' * (end - start)
    text = ''.join(chars)
    for pattern in (_THICKNESS_LABEL_RE, _THICKNESS_MARKER_RE,
                    _DECIMAL_THICKNESS_RE):
        for match in pattern.finditer(text):
            if pattern is _THICKNESS_MARKER_RE:
                label = match.group('label').lower()
                if label in ('гост', 'gost', 'aisi', 'din', 'en', 'ст', 'сталь', 'лист'):
                    continue
            raw = match.group('t')
            if _is_thickness(_size_number(raw)):
                return normalize_thick(raw)
    return '0'


def _parse_sheet_spec(row):
    triples, pairs, spans = [], [], []
    for match in _SHEET_SPEC_RE.finditer(row):
        spans.append(match.span())
        before = row[:match.start()].rstrip()
        # Do not take a suffix of a longer/invalid dimension expression.
        if before.endswith(('x', 'х', '×', '*')):
            continue
        if before.endswith(('-', '–')):
            marker = before[:-1].rstrip()
            if marker.endswith(('x', 'х', '×', '*')) or not re.search(r'[а-яa-zё][-–]$', before):
                continue
        if _AUXILIARY_SIZE_RE.search(before[-100:]):
            continue
        raw = re.split(r'\s*' + _SIZE_SEPARATOR + r'\s*', match.group('spec'))
        values = [_size_number(value) for value in raw]
        if len(values) == 3:
            if _is_thickness(values[0]) and all(_is_sheet_side(v) for v in values[1:]):
                thickness, sides, raw_thick = values[0], values[1:], raw[0]
            elif _is_thickness(values[2]) and all(_is_sheet_side(v) for v in values[:2]):
                thickness, sides, raw_thick = values[2], values[:2], raw[2]
            else:
                continue
            size = tuple(sorted(sides, reverse=True))
            triples.append((thickness, size, normalize_thick(raw_thick)))
        elif len(values) == 2 and all(_is_sheet_side(v) for v in values):
            size = tuple(sorted(values, reverse=True))
            pairs.append((size, bool(_EXPLICIT_SIZE_LABEL_RE.search(before))))

    if triples:
        thick = triples[0][2]
        specs = {(thickness, size) for thickness, size, _raw in triples}
        sizes = {size for _thickness, size in specs}
        # A real second sheet-size label is not an incidental note/perforation.
        sizes.update(size for size, explicit in pairs if explicit)
        ambiguous = len(specs) > 1 or len(sizes) > 1
    else:
        thick = _separate_thickness(row, spans)
        sizes = {size for size, _explicit in pairs}
        ambiguous = len(sizes) > 1

    if ambiguous:
        return thick, 2500, 1250, 'ambiguous', ''
    if not sizes:
        return thick, 2500, 1250, 'missing', ''
    x, y = next(iter(sizes))
    return thick, _sheet_value(x), _sheet_value(y), 'found', '%sx%s' % (
        _sheet_text(x), _sheet_text(y))


def parse_material_row(material_row, tti=False):
    row = (material_row or '').lower()
    thick, sheet_x, sheet_y, status, size_text = _parse_sheet_spec(row)
    family = detect_family(row)
    folder_code = thick + FAMILY_FOLDER_SUFFIX[family]
    rns_code = thick + FAMILY_RNS_SUFFIX[family] + ('-nofoil' if tti else '')

    return {
        'thick': thick,
        'family': family,
        'folder_code': folder_code,
        'rns_code': rns_code,
        'sheet_x': sheet_x,
        'sheet_y': sheet_y,
        'sheet_size_found': status == 'found',
        'sheet_size_text': size_text,
        'sheet_size_status': status,
    }


def get_plural_form(num_str, base_word):
    try:
        n = int(num_str)
    except Exception:
        n = 1
    if n % 10 == 1 and n % 100 != 11:
        form = 0
    elif 2 <= n % 10 <= 4 and not (12 <= n % 100 <= 14):
        form = 1
    else:
        form = 2
    words = {
        "лист": ["лист", "листа", "листов"],
        "обрезь": ["обрезь", "обрези", "обрезей"],
        "обрезь подобрать": ["обрезь подобрать", "обрези подобрать", "обрезей подобрать"],
    }
    return words.get(base_word.strip(), [base_word, base_word, base_word])[form]


def strip_bracket_note(name):
    name = str(name or '').strip()
    depth = 0
    out = []
    for ch in name:
        if ch == '(':
            depth += 1
        elif ch == ')':
            if depth > 0:
                depth -= 1
        elif depth == 0:
            out.append(ch)
    return re.sub(r'\s+', ' ', ''.join(out)).strip()


def normalize_code(c):
    c = c.strip()
    c = re.sub(r"^(LS|LR)\s*", "", c, flags=re.I)
    c = strip_bracket_note(c)
    c = re.sub(r"s\d+$", "", c, flags=re.I)
    return c


def parse_material_line(line):
    """Return the shared annotation and film hint, not the physical grade proof."""
    metadata = material_metadata(line)
    return metadata['label'], metadata['film_possible']

def long_path(path):
    if not path:
        return path
    if os.name != "nt":
        return path
    p = os.path.abspath(path)
    if len(p) < 240 or p.startswith("\\\\?\\"):
        return p
    if p.startswith("\\\\"):
        return "\\\\?\\UNC" + p[1:]
    return "\\\\?\\" + p
