import codecs
import os
import re
import tempfile
from decimal import Decimal, InvalidOperation
import xml.etree.ElementTree as ET

from naming import long_path
from xml.sax.saxutils import escape

def read_rns(path):
    path = long_path(path)
    with open(path, 'rb') as f:
        raw = f.read()
    encodings = (('utf-8-sig', 'cp1251') if raw.startswith(codecs.BOM_UTF8)
                 else ('utf-8', 'cp1251'))
    for enc in encodings:
        try:
            return raw.decode(enc), enc
        except UnicodeDecodeError:
            continue
    return raw.decode('utf-8', errors='replace'), 'utf-8'

def write_rns(path, text, enc):
    # Encode before opening any file: a codec failure must not truncate the RNS.
    data = text.encode(enc)
    path = long_path(path)
    tmp = None
    try:
        with tempfile.NamedTemporaryFile(
                mode='wb', prefix='.rns-', suffix='.tmp',
                dir=os.path.dirname(path) or '.', delete=False) as f:
            tmp = f.name
            f.write(data)
            f.flush()
            os.fsync(f.fileno())
        os.replace(tmp, path)
    finally:
        if tmp and os.path.exists(tmp):
            try:
                os.remove(tmp)
            except OSError:
                pass

def build_parts_xml(parts):
    xml = f'<Parts count="{len(parts)}">\n'

    for p in parts:
        strat_xml = f'<Strategy>{escape(p["strategy"])}</Strategy>' if p["strategy"] else '<Strategy/>'
        priority = p.get("priority", "5")

        xml += (
            "<Part>\n"
            f"<Symbol>{escape(p['sym_path'])}</Symbol>\n"
            "<Kit>-</Kit>\n"
            f"<Number>{p['qty']}</Number>\n"
            "<NumExtra>0</NumExtra>\n"
            f"<Priority>{priority}</Priority>\n"
            "<Bin>0</Bin>\n"
            f"<Orient>{p['orient']}</Orient>\n"
            "<Mirror>n</Mirror>\n"
            "<CCut>none</CCut>\n"
            "<MaxCCut>2</MaxCCut>\n"
            "<PickingCluster>n</PickingCluster>\n"
            f"<Material>{escape(p['material'])}</Material>\n"
            f"<Thickness>{p['thickness']}</Thickness>\n"
            "<ThickUnits>mm</ThickUnits>\n"
            f"{strat_xml}\n"
            "<Exclude>n</Exclude>\n"
            "</Part>\n"
        )

    xml += '</Parts>'
    return xml

def replace_parts(content, parts_xml):
    if re.search(r'<Parts\b[^>]*>.*?</Parts>', content, re.S):
        return re.sub(r'<Parts\b[^>]*>.*?</Parts>', lambda m: parts_xml, content, flags=re.S)

    if re.search(r'<Parts\b[^>]*/>', content):
        return re.sub(r'<Parts\b[^>]*/>', lambda m: parts_xml, content)

    if '</RadanSchedule>' in content:
        return content.replace('</RadanSchedule>', parts_xml + '\n</RadanSchedule>')

    return content + '\n' + parts_xml


_RNS_NAMESPACE = 'http://www.radan.com/ns/rns'


def _sheet_number(value, name):
    if isinstance(value, bool) or not isinstance(value, (str, int, float, Decimal)):
        raise ValueError('%s: нужен положительный конечный размер.' % name)
    try:
        number = value if isinstance(value, Decimal) else Decimal(str(value).strip())
    except (InvalidOperation, ValueError, TypeError) as e:
        raise ValueError('%s: неверный размер.' % name) from e
    if not number.is_finite() or number <= 0:
        raise ValueError('%s: нужен положительный конечный размер.' % name)
    return number


def _sheet_number_text(number):
    text = format(number, 'f')
    return text.rstrip('0').rstrip('.') if '.' in text else text


def _rns_tag_end(content, start):
    quote = None
    for position in range(start, len(content)):
        char = content[position]
        if quote is not None:
            if char == quote:
                quote = None
        elif char in ('"', "'"):
            quote = char
        elif char == '>':
            return position + 1
    raise ValueError('RNS: незавершённый XML-тег.')


def _rns_element_spans(content):
    """Lexical element spans; comments, CDATA and PI are never element nodes."""
    nodes, stack = [], []
    position = 0
    while True:
        start = content.find('<', position)
        if start < 0:
            break
        special = None
        for opening, closing in (('<!--', '-->'), ('<![CDATA[', ']]>'), ('<?', '?>')):
            if content.startswith(opening, start):
                special = (opening, closing)
                break
        if special is not None:
            opening, closing = special
            end = content.find(closing, start + len(opening))
            if end < 0:
                raise ValueError('RNS: незавершённый комментарий, CDATA или PI.')
            position = end + len(closing)
            continue
        if content.startswith('<!', start):
            # Reject DTD/entities before parsing: no external lookups or expansion.
            raise ValueError('RNS: DTD и объявления сущностей не поддерживаются.')
        end = _rns_tag_end(content, start + 1)
        closing = content.startswith('</', start)
        name_start = start + (2 if closing else 1)
        name = re.match(r'[^\s/>]+', content[name_start:end - 1])
        if name is None:
            raise ValueError('RNS: неверный XML-тег.')
        qname = name.group(0)
        if closing:
            if not stack or stack[-1]['qname'] != qname:
                raise ValueError('RNS: несовпадающие XML-теги.')
            node = stack.pop()
            node['close_start'] = start
            node['end'] = end
        else:
            self_closing = content[start:end - 1].rstrip().endswith('/')
            node = {'qname': qname, 'start': start, 'open_end': end,
                    'close_start': None, 'end': end, 'self_closing': self_closing}
            nodes.append(node)
            if not self_closing:
                stack.append(node)
        position = end
    if stack:
        raise ValueError('RNS: незакрытый XML-тег.')
    return nodes


def _rns_parse_text(content):
    # content is already Unicode. Normalize encoding for validation ONLY, not output.
    header = re.match(r'\A\ufeff?<\?xml\b.*?\?>', content, re.S)
    if header is None:
        return content
    normalized = re.sub(r'(\bencoding\s*=\s*)([\'"]).*?\2',
                        lambda match: match.group(1) + '"utf-8"', header.group(0), flags=re.S)
    return normalized + content[header.end():]


def _rns_local_name(tag):
    return tag.rsplit('}', 1)[-1]


def _rns_one_child(parent, name, namespace, required=True):
    children = [child for child in parent if _rns_local_name(child.tag) == name]
    expected = '{%s}%s' % (namespace, name) if namespace else name
    if not children and not required:
        return None
    if len(children) != 1 or children[0].tag != expected:
        raise ValueError('RNS: требуется единственное поле %s в правильном namespace.' % name)
    return children[0]


def _rns_leaf_text(element, name):
    if len(element):
        raise ValueError('RNS: поле %s должно содержать только значение.' % name)
    return (element.text or '').strip()


def _rns_numeric_edits(content, span, value):
    """Replace value text only, retaining whitespace, comments, PI and CDATA wrappers."""
    if span['self_closing']:
        opening = content[span['start']:span['end']]
        slash = opening.rfind('/')
        expanded = opening[:slash] + opening[slash + 1:] + value + '</%s>' % span['qname']
        return [(span['start'], span['end'], expanded)]
    position, limit = span['open_end'], span['close_start']
    ranges = []
    while position < limit:
        if content.startswith('<!--', position) or content.startswith('<?', position):
            marker = '-->' if content.startswith('<!--', position) else '?>'
            position = content.index(marker, position) + len(marker)
        elif content.startswith('<![CDATA[', position):
            end = content.index(']]>', position + 9)
            ranges.append((position + 9, end))
            position = end + 3
        else:
            end = content.find('<', position, limit)
            if end < 0:
                end = limit
            if end == position:
                raise ValueError('RNS: неподдерживаемое содержимое размерного поля.')
            ranges.append((position, end))
            position = end
    edits = []
    for start, end in ranges:
        raw = content[start:end]
        first = len(raw) - len(raw.lstrip())
        last = len(raw.rstrip())
        if first < last:
            edits.append((start + first, start + last, value if not edits else ''))
    if not edits:
        raise ValueError('RNS: отсутствует текст размерного поля.')
    return edits


def update_sheet_dimensions(content, sheet_x, sheet_y, units='mm'):
    """Update only native SheetX/Y of one single/mm sheet, with no file I/O.

    Accept the RNS default/prefixed namespace, or unnamespaced synthetic schedules.
    Axis order is preserved; callers decide orientation. All other text is literal.
    Empty self-closing dimensions are fillable only without a stock identity.
    Unsupported/ambiguous schemas and non-positive/non-finite numbers raise ValueError.
    """
    if not isinstance(content, str):
        raise ValueError('RNS: content должен быть текстом.')
    if not isinstance(units, str) or units.strip() != 'mm':
        raise ValueError('RNS: поддерживаются только размеры в mm.')
    requested = (_sheet_number(sheet_x, 'SheetX'), _sheet_number(sheet_y, 'SheetY'))
    spans = _rns_element_spans(content)
    try:
        root = ET.fromstring(_rns_parse_text(content))
    except (ET.ParseError, ValueError) as e:
        raise ValueError('RNS: неверный XML.') from e
    if root.tag == '{%s}RadanSchedule' % _RNS_NAMESPACE:
        namespace = _RNS_NAMESPACE
    elif root.tag == 'RadanSchedule':
        namespace = ''
    else:
        raise ValueError('RNS: неподдерживаемый корень или namespace.')
    elements = list(root.iter())
    if len(elements) != len(spans) or any(
            span['qname'].split(':')[-1] != _rns_local_name(element.tag)
            for element, span in zip(elements, spans)):
        raise ValueError('RNS: невозможно однозначно адресовать XML-поля.')
    locations = {id(element): span for element, span in zip(elements, spans)}
    job = _rns_one_child(root, 'JobDetails', namespace)
    job_units = _rns_one_child(job, 'Units', namespace)
    if _rns_leaf_text(job_units, 'Units') != 'mm':
        raise ValueError('RNS: Units должны быть mm.')
    project = _rns_one_child(job, 'UseProjectSheets', namespace, required=False)
    if project is not None and _rns_leaf_text(project, 'UseProjectSheets') != 'n':
        raise ValueError('RNS: проектный источник листов не поддерживается.')
    source = _rns_one_child(job, 'SheetSource', namespace)
    if source.get('source') != 'single':
        raise ValueError('RNS: поддерживается только SheetSource source="single".')
    sheet = _rns_one_child(source, 'Sheet', namespace)
    if sum(_rns_local_name(element.tag) == 'Sheet' for element in source.iter()) != 1:
        raise ValueError('RNS: несколько определений листа не поддерживаются.')
    sheet_units = _rns_one_child(sheet, 'SheetUnits', namespace)
    if _rns_leaf_text(sheet_units, 'SheetUnits') != 'mm':
        raise ValueError('RNS: SheetUnits должны быть mm.')
    fields = (_rns_one_child(sheet, 'SheetX', namespace),
              _rns_one_child(sheet, 'SheetY', namespace))
    old_values = []
    for field in fields:
        raw = _rns_leaf_text(field, _rns_local_name(field.tag))
        old_values.append(None if locations[id(field)]['self_closing']
                          else _sheet_number(raw, _rns_local_name(field.tag)))
    stock = _rns_one_child(sheet, 'StockID', namespace, required=False)
    stock_id = _rns_leaf_text(stock, 'StockID') if stock is not None else ''
    changed = [old is None or old != new for old, new in zip(old_values, requested)]
    if stock_id and any(changed):
        raise ValueError('RNS: нельзя менять размер листа с непустым StockID.')
    if not any(changed):
        return content
    edits = []
    for field, number, change in zip(fields, requested, changed):
        if change:
            edits.extend(_rns_numeric_edits(content, locations[id(field)], _sheet_number_text(number)))
    updated = content
    for start, end, replacement in sorted(edits, reverse=True):
        updated = updated[:start] + replacement + updated[end:]
    try:
        ET.fromstring(_rns_parse_text(updated))
    except (ET.ParseError, ValueError) as e:
        raise ValueError('RNS: результат обновления не является корректным XML.') from e
    return updated


def update_project_metadata(content, job_name, nest_folder, material, thickness):
    """Update declared job/sheet properties only; no XML serialization or I/O."""
    spans = _rns_element_spans(content)
    try:
        root = ET.fromstring(_rns_parse_text(content))
    except (ET.ParseError, ValueError) as error:
        raise ValueError('RNS: неверный XML.') from error
    if root.tag == '{%s}RadanSchedule' % _RNS_NAMESPACE:
        namespace = _RNS_NAMESPACE
    elif root.tag == 'RadanSchedule':
        namespace = ''
    else:
        raise ValueError('RNS: неподдерживаемый корень или namespace.')
    elements = list(root.iter())
    if len(elements) != len(spans) or any(span['qname'].split(':')[-1] != _rns_local_name(element.tag) for element, span in zip(elements, spans)):
        raise ValueError('RNS: невозможно однозначно адресовать поля проекта.')
    locations = {id(element): span for element, span in zip(elements, spans)}
    job = _rns_one_child(root, 'JobDetails', namespace)
    source = _rns_one_child(job, 'SheetSource', namespace)
    if source.get('source') != 'single':
        raise ValueError('RNS: поддерживается только источник single.')
    sheet = _rns_one_child(source, 'Sheet', namespace)
    if _rns_leaf_text(_rns_one_child(job, 'Units', namespace), 'Units') != 'mm':
        raise ValueError('RNS: единицы проекта должны быть mm.')
    unit = _rns_one_child(sheet, 'ThickUnits', namespace, required=False)
    if unit is not None and _rns_leaf_text(unit, 'ThickUnits') != 'mm':
        raise ValueError('RNS: единицы толщины должны быть mm.')
    wanted_thickness = _sheet_number_text(_sheet_number(str(thickness).replace(',', '.'), 'Thickness'))
    material = str(material or '').strip()
    if not material:
        raise ValueError('RNS: материал листа не определён.')
    stock = _rns_one_child(sheet, 'StockID', namespace, required=False)
    fixed_stock = bool(_rns_leaf_text(stock, 'StockID')) if stock is not None else False
    old_material = _rns_one_child(sheet, 'Material', namespace, required=False)
    old_thickness = _rns_one_child(sheet, 'Thickness', namespace, required=False)
    if fixed_stock and (old_material is None or old_thickness is None or
                        _rns_leaf_text(old_material, 'Material') != material or
                        _sheet_number(_rns_leaf_text(old_thickness, 'Thickness'), 'Thickness') != _sheet_number(wanted_thickness, 'Thickness')):
        raise ValueError('RNS: нельзя менять материал/толщину листа с непустым StockID.')
    edits, additions = [], {}
    for parent, name, value in ((job, 'JobName', str(job_name)), (job, 'NestFolder', str(nest_folder)),
                                (sheet, 'Material', material), (sheet, 'Thickness', wanted_thickness),
                                (sheet, 'ThickUnits', 'mm')):
        element = _rns_one_child(parent, name, namespace, required=False)
        escaped = escape(value)
        if element is None:
            parent_span = locations[id(parent)]
            prefix = parent_span['qname'].rsplit(':', 1)[0] + ':' if ':' in parent_span['qname'] else ''
            additions.setdefault(parent_span['close_start'], []).append('\n<%s%s>%s</%s%s>\n' % (prefix, name, escaped, prefix, name))
            continue
        if _rns_leaf_text(element, name) == value:
            continue
        span = locations[id(element)]
        if span['self_closing']:
            opening = content[span['start']:span['end']]
            slash = opening.rfind('/')
            replacement = opening[:slash] + opening[slash + 1:] + escaped + '</%s>' % span['qname']
            edits.append((span['start'], span['end'], replacement))
        else:
            edits.append((span['open_end'], span['close_start'], escaped))
    for position, values in additions.items():
        edits.append((position, position, ''.join(values)))
    updated = content
    for start, end, replacement in sorted(edits, reverse=True):
        updated = updated[:start] + replacement + updated[end:]
    try:
        ET.fromstring(_rns_parse_text(updated))
    except (ET.ParseError, ValueError) as error:
        raise ValueError('RNS: неверный результат обновления данных проекта.') from error
    return updated
