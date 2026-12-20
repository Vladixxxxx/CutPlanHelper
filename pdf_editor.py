import hashlib
import json
import logging
import os
import re
import tempfile

import fitz
import quantity_validation

from naming import get_plural_form, normalize_code

DEFAULT_RULES = [
    [2500, 1250, "лист"],
    [2400, 1250, "лист"],
    [1800, 1250, "лист"],
    [1500, 1250, "лист"],
    [3000, 1250, "лист"],
    [3000, 1500, "лист"],
]

DEFAULT_STANDARDS = [[2500, 1250]]
DEFAULT_PREFIX_MAP = [["1.8", "1.8"], ["1.3", "1.3"]]

_parse_cache = {}
_PARSE_CACHE_LIMIT = 512


def open_pdf(pdf_path):
    try:
        return fitz.open(pdf_path)
    except Exception as e:
        logging.warning("fitz.open не удался для %s: %s", pdf_path, e)
        with open(pdf_path, 'rb') as f:
            data = f.read()
        return fitz.open(stream=data, filetype="pdf")


def clear_parse_cache():
    _parse_cache.clear()


def pdf_file_signature(pdf_path):
    """Bind UI edits to an exact source path and a stable byte version."""
    path = os.path.abspath(os.fspath(pdf_path))
    before = os.stat(path)
    digest = hashlib.sha256()
    with open(path, 'rb') as handle:
        for block in iter(lambda: handle.read(65536), b''):
            digest.update(block)
    after = os.stat(path)
    if (before.st_mtime_ns, before.st_size) != (after.st_mtime_ns, after.st_size):
        raise ValueError('PDF изменился во время чтения; обновите список файлов.')
    return {'path': os.path.normcase(path), 'mtime_ns': after.st_mtime_ns, 'size': after.st_size, 'sha256': digest.hexdigest()}


def extract_value(lines, keyword):
    key = keyword.strip().lower()
    for i, line in enumerate(lines):
        if line.lower().startswith(key):
            rest = line[len(keyword):].strip()
            if rest.startswith("|"):
                rest = rest.replace("|", "", 1).strip()
            if rest:
                return rest
            if i + 1 < len(lines):
                nxt = lines[i + 1].strip()
                if nxt.startswith("|"):
                    nxt = nxt.replace("|", "", 1).strip()
                return nxt.strip()
    return ""


def parse_pdf_data(pdf_path):
    try:
        st = os.stat(pdf_path)
        cache_key = (pdf_path, st.st_mtime_ns, st.st_size)
    except Exception:
        cache_key = None
    if cache_key is not None and cache_key in _parse_cache:
        return _parse_cache[cache_key]
    result = _parse_pdf_data_impl(pdf_path)
    if cache_key is not None:
        if len(_parse_cache) > _PARSE_CACHE_LIMIT:
            _parse_cache.clear()
        _parse_cache[cache_key] = result
    return result


def _parse_pdf_data_impl(pdf_path):
    num_sheets = None
    w, h = 0.0, 0.0
    sheet_size_str = ""
    draw_name = ""
    material = ""
    run_hours = None
    try:
        doc = open_pdf(pdf_path)
        try:
            text = doc[0].get_text("text") if doc.page_count else ""
        finally:
            doc.close()
        lines = [line.strip() for line in text.splitlines() if line.strip()]
        m = re.search(r"Number of Sheets\s*[|:]?\s*([^\r\n]+)", text, re.I)
        value = m.group(1).strip(" |:") if m else extract_value(lines, "Number of Sheets").strip(" |:")
        quantity = quantity_validation.validate_quantity(value)
        num_sheets = quantity['value'] if quantity['valid'] else None
        m = re.search(r"Sheet Size\s*[:|-]?\s*(\d+(?:[.,]\d+)?)\s*x\s*(\d+(?:[.,]\d+)?)", text, re.I)
        if not m:
            m = re.search(r"(\d+(?:[.,]\d+)?)\s*x\s*(\d+(?:[.,]\d+)?)", text)
        if m:
            w = float(m.group(1).replace(",", "."))
            h = float(m.group(2).replace(",", "."))
            w_str = str(int(w)) if w.is_integer() else str(w)
            h_str = str(int(h)) if h.is_integer() else str(h)
            sheet_size_str = f"{w_str}x{h_str}"
        m = re.search(r"Drawing Name\s+(.+?)\s+Issue", text, re.I | re.S)
        if not m:
            m = re.search(r"Drawing Name\s+(.+?)(?:\s+Material|\s+Sheet Size|\s*$)", text, re.I | re.S)
        if m:
            draw_name = m.group(1).strip()
        else:
            draw_name = extract_value(lines, "Drawing Name")
        m = re.search(r"Material\s+(.+?)\s+Sheet Size", text, re.I | re.S)
        if not m:
            m = re.search(r"Material\s+(.+?)(?:\s+Thickness|\s+Clamp|\s+Number of Sheets|\s*$)", text, re.I | re.S)
        if m:
            material = m.group(1).strip()
        else:
            material = extract_value(lines, "Material")
        m = re.search(r"Run Time\s*[|:]?\s*(\d+)\s*Hrs\.?\s*(\d+)\s*Min\.?\s*([0-9]+(?:[.,][0-9]+)?)\s*Sec", text, re.I)
        if m:
            hrs = (float(m.group(1)) + float(m.group(2)) / 60.0 +
                   float(m.group(3).replace(',', '.')) / 3600.0)
            # The approved Run Time is PER ONE SHEET, never multiplied/divided.
            run_hours = max(0.100, round(hrs, 3))
    except Exception as e:
        logging.warning("Ошибка чтения %s: %s", pdf_path, e)
    if not draw_name:
        draw_name = os.path.splitext(os.path.basename(pdf_path))[0]
    return num_sheets, w, h, sheet_size_str, draw_name, material, run_hours


def determine_suffix(w, h, rules=None):
    if w == 0 or h == 0:
        return "лист"
    if h > w:
        w, h = h, w
    if rules:
        for rule in rules:
            try:
                rw = float(rule[0]); rh = float(rule[1]); suffix = str(rule[2])
            except Exception:
                continue
            if rh > rw:
                rw, rh = rh, rw
            if abs(w - rw) < 2 and abs(h - rh) < 2:
                return suffix
    if h <= 300 or (w * h <= 300000):
        return "обрезь подобрать"
    return "обрезь"


def is_standard_size(w, h, standards):
    if w <= 0 or h <= 0:
        return False
    if h > w:
        w, h = h, w
    for st in standards:
        try:
            sw = float(st[0]); sh = float(st[1])
        except Exception:
            continue
        if sh > sw:
            sw, sh = sh, sw
        if abs(w - sw) < 2 and abs(h - sh) < 2:
            return True
    return False


def get_sort_key(draw_name):
    parts = draw_name.split("-")
    if len(parts) > 1:
        suffix = parts[-1].strip()
        m = re.match(r"^(\d+(?:\.\d+)?)(.*)$", suffix)
        if m:
            return (bool(m.group(2).strip()), float(m.group(1)), m.group(2).strip(), draw_name)
    return (False, 9999.0, "", draw_name)


def build_full_text(file_info):
    current_num = file_info.get("num_sheets", "1")
    base_suffix = get_plural_form(current_num, file_info.get("suffix", "лист"))
    parts = [base_suffix.strip()]
    if file_info.get("film"):
        parts.append("без пленки")
    material = file_info.get("material", "").strip()
    if material:
        parts.append(material)
    extra = file_info.get("extra", "").strip()
    if extra:
        parts.append(extra)
    if file_info.get("size") and file_info.get("sheet_size_str"):
        parts.append(f"{file_info['sheet_size_str']}!")
    return ", ".join([p for p in parts if p])


def clean_blank_text(text):
    if not text:
        return ""
    text = re.sub(r"Стр\.\s*\d+\s*из\s*\d+", " ", text, flags=re.IGNORECASE)
    text = re.sub(r"Page\s*\d+\s*(of\s*\d+)?", " ", text, flags=re.IGNORECASE)
    text = re.sub(r"mhtml:file://\S+", " ", text, flags=re.IGNORECASE)
    text = re.sub(r"file://\S+", " ", text, flags=re.IGNORECASE)
    text = re.sub(r"\d{2}\.\d{2}\.\d{4}", " ", text)
    text = re.sub(r"\d+", " ", text)
    text = re.sub(r"[\s\-–—_.:,/\\]+", "", text)
    return text


def _browser_margin_clip(page):
    """Whitelist browser/Radan boilerplate ONLY in the outer margin bands.

    Do not erase arbitrary numbers, drawing names or text in the page body.
    A page counter or browser URL must positively identify the boilerplate.
    """
    rect = page.rect
    band = min(36.0, max(12.0, rect.height * 0.10))
    recognized = False
    blocks = page.get_text('blocks')
    if not blocks:
        return None
    for block in blocks:
        if len(block) < 5 or (len(block) > 6 and block[6] != 0):
            return None
        if not (float(block[3]) <= rect.y0 + band or float(block[1]) >= rect.y1 - band):
            return None
        for raw in str(block[4]).splitlines():
            line = raw.strip()
            if not line:
                continue
            if re.fullmatch(r'(?:Стр\.\s*\d+\s*из\s*\d+|Page\s*\d+(?:\s*of\s*\d+)?)', line, re.I):
                recognized = True
            elif re.match(r'^(?:mhtml:)?file://', line, re.I):
                recognized = True
            elif re.fullmatch(r'\d{2}\.\d{2}\.\d{4}', line):
                pass
            elif re.fullmatch(r'P\d+\s+(?:zapusk|запуск)\b[^\r\n]*', line, re.I):
                pass
            else:
                return None
    return fitz.Rect(rect.x0, rect.y0 + band, rect.x1, rect.y1 - band) if recognized else None


def is_page_blank(page, pixel_threshold=250, max_blocks=3, max_area_pct=6):
    """Delete only positively empty pages, including known browser-only margins.

    Images, annotations, nonwhite vectors and actual part text are always kept.
    Legacy thresholds cannot make sparse real content disappear.
    """
    try:
        if page.get_images(full=True):
            return False
        for drawing in page.get_drawings():
            kind = drawing.get('type')
            if kind not in ('f', 's', 'fs'):
                return False
            for flag, field in (('f', 'fill'), ('s', 'color')):
                if flag in kind:
                    color = drawing.get(field)
                    if not color or any(float(channel) < 1.0 for channel in color):
                        return False  # Even a single thin/faint vector is content.
        if page.first_annot is not None:
            return False
        clip = None
        if (page.get_text('text') or '').strip():
            clip = _browser_margin_clip(page)
            if clip is None:
                return False
        options = {'matrix': fitz.Matrix(2, 2), 'colorspace': fitz.csGRAY, 'alpha': False}
        if clip is not None:
            options['clip'] = clip
        pix = page.get_pixmap(**options)
        samples = pix.samples
        if pix.width <= 0 or pix.height <= 0 or not samples:
            return False
        return min(samples) == 255
    except Exception as e:
        logging.warning('Пустота страницы не подтверждена: %s', e)
        return False


def overlay_parameters_on_pdf(input_pdf, output_pdf, file_info, lines_data, font_path,
                              font_size_num=14, font_size_text=12, circle_radius=12.0,
                              circle_width=1.2, remove_blank=True,
                              blank_pixel_threshold=250, blank_max_blocks=3,
                              blank_max_area_pct=6):
    doc, temporary = None, None
    output_pdf = os.path.abspath(os.fspath(output_pdf))
    try:
        if os.path.normcase(os.path.abspath(os.fspath(input_pdf))) == os.path.normcase(output_pdf):
            return False, "Исходный PDF нельзя перезаписывать; выберите папку Отчеты."
        quantity = quantity_validation.validate_quantity(file_info.get("num_sheets"))
        if not quantity['valid']:
            return False, "Количество листов PDF неизвестно или некорректно. Обновите/исправьте карту; значение 1 не подставляется."
        expected_source = file_info.get('source_signature')
        if expected_source is not None and pdf_file_signature(input_pdf) != expected_source:
            return False, "Исходный PDF изменился после загрузки. Обновите список и проверьте приписки."
        fixed_path = file_info.get('_fixed_excel_path')
        fixed_fingerprint = file_info.get('_fixed_excel_fingerprint')
        if fixed_path and (not fixed_fingerprint or pdf_file_signature(fixed_path)['sha256'] != fixed_fingerprint):
            return False, "Исправленный Excel изменился после загрузки карт; результат не записан."
        doc = open_pdf(input_pdf)
        if doc.page_count == 0:
            return False, "PDF без страниц"
        page = doc[0]
        fontname = "customfont"
        font_ok = False
        try:
            if font_path and os.path.exists(font_path):
                page.insert_font(fontname=fontname, fontfile=font_path)
                font_ok = True
        except Exception:
            font_ok = False
        if not font_ok:
            try:
                page.insert_font(fontname=fontname, fontfile=r"C:\Windows\Fonts\arial.ttf")
                font_ok = True
            except Exception:
                fontname = "helv"
        for line in lines_data:
            page.draw_line(fitz.Point(float(line["x1"]), float(line["y1"])),
                           fitz.Point(float(line["x2"]), float(line["y2"])),
                           color=(0, 0, 0), width=2.0)
        x = float(file_info.get("x", 150))
        y = float(file_info.get("y", 150))
        try:
            fs_num = float(font_size_num)
        except Exception:
            fs_num = 14.0
        try:
            fs_text = float(font_size_text)
        except Exception:
            fs_text = 12.0
        radius = max(6.0, float(circle_radius))
        shape = page.new_shape()
        shape.draw_circle(fitz.Point(x, y), radius)
        shape.finish(color=(0, 0, 0), fill=(1, 1, 1), width=max(0.3, float(circle_width)))
        shape.commit()
        font_obj = None
        try:
            if font_ok and font_path and os.path.exists(font_path):
                font_obj = fitz.Font(fontfile=font_path)
        except Exception:
            font_obj = None
        if font_obj is None:
            try:
                font_obj = fitz.Font(fontname="helv")
            except Exception:
                font_obj = None

        def tw(t, fs):
            if font_obj is not None:
                try:
                    return font_obj.text_length(t, fontsize=fs)
                except Exception:
                    pass
            return len(t) * fs * 0.6

        base_y = y + 0.35 * max(fs_num, fs_text)
        num_text = quantity['value']
        page.insert_text(fitz.Point(x - tw(num_text, fs_num) / 2.0, base_y), num_text,
                         fontname=fontname, fontsize=fs_num, color=(0, 0, 0))
        page.insert_text(fitz.Point(x + radius + 8, base_y), build_full_text(file_info),
                         fontname=fontname, fontsize=fs_text, color=(0, 0, 0))
        if remove_blank:
            for i in range(doc.page_count - 1, 0, -1):
                if is_page_blank(doc[i], pixel_threshold=blank_pixel_threshold,
                                 max_blocks=blank_max_blocks,
                                 max_area_pct=blank_max_area_pct):
                    doc.delete_page(i)
        metadata = {key: str(value or '') for key, value in (doc.metadata or {}).items()
                    if key in ('title', 'author', 'subject', 'keywords', 'creator',
                               'producer', 'creationDate', 'modDate', 'trapped')}
        workflow = {key: file_info.get(key) for key in
                    ('group_key', 'suffix', 'num_sheets', 'material', 'film', 'extra', 'size', 'out_name')
                    if key in file_info}
        workflow['raw_name'] = file_info.get('original_name') or os.path.basename(input_pdf)
        metadata['subject'] = 'CutPlanHelper:' + json.dumps(workflow, ensure_ascii=False, sort_keys=True)
        doc.set_metadata(metadata)
        fd, temporary = tempfile.mkstemp(prefix='.cutplan-pdf-', suffix='.pdf',
                                         dir=os.path.dirname(output_pdf))
        os.close(fd)
        doc.save(temporary, garbage=3, deflate=True)
        doc.close()
        doc = None
        with open(temporary, 'r+b') as saved:
            saved.flush()
            os.fsync(saved.fileno())
        check = open_pdf(temporary)
        try:
            if check.page_count == 0:
                raise ValueError('Результат обработки PDF не содержит страниц.')
        finally:
            check.close()
        if expected_source is not None and pdf_file_signature(input_pdf) != expected_source:
            raise ValueError("Исходный PDF изменился во время обработки; результат не записан. Обновите список файлов.")
        if fixed_path and pdf_file_signature(fixed_path)['sha256'] != fixed_fingerprint:
            raise ValueError("Исправленный Excel изменился во время обработки; результат не записан.")
        os.replace(temporary, output_pdf)
        return True, ""
    except Exception as e:
        return False, str(e)
    finally:
        if doc is not None:
            doc.close()
        if (temporary and os.path.dirname(os.path.abspath(temporary)) == os.path.dirname(output_pdf)
                and os.path.basename(temporary).startswith('.cutplan-pdf-')
                and os.path.isfile(temporary)):
            os.remove(temporary)


def read_pdf_workflow_info(pdf_path):
    doc = None
    try:
        doc = open_pdf(pdf_path)
        subject = (doc.metadata or {}).get('subject', '') or ''
        if subject.startswith('CutPlanHelper:'):
            value = json.loads(subject[len('CutPlanHelper:'):])
            return value if isinstance(value, dict) else {}
    except Exception as error:
        logging.warning('Не удалось прочитать состояние карты %s: %s', pdf_path, error)
    finally:
        if doc is not None:
            doc.close()
    return {}


def parse_pdf_part_records(pdf_path):
    """Read actual LR/LS drawing names WITH qualifiers, notices and quantities."""
    doc = None
    try:
        doc = open_pdf(pdf_path)
        text = '\n'.join(doc[index].get_text('text') for index in range(doc.page_count))
    except Exception as error:
        logging.warning('Чтение деталей PDF не удалось (%s): %s', pdf_path, error)
        return []
    finally:
        if doc is not None:
            doc.close()
    from project_model import part_identity
    pattern = re.compile(
        r'\b(?P<prefix>LR|LS|ЛС)\s*(?P<code>(?:[AА]\s*)?[0-9][0-9.]*(?:-[0-9]+)*(?:s[0-9]+)?)'
        r'\s*(?P<notice>\([^\)\n]*\)|\[[^\]\n]*\]|_[^_\n]+_)?'
        r'(?:\.sym)?(?:\s*\|\s*|\s+)(?P<qty>[0-9]+)\b', re.I)
    result = []
    for match in pattern.finditer(text):
        from naming import normalize_designation_letters
        name = normalize_designation_letters(match.group('code')).strip() + ((' ' + match.group('notice')) if match.group('notice') else '')
        prefix = match.group('prefix').upper().replace('ЛС', 'LS')
        result.append({'prefix': prefix, 'name': name,
                       'identity': part_identity(name), 'qty': int(match.group('qty'))})
    return result


def parse_pdf_parts(pdf_path):
    # Backward-compatible tuple API without the former notice-stripping bug.
    return [(row['name'], str(row['qty'])) for row in parse_pdf_part_records(pdf_path)]
