"""Project PDF report with exact LR/notice/group matching and styled XLSX.

``build_project_report`` returns separate headers and body rows.  ``write_xlsx``
keeps the old header-inclusive calling convention, or accepts body rows when
``headers`` is supplied explicitly.  No directory is created while scanning.
"""
import copy
import ntpath
import os
import re
import tempfile

import quantity_validation
from material_rules import material_metadata
from pdf_editor import (DEFAULT_RULES, determine_suffix, get_sort_key,
                        parse_pdf_data, parse_pdf_part_records, pdf_file_signature,
                        read_pdf_workflow_info)
from project_model import ensure_project_groups, part_identity

REPORT_NAME = "Отчет.xlsx"
REPORT_HEADERS = [
    "N", "Порядок строк", "Номенклатура (Материал)", "Файл раскладки",
    "Количество листов", "Номер РМ", "Н/час по 1 листу файла",
    "Обрезь", "Размер обрези",
]
MATERIAL_COLUMN = 2
FIRST_MATERIAL_COLOR = "000000"
REPEATED_MATERIAL_COLOR = "808080"


def normalize_project_root(root):
    """An explicitly selected Reports directory means its project parent."""
    path = os.path.abspath(os.fspath(root)) if root else ""
    if path and os.path.basename(path).casefold().replace("ё", "е") in ("отчеты", "отчет"):
        path = os.path.dirname(path)
    return path


def reports_folder(root):
    root = normalize_project_root(root)
    if not root:
        return ""
    if os.path.isdir(root):
        matches = [name for name in os.listdir(root)
                   if name.casefold().replace("ё", "е") == "отчеты"
                   and os.path.isdir(os.path.join(root, name))]
        if len(matches) > 1:
            raise ValueError("Найдено несколько папок Отчеты с различным регистром.")
        if matches:
            return os.path.join(root, matches[0])
    return os.path.join(root, "Отчеты")


def scan_project_pdfs(root):
    """Only raw root PDFs and direct output PDFs; never recurse into outputs."""
    root = normalize_project_root(root)
    if not root or not os.path.isdir(root):
        raise ValueError("Корень проекта не найден: %s" % (root or "не выбран"))
    out = reports_folder(root)
    def pdfs(folder):
        if not os.path.isdir(folder):
            return []
        return [os.path.join(folder, name) for name in sorted(os.listdir(folder), key=str.casefold)
                if name.casefold().endswith(".pdf") and not name.casefold().startswith(".cutplan-")
                and os.path.isfile(os.path.join(folder, name))]
    return {"root": root, "output": out, "raw": pdfs(root), "processed": pdfs(out)}


def prepare_project_context(context=None, corrected_excel=None):
    """Exact fixed disk data owns reports; unsaved edits cannot become PDF facts."""
    result = copy.deepcopy(context or {})
    errors = []
    fixed = corrected_excel or result.get("fixed_excel") or ""
    result["fixed_excel"] = os.fspath(fixed) if fixed else ""
    # Only a successful exact read below may provide a trusted disk observation.
    result.pop('fixed_excel_fingerprint', None)
    if result.get("unsaved_changes") or result.get("project_dirty"):
        errors.append("Перечень содержит несохранённые изменения. Сохраните рабочий Excel перед обработкой PDF.")
        result.update(grouped_parts={}, group_info={}, rns_names={})
    elif fixed:
        # Always reread this exact file, even when its path equals an old context.
        # The project reader supplies the fingerprint of the SAME parsed bytes.
        try:
            if not os.path.isfile(fixed):
                raise ValueError("Исправленный Excel не найден: %s" % fixed)
            import excel_parser
            before = pdf_file_signature(fixed)
            groups, _count, launch, meta = excel_parser.parse_excel(fixed, preserve_positions=True)
            was_normalized = bool(meta.get("normalized"))
            ensure_project_groups(groups, meta)
            reader_fingerprint = (meta.get("working_fingerprint") or
                                  (meta.get("working_signature") or {}).get("sha256"))
            if was_normalized and not reader_fingerprint:
                raise ValueError("Читатель рабочего Excel не подтвердил отпечаток прочитанных байтов.")
            fingerprint = reader_fingerprint or before["sha256"]
            after = pdf_file_signature(fixed)
            if before["sha256"] != fingerprint or after["sha256"] != fingerprint:
                raise ValueError("Исправленный Excel изменился во время чтения; повторите загрузку.")
            result.update(grouped_parts=groups, group_info=meta.get("group_info", {}),
                          launch=launch, rns_names=meta.get("rns_names", {}),
                          fixed_excel_fingerprint=fingerprint)
        except Exception as error:
            result.update(grouped_parts={}, group_info={}, rns_names={})
            errors.append("Не удалось прочитать выбранный исправленный Excel: %s" % error)
    elif not result.get("grouped_parts"):
        errors.append("Не выбран исправленный Excel / итоговый контекст проекта.")
    result.setdefault("grouped_parts", {})
    result.setdefault("group_info", {})
    result.setdefault("rns_names", {})
    return result, errors


def _item_names(item):
    # The chosen SYM/actual corrected filename has priority over the SOURCE
    # Excel LR. A renamed original must not silently match the obsolete code.
    if 'НЕТ LR' in str(item.get('note') or '').upper() and not any(
            item.get(field) for field in ('confirmed_path', 'project_path', 'server_path', 'found_path', 'path')):
        return set()  # An unbound parser fallback is still not an actual SYM.
    selected = [item.get(field) for field in
                ("confirmed_name", "server_name", "part_name")]
    selected.extend(ntpath.splitext(ntpath.basename(str(item.get(field) or "")))[0]
                    for field in ("confirmed_path", "project_path", "server_path", "found_path", "path"))
    values = [value for value in selected if value]
    if not values:
        values = [item.get("excel_name")]
        values.extend(source.get("name") for source in item.get("lr_sources", [])
                      if isinstance(source, dict))
    return {part_identity(value) for value in values if value}


def project_part_index(context, prefix=None):
    index = {}
    for group, items in context.get("grouped_parts", {}).items():
        for item in items:
            if prefix == 'LS':
                paths = [item.get(field) for field in ('confirmed_path', 'project_path', 'server_path', 'found_path', 'path') if item.get(field)]
                names = [ntpath.splitext(ntpath.basename(str(path)))[0] for path in paths]
                if not names:
                    names = [next((item.get(field) for field in ('confirmed_name', 'server_name', 'part_name') if item.get(field)), '')]
                if not any(re.match(r'^\s*(?:LS|ЛС)\b', str(name), re.I) for name in names):
                    continue
            for identity in _item_names(item):
                index.setdefault(identity, set()).add(group)
    return index


def _drawing_token(value):
    text = ntpath.basename(str(value or ""))
    text = re.sub(r"\.(?:pdf|rns|drg|nc|sym)$", "", text, flags=re.I)
    text = re.sub(r"^(?:1\.3|1\.8|2\.0)_\d+_", "", text, flags=re.I)
    text = re.sub(r"^(?:LR|LS)\s+", "", text, flags=re.I)
    return re.sub(r"\s+", " ", text).strip().casefold()


def match_pdf_group(records, pdf_data, context, forced_group=None):
    """Intersection of exact LR+notice aliases, refined by final group format.

    Ambiguity remains an error until a user explicitly selects a compatible
    final group. Neither quantity nor PDF metal/grade/thickness guesses an
    assignment. The matched Excel group supplies material for the stamp/report.
    """
    index = project_part_index(context)
    errors, candidates = [], None
    valid = [record for record in records if record.get("prefix", "LR").upper() in ("LR", "LS", "ЛС")]
    if not valid:
        # Text-only PDFs (e.g. "Drawing Name LR 10.1 (01-123-24)") still carry an
        # exact identity; use it as a candidate when the drawing token of one
        # final group matches. Quantity is never guessed - the group format is.
        token = _drawing_token(pdf_data.get("draw_name"))
        tokens = {}
        for group, items in context.get("grouped_parts", {}).items():
            for item in items:
                for name in (item.get("server_name"), item.get("part_name"), item.get("excel_name")):
                    if _drawing_token(name):
                        tokens.setdefault(_drawing_token(name), set()).add(group)
                        break
        matched = tokens.get(token, set())
        if len(matched) == 1:
            return next(iter(matched)), []
        errors.append("В PDF не найдены фактические LR с количеством; укажите соответствие вручную.")
    for record in valid:
        identity = record.get("identity") or part_identity(record.get("name"))
        prefix = record.get('prefix', 'LR').upper().replace('ЛС', 'LS')
        matched = (project_part_index(context, prefix='LS') if prefix == 'LS' else index).get(identity, set())
        if not matched:
            errors.append("%s %s не найден в итоговых группах исправленного Excel." % (prefix, record.get("name", identity)))
        candidates = set(matched) if candidates is None else candidates.intersection(matched)
    groups = context.get("grouped_parts", {})
    if forced_group:
        if forced_group not in groups:
            errors.append("Сохраненная/выбранная группа больше не существует в проекте.")
            return None, errors
        if valid and forced_group not in (candidates or set()):
            errors.append("Выбранная группа не содержит все LR/извещения этой карты.")
            return None, errors
        # Explicit assignment may resolve a PDF whose text has no readable LR.
        return forced_group, [error for error in errors if not error.startswith("В PDF не найдены")]
    candidates = candidates or set()
    if len(candidates) > 1:
        wanted = _drawing_token(pdf_data.get("draw_name"))
        named = set()
        for group, name in context.get("rns_names", {}).items():
            token = _drawing_token(name)
            if token and (wanted == token or re.match(re.escape(token) + r"\s*-\s*\d+(?:s\d+)?$", wanted)):
                named.add(group)
        if candidates.intersection(named):
            candidates.intersection_update(named)
    if len(candidates) > 1:
        width, height = float(pdf_data.get("w") or 0), float(pdf_data.get("h") or 0)
        size_matches = set()
        for group in candidates:
            info = context.get("group_info", {}).get(group, {})
            if info.get("sheet_size_found"):
                try:
                    dims = sorted((float(info["sheet_x"]), float(info["sheet_y"])))
                    actual = sorted((width, height))
                    if min(actual) > 0 and all(abs(a - b) < 2 for a, b in zip(dims, actual)):
                        size_matches.add(group)
                except (KeyError, ValueError, TypeError):
                    pass
        if size_matches:
            candidates.intersection_update(size_matches)
    if len(candidates) == 1 and not errors:
        return next(iter(candidates)), []
    if len(candidates) > 1:
        errors.append("LR подходят нескольким группам материала/формата/пленки/ТТИ; выберите группу вручную.")
    elif not errors:
        errors.append("LR карты не принадлежат одной итоговой группе проекта.")
    return None, errors


def machine_prefix(material, settings=None):
    # Keep the real shop rules, including their default 2.0 and 1.3 priority.
    if re.search(r"-\s*1\.3", str(material or "")):
        return "1.3"
    if re.search(r"-\s*1\.8", str(material or "")):
        return "1.8"
    return "2.0"


def describe_project_pdf(path, context, settings=None, overrides=None):
    settings = settings or {}
    source_signature = pdf_file_signature(path)
    sheets, w, h, size, drawing, material, hours = parse_pdf_data(path)
    persisted = read_pdf_workflow_info(path)
    override = dict(persisted)
    manual = dict(overrides or {})
    if manual.get("_source_signature") is not None and manual["_source_signature"] != source_signature:
        manual = {}  # Edits belong to the old bytes, not a replacement PDF.
    override.update(manual)
    info = {"original_name": os.path.basename(path), "source_path": path,
            "source_signature": source_signature,
            "draw_name": drawing, "pdf_material": material,
            "num_sheets": sheets, "w": w, "h": h, "sheet_size_str": size,
            "prefix": machine_prefix(material), "run_hours": hours,
            "is_processed": bool(persisted),
            "suffix": override.get("suffix") or determine_suffix(w, h, settings.get("sheet_rules", DEFAULT_RULES)),
            "sort_key": get_sort_key(drawing)}
    records = parse_pdf_part_records(path)
    group, errors = match_pdf_group(records, info, context, override.get("group_key"))
    info["group_key"], info["errors"] = group, errors
    g_info = context.get("group_info", {}).get(group, {})
    info["material_line"] = str(g_info.get("material_text") or "")
    info["material_order"] = g_info.get("material_order")
    meta = material_metadata(info["material_line"])
    info["material"] = meta["label"] if settings.get("excel_auto", True) else ""
    # Use the final group decisions, not the original Excel film guess.
    info["film"] = bool(g_info.get("film_possible") and not g_info.get("film"))
    for field in ("material", "film", "extra", "suffix", "size", "out_name"):
        if field in override:
            info[field] = override[field]
    info["raw_name"] = persisted.get("raw_name", os.path.basename(path))
    if not quantity_validation.validate_quantity(sheets)['valid']:
        info["errors"].append("Number of Sheets не прочитан или не является положительным целым числом; количество листов неизвестно.")
    if hours is None:
        info["errors"].append("Run Time не прочитан; нормо-часы на лист требуют проверки.")
    if not info["material_line"]:
        info["errors"].append("Номенклатура материала не определена; выберите итоговую группу.")
    if pdf_file_signature(path) != source_signature:
        raise ValueError("PDF изменился во время разбора; обновите список файлов.")
    return info


def plan_pdf_outputs(infos):
    counters = {}
    result = sorted(infos, key=lambda item: (item.get("prefix", "2.0"), item.get("sort_key", ())))
    for info in result:
        if info.get("is_processed"):
            info["out_name"] = os.path.basename(info.get("source_path", ""))
            continue
        prefix = info.get("prefix", "2.0")
        counters[prefix] = counters.get(prefix, 0) + 1
        safe = re.sub(r'[\\/*?:"<>|\x00-\x1f]', "", str(info.get("draw_name") or "карта")).strip(" .") or "карта"
        info["out_name"] = "%s_%02d_%s.pdf" % (prefix, counters[prefix], safe[:160])
    return result


def _report_display_name(value):
    """Remove service markers for display only; keep physical PDF names intact."""
    name = ntpath.basename(os.fspath(value)) if value else ""
    name = re.sub(r"^(?:1\.3|1\.8|2\.0)_[0-9]+_", "", name)
    return re.sub(r"\.pdf$", "", name, flags=re.I)


def report_row(info, number):
    old_remnant = info.get("suffix") in ("обрезь", "обрезь подобрать")
    quantity = quantity_validation.validate_quantity(info.get("num_sheets"))
    sheets = int(quantity['value']) if quantity['valid'] else None
    try:
        order = int(info.get("material_order"))
    except (TypeError, ValueError):
        order = None
    try:
        machine = str(info.get("prefix") or "")
    except (TypeError, ValueError):
        machine = ""
    hours = info.get("run_hours")
    return [number, order, info.get("material_line") or "ТРЕБУЕТ РУЧНОГО СОПОСТАВЛЕНИЯ",
            _report_display_name(info.get("out_name") or info.get("source_path")),
            None if old_remnant else sheets, machine,
            max(0.100, round(float(hours), 3)) if hours is not None else None,
            bool(old_remnant), info.get("sheet_size_str", "") if old_remnant else None]


def build_project_report(root, corrected_excel=None, context=None, include_planned=False):
    """Actual output-folder report; raw/planned rows require explicit opt-in."""
    expected_root = normalize_project_root((context or {}).get("root") or "")
    actual_root = normalize_project_root(root)
    if expected_root and os.path.normcase(expected_root) != os.path.normcase(actual_root):
        return {"headers": list(REPORT_HEADERS), "rows": [], "files": [], "infos": [],
                "root": actual_root, "fixed_excel": "",
                "errors": ["Контекст относится к другому корню проекта; обновите проект перед отчетом."]}
    prepared, errors = prepare_project_context(context, corrected_excel)
    result = {"headers": list(REPORT_HEADERS), "rows": [], "errors": list(errors), "files": [], "infos": [],
              "root": actual_root, "fixed_excel": prepared.get("fixed_excel", ""),
              "data_revision": prepared.get('data_revision'),
              "fixed_excel_fingerprint": prepared.get('fixed_excel_fingerprint', ''),
              "include_planned": bool(include_planned), "title": "Отчет по картам раскроя"}
    try:
        paths = scan_project_pdfs(root)
    except (ValueError, OSError) as error:
        result["errors"].append(str(error))
        return result
    settings = prepared.get("pdf_settings", {})
    manual = prepared.get("pdf_overrides", {})
    actual_infos = []
    for path in paths["processed"]:
        try:
            # Actual saved metadata owns its suffix/annotation; do not present
            # unsaved raw-panel edits as facts about an existing output file.
            info = describe_project_pdf(path, prepared, settings, manual.get(os.path.basename(path)))
            info["out_name"] = os.path.basename(path)
            actual_infos.append(info)
        except Exception as error:
            result["errors"].append("%s: %s" % (os.path.basename(path), error))
    all_infos = list(actual_infos)
    if include_planned:
        raw_infos = []
        for path in paths["raw"]:
            try:
                info = describe_project_pdf(path, prepared, settings, manual.get(os.path.basename(path)))
                if not info.get("is_processed"):
                    raw_infos.append(info)
            except Exception as error:
                result["errors"].append("%s: %s" % (os.path.basename(path), error))
        existing_names = {info["out_name"].casefold() for info in actual_infos}
        existing_raw = {str(info.get("raw_name") or "").casefold() for info in actual_infos}
        for info in plan_pdf_outputs(raw_infos):
            if (info["out_name"].casefold() not in existing_names and
                    info["original_name"].casefold() not in existing_raw):
                all_infos.append(info)
                result["title"] = "План, файлы ещё не созданы"
    all_infos.sort(key=lambda info: (info.get("material_order") or 10 ** 9,
                                     str(info.get("prefix", "")), info.get("sort_key", ()),
                                     info.get("out_name", "")))
    actual_paths = {info["source_path"] for info in actual_infos}
    for number, info in enumerate(all_infos, 1):
        result["rows"].append(report_row(info, number))
        result["errors"].extend("%s: %s" % (info.get("out_name"), error) for error in info.get("errors", []))
        if info["source_path"] in actual_paths:
            result["files"].append(info["source_path"])
    result["infos"] = all_infos
    if result['fixed_excel'] and result['fixed_excel_fingerprint']:
        try:
            unchanged = pdf_file_signature(result['fixed_excel'])['sha256'] == result['fixed_excel_fingerprint']
        except (OSError, ValueError):
            unchanged = False
        if not unchanged:
            result['fixed_excel_fingerprint'] = ''
            result['rows'], result['files'], result['infos'] = [], [], []
            result['errors'].append('Рабочий Excel изменился во время подготовки отчёта; повторите обновление.')
    result["errors"] = list(dict.fromkeys(result["errors"]))
    return result


def parse_excel_orders(path):
    """Compatibility API, now exact LR+notice keys and row-scoped groups."""
    context, errors = prepare_project_context(corrected_excel=path)
    if errors:
        raise ValueError("\n".join(errors))
    result = {}
    for group, items in context["grouped_parts"].items():
        info = context["group_info"].get(group, {})
        meta = material_metadata(info.get("material_text", ""))
        for item in items:
            record = {"qty": str(item.get("qty") or ""), "material": meta["label"],
                      "film_possible": info.get("film_possible", meta["film_possible"]),
                      "tti": bool(info.get("tti")), "film": bool(info.get("film")),
                      "line": info.get("material_text", ""), "group_key": group,
                      "row_id": item.get("row_id"), "material_order": info.get("material_order")}
            for name in _item_names(item):
                result.setdefault(name, []).append(dict(record))
    return result, len(context["grouped_parts"])


def read_xlsx_rows(path):
    """Retain sparse Excel column positions instead of compacting XML cells."""
    import openpyxl
    workbook = openpyxl.load_workbook(path, data_only=True, read_only=True)
    try:
        return [list(row) for row in workbook.active.iter_rows(values_only=True)]
    finally:
        workbook.close()


def material_cell_colors(rows):
    seen, colors = set(), []
    for row in rows:
        text = re.sub(r"\s+", " ", str(row[MATERIAL_COLUMN] or "")).strip().casefold()
        repeat = bool(text and text in seen)
        colors.append(REPEATED_MATERIAL_COLOR if repeat else FIRST_MATERIAL_COLOR)
        if text:
            seen.add(text)
    return colors


def write_xlsx(path, rows, headers=None):
    """Atomically write an actual styled XLSX with numeric/bool cell types."""
    import openpyxl
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
    data = [list(row) for row in rows]
    if headers is None:
        if data and data[0] == REPORT_HEADERS:
            data = data[1:]
        headers = REPORT_HEADERS
    else:
        headers = list(headers)
    if list(headers) != REPORT_HEADERS or any(len(row) != 9 for row in data):
        raise ValueError("Отчет должен содержать согласованные 9 колонок.")
    for row in data:
        machine = row[5]
        if machine is not None and machine != "":
            if isinstance(machine, bool):
                raise ValueError("Номер РМ должен быть текстовым идентификатором станка.")
            machine = ("%.1f" % machine) if isinstance(machine, (int, float)) else str(machine)
            if machine not in ("1.3", "1.8", "2.0"):
                raise ValueError("Неизвестный Номер РМ: %s" % machine)
            row[5] = machine
    target = os.path.abspath(os.fspath(path))
    if not os.path.isdir(os.path.dirname(target)):
        raise ValueError("Папка для сохранения отчета не существует.")
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.title = "Отчет"
    sheet.append(list(headers))
    thin = Side(style="thin", color="D9DFE7")
    for cell in sheet[1]:
        cell.font = Font(name="Arial", size=10, bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="2F5597")
        cell.alignment = Alignment(wrap_text=True, vertical="center")
    for row_number, (row, color) in enumerate(zip(data, material_cell_colors(data)), 2):
        sheet.append(row)
        for cell in sheet[row_number]:
            # Strings resembling formulas are identifiers, not executable formulas.
            if isinstance(cell.value, str):
                cell.data_type = "s"
            cell.font = Font(name="Arial", size=10, color="000000")
            cell.alignment = Alignment(wrap_text=True, vertical="top")
            cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)
        sheet.cell(row_number, 3).font = Font(name="Arial", size=10, color=color)
        sheet.cell(row_number, 6).number_format = "@"
        sheet.cell(row_number, 7).number_format = "0.000"
    for index, width in enumerate((6, 12, 70, 52, 18, 13, 24, 12, 22), 1):
        sheet.column_dimensions[get_column_letter(index)].width = width
    sheet.row_dimensions[1].height = 42
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    sheet.page_setup.orientation = "landscape"
    sheet.page_setup.paperSize = sheet.PAPERSIZE_A4
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 0
    sheet.print_title_rows = "1:1"
    fd, temporary = tempfile.mkstemp(prefix=".cutplan-report-", suffix=".xlsx", dir=os.path.dirname(target))
    os.close(fd)
    try:
        workbook.save(temporary)
        # Reopen before replacing the previous good report.
        # Eager mode closes worksheet ZipExtFile streams before Windows rename.
        # A partially consumed read_only row generator can keep temp.xlsx locked
        # even after workbook.close() on openpyxl 3.1.x.
        check = openpyxl.load_workbook(temporary, read_only=False, data_only=False)
        try:
            if [cell.value for cell in check.active[1]] != REPORT_HEADERS:
                raise ValueError("Проверка записанного отчета не пройдена.")
        finally:
            check.close()
        os.replace(temporary, target)
    finally:
        workbook.close()
        if os.path.isfile(temporary):
            os.remove(temporary)
    return target
