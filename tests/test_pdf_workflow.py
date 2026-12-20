"""Synthetic PDF/XLSX workflows; injected print backend, no app/server/printer.

The caller may supply isolated CUTPLAN_* directories. Defaults are private
process-temporary directories set BEFORE importing any application modules.
"""
import copy
import ctypes
import os
from pathlib import Path
import sys
import tempfile
import threading
import types
import unittest
from unittest import mock

ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))
_ISOLATION = tempfile.TemporaryDirectory(prefix="cph-pdf-import-")
os.environ.setdefault("CUTPLAN_DATA_DIR", os.path.join(_ISOLATION.name, "data"))
os.environ.setdefault("CUTPLAN_TEMPLATES_DIR", os.path.join(_ISOLATION.name, "templates"))

import fitz
import openpyxl
import material_rules
import pdf_editor
import pdf_report
import pdf_panel
import print_adapter
from project_model import part_identity
from report_table import ReportTable


def context_for(groups=None):
    groups = groups or {"group-a": [("38.0020 (11)", "38.0020 (11)")]}
    parts, info = {}, {}
    for order, (key, members) in enumerate(groups.items(), 1):
        parts[key] = [{"excel_name": original, "part_name": selected,
                       "server_name": selected, "qty": str(order), "row_id": "%s-%d" % (key, n)}
                      for n, (original, selected) in enumerate(members)]
        info[key] = {"material_text": "Лист AISI304 1.0 2500x1250", "material_order": order,
                     "family": "n304", "thick": "1.0", "sheet_x": 2500, "sheet_y": 1250,
                     "sheet_size_found": True, "sheet_size_text": "2500x1250",
                     "film_possible": True, "film": True, "tti": False}
    return {"grouped_parts": parts, "group_info": info, "rns_names": {}}


def make_pdf(path, name="card-1", size="2500x1250", sheets=4,
             lr="LR 38.0020 (11) 2", runtime="0 Hrs. 7 Min. 45 Sec.", pages=1):
    with fitz.open() as document:
        first = document.new_page(width=400, height=400)
        first.insert_text((20, 25), "Drawing Name %s Issue 1\nMaterial AISI304-1.8\nSheet Size %s\nNumber of Sheets %s\nRun Time %s\n%s" %
                          (name, size, sheets, runtime, lr), fontsize=10)
        for number in range(1, pages):
            page = document.new_page(width=400, height=400)
            page.insert_text((20, 25), "Important page %d" % number)
        document.save(str(path))
    return str(path)


def builtin_fonts_only():
    original = fitz.Page.insert_font
    def insert(page, *args, **kwargs):
        if kwargs.get("fontfile"):
            raise RuntimeError("external fonts intentionally disabled in test")
        return original(page, *args, **kwargs)
    return mock.patch.object(fitz.Page, "insert_font", new=insert)


class MaterialRuleTests(unittest.TestCase):
    def test_approved_annotations_and_families(self):
        examples = [
            ("Лист ст3 черная сталь", "fe37", ""),
            ("Лист AISI 304", "n304", ""),
            ("Лист AISI 304L", "n304", ""),
            ("Лист AISI 321", "n321", "321 нерж."),
            ("Лист 12Х18Н10Т", "n321", "321 нерж."),
            ("Лист АМг3М", "al", "алюм. АМг3М"),
            ("Лист оцинкованный", "zn", "оцинк."),
            ("Лист AISI316L", "n316", "316 нерж."),
            ("Лист медный", "cu", "медь"),
            ("Лист луженый", "sn", "луж."),
        ]
        for text, family, label in examples:
            with self.subTest(text=text):
                meta = material_rules.material_metadata(text)
                self.assertEqual(meta["family"], family)
                self.assertEqual(meta["label"], label)

    def test_china_is_the_approved_phrase_rule_not_origin_inference(self):
        meta = material_rules.material_metadata("STAINLESS \n STEEL\tSHEET AISI304L")
        self.assertTrue(meta["china"])
        self.assertEqual(meta["label"], "Китай")
        self.assertEqual(meta["grade"], "304L")
        combined = material_rules.material_metadata("Stainless steel sheet AISI321 mirror")
        self.assertEqual(combined["family"], "zerk")
        self.assertEqual(combined["label"], "321 нерж., зерк, Китай")

    def test_negative_film_is_not_film_possible(self):
        self.assertFalse(material_rules.material_metadata("AISI304 без пленки")["film_possible"])
        self.assertTrue(material_rules.material_metadata("AISI304 2B+LASER FILM")["film_possible"])


class PdfDataAndGroupTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory(prefix="cph-pdf-workflow-")
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        self.context = context_for()

    def test_notices_and_lr_ls_prefixes_are_not_lost(self):
        path = make_pdf(self.root / "raw.pdf", lr="LR 38.0020 (11) 2\nLR 38.0020 [12] 3\nLS 99.1 4")
        records = pdf_editor.parse_pdf_part_records(path)
        self.assertEqual([(row["prefix"], row["identity"], row["qty"]) for row in records],
                         [("LR", "38.0020|11", 2), ("LR", "38.0020|12", 3), ("LS", "99.1|", 4)])

    def test_time_is_per_one_sheet_three_decimals(self):
        path = make_pdf(self.root / "raw.pdf", sheets=4)
        data = pdf_editor.parse_pdf_data(path)
        self.assertEqual(data[0], "4")
        self.assertEqual(data[-1], 0.129)
        report = pdf_report.build_project_report(self.root, context=self.context, include_planned=True)
        self.assertEqual(report["headers"], pdf_report.REPORT_HEADERS)
        self.assertEqual(len(report["rows"][0]), 9)
        self.assertEqual(report["rows"][0][4], 4)
        self.assertEqual(report["rows"][0][6], 0.129)
        self.assertEqual(report["rows"][0][5], "1.8")
        self.assertEqual(report["files"], [])  # Planned files are not printable yet.

    def test_runtime_floor(self):
        path = make_pdf(self.root / "short.pdf", runtime="0 Hrs. 0 Min. 1 Sec.")
        self.assertEqual(pdf_editor.parse_pdf_data(path)[-1], 0.100)

    def test_selected_corrected_name_not_obsolete_source_lr(self):
        context = context_for({"a": [("38.0020 (11)", "77.001 (12)")]})
        old = make_pdf(self.root / "old.pdf")
        info = pdf_report.describe_project_pdf(old, context)
        self.assertIsNone(info["group_key"])
        selected = make_pdf(self.root / "right.pdf", lr="LR 77.001 (12) 2")
        self.assertEqual(pdf_report.describe_project_pdf(selected, context)["group_key"], "a")

    def test_different_notice_never_falls_back_by_code_or_quantity(self):
        path = make_pdf(self.root / "other.pdf", lr="LR 38.0020 (12) 1")
        info = pdf_report.describe_project_pdf(path, self.context)
        self.assertIsNone(info["group_key"])
        self.assertTrue(any("извещ" in error or "не найден" in error for error in info["errors"]))

    def test_ls_is_not_a_replacement_for_actual_lr(self):
        path = make_pdf(self.root / "ls.pdf", lr="LS 38.0020 (11) 2")
        self.assertIsNone(pdf_report.describe_project_pdf(path, self.context)["group_key"])

    def test_ambiguous_final_groups_require_explicit_assignment(self):
        context = context_for({"a": [("38.0020 (11)", "38.0020 (11)")],
                               "b": [("38.0020 (11)", "38.0020 (11)")]})
        context["group_info"]["b"].update(film=False, tti=True)
        path = make_pdf(self.root / "ambiguous.pdf", lr="LR 38.0020 (11) 1")
        info = pdf_report.describe_project_pdf(path, context)
        self.assertIsNone(info["group_key"])
        self.assertTrue(any("нескольким группам" in error for error in info["errors"]))
        manual = pdf_report.describe_project_pdf(path, context, overrides={"group_key": "b", "material": "ручная приписка"})
        self.assertEqual(manual["group_key"], "b")
        self.assertTrue(manual["film"])
        self.assertEqual(manual["material"], "ручная приписка")
        self.assertEqual(manual["material_order"], 2)

    def test_pdf_metal_is_not_checked_and_excel_owns_stamp_and_report(self):
        path = make_pdf(self.root / 'different-metal.pdf')  # PDF says AISI304.
        self.context['group_info']['group-a'].update(
            material_text='Лист оцинкованный 1,0х1250х2500', family='zn')
        info = pdf_report.describe_project_pdf(path, self.context)
        self.assertEqual(info['group_key'], 'group-a')
        self.assertEqual(info['errors'], [])
        self.assertEqual(info['material'], 'оцинк.')
        self.assertEqual(pdf_report.report_row(info, 1)[2], 'Лист оцинкованный 1,0х1250х2500')

    def test_pdf_metal_and_thickness_cannot_guess_an_ambiguous_group(self):
        context = context_for({'a': [('38.0020 (11)', '38.0020 (11)')],
                               'b': [('38.0020 (11)', '38.0020 (11)')]})
        context['group_info']['b'].update(family='al', thick='5', material_text='Лист алюминиевый')
        records = [{'prefix': 'LR', 'identity': '38.0020|11', 'name': '38.0020 (11)', 'qty': 1}]
        for material in ('AL', 'AISI304', '', 'UNKNOWN'):
            group, errors = pdf_report.match_pdf_group(records,
                {'pdf_material': material, 'thick': '5', 'w': 2500, 'h': 1250}, context)
            self.assertIsNone(group)
            self.assertTrue(any('нескольким группам' in error for error in errors))

    def test_format_can_disambiguate_same_exact_lr(self):
        context = context_for({"a": [("38.0020 (11)", "38.0020 (11)")],
                               "b": [("38.0020 (11)", "38.0020 (11)")]})
        context["group_info"]["b"].update(sheet_x=3000, sheet_y=1500)
        path = make_pdf(self.root / "format.pdf")
        self.assertEqual(pdf_report.describe_project_pdf(path, context)["group_key"], "a")

    def test_remnant_means_input_blank_and_sheet_count_is_blank(self):
        path = make_pdf(self.root / "remnant.pdf", size="700x400", sheets=3)
        result = pdf_report.build_project_report(self.root, context=self.context, include_planned=True)
        row = result["rows"][0]
        self.assertIsNone(row[4])
        self.assertIs(row[7], True)
        self.assertEqual(row[8], "700x400")

    def test_root_and_case_insensitive_reports_do_not_recurse(self):
        make_pdf(self.root / "raw.pdf")
        output = self.root / "оТчЕтЫ"
        output.mkdir()
        nested = output / "Отчеты"
        nested.mkdir()
        make_pdf(nested / "not-an-input.pdf")
        self.assertEqual(pdf_report.reports_folder(self.root), str(output))
        self.assertEqual(pdf_report.normalize_project_root(output), str(self.root))
        scan = pdf_report.scan_project_pdfs(output)
        self.assertEqual(len(scan["raw"]), 1)
        self.assertEqual(scan["processed"], [])
        self.assertFalse((nested / "Отчеты").exists())

    def test_fixed_excel_is_exact_and_missing_file_does_not_use_source(self):
        fixed = self.root / "exact_fixed.xlsx"
        fixed.write_bytes(b"placeholder; parser is injected")
        wrong = self.root / "first_source.xlsx"
        wrong.write_bytes(b"not selected")
        meta = {"normalized": True, "group_info": self.context["group_info"], "rns_names": {},
                "working_signature": pdf_editor.pdf_file_signature(fixed)}
        with mock.patch("excel_parser.parse_excel", return_value=(copy.deepcopy(self.context["grouped_parts"]), 1, "42", meta)) as parse:
            prepared, errors = pdf_report.prepare_project_context(corrected_excel=fixed)
            self.assertFalse(errors)
            parse.assert_called_once_with(fixed, preserve_positions=True)
            self.assertEqual(prepared["launch"], "42")
        prepared, errors = pdf_report.prepare_project_context({"source_excel": str(wrong)}, self.root / "missing.xlsx")
        self.assertTrue(errors)
        self.assertFalse(prepared["grouped_parts"])

    def test_processed_pdf_is_atomic_preserves_source_and_all_content_pages(self):
        path = make_pdf(self.root / "raw.pdf", pages=2)
        original = Path(path).read_bytes()
        info = pdf_report.plan_pdf_outputs([pdf_report.describe_project_pdf(path, self.context)])[0]
        output = self.root / "Отчеты"
        output.mkdir()
        target = output / info["out_name"]
        with builtin_fonts_only():
            success, message = pdf_editor.overlay_parameters_on_pdf(path, str(target), info, [], None)
        self.assertTrue(success, message)
        self.assertEqual(Path(path).read_bytes(), original)
        with fitz.open(str(target)) as doc:
            self.assertEqual(doc.page_count, 2)
        saved = pdf_editor.read_pdf_workflow_info(str(target))
        self.assertEqual(saved["raw_name"], "raw.pdf")
        self.assertEqual(saved["group_key"], "group-a")
        result = pdf_report.build_project_report(self.root, context=self.context)
        self.assertEqual(len(result["rows"]), 1)
        self.assertEqual(result["rows"][0][3], "card-1")
        self.assertEqual(result["files"], [str(target)])
        before = target.read_bytes()
        with builtin_fonts_only(), mock.patch.object(pdf_editor.os, "replace", side_effect=OSError("synthetic replace failure")):
            success, _message = pdf_editor.overlay_parameters_on_pdf(path, str(target), info, [], None)
        self.assertFalse(success)
        self.assertEqual(target.read_bytes(), before)
        self.assertEqual(list(output.glob(".cutplan-pdf-*")), [])

    def test_original_cannot_be_overwritten(self):
        path = make_pdf(self.root / "original.pdf")
        before = Path(path).read_bytes()
        success, error = pdf_editor.overlay_parameters_on_pdf(path, path, {}, [], None)
        self.assertFalse(success)
        self.assertIn("нельзя перезаписывать", error)
        self.assertEqual(Path(path).read_bytes(), before)


    def test_final_film_flag_is_independent_of_tti_in_all_four_cases(self):
        path = make_pdf(self.root / "film.pdf")
        for tti in (False, True):
            for film in (False, True):
                with self.subTest(tti=tti, film=film):
                    context = copy.deepcopy(self.context)
                    context["group_info"]["group-a"].update(film_possible=True, film=film, tti=tti)
                    info = pdf_report.describe_project_pdf(path, context)
                    self.assertEqual(info["film"], not film)

    def test_actual_report_stays_empty_until_outputs_exist(self):
        make_pdf(self.root / "raw.pdf")
        result = pdf_report.build_project_report(self.root, context=self.context)
        self.assertEqual(result["rows"], [])
        self.assertEqual(result["files"], [])
        preview = pdf_report.build_project_report(self.root, context=self.context, include_planned=True)
        self.assertEqual(len(preview["rows"]), 1)
        self.assertEqual(preview["title"], "План, файлы ещё не созданы")
        self.assertEqual(preview["files"], [])

    def test_project_scoped_path_matches_without_global_storage_probe(self):
        context = context_for({"a": [("38.0020 (11)", "")]})
        item = context["grouped_parts"]["a"][0]
        item["project_path"] = r"D:\synthetic-never-opened\77.1 (12).sym"
        path = make_pdf(self.root / "project-path.pdf", lr="LR 77.1 (12) 2")
        self.assertEqual(pdf_report.describe_project_pdf(path, context)["group_key"], "a")

    def test_missing_quantity_does_not_steal_last_digit_of_lr(self):
        path = make_pdf(self.root / "no-count.pdf", lr="LR 38.0020")
        self.assertEqual(pdf_editor.parse_pdf_part_records(path), [])

    def test_decimal_thickness_rns_names_can_disambiguate(self):
        context = context_for({"a": [("38.0020 (11)", "38.0020 (11)")],
                               "b": [("38.0020 (11)", "38.0020 (11)")]})
        context["rns_names"] = {"a": "run -1.0n -2500x1250 -TTI -nofoil.rns",
                                "b": "run -1.0n -2500x1250 -noTTI -foil.rns"}
        path = make_pdf(self.root / "named.pdf", name="run -1.0n -2500x1250 -TTI -nofoil-1")
        self.assertEqual(pdf_report.describe_project_pdf(path, context)["group_key"], "a")

    def test_wrong_project_context_does_not_produce_stale_rows(self):
        context = dict(self.context, root=str(self.root / "different-project"))
        make_pdf(self.root / "raw.pdf")
        result = pdf_report.build_project_report(self.root, context=context)
        self.assertEqual(result["rows"], [])
        self.assertEqual(result["files"], [])
        self.assertTrue(any("другому корню" in error for error in result["errors"]))

    def test_pending_atomic_pdf_is_not_discovered_or_printable(self):
        out = self.root / "Отчеты"
        out.mkdir()
        make_pdf(out / ".cutplan-pdf-pending.pdf")
        self.assertEqual(pdf_report.scan_project_pdfs(self.root)["processed"], [])


class ReportStyleTests(unittest.TestCase):
    def test_xlsx_roundtrip_types_three_decimals_and_only_material_gray(self):
        rows = [[1, 1, "Лист AISI304", "1.8_01_card.pdf", 3, 1.8, 0.129, False, None],
                [2, 1, "Лист AISI304", "1.8_02_card.pdf", None, 1.8, 0.1, True, "700x400"]]
        with tempfile.TemporaryDirectory(prefix="cph-report-test-") as temp:
            target = os.path.join(temp, "Отчет.xlsx")
            pdf_report.write_xlsx(target, rows, headers=pdf_report.REPORT_HEADERS)
            workbook = openpyxl.load_workbook(target, data_only=False)
            try:
                sheet = workbook.active
                self.assertEqual([cell.value for cell in sheet[1]], pdf_report.REPORT_HEADERS)
                self.assertEqual(sheet["A2"].data_type, "n")
                self.assertEqual(sheet["F2"].data_type, "s")
                self.assertEqual(sheet["F2"].value, "1.8")
                self.assertEqual(sheet["F2"].number_format, "@")
                self.assertEqual(sheet["G2"].value, 0.129)
                self.assertEqual(sheet["G2"].number_format, "0.000")
                self.assertEqual(sheet["H3"].data_type, "b")
                self.assertIs(sheet["H3"].value, True)
                self.assertIsNone(sheet["E3"].value)
                self.assertTrue(sheet["C2"].font.color.rgb.endswith("000000"))
                self.assertTrue(sheet["C3"].font.color.rgb.endswith("808080"))
                self.assertTrue(sheet["D3"].font.color.rgb.endswith("000000"))
                self.assertEqual(sheet.freeze_panes, "A2")
            finally:
                workbook.close()

    def test_report_can_be_atomically_replaced_twice_without_zip_locks(self):
        row = [1, 1, "Материал", "a.pdf", 1, "2.0", 0.123, False, None]
        with tempfile.TemporaryDirectory(prefix="cph-report-lock-") as temp:
            target = os.path.join(temp, "Отчет.xlsx")
            pdf_report.write_xlsx(target, [row], headers=pdf_report.REPORT_HEADERS)
            row[6] = 0.456
            pdf_report.write_xlsx(target, [row], headers=pdf_report.REPORT_HEADERS)
            workbook = openpyxl.load_workbook(target, read_only=False, data_only=False)
            try:
                self.assertEqual(workbook.active["G2"].value, 0.456)
                self.assertEqual(workbook.active["F2"].value, "2.0")
            finally:
                workbook.close()
            self.assertEqual(list(Path(temp).glob(".cutplan-report-*")), [])

    def test_canvas_colors_only_one_cell_and_get_rows_is_defensive(self):
        table = ReportTable.__new__(ReportTable)
        table.headers, table.widths = list(pdf_report.REPORT_HEADERS), [100] * 9
        table.body, table.header, table.row_height = mock.Mock(), mock.Mock(), 46
        rows = [[1, 1, "Материал", "a.pdf", 1, 2.0, 0.1, False, None],
                [2, 1, "Материал", "b.pdf", 1, 2.0, 0.1, False, None]]
        table.set_rows(rows)
        self.assertEqual(table.get_cell_color(0, 2), "#000000")
        self.assertEqual(table.get_cell_color(1, 2), "#808080")
        self.assertEqual(table.get_cell_color(1, 3), "#000000")
        copied = table.get_rows()
        copied[0][2] = "changed outside"
        self.assertEqual(table.get_rows()[0][2], "Материал")


class PdfStopAndPrintTests(unittest.TestCase):
    def _worker_stop(self, files):
        event = threading.Event()
        owner = types.SimpleNamespace(stop_event=event, _process_progress=mock.Mock(), _process_done=mock.Mock())
        def overlay(**kwargs):
            event.set()
            return True, ""
        snapshots = {name: {"out_name": "output-" + name, "lines": []} for name in files}
        report = {"headers": pdf_report.REPORT_HEADERS, "rows": [], "files": [], "errors": []}
        with mock.patch.object(pdf_panel, "overlay_parameters_on_pdf", side_effect=overlay) as process, \
                mock.patch.object(pdf_panel, "build_project_report", return_value=report), \
                mock.patch.object(pdf_panel, "ui_call", side_effect=lambda obj, callback, *args: callback(*args)):
            pdf_panel.PdfPanel._process_worker(owner, "synthetic-root", "synthetic-output", files, snapshots,
                                               {"font_path": None}, {}, True)
        self.assertEqual(process.call_count, 1)
        self.assertTrue(owner._process_done.call_args[0][4])
        self.assertEqual(owner._process_done.call_args[0][0], 1)

    def test_stop_cancels_remaining_without_worker_tk_getters(self):
        self._worker_stop(["a.pdf", "b.pdf"])

    def test_stop_during_only_last_pdf_is_reported_as_stopped(self):
        self._worker_stop(["only.pdf"])

    def test_send_to_check_method_was_removed(self):
        self.assertFalse(hasattr(pdf_panel.PdfPanel, "send_to_check"))

    def test_print_injected_backend_all_pages_order_and_deduplication(self):
        with tempfile.TemporaryDirectory(prefix="cph-print-test-") as temp:
            a = make_pdf(Path(temp) / "a.pdf", pages=2)
            b = make_pdf(Path(temp) / "b.pdf", pages=3)
            backend = mock.Mock()
            backend.choose_printer.return_value = {"printer": "synthetic-no-device"}
            def submit(path, selection, stop):
                with fitz.open(path) as doc:
                    return {"pages": doc.page_count, "job_id": 123}
            backend.submit_pdf.side_effect = submit
            with mock.patch.object(print_adapter, "WindowsPrintBackend", side_effect=AssertionError("real printer prohibited")):
                result = print_adapter.print_pdf_files([b, a, b], backend=backend, owner=999)
            self.assertEqual(len(result['sent']), 1)
            self.assertEqual(result['sent'][0]['source_files'], [b, a])
            self.assertEqual(result['sent'][0]['pages'], 5)
            backend.submit_pdf.assert_called_once()
            self.assertFalse(result["failed"])
            backend.choose_printer.assert_called_once_with(999)
            backend.close_selection.assert_called_once()

    def test_empty_print_batch_never_constructs_native_backend(self):
        with mock.patch.object(print_adapter, "WindowsPrintBackend", side_effect=AssertionError("native access prohibited")):
            result = print_adapter.print_pdf_files([])
        self.assertEqual(result["sent"], [])
        self.assertEqual(result["failed"], [])

    @unittest.skipUnless(os.name == "nt", "Windows structure ABI only")
    def test_native_printdlg_layout_without_calling_printer_api(self):
        expected = 120 if ctypes.sizeof(ctypes.c_void_p) == 8 else 66
        self.assertEqual(ctypes.sizeof(print_adapter.PRINTDLGW), expected)

    def test_cleanup_error_does_not_erase_accepted_queue_jobs(self):
        with tempfile.TemporaryDirectory(prefix="cph-print-cleanup-") as temp:
            path = make_pdf(Path(temp) / "queued.pdf")
            backend = mock.Mock()
            backend.choose_printer.return_value = {"printer": "synthetic"}
            backend.submit_pdf.return_value = {"pages": 1, "job_id": 123}
            backend.close_selection.side_effect = RuntimeError("synthetic cleanup failure")
            result = print_adapter.print_pdf_files([path], backend=backend)
            self.assertEqual(len(result["sent"]), 1)
            self.assertEqual(len(result["failed"]), 1)
            self.assertIn("cleanup failure", result["failed"][0]["error"])

    def test_native_dialog_cancellation_never_submits(self):
        backend = mock.Mock()
        backend.choose_printer.return_value = None
        result = print_adapter.print_pdf_files(["synthetic.pdf"], backend=backend)
        self.assertTrue(result["cancelled"])
        backend.submit_pdf.assert_not_called()

    def test_print_failures_are_not_reported_as_physically_printed(self):
        with tempfile.TemporaryDirectory(prefix="cph-print-failure-") as temp:
            a = make_pdf(Path(temp) / "a.pdf")
            backend = mock.Mock()
            backend.choose_printer.return_value = {"printer": "synthetic"}
            backend.submit_pdf.side_effect = RuntimeError("synthetic queue failure")
            result = print_adapter.print_pdf_files([a], backend=backend)
            self.assertEqual(result["sent"], [])
            self.assertEqual(len(result["failed"]), 1)
            self.assertIn("queue failure", result["failed"][0]["error"])


class PdfProjectCallbackTests(unittest.TestCase):
    def test_folder_choice_delegates_on_main_thread_and_keeps_legacy_fallback(self):
        chosen = "synthetic-selected-project"
        thread_id = threading.get_ident()
        for accepted in (True, False, None):
            with self.subTest(accepted=accepted):
                old_context = {"root": "synthetic-old-project"}
                owner = types.SimpleNamespace(
                    input_dir=mock.Mock(get=mock.Mock(return_value=old_context["root"])),
                    project_context=old_context, set_project_folder=mock.Mock(),
                    save_settings=mock.Mock())
                def delegate(folder):
                    self.assertEqual(threading.get_ident(), thread_id)
                    self.assertEqual(folder, chosen)
                    return accepted
                callback = mock.Mock(side_effect=delegate)
                owner.choose_project_folder = types.MethodType(pdf_panel.PdfPanel.choose_project_folder, owner)
                owner._project_folder_changed_cb = callback if accepted is not None else None
                with mock.patch.object(pdf_panel.filedialog, "askdirectory", return_value=chosen):
                    pdf_panel.PdfPanel.browse_input(owner)
                self.assertIs(owner.project_context, old_context)
                if accepted is None:
                    callback.assert_not_called()
                    owner.set_project_folder.assert_called_once_with(chosen)
                    owner.save_settings.assert_called_once_with()
                else:
                    callback.assert_called_once_with(chosen)
                    owner.set_project_folder.assert_not_called()
                    if accepted:
                        owner.save_settings.assert_called_once_with()
                    else:
                        owner.save_settings.assert_not_called()

    def test_fixed_excel_choice_delegates_on_main_thread_and_keeps_legacy_fallback(self):
        chosen = "synthetic-selected-fixed.xlsx"
        thread_id = threading.get_ident()
        for accepted in (True, False, None):
            with self.subTest(accepted=accepted):
                old_context = {"root": "synthetic-old-project", "fixed_excel": "synthetic-old-fixed.xlsx"}
                owner = types.SimpleNamespace(
                    processing=False,
                    input_dir=mock.Mock(get=mock.Mock(return_value=old_context["root"])),
                    project_context=old_context, set_project_context=mock.Mock(),
                    save_settings=mock.Mock())
                def delegate(path):
                    self.assertEqual(threading.get_ident(), thread_id)
                    self.assertEqual(path, chosen)
                    return accepted
                callback = mock.Mock(side_effect=delegate)
                owner._project_excel_changed_cb = callback if accepted is not None else None
                with mock.patch.object(pdf_panel.filedialog, "askopenfilename", return_value=chosen):
                    pdf_panel.PdfPanel.browse_corrected_excel(owner)
                self.assertIs(owner.project_context, old_context)
                self.assertEqual(owner.project_context["fixed_excel"], "synthetic-old-fixed.xlsx")
                if accepted is None:
                    callback.assert_not_called()
                    owner.set_project_context.assert_called_once_with({"root": old_context["root"], "fixed_excel": chosen})
                    owner.save_settings.assert_not_called()
                else:
                    callback.assert_called_once_with(chosen)
                    owner.set_project_context.assert_not_called()
                    if accepted:
                        owner.save_settings.assert_called_once_with()
                    else:
                        owner.save_settings.assert_not_called()


if __name__ == "__main__":
    unittest.main()
