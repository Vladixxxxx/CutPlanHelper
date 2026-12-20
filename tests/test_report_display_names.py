"""Display-only PDF report names; synthetic QA files, no app or printer.

Import-time settings and all generated files stay in a private workspace QA
folder unless the caller has already supplied isolated CUTPLAN_* directories.
"""
import copy
import os
from pathlib import Path
import sys
import tempfile
import unittest
from unittest import mock

ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))
_ISOLATION = tempfile.TemporaryDirectory(prefix="cph-report-display-qa-", dir=str(ROOT))
os.environ.setdefault("CUTPLAN_DATA_DIR", os.path.join(_ISOLATION.name, "data"))
os.environ.setdefault("CUTPLAN_TEMPLATES_DIR", os.path.join(_ISOLATION.name, "templates"))

import openpyxl
import pdf_report


USER_NAME = "P60 zapusk 913-0.6"


def pdf_info(path, prefix="1.3", processed=False):
    return {"source_path": os.fspath(path), "original_name": Path(path).name,
            "raw_name": Path(path).name, "draw_name": USER_NAME,
            "prefix": prefix, "sort_key": (), "is_processed": processed,
            "material_line": "QA material", "material_order": 1,
            "num_sheets": 2, "run_hours": 0.123, "suffix": "лист",
            "sheet_size_str": "2500x1250", "errors": []}


class ReportDisplayNameTests(unittest.TestCase):
    def test_user_example_and_all_service_prefixes(self):
        examples = ["1.3_01_", "1.8_01_", "2.0_01_", "1.3_100_",
                    "1.8_123_", "2.0_12345_"]
        for prefix in examples:
            with self.subTest(prefix=prefix):
                info = {"out_name": prefix + USER_NAME + ".pdf"}
                self.assertEqual(pdf_report.report_row(info, 1)[3], USER_NAME)

    def test_case_spaces_and_meaningful_name_are_preserved(self):
        examples = [
            (USER_NAME + ".pdf", USER_NAME),
            (USER_NAME, USER_NAME),
            ("1.3_01_" + USER_NAME, USER_NAME),
            ("1.8_01_  P60  ZaPuSk 913-0.6 .pDf", "  P60  ZaPuSk 913-0.6 "),
            ("P60 Zapusk  913-0.6.PDF", "P60 Zapusk  913-0.6"),
            ("LR P60-01.3_extra.pdf", "LR P60-01.3_extra"),
            ("P60.pdf.part.pdf", "P60.pdf.part"),
            ("P60.pdf.bak", "P60.pdf.bak"),
            ("3.0_01_P60.pdf", "3.0_01_P60"),
            ("1x3_01_P60.pdf", "1x3_01_P60"),
            ("1.3_note_P60.pdf", "1.3_note_P60"),
            ("1.3_01P60.pdf", "1.3_01P60"),
            ("P60_1.3_01_card.pdf", "P60_1.3_01_card"),
            ("1.3_01_1.8_02_P60.pdf", "1.8_02_P60"),
        ]
        for filename, expected in examples:
            with self.subTest(filename=filename):
                self.assertEqual(pdf_report.report_row({"out_name": filename}, 1)[3], expected)

    def test_source_path_fallback_handles_windows_and_other_paths(self):
        paths = [
            os.path.join("QA only", "Отчеты", "1.3_01_" + USER_NAME + ".pdf"),
            Path("QA only") / ("1.8_100_" + USER_NAME + ".PDF"),
            r"D:\QA only\Отчеты\2.0_123_P60 zapusk 913-0.6.PdF",
            r"\\QA-NOT-OPENED\share\Отчеты\1.8_01_P60 zapusk 913-0.6.pdf",
            "/QA only/Отчеты/1.3_01_P60 zapusk 913-0.6.pdf",
        ]
        for path in paths:
            for out_name in (None, ""):
                with self.subTest(path=path, out_name=out_name):
                    info = {"out_name": out_name, "source_path": path}
                    before = copy.deepcopy(info)
                    self.assertEqual(pdf_report.report_row(info, 1)[3], USER_NAME)
                    self.assertEqual(info, before)
        self.assertEqual(pdf_report.report_row({"source_path": paths[0]}, 1)[3], USER_NAME)
        self.assertEqual(pdf_report.report_row({"source_path": r"D:\QA only\Plain Name.PDF"}, 1)[3],
                         "Plain Name")

    def test_out_name_has_priority_and_info_is_not_mutated(self):
        for out_name in ("1.3_01_" + USER_NAME + ".pdf",
                         r"D:\QA only\1.3_01_P60 zapusk 913-0.6.pdf"):
            with self.subTest(out_name=out_name):
                info = {"out_name": out_name,
                        "source_path": r"D:\QA only\1.8_99_Other Name.PDF",
                        "original_name": "Other Name.PDF", "sort_key": (9,),
                        "metadata": {"names": [out_name]}}
                before = copy.deepcopy(info)
                row = pdf_report.report_row(info, 1)
                self.assertEqual(row[3], USER_NAME)
                row[3] = "changed outside the report"
                self.assertEqual(info, before)
                self.assertEqual(pdf_report.report_row(info, 2)[3], USER_NAME)

    def test_missing_or_empty_values_display_as_empty(self):
        examples = [{}, {"out_name": None}, {"out_name": ""},
                    {"source_path": None}, {"source_path": ""},
                    {"out_name": None, "source_path": None},
                    {"out_name": "", "source_path": ""}]
        for info in examples:
            with self.subTest(info=info):
                before = copy.deepcopy(info)
                self.assertEqual(pdf_report.report_row(info, 1)[3], "")
                self.assertEqual(info, before)

    def test_real_planner_keeps_full_names_and_numbers_above_99(self):
        for prefix in ("1.3", "1.8", "2.0"):
            with self.subTest(prefix=prefix):
                infos = [pdf_info("qa-raw-%03d.pdf" % index, prefix=prefix)
                         for index in range(100)]
                for index, info in enumerate(infos):
                    info["sort_key"] = (index,)
                planned = pdf_report.plan_pdf_outputs(infos)
                before = copy.deepcopy(planned)
                self.assertEqual(planned[0]["out_name"], prefix + "_01_" + USER_NAME + ".pdf")
                self.assertEqual(planned[-1]["out_name"], prefix + "_100_" + USER_NAME + ".pdf")
                self.assertEqual([pdf_report.report_row(info, index + 1)[3]
                                  for index, info in enumerate(planned)], [USER_NAME] * 100)
                self.assertEqual(planned, before)
                self.assertEqual([info["source_path"] for info in planned],
                                 ["qa-raw-%03d.pdf" % index for index in range(100)])


class ReportDisplayNameWorkflowTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory(prefix="workflow-", dir=_ISOLATION.name)
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        self.output = self.root / "Отчеты"
        self.output.mkdir()
        self.context = {"grouped_parts": {"qa-group": [{"part_name": "QA-part"}]},
                        "group_info": {}, "rns_names": {}}

    def test_actual_planned_and_exports_share_display_without_renaming(self):
        actual = self.output / ("1.3_01_" + USER_NAME + ".pdf")
        raw = self.root / "QA raw card.pdf"
        actual.write_bytes(b"synthetic actual PDF; parser is injected")
        raw.write_bytes(b"synthetic raw PDF; parser is injected")
        original_bytes = {path: path.read_bytes() for path in (actual, raw)}
        original_files = sorted(str(path) for path in self.root.rglob("*.pdf"))
        infos = {str(actual): pdf_info(actual, processed=True),
                 str(raw): pdf_info(raw, prefix="1.8")}
        before = copy.deepcopy(infos)
        with mock.patch.object(pdf_report, "describe_project_pdf",
                               side_effect=lambda path, *args: copy.deepcopy(infos[path])):
            actual_report = pdf_report.build_project_report(self.root, context=self.context)
            planned_report = pdf_report.build_project_report(self.root, context=self.context,
                                                             include_planned=True)
        self.assertEqual(infos, before)
        for report, expected in ((actual_report, [USER_NAME]),
                                 (planned_report, [USER_NAME, USER_NAME])):
            self.assertFalse(report["errors"])
            self.assertEqual([row[3] for row in report["rows"]], expected)
            self.assertEqual(report["files"], [str(actual)])
            snapshot = copy.deepcopy(report)
            for header_inclusive in (False, True):
                with self.subTest(planned=report["include_planned"],
                                  header_inclusive=header_inclusive):
                    target = self.root / ("qa-%s-%s.xlsx" % (report["include_planned"], header_inclusive))
                    if header_inclusive:
                        pdf_report.write_xlsx(target, [report["headers"]] + report["rows"])
                    else:
                        pdf_report.write_xlsx(target, report["rows"], headers=report["headers"])
                    workbook = openpyxl.load_workbook(target, data_only=False)
                    try:
                        self.assertEqual([workbook.active.cell(index + 2, 4).value
                                          for index in range(len(expected))], expected)
                    finally:
                        workbook.close()
            self.assertEqual(report, snapshot)
        self.assertEqual([info["out_name"] for info in planned_report["infos"]],
                         [actual.name, "1.8_01_" + USER_NAME + ".pdf"])
        self.assertEqual([info["source_path"] for info in planned_report["infos"]],
                         [str(actual), str(raw)])
        self.assertEqual(sorted(str(path) for path in self.root.rglob("*.pdf")), original_files)
        for path, contents in original_bytes.items():
            self.assertEqual(path.read_bytes(), contents)

    def test_sort_and_print_files_still_use_full_physical_names(self):
        names = ["1.3_01_ZETA.pdf", "1.3_02_ALPHA.pdf"]
        paths = [self.output / name for name in names]
        for path in paths:
            path.write_bytes(b"synthetic PDF; parser is injected")
        with mock.patch.object(pdf_report, "describe_project_pdf",
                               side_effect=lambda path, *args: pdf_info(path, processed=True)):
            report = pdf_report.build_project_report(self.root, context=self.context)
        self.assertEqual([row[3] for row in report["rows"]], ["ZETA", "ALPHA"])
        self.assertEqual([info["out_name"] for info in report["infos"]], names)
        self.assertEqual(report["files"], [str(path) for path in paths])
        self.assertEqual(sorted(path.name for path in self.output.iterdir()), names)


if __name__ == "__main__":
    unittest.main()
