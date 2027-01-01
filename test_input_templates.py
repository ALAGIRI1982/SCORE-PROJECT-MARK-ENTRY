"""Offline checks: generated Excel headers, actual parsers and download wiring."""
import ast
import datetime
from io import BytesIO
import math
import os
from pathlib import Path
import re
import sys
from tempfile import TemporaryDirectory
import types
import unittest
from unittest.mock import MagicMock, patch

import pandas as pd
from openpyxl import load_workbook

from file_contracts import (
    FACULTY_COLUMNS, STUDENT_COLUMNS, SUBMISSION_COLUMNS,
    read_master_file, select_columns, validate_rows,
)
from erp_ids import require_numeric_erp
from input_templates import TEMPLATES, SAMPLE_ROWS, SAMPLE_ROW_NOTICE, excel_template_bytes, render_all_excel_templates

ROOT = Path(__file__).resolve().parent


def functions_from(filename, names, **env):
    """Execute pure parser functions without starting Streamlit/DB/PDF backends."""
    tree = ast.parse((ROOT / filename).read_text())
    nodes = [n for n in tree.body if isinstance(n, ast.FunctionDef) and n.name in names]
    namespace = dict(pd=pd, re=re, os=os, datetime=datetime, math=math, **env)
    exec(compile(ast.Module(body=nodes, type_ignores=[]), filename, "exec"), namespace)
    return namespace


def filled(template_id, rows_by_sheet):
    workbook = load_workbook(BytesIO(excel_template_bytes(template_id)))
    for sheet in workbook:
        sheet.delete_rows(2)  # simulate replacing the example with actual data
    for sheet, rows in rows_by_sheet.items():
        for row in rows:
            workbook[sheet].append(row)
    out = BytesIO()
    workbook.save(out)
    workbook.close()
    out.seek(0)
    return out


class InputTemplateTests(unittest.TestCase):
    def test_nine_workbooks_with_exact_sheets_headers_and_one_sample(self):
        self.assertEqual(len(TEMPLATES), 9)
        for template_id, (_, filename, sheets, _) in TEMPLATES.items():
            with self.subTest(template=template_id):
                self.assertTrue(filename.endswith(".xlsx"))
                workbook = load_workbook(BytesIO(excel_template_bytes(template_id)))
                self.assertEqual(workbook.sheetnames, [name for name, _ in sheets])
                for name, headers in sheets:
                    sheet = workbook[name]
                    self.assertEqual(sheet.max_row, 2)
                    self.assertEqual(tuple(c.value for c in sheet[1]), headers)
                    self.assertEqual(len(SAMPLE_ROWS[template_id][name]), len(headers))
                    self.assertTrue(any(c.value is not None for c in sheet[2]))
                    self.assertTrue(all(c.fill.fgColor.rgb == "00FFF2CC" for c in sheet[2]))
                    self.assertEqual(sheet["A2"].comment.text, SAMPLE_ROW_NOTICE)
                    self.assertEqual(len(pd.read_excel(BytesIO(excel_template_bytes(template_id)), sheet_name=name)), 1)
                    self.assertEqual(sheet.freeze_panes, "A2")
                    self.assertEqual(list(pd.read_excel(BytesIO(excel_template_bytes(template_id)), sheet_name=name).columns), list(headers))
                workbook.close()

    def test_identifier_columns_are_text_and_dob_optional(self):
        sheet = load_workbook(BytesIO(excel_template_bytes("faculty"))).active
        self.assertEqual(sheet.column_dimensions["B"].number_format, "@")
        self.assertEqual(sheet.column_dimensions["D"].number_format, "@")
        self.assertEqual(sheet["B2"].number_format, "@")
        self.assertEqual(sheet["D2"].number_format, "@")
        student = load_workbook(BytesIO(excel_template_bytes("student"))).active
        self.assertEqual(student.column_dimensions["A"].number_format, "@")
        self.assertIn("Optional", student["C1"].comment.text)

    def test_master_file_validators(self):
        ns = functions_from("guide_selection_backend.py", {"validate_student_excel", "validate_guide_excel"},
            FACULTY_COLUMNS=FACULTY_COLUMNS, STUDENT_COLUMNS=STUDENT_COLUMNS,
            read_master_file=read_master_file, select_columns=select_columns, validate_rows=validate_rows,
            require_numeric_erp=require_numeric_erp,
            db=types.SimpleNamespace(norm_erp=lambda s: str(s), norm_reg_no=lambda s: str(s).upper()))
        student = filled("student", {"Student List": [
            ["24BCA0001", "Test Student", None], ["24BCA0002", "Other Student", datetime.date(2005, 2, 3)]
        ]})
        parsed = ns["validate_student_excel"](student.getvalue())
        self.assertEqual(list(parsed.reg_no), ["24BCA0001", "24BCA0002"])
        self.assertEqual(parsed.dob.iloc[0], "")
        faculty = filled("faculty", {"Faculty List": [["Test Faculty", "00123", "Professor", "0123456789", "test@example.com", 4]]})
        parsed = ns["validate_guide_excel"](faculty.getvalue())
        self.assertEqual(parsed.mobile_no.iloc[0], "0123456789")
        self.assertEqual(str(parsed["rank"].iloc[0]), "4")

    def test_submission_template_supports_legacy_and_both_schedulers(self):
        out = filled("submission", {"Submissions": [["BCA", "24BCA0001", "Test Student", "Project", "AI", "Test Faculty", "In-House", "00123", None]]})
        self.assertEqual(list(select_columns(read_master_file(out.getvalue()), SUBMISSION_COLUMNS).columns), list(SUBMISSION_COLUMNS))
        for module in ("review_scheduler_backend.py", "fat_scheduler_backend.py"):
            with self.subTest(module=module), TemporaryDirectory() as td:
                path = Path(td) / "submission.xlsx"
                path.write_bytes(out.getvalue())
                ns = functions_from(module, {"load_submissions_file", "validate_submission_data", "find_col", "normalize_project_type"})
                self.assertEqual(ns["validate_submission_data"](ns["load_submissions_file"](str(path))), [])

    def test_scheduling_workbooks(self):
        names = {"load_faculty_file", "load_fat_faculty_file", "load_rooms_file",
                 "load_programme_schedule_file", "find_col", "normalize_prog_key",
                 "normalize_type_key", "normalize_project_type", "clean_date_val", "clean_time_val"}
        review = functions_from("review_scheduler_backend.py", names)
        fat = functions_from("fat_scheduler_backend.py", names)
        date = datetime.date(2027, 1, 20)
        time = "09:00 AM - 12:00 PM"
        examples = {
            "faculty": {"Faculty List": [["Test Faculty", "00123", "Professor", "0123456789", "test@example.com", 4]]},
            "review_rooms": {"Rooms": [["SJT 101", 2]]},
            "review_schedule": {"Programme Schedule": [["BCA", date, time, None]]},
            "fat_rooms": {"Rooms": [["SJT 101"]]},
            "fat_schedule": {"FAT Schedule": [["BCA", date, time, None, None]]},
            "fat_faculty": {"External Examiner": [["Test External", date, time, None, None, None]],
                            "Internal Examiner": [["Test Faculty", 4, "00123", None, None]]},
        }
        with TemporaryDirectory() as td:
            paths = {}
            for template_id, rows in examples.items():
                path = Path(td) / (template_id + ".xlsx")
                path.write_bytes(filled(template_id, rows).getvalue())
                paths[template_id] = str(path)
            self.assertEqual(len(review["load_faculty_file"](paths["faculty"])), 1)
            self.assertEqual(review["load_rooms_file"](paths["review_rooms"]), {"SJT 101": 2})
            self.assertEqual(review["load_programme_schedule_file"](paths["review_schedule"])[("bca", "*")], ("20-01-2027", time))
            self.assertEqual(fat["load_rooms_file"](paths["fat_rooms"]), ["SJT 101"])
            self.assertIn(("bca", "*"), fat["load_programme_schedule_file"](paths["fat_schedule"]))
            external, internal = fat["load_fat_faculty_file"](paths["fat_faculty"])
            self.assertEqual(external["Session 1"].iloc[0], time)
            self.assertEqual(internal["Rank"].iloc[0], 4)

    def test_panel_and_guide_rubric_parsing(self):
        out = filled("criteria", {"In-House": [["Criterion A", 10]],
                                  "Off-Campus Internship": [["Criterion B", 15]],
                                  "Guide": [["Criterion C", 20]]})
        out.name = "criteria.xlsx"
        ns = functions_from("mark_report.py", {"parse_criteria_file", "panel_sheet_review", "_parse_single_criteria_df", "clean_header_text", "norm_col_key"},
            TYPE_INHOUSE="In-House", TYPE_OFFCAMPUS="Off-Campus Internship", TYPE_ALL="All")
        panel, guide = ns["parse_criteria_file"](out)
        self.assertEqual(list(panel.Max_Marks), [10.0, 15.0])
        self.assertEqual(list(guide.Max_Marks), [20.0])
        self.assertEqual(list(guide.Project_Type), ["All"])

    def test_review_specific_rubric_sheets_and_guide_preservation(self):
        from openpyxl import Workbook
        wb = Workbook()
        wb.remove(wb.active)
        for name, criterion, maximum in [
            ("Review 2 In-House", "Implementation", 15),
            ("R2 Off-Campus Internship", "Progress", 20),
            ("Review 1 In-House", "Proposal", 5),
            ("Review 1 Off-Campus Internship", "Plan", 10),
            ("Guide", "Common guide", 25),
        ]:
            ws = wb.create_sheet(name)
            ws.append(["Criterion Name", "Max Marks"])
            ws.append([criterion, maximum])
        out = BytesIO()
        wb.save(out)
        wb.close()
        out.name = "criteria.xlsx"
        ns = functions_from("mark_report.py", {"parse_criteria_file", "panel_sheet_review", "_parse_single_criteria_df", "clean_header_text", "norm_col_key"},
            TYPE_INHOUSE="In-House", TYPE_OFFCAMPUS="Off-Campus Internship", TYPE_ALL="All")
        parse = ns["parse_criteria_file"]
        for review, names, maxima in [
            ("Review-1", ["Proposal", "Plan"], [5.0, 10.0]),
            ("Review-2", ["Implementation", "Progress"], [15.0, 20.0]),
        ]:
            out.seek(0)
            panel, guide = parse(out, review_name=review, include_guide=False)
            self.assertEqual(list(panel.Criterion_Name), names)
            self.assertEqual(list(panel.Max_Marks), maxima)
            self.assertIsNone(guide)
        out.seek(0)
        with self.assertRaisesRegex(ValueError, "specifically for Final"):
            parse(out, review_name="Final", include_guide=False)
        out.seek(0)
        _, guide = parse(out, review_name="Review-2", include_guide=True)
        self.assertEqual(list(guide.Criterion_Name), ["Common guide"])

    def test_review_two_generic_template_and_wrong_review_rejected(self):
        out = filled("criteria", {"In-House": [["Review two item", 14]],
                                  "Off-Campus Internship": [["Review two report", 16]],
                                  "Guide": [["Common", 10]]})
        out.name = "criteria.xlsx"
        ns = functions_from("mark_report.py", {"parse_criteria_file", "panel_sheet_review", "_parse_single_criteria_df", "clean_header_text", "norm_col_key"},
            TYPE_INHOUSE="In-House", TYPE_OFFCAMPUS="Off-Campus Internship", TYPE_ALL="All")
        panel, guide = ns["parse_criteria_file"](out, review_name="Review-2", include_guide=False)
        self.assertEqual(list(panel.Max_Marks), [14.0, 16.0])
        self.assertIsNone(guide)
        out.seek(0)
        wb = load_workbook(out)
        wb["In-House"].title = "Review 1 In-House"
        wb["Off-Campus Internship"].title = "Review 1 Off-Campus Internship"
        wrong = BytesIO()
        wb.save(wrong)
        wb.close()
        wrong.name = "criteria.xlsx"
        wrong.seek(0)
        with self.assertRaisesRegex(ValueError, "specifically for Review-2"):
            ns["parse_criteria_file"](wrong, review_name="Review-2", include_guide=False)

    def test_help_downloads_all_nine(self):
        stub = MagicMock()
        stub.__version__ = "1.52.0"
        with patch.dict(sys.modules, {"streamlit": stub}):
            render_all_excel_templates()
        calls = stub.download_button.call_args_list
        self.assertEqual(len(calls), 9)
        self.assertEqual(len({c.kwargs["key"] for c in calls}), 9)
        self.assertTrue(all(c.kwargs["data"].startswith(b"PK") for c in calls))
        self.assertTrue(all(c.kwargs["on_click"] == "ignore" for c in calls))
        stub.info.assert_called_once()
        self.assertEqual(sum(SAMPLE_ROW_NOTICE in str(call.args[0]) for call in stub.caption.call_args_list), 9)

    def test_every_excel_upload_is_covered(self):
        expected = {
            "admin_dashboard.py": ['download_excel_template(key, f"master_{key}")', "render_all_excel_templates()"],
            "student_submission_portal.py": ['download_excel_template("submission", "legacy_submission")'],
            "mark_report.py": [
                "download_excel_template('submission', f'review_sub_{stage_key}')",
                "st.info(REVIEW2_WORKBOOK_NOTE)",
                "download_excel_template('faculty', f'review_fac_{stage_key}')",
                "download_excel_template('review_rooms', f'review_rooms_{stage_key}')",
                "download_excel_template('review_schedule', f'review_schedule_{stage_key}')",
                "download_excel_template('submission', 'fat_sub')",
                "download_excel_template('fat_faculty', 'fat_fac')",
                "download_excel_template('fat_rooms', 'fat_rooms')",
                "download_excel_template('fat_schedule', 'fat_schedule')",
                'download_excel_template("criteria", "evaluation_criteria")',
            ],
        }
        for filename, snippets in expected.items():
            source = (ROOT / filename).read_text()
            for snippet in snippets:
                self.assertIn(snippet, source)


if __name__ == "__main__":
    unittest.main()
