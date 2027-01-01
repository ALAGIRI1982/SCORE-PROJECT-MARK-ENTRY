"""Offline ERP identity/format regression tests; no Supabase or browser needed."""
import ast
from contextlib import contextmanager
import importlib.util
import io
from pathlib import Path
import re
import sys
import tempfile
import types
import unittest
from unittest.mock import Mock, patch

import pandas as pd
from openpyxl import load_workbook
from erp_ids import (
    display_erp, display_erp_frame, display_erp_labels, require_numeric_erp,
    resolve_erp_key, storage_erp,
)
from file_contracts import submission_excel_bytes

ROOT = Path(__file__).resolve().parent


def load(name, file):
    spec = importlib.util.spec_from_file_location(name, ROOT / file)
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


def excel(rows):
    output = io.BytesIO()
    pd.DataFrame(rows).to_excel(output, index=False)
    return output.getvalue()


class ERPTests(unittest.TestCase):
    def test_display_aliases(self):
        for value in ("10889", "ERP10889", "ERPID10889", "ERP ID: 10889",
                      "ERP-10889", "ERP NO. 10889", "ID10889", 10889, 10889.0):
            with self.subTest(value=value):
                self.assertEqual(display_erp(value), "10889")

    def test_leading_zeros_and_blank(self):
        self.assertEqual(display_erp("ERP00008"), "00008")
        self.assertEqual(display_erp("00008"), "00008")
        self.assertEqual(display_erp(None), "")
        self.assertEqual(display_erp(float("nan")), "")

    def test_unrecognized_input_not_guessed(self):
        self.assertEqual(display_erp("FAC-ABC10889"), "FAC-ABC10889")
        with self.assertRaises(ValueError):
            require_numeric_erp("FAC-ABC10889")

    def test_storage_compatibility(self):
        self.assertEqual(storage_erp("10889"), "10889")
        self.assertEqual(storage_erp("ERPID10889"), "10889")
        self.assertEqual(storage_erp("ID10889"), "10889")
        self.assertEqual(storage_erp("ERP10889"), "10889")

    def test_resolve_migrated_numeric_key_and_reject_unmigrated_legacy(self):
        self.assertEqual(resolve_erp_key("ERP10889", ["10889"]), "10889")
        for key in ("ERP10889", "ERPID10889", "ID10889"):
            with self.subTest(key=key):
                with self.assertRaisesRegex(ValueError, "migration"):
                    resolve_erp_key("10889", [key])

    def test_alias_collision_refuses_ambiguous_import(self):
        with self.assertRaisesRegex(ValueError, "Multiple faculty"):
            resolve_erp_key("10889", ["ERP10889", "ID10889"])
        with self.assertRaisesRegex(ValueError, "Multiple faculty"):
            resolve_erp_key("ID10889", ["ERP10889", "ID10889"], prefer_exact=True)

    def test_display_copy_no_mapping_or_unrelated_fields_changed(self):
        original = pd.DataFrame([{
            "Guide_ERP": "ERP10889", "Guide_Marks_Recorded_ERP": "ID00123",
            "Guide_Name": "Faculty A (ERPID10889)", "ERP ID": "ERP00123",
            "Reg_No": "24BCA0001", "Mobile": "ERP00123", "Remarks": "ERP10889",
            "Marks": 12,
        }])
        converted = display_erp_frame(original)
        self.assertEqual(converted.iloc[0]["Guide_ERP"], "10889")
        self.assertEqual(converted.iloc[0]["Guide_Marks_Recorded_ERP"], "00123")
        self.assertEqual(converted.iloc[0]["Guide_Name"], "Faculty A (10889)")
        self.assertEqual(converted.iloc[0]["ERP ID"], "00123")
        self.assertEqual(converted.iloc[0]["Mobile"], original.iloc[0]["Mobile"])
        self.assertEqual(converted.iloc[0]["Remarks"], original.iloc[0]["Remarks"])
        self.assertEqual(converted.iloc[0]["Marks"], 12)
        self.assertEqual(original.iloc[0]["Guide_ERP"], "ERP10889")

    def test_submission_export_preserves_exact_headers_and_numeric_text(self):
        frame = pd.DataFrame([{"Programme":"BCA","Register_Number":"24BCA0001",
            "Student_Name":"Student","Project_Title":"Project","Domain":"AI",
            "Guide_Name":"Faculty (ERPID10889)","Project Type":"In-House",
            "Guide_ERP_ID":"ERP00123"}])
        data = submission_excel_bytes(frame)
        ws = load_workbook(io.BytesIO(data)).active
        self.assertEqual(ws["H1"].value, "Guide_ERP_ID")
        self.assertEqual(ws["H2"].value, "00123")
        self.assertEqual(ws["H2"].data_type, "s")
        self.assertEqual(ws["F2"].value, "Faculty (10889)")
        self.assertEqual(frame["Guide_ERP_ID"].iloc[0], "ERP00123")

    def test_guide_name_cleanup_keeps_phone_and_email(self):
        self.assertEqual(display_erp_labels("Dr A (ERP ID: 10889) Mobile: 9876543210"),
                         "Dr A (10889) Mobile: 9876543210")

    def test_unassigned_legacy_ids(self):
        self.assertEqual(display_erp("-"), "-")
        self.assertEqual(resolve_erp_key("10889", []), "10889")


class FacultyImportTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        sa = types.ModuleType("sqlalchemy")
        sa.text = lambda stmt: stmt
        sa.create_engine = lambda *a, **k: None
        sa_engine = types.ModuleType("sqlalchemy.engine")
        sa_engine.Engine = object
        with patch.dict(sys.modules, {"sqlalchemy": sa, "sqlalchemy.engine": sa_engine}):
            cls.db = load("_erp_db", "db.py")
            with patch.dict(sys.modules, {"db": cls.db}):
                cls.backend = load("_erp_guide_backend", "guide_selection_backend.py")

    def faculty(self, value):
        return {"Name": "Faculty", "ERP ID": value, "Designation": "Professor",
                "Mobile No": "0987654321", "Email-ID": "faculty@example.edu", "Rank": "01"}

    def test_prefixed_and_numeric_upload_identical(self):
        for value in ("ERP10889", "ERPID10889", "10889"):
            rows = self.backend.validate_guide_excel(excel([self.faculty(value)]))
            self.assertEqual(rows.iloc[0]["guide_erp"], "10889")
            self.assertEqual(rows.iloc[0]["rank"], "01")

    def test_duplicate_upload_aliases_rejected(self):
        with self.assertRaisesRegex(ValueError, "Duplicate"):
            self.backend.validate_guide_excel(excel([self.faculty("10889"), self.faculty("ERPID10889")]))

    def test_import_reuses_migrated_numeric_key(self):
        conn = Mock()
        keys = conn.execute.return_value.scalars.return_value
        keys.all.return_value = ["10889"]
        engine = Mock()
        @contextmanager
        def begin():
            yield conn
        engine.begin = begin
        with patch.object(self.db, "get_engine", return_value=engine), \
             patch.object(self.backend, "ensure_guide_selection_schema"), \
             patch.object(self.db, "log_audit"):
            self.assertEqual(self.backend.import_guides(excel([self.faculty("10889")]), "test"), 1)
        inserts = [c for c in conn.execute.call_args_list if "INSERT INTO public.guides" in c.args[0]]
        self.assertEqual(inserts[0].args[1][0]["guide_erp"], "10889")
        self.assertEqual(inserts[0].args[1][0]["mobile_no"], "0987654321")

    def test_unmigrated_faculty_master_detected_before_write(self):
        conn = Mock()
        conn.execute.return_value.scalars.return_value.all.return_value = ["ERP10889"]
        with self.assertRaisesRegex(ValueError, "migration"):
            self.db.existing_guide_erp_keys(conn)

    def test_runtime_resolves_numeric_key(self):
        conn = Mock()
        conn.execute.return_value.scalars.return_value.all.return_value = ["10889"]
        self.assertEqual(self.db.resolve_guide_erp(conn, "10889"), "10889")
        self.assertEqual(self.db.resolve_guide_erp(conn, "ERP00123"), "00123")


def scheduler_functions(filename, names):
    """Run calculation/export functions without importing optional PDF libraries."""
    tree = ast.parse((ROOT / filename).read_text())
    functions = [node for node in tree.body if isinstance(node, ast.FunctionDef) and node.name in names]
    namespace = {"pd":pd,"re":re,"display_erp":display_erp,"display_erp_frame":display_erp_frame,
                 "display_erp_labels":display_erp_labels}
    exec(compile(ast.Module(body=functions, type_ignores=[]), filename, "exec"), namespace)
    return namespace


class SchedulerTests(unittest.TestCase):
    def test_review_numeric_faculty_tie_break(self):
        helpers = scheduler_functions("review_scheduler_backend.py", {
            "build_base_panels","find_col","normalize_name","clean_mobile","clean_email","format_faculty_display"})
        frame = pd.DataFrame({"Name":["Faculty A","Faculty B"],"ERP ID":["ERP200","ERPID100"],"Rank":[1,1]})
        panels, erps = helpers["build_base_panels"](frame)
        self.assertEqual(erps, {"FACULTY A":"200", "FACULTY B":"100"})
        self.assertEqual(panels[0]["ie_norm"], "FACULTY B")
        self.assertEqual(frame["ERP ID"].tolist(), ["ERP200","ERPID100"])

    def test_fat_numeric_internal_tie_break(self):
        helpers = scheduler_functions("fat_scheduler_backend.py", {
            "_parse_fat_internal_sheet","find_col","normalize_name","clean_mobile","clean_email","format_faculty_display"})
        frame = pd.DataFrame({"Name":["Faculty A","Faculty B"],"ERP ID":["ERP200","ERPID100"],"Rank":[4,4]})
        internal, erps = helpers["_parse_fat_internal_sheet"](frame)
        self.assertEqual([r["pi_erp_id"] for r in internal], ["100", "200"])
        self.assertEqual(erps["FACULTY A"], "200")

    def test_review_allocation_excel_formats_erp(self):
        helpers = scheduler_functions("review_scheduler_backend.py", {"export_allocation_excel"})
        panels = [{"panel_no":1,"projects":[{"guide_erp_id":"ERP00123","guide_name":"Faculty (ERP00123)"}]}]
        with tempfile.TemporaryDirectory() as tmp:
            path = str(Path(tmp) / "report.xlsx")
            empty = pd.DataFrame()
            # Empty summary frames need headers for worksheet formatting.
            empty = pd.DataFrame(columns=["Status"])
            staff = pd.DataFrame({"ERPID":["ERPID10889"],"Employee Name":["Faculty"]})
            helpers["export_allocation_excel"](panels,empty,empty,empty,[{"Status":"OK"}],path,staff)
            book = load_workbook(path)
            for name, field, expected in [("Project Details","guide_erp_id","00123"),("Employee Summary","ERPID","10889")]:
                rows = list(book[name].values)
                self.assertEqual(rows[1][rows[0].index(field)], expected)
            self.assertEqual(panels[0]["projects"][0]["guide_erp_id"], "ERP00123")

    def test_student_dob_login_unchanged(self):
        source = (ROOT / "student_submission_portal.py").read_text()
        self.assertIn("Date of Birth (DOB) — Optional", source)
        self.assertNotIn("Student Access Code", source)


if __name__ == "__main__":
    unittest.main()
