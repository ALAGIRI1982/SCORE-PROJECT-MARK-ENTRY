"""Offline regression tests for unified admin contracts.

Run: python -m unittest discover -s tests -v
External services are replaced by test doubles; actual Excel files are parsed.
"""
import ast
import warnings
from contextlib import contextmanager
from functools import lru_cache
import importlib.util
from io import BytesIO
from pathlib import Path
import sys
import time
import types
import unittest
from unittest.mock import Mock, patch

import pandas as pd
from openpyxl import load_workbook

from erp_ids import display_erp_frame
from file_contracts import FILE_FORMATS, SUBMISSION_COLUMNS, submission_excel_bytes, submission_export_frame, PROGRAMME_CODES, programme_from_register

ROOT = Path(__file__).resolve().parent if (Path(__file__).resolve().parent / "db.py").exists() else Path(__file__).resolve().parents[1]


def load(name, path):
    spec = importlib.util.spec_from_file_location(name, ROOT / path)
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


def workbook(rows):
    out = BytesIO()
    pd.DataFrame(rows).to_excel(out, index=False, engine="openpyxl")
    return out.getvalue()


class MockEngine:
    def __init__(self):
        self.calls = []

    @contextmanager
    def begin(self):
        yield self

    def execute(self, sql, params=None):
        self.calls.append((sql, params))


# Import actual backend using only SQLAlchemy's interfaces as doubles.
sa = types.ModuleType("sqlalchemy")
sa.text = lambda statement: statement
sa.create_engine = lambda *args, **kwargs: None
sa_engine = types.ModuleType("sqlalchemy.engine")
sa_engine.Engine = object
with patch.dict(sys.modules, {"sqlalchemy": sa, "sqlalchemy.engine": sa_engine}):
    db = load("_test_db", "db.py")
    with patch.dict(sys.modules, {"db": db}):
        backend = load("_test_guide_backend", "guide_selection_backend.py")


class UploadTests(unittest.TestCase):
    def setUp(self):
        self.engine = MockEngine()
        self.patches = [
            patch.object(backend, "ensure_guide_selection_schema"),
            patch.object(db, "get_engine", return_value=self.engine),
            patch.object(db, "log_audit"),
            patch.object(db, "existing_guide_erp_keys", return_value=[]),
        ]
        for item in self.patches:
            item.start()
            self.addCleanup(item.stop)

    def test_student_excel_blank_dob_and_no_programme(self):
        data = workbook([{"Register_Number": "001ABC", "Student_Name": "Student One", "DOB": ""},
                         {"Register_Number": "002ABC", "Student_Name": "Student Two", "DOB": "2003-05-01"}])
        self.assertEqual(backend.import_students(data, "test-admin"), 2)
        sql, params = self.engine.calls[0]
        self.assertEqual(params[0]["dob"], "")
        self.assertEqual(params[1]["dob"], "2003-05-01")
        self.assertEqual(params[0]["programme"], "")
        self.assertIn("COALESCE(NULLIF(EXCLUDED.programme,''),public.master_students.programme)", sql)
        self.assertEqual(params[0]["reg_no"], "001ABC")

    def test_student_csv_without_dob_header(self):
        data = b"Register_Number,Student_Name\n001ABC,Student One\n"
        rows = backend.validate_student_excel(data, "students.csv")
        self.assertEqual(rows.iloc[0]["dob"], "")

    def test_missing_student_name_rejects_before_database_write(self):
        data = b"Register_Number,Student_Name,DOB\n101ABC,,\n"
        with self.assertRaisesRegex(ValueError, "Missing"):
            backend.import_students(data, "admin", "students.csv")
        self.assertEqual(self.engine.calls, [])

    def test_missing_register_number_rejects(self):
        with self.assertRaisesRegex(ValueError, "Missing required column"):
            backend.validate_student_excel(b"Student_Name,DOB\nStudent,\n", "a.csv")

    def test_duplicate_ids_reject_before_database_write(self):
        data = b"Register_Number,Student_Name,DOB\n101abc,One,\n101ABC,Two,\n"
        with self.assertRaisesRegex(ValueError, "Duplicate"):
            backend.import_students(data, "admin", "students.csv")
        self.assertEqual(self.engine.calls, [])

    def test_faculty_exact_columns_and_rank_preserved(self):
        data = workbook([{"Name": "Faculty A", "ERP ID": "00123", "Designation": "Professor",
                          "Mobile No": "0123456789", "Email-ID": "guide@example.org", "Rank": "07"},
                         {"Name": "Faculty B", "ERP ID": "456", "Designation": "Assistant Professor",
                          "Mobile No": "0987654321", "Email-ID": "second@example.org", "Rank": "Provided rank"}])
        self.assertEqual(backend.import_guides(data, "admin"), 2)
        sql, params = self.engine.calls[0]
        self.assertIn("rank=EXCLUDED.rank", sql)
        self.assertEqual(params[0], {"guide_name": "Faculty A", "guide_erp": "ERP00123",
                                     "designation": "Professor", "mobile_no": "0123456789",
                                     "guide_email": "guide@example.org", "rank": "07"})
        self.assertEqual(params[1]["rank"], "Provided rank")

    def test_blank_rank_is_saved_without_rank_validation(self):
        data = b"Name,ERP ID,Designation,Mobile No,Email-ID,Rank\nA,123,Professor,0123,a@example.org,\n"
        self.assertEqual(backend.import_guides(data, "admin", "faculty.csv"), 1)
        self.assertEqual(self.engine.calls[0][1][0]["rank"], "")


class ExportTests(unittest.TestCase):
    def setUp(self):
        self.subs = pd.DataFrame([{"Programme": "MCA", "Register_Number": "001ABC", "Student_Name": "Student One",
            "Project_Type": "In-House", "Project_Title": "=SUM(1,2)", "Domain": "AI", "Guide_Name": "Old Guide",
            "Guide_ERP_ID": "ERP123", "Abstract_Link": "https://example.org/abstract.pdf"}])

    def test_exact_export_column_order_and_current_guide(self):
        assignments = pd.DataFrame([{"reg_no": "001ABC", "guide_name": "Approved Guide", "guide_erp": "ERP987"}])
        out = submission_excel_bytes(self.subs, assignments)
        wb = load_workbook(BytesIO(out))
        self.assertEqual(wb.sheetnames, ["Submissions"])
        ws = wb.active
        self.assertEqual(tuple(c.value for c in ws[1]), SUBMISSION_COLUMNS)
        self.assertEqual(ws["B2"].value, "001ABC")
        self.assertEqual(ws["F2"].value, "Approved Guide")
        self.assertEqual(ws["H2"].value, "987")
        self.assertEqual(ws["G2"].value, "In-House")
        self.assertEqual(ws["D2"].data_type, "s")  # formula-like title remains text

    def test_historical_submission_without_mapping(self):
        df = submission_export_frame(self.subs, pd.DataFrame())
        self.assertEqual(df.loc[0, "Guide_Name"], "Old Guide")
        self.assertEqual(df.loc[0, "Guide_ERP_ID"], "123")

    def test_empty_report_has_exact_header(self):
        ws = load_workbook(BytesIO(submission_excel_bytes(pd.DataFrame()))).active
        self.assertEqual(tuple(c.value for c in ws[1]), SUBMISSION_COLUMNS)
        self.assertEqual(ws.max_row, 1)

    def test_help_contract(self):
        self.assertEqual(FILE_FORMATS[0][1], ("Programme", "Review Date", "Review Time"))
        self.assertEqual(FILE_FORMATS[1][1], ("Room No", "No of panels"))
        self.assertEqual(FILE_FORMATS[2][1], ("Name", "ERP ID", "Designation", "Mobile No", "Email-ID", "Rank"))
        self.assertEqual(FILE_FORMATS[3][1], ("Register_Number", "Student_Name", "DOB"))


class AbsentMarkTests(unittest.TestCase):
    def setUp(self):
        self.raw = pd.DataFrame([
            {"Reg_No": "25MCA001", "Status": "PRESENT", "Total_Marks": "3.5",
             "criteria_scores": {"Presentation": 3.5, "Documentation": 0}},
            {"Reg_No": "25MCA002", "Status": "AB", "Total_Marks": "AB",
             "criteria_scores": '{"Presentation":"AB","Documentation":"AB"}'},
            {"Reg_No": "25MCA003", "Status": "PRESENT", "Total_Marks": "4",
             "criteria_scores": {"Presentation": 4}},
            {"Reg_No": "25MCA004", "Status": "PRESENT", "Total_Marks": "0",
             "criteria_scores": None},
        ], index=[20, 10, 50, 30])

    def test_mixed_marks_in_both_panel_and_guide_reads(self):
        engine = Mock()
        engine.begin.return_value.__enter__ = Mock(return_value=Mock())
        engine.begin.return_value.__exit__ = Mock(return_value=False)
        for is_guide in (False, True):
            for reverse in (False, True):
                with self.subTest(is_guide=is_guide, absent_first=reverse):
                    source = self.raw.iloc[::-1] if reverse else self.raw
                    with patch.object(db, "_compat_ensure_schema"), patch.object(db, "_resolve_compat_context", return_value=("Review-1", "TEST", "Review-1", True)), \
                         patch.object(db, "get_engine", return_value=engine), \
                         patch.object(pd, "read_sql", return_value=source.copy()), warnings.catch_warnings():
                        warnings.simplefilter("error", FutureWarning)
                        result = db.read_marks(is_guide=is_guide, review_name="Review-1")
                    self.assertEqual(result.index.tolist(), source.index.tolist())
                    self.assertEqual(result.loc[20, "Presentation"], 3.5)
                    self.assertIsInstance(result.loc[20, "Presentation"], float)
                    self.assertEqual(result.loc[10, "Presentation"], "AB")
                    self.assertEqual(result.loc[10, "Total_Marks"], "AB")
                    self.assertEqual(result.loc[20, "Documentation"], 0)
                    self.assertTrue(pd.isna(result.loc[50, "Documentation"]))
                    self.assertTrue(pd.isna(result.loc[30, "Presentation"]))
                    self.assertEqual(result["Presentation"].dtype, object)
                    self.assertNotIn("criteria_scores", result.columns)
                    self.assertIn("criteria_scores", source.columns)

    def test_absent_mark_excel_export_keeps_numeric_values_numeric(self):
        result = db._expand_criteria_scores(self.raw)
        out = BytesIO()
        result.to_excel(out, index=False, engine="openpyxl")
        out.seek(0)
        ws = load_workbook(out).active
        presentation = next(c.column for c in ws[1] if c.value == "Presentation")
        self.assertEqual(ws.cell(2, presentation).value, 3.5)
        self.assertEqual(ws.cell(2, presentation).data_type, "n")
        self.assertEqual(ws.cell(3, presentation).value, "AB")
        self.assertEqual(ws.cell(3, presentation).data_type, "s")

    def test_empty_invalid_or_missing_criterion_payloads(self):
        raw = pd.DataFrame({"Reg_No": ["1", "2", "3"], "criteria_scores": [None, "{broken", [3]]})
        result = db._expand_criteria_scores(raw)
        self.assertEqual(result.columns.tolist(), ["Reg_No"])
        self.assertEqual(len(result), 3)
        empty = db._expand_criteria_scores(raw.iloc[:0])
        self.assertTrue(empty.empty)
        untouched = pd.DataFrame({"Reg_No": ["1"]})
        pd.testing.assert_frame_equal(db._expand_criteria_scores(untouched), untouched)

    def test_duplicate_rubric_name_preserves_existing_missing_key_behavior(self):
        raw = pd.DataFrame({"Reg_No": ["1", "2"], "Total_Marks": [3.5, 4.0],
                            "criteria_scores": [{"Total_Marks": "AB"}, {}]})
        with warnings.catch_warnings():
            warnings.simplefilter("error", FutureWarning)
            result = db._expand_criteria_scores(raw)
        self.assertEqual(result["Total_Marks"].tolist(), ["AB", 4.0])


class AuthenticationTests(unittest.TestCase):
    def setUp(self):
        self.st = types.ModuleType("streamlit")
        self.st.cache_resource = lru_cache
        self.st.session_state = {}
        self.st.secrets = {"ADMIN_USER": "primary", "ADMIN_PASS": "primary-secret",
                           "admin": {"username": "legacy", "password": "legacy-secret"}}
        with patch.dict(sys.modules, {"streamlit": self.st}):
            self.auth = load("_test_auth", "admin_auth.py")

    def test_one_configured_credential_pair(self):
        self.assertEqual(self.auth._credentials(), ("primary", "primary-secret"))
        self.st.secrets.pop("ADMIN_USER")
        self.st.secrets.pop("ADMIN_PASS")
        self.assertEqual(self.auth._credentials(), ("legacy", "legacy-secret"))

    def test_partial_primary_configuration_never_enables_second_login(self):
        self.st.secrets.pop("ADMIN_PASS")
        self.assertEqual(self.auth._credentials(), ("primary", ""))

    def test_expired_session_clears_sensitive_state(self):
        self.st.session_state.update(admin_logged_in=True, admin_login_at=time.time()-3601,
                                     submission_admin_logged_in=True, adm_master_student="file",
                                     pending_upload_preview="old", active_guide_erp="ERP123")
        self.assertFalse(self.auth.is_authenticated())
        self.assertNotIn("admin_logged_in", self.st.session_state)
        self.assertNotIn("adm_master_student", self.st.session_state)
        self.assertEqual(self.st.session_state["active_guide_erp"], "ERP123")

    def test_shared_session_and_logout(self):
        self.st.session_state.update(admin_logged_in=True, admin_login_at=time.time(), admin_user_saved="primary")
        self.assertTrue(self.auth.is_authenticated())
        self.assertEqual(self.auth.actor(), "primary")
        self.auth.logout()
        self.assertFalse(self.auth.is_authenticated())

    def test_no_second_login_form_and_no_old_admin_mode(self):
        student = (ROOT / "student_submission_portal.py").read_text()
        marks = (ROOT / "mark_report.py").read_text()
        self.assertNotIn("admin_login_form", student)
        self.assertNotIn("Admin Dashboard\"],", student)
        self.assertNotIn("admin_login_btn", marks)
        for file in ROOT.glob("*.py"):
            ast.parse(file.read_text(), filename=str(file))


class AutomaticGuideMappingTests(unittest.TestCase):
    def setUp(self):
        self.engine = MockEngine()
        self.engine.execute = Mock()
        for item in [patch.object(backend, "ensure_guide_selection_schema"),
                     patch.object(db, "get_engine", return_value=self.engine),
                     patch.object(db, "log_audit"),
                     patch.object(db, "existing_guide_erp_keys", return_value=[])]:
            item.start()
            self.addCleanup(item.stop)

    @staticmethod
    def result(first=None, mapping=None, scalar=None):
        obj = Mock()
        obj.first.return_value = first
        obj.mappings.return_value.first.return_value = mapping
        obj.scalar_one.return_value = scalar
        return obj

    def test_open_submission_automatically_saves_mapping_without_legacy_window(self):
        self.engine.execute.side_effect = [
            self.result(first=types.SimpleNamespace(programme="MCA")),
            self.result(first=("ERP123",)),
            self.result(), self.result(), self.result()
        ]
        status = Mock(return_value=True)
        backend.make_initial_selection("25mca001", "123", "MCA", submission_is_open=status)
        status.assert_called_once()
        calls = self.engine.execute.call_args_list
        self.assertTrue(any("INSERT INTO public.guide_selections" in c.args[0] for c in calls))
        self.assertTrue(any(c.args[1] == {"reg": "25MCA001", "erp": "ERP123"}
                            for c in calls if len(c.args) > 1))
        self.assertFalse(any("selection_config" in c.args[0] for c in calls))

    def test_wrong_programme_for_valid_register_is_rejected_before_writes(self):
        with self.assertRaisesRegex(ValueError, "Programme does not match"):
            backend.make_initial_selection("24BCA0001", "123", "MCA", submission_is_open=lambda: True)
        self.engine.execute.assert_not_called()

    def test_unrecognised_programme_cannot_be_saved(self):
        with self.assertRaisesRegex(ValueError, "Unrecognised programme"):
            backend.make_initial_selection("24XYZ0001", "123", submission_is_open=lambda: True)
        self.engine.execute.assert_not_called()

    def test_blank_programme_is_derived_and_stale_master_programme_corrected(self):
        self.engine.execute.side_effect = [
            self.result(first=types.SimpleNamespace(programme="MCA")),
            self.result(first=("ERP123",)),
            self.result(), self.result(), self.result()
        ]
        backend.make_initial_selection("24bca0001", "123", submission_is_open=lambda: True)
        calls = self.engine.execute.call_args_list
        update = next(c for c in calls if "UPDATE public.master_students" in c.args[0])
        self.assertEqual(update.args[1], {"reg": "24BCA0001", "programme": "BCA"})
        self.assertIn("IS DISTINCT FROM", update.args[0])
        self.assertTrue(any("INSERT INTO public.guide_selections" in c.args[0] for c in calls))

    def test_closed_submission_portal_still_blocks_initial_selection(self):
        with self.assertRaisesRegex(ValueError, "submissions are closed"):
            backend.make_initial_selection("25MCA001", "123", "MCA", submission_is_open=lambda: False)
        self.engine.execute.assert_not_called()

    def test_disabled_guide_changes_stop_requests_before_any_write(self):
        for row in (None, ("false",), ("unexpected",)):
            with self.subTest(row=row):
                self.engine.execute.reset_mock()
                self.engine.execute.side_effect = [self.result(first=row)]
                db.log_audit.reset_mock()
                with self.assertRaisesRegex(ValueError, "currently disabled"):
                    backend.request_guide_change("25MCA001", "456")
                self.engine.execute.assert_called_once()
                self.assertIn("FOR SHARE", self.engine.execute.call_args.args[0])
                db.log_audit.assert_not_called()

    def test_independent_guide_change_switch_defaults_to_disabled(self):
        with patch.object(db, "ensure_schema"), patch.object(db, "get_setting", return_value="false") as setting:
            self.assertFalse(backend.is_guide_change_requests_enabled())
            setting.assert_called_once_with(backend.GUIDE_CHANGE_SETTING, "false")
            setting.return_value = "true"
            self.assertTrue(backend.is_guide_change_requests_enabled())

    def test_admin_toggle_persists_and_audits_atomically(self):
        with patch.object(db, "ensure_schema"):
            for enabled in (True, False):
                self.engine.execute.reset_mock()
                backend.set_guide_change_requests_enabled(enabled, actor="test-admin")
                self.engine.execute.assert_called_once()
                sql, params = self.engine.execute.call_args.args
                self.assertIn("INSERT INTO public.app_settings", sql)
                self.assertIn("INSERT INTO public.audit_log", sql)
                self.assertEqual(params["key"], backend.GUIDE_CHANGE_SETTING)
                self.assertEqual(params["value"], str(enabled).lower())
                self.assertEqual(params["actor"], "test-admin")
                self.assertEqual(params["action"], "GUIDE_CHANGE_REQUESTS_ENABLED" if enabled else "GUIDE_CHANGE_REQUESTS_DISABLED")

    def test_initial_selection_cannot_replace_previous_mapping(self):
        self.engine.execute.side_effect = [
            self.result(first=types.SimpleNamespace(programme="MCA")),
            self.result(first=("ERP123",)),
            self.result(first=(1,))
        ]
        with self.assertRaisesRegex(ValueError, "already assigned"):
            backend.make_initial_selection("25MCA001", "123", "MCA", submission_is_open=lambda: True)
        self.assertFalse(any("INSERT INTO public.guide_selections" in c.args[0]
                             for c in self.engine.execute.call_args_list))

    def test_new_change_request_uses_independent_live_control(self):
        self.engine.execute.side_effect = [
            self.result(first=("true",)),
            self.result(first=("ERP123",)), self.result(first=(1,)), self.result(),
            self.result(scalar=42)
        ]
        self.assertEqual(backend.request_guide_change("25MCA001", "456"), 42)
        calls = self.engine.execute.call_args_list
        self.assertIn("FOR SHARE", calls[0].args[0])
        self.assertEqual(calls[0].args[1], {"key": backend.GUIDE_CHANGE_SETTING})
        self.assertTrue(any("INSERT INTO public.guide_change_requests" in c.args[0] for c in calls))
        self.assertFalse(any("selection_config" in c.args[0] for c in calls))

    def test_duplicate_request_still_rejected_when_enabled(self):
        self.engine.execute.side_effect = [
            self.result(first=("true",)), self.result(first=("ERP123",)),
            self.result(first=(1,)), self.result(first=(1,))
        ]
        with self.assertRaisesRegex(ValueError, "already have a pending"):
            backend.request_guide_change("25MCA001", "456")
        self.assertFalse(any("INSERT INTO public.guide_change_requests" in c.args[0]
                             for c in self.engine.execute.call_args_list))


    def test_pending_approval_no_longer_needs_separate_deadline(self):
        pending = {"status": "PENDING", "student_reg_no": "25MCA001",
                   "old_guide_erp": "ERP123", "new_guide_erp": "ERP456"}
        self.engine.execute.side_effect = [
            self.result(mapping=pending), self.result(first=(1,)),
            self.result(first=("ERP123",)), self.result(), self.result()
        ]
        backend.respond_to_change(42, "456", True)
        calls = self.engine.execute.call_args_list
        self.assertFalse(any("selection_config" in c.args[0] for c in calls))
        self.assertTrue(any("UPDATE public.guide_selections" in c.args[0] and
                            c.args[1]["new"] == "ERP456" for c in calls))
        self.assertFalse(any("public.app_settings" in c.args[0] for c in calls))

    def test_only_target_guide_can_approve(self):
        self.engine.execute.side_effect = [
            self.result(mapping={"status": "PENDING", "student_reg_no": "25MCA001",
                                 "old_guide_erp": "ERP123", "new_guide_erp": "ERP456"})
        ]
        with self.assertRaises(PermissionError):
            backend.respond_to_change(42, "999", True)
        self.assertEqual(self.engine.execute.call_count, 1)

    def test_guide_roster_uses_current_mapping_but_preserves_scheduled_rows(self):
        roster = pd.DataFrame([
            {"Reg_No": "25mca001", "Guide_ERP": "ERP123", "Guide_Name": "Old Guide", "Panel_No": "P01"},
            {"Reg_No": "25MCA002", "Guide_ERP": "ERP999", "Guide_Name": "Legacy Guide", "Panel_No": "P02"}
        ])
        assignments = pd.DataFrame([
            {"reg_no": "25MCA001", "guide_erp": "ERP456", "guide_name": "New Guide"},
            {"reg_no": "25MCA003", "guide_erp": "ERP456", "guide_name": "New Guide"},
        ])
        result = backend.apply_current_guide_mapping(roster, assignments)
        self.assertEqual(result.Guide_ERP.tolist(), ["ERP456", "ERP999"])
        self.assertEqual(result.Guide_Name.tolist(), ["New Guide", "Legacy Guide"])
        self.assertEqual(result.Panel_No.tolist(), ["P01", "P02"])
        self.assertEqual(roster.Guide_ERP.tolist(), ["ERP123", "ERP999"])

    def test_previously_unscheduled_assignments_are_visible_without_grading(self):
        assigned = pd.DataFrame([{"Reg_No": "25MCA001", "Student_Name": "One", "Programme": "MCA"},
                                 {"Reg_No": "25MCA002", "Student_Name": "Two", "Programme": "MCA"}])
        scheduled = pd.DataFrame([{"Reg_No": "25mca001", "Panel_No": "P01"}])
        result = backend.unscheduled_guide_students(assigned, scheduled)
        self.assertEqual(result.Reg_No.tolist(), ["25MCA002"])
        self.assertEqual(backend.unscheduled_guide_students(assigned, pd.DataFrame()).Reg_No.tolist(),
                         ["25MCA001", "25MCA002"])

    def test_authoritative_status_failure_is_closed(self):
        tree = ast.parse((ROOT / "student_submission_portal.py").read_text())
        func = next(n for n in tree.body if isinstance(n, ast.FunctionDef) and n.name == "read_portal_open")
        get_settings = Mock(side_effect=RuntimeError("service unavailable"))
        env = {"_get_or_create_settings_ws": get_settings}
        exec(compile(ast.Module(body=[func], type_ignores=[]), "<status function>", "exec"), env)
        self.assertFalse(env["read_portal_open"]())
        get_settings.side_effect = None
        get_settings.return_value.get_all_records.return_value = [
            {"Setting_Key": "PORTAL_OPEN", "Setting_Value": "TRUE"}]
        self.assertTrue(env["read_portal_open"]())
        get_settings.return_value.get_all_records.return_value = [
            {"Setting_Key": "PORTAL_OPEN", "Setting_Value": "FALSE"}]
        self.assertFalse(env["read_portal_open"]())


class NavigationTests(unittest.TestCase):
    def test_four_main_routes_and_admin_controls_retained(self):
        tree = ast.parse((ROOT / "app.py").read_text())
        nav = next(node for node in tree.body
                   if isinstance(node, ast.Assign) and any(
                       isinstance(t, ast.Name) and t.id == "NAV_OPTIONS" for t in node.targets))
        options = ast.literal_eval(nav.value)
        self.assertEqual(len(options), 4)
        self.assertEqual([v.split("  ", 1)[1] for v in options],
                         ["Student Project Submission", "Project Evaluation",
                          "Guide Mark Entry", "Admin Dashboard"])
        self.assertNotIn("NAV_OPTIONS[4]", (ROOT / "app.py").read_text())
        admin = (ROOT / "admin_dashboard.py").read_text()

        self.assertNotIn('elif workspace == "Guide Selection"', admin)
        self.assertNotIn("render_admin()", admin)
        self.assertIn('"Student Submissions"', admin)
        student = (ROOT / "student_submission_portal.py").read_text()
        self.assertIn("render_assignment_audit()", student)
        self.assertNotIn("selection_window_open_now", student)
        self.assertIn("submission_is_open=read_portal_open", student)
        self.assertIn("Guide Change Request Control", student)
        self.assertIn("guide_db.set_guide_change_requests_enabled", student)
        self.assertIn("guide_db.request_guide_change(r[\"reg_no\"], target.guide_erp)", student)

    def test_one_workspace_banner_with_correct_title(self):
        source = (ROOT / "app.py").read_text()
        tree = ast.parse(source)
        nav = next(node for node in tree.body if isinstance(node, ast.Assign)
                   and any(isinstance(t, ast.Name) and t.id == "NAV_OPTIONS" for t in node.targets))
        options = ast.literal_eval(nav.value)

        class State(dict):
            def __setattr__(self, key, value):
                self[key] = value

        expected_titles = ["Student Project Submission Portal", "Project Evaluation Portal",
                           "Guide Mark Entry Portal", "Admin Dashboard"]
        for option, title in zip(options, expected_titles):
            with self.subTest(workspace=title):
                st = types.ModuleType("streamlit")
                st.session_state = State(vit_portal_navigation=option)
                st.set_page_config = Mock()
                st.markdown = Mock()
                placeholder = Mock()
                st.empty = Mock(return_value=placeholder)
                @contextmanager
                def container():
                    yield
                st.container = container
                st.radio = Mock(return_value=option)
                auth = types.ModuleType("admin_auth")
                auth.is_authenticated = Mock(return_value=False)
                dashboard = types.ModuleType("admin_dashboard")
                dashboard.render = Mock()
                with patch.dict(sys.modules, {"streamlit": st, "admin_auth": auth,
                                              "admin_dashboard": dashboard}), patch("runpy.run_path"):
                    load("_test_app_banner", "app.py")
                placeholder.markdown.assert_called_once()
                banner_html = placeholder.markdown.call_args.args[0]
                self.assertIn(f'<h1 class="vit-heading">{title}</h1>', banner_html)
                self.assertEqual(banner_html.count('class="vit-main-banner"'), 1)
                self.assertIn("School of Computer Science Engineering and Information Systems (SCORE)", banner_html)
                self.assertIn('alt="Vellore Institute of Technology"', banner_html)
                self.assertNotIn("Ambient Academic Suite", banner_html)
        self.assertNotIn('class="hero-banner"', (ROOT / "student_submission_portal.py").read_text())
        self.assertNotIn('st.title("Admin Dashboard")', (ROOT / "admin_dashboard.py").read_text())

    def test_guide_requests_are_routed_inside_mark_entry(self):
        marks = (ROOT / "mark_report.py").read_text()
        self.assertIn('if guide_workspace == "🔄 Guide Change Requests":', marks)
        self.assertIn("from guide_selection_portal import render_guide_requests", marks)
        self.assertIn("render_guide_requests()", marks)

    def setUp(self):
        self.st = types.ModuleType("streamlit")
        self.st.session_state = {}
        for name in ("subheader", "info", "error"):
            setattr(self.st, name, Mock())
        self.gs = types.ModuleType("guide_selection_backend")
        self.gs.guide_pending_requests = Mock(return_value=pd.DataFrame())
        auth = types.ModuleType("admin_auth")
        with patch.dict(sys.modules, {"streamlit": self.st, "admin_auth": auth,
                                     "guide_selection_backend": self.gs}):
            self.portal = load("_test_requests_portal", "guide_selection_portal.py")

    def test_requests_reuse_authenticated_guide_session(self):
        self.st.session_state.update(active_guide_erp="ERP123",
                                     active_guide_email="guide@example.org",
                                     guide_login_at=time.time())
        cache = types.ModuleType("portal_cache")
        cache.guide_requests = self.gs.guide_pending_requests
        with patch.dict(sys.modules, {"portal_cache": cache}):
            self.portal.render_guide_requests()
        self.gs.guide_pending_requests.assert_called_once_with("ERP123")
        self.st.info.assert_called_once_with("No pending guide-change requests.")

    def test_requests_require_unexpired_otp_session(self):
        self.st.session_state.update(active_guide_erp="ERP123",
                                     active_guide_email="guide@example.org",
                                     guide_login_at=time.time()-1801)
        self.portal.render_guide_requests()
        self.gs.guide_pending_requests.assert_not_called()
        self.assertNotIn("active_guide_erp", self.st.session_state)
        self.st.info.assert_called_once()

    def test_requests_without_guide_session_do_not_query(self):
        self.portal.render_guide_requests()
        self.gs.guide_pending_requests.assert_not_called()
        self.st.info.assert_called_once()



class FastMarkSaveTests(unittest.TestCase):
    def setUp(self):
        self.engine = Mock()
        self.conn = Mock()
        self.engine.begin.return_value.__enter__ = Mock(return_value=self.conn)
        self.engine.begin.return_value.__exit__ = Mock(return_value=False)
        context = Mock()
        context.fetchone.return_value = ("Review-1", "Review-1", "TEST", "true")
        saved = Mock()
        saved.scalar_one_or_none.return_value = 1
        self.context, self.saved = context, saved
        self.conn.execute.side_effect = [context, saved]
        self.record = {"Reg_No": "25abc001", "Student_Name": "Student",
                       "Panel_No": "1", "Guide_ERP": "123", "Status": "PRESENT",
                       "Total_Marks": 14.0, "Remarks": "Good progress"}
        for item in (patch.object(db, "_compat_ensure_schema"),
                     patch.object(db, "get_engine", return_value=self.engine),
                     patch.object(db, "log_audit")):
            item.start()
            self.addCleanup(item.stop)

    def test_panel_save_uses_one_transaction_and_atomic_audit(self):
        db.upsert_panel_mark(self.record, {"Presentation": 5.0},
                            review_name="Review-1", enforce_live_guard=True)
        self.engine.begin.assert_called_once()
        self.assertEqual(self.conn.execute.call_count, 2)
        sql, params = self.conn.execute.call_args.args
        self.assertIn("WITH saved AS (INSERT INTO public.panel_mark_details", sql)
        self.assertIn("INSERT INTO public.audit_log", sql)
        self.assertIn("public.panel_submissions", sql)
        self.assertEqual(params["reg"], "25ABC001")
        self.assertEqual(params["total"], "14.0")
        self.assertEqual(params["review"], "Review-1")
        self.assertTrue(params["guard"])
        db.log_audit.assert_not_called()

    def test_guide_absent_save_preserves_ab_and_audit(self):
        self.record["Status"] = "AB"
        db.upsert_guide_mark(self.record, {"Presentation": "AB"}, enforce_live_guard=True)
        sql, params = self.conn.execute.call_args.args
        self.assertIn("public.guide_mark_details", sql)
        self.assertIn("public.guide_submissions", sql)
        self.assertIn("FROM saved RETURNING 1", sql)
        self.assertEqual(params["erp"], "ERP123")
        self.assertEqual(params["total"], "AB")
        self.assertEqual(params["scores"], '{"Presentation": "AB"}')
        self.engine.begin.assert_called_once()
        db.log_audit.assert_not_called()

    def test_lock_blocks_save_and_audit(self):
        self.saved.scalar_one_or_none.return_value = None
        with self.assertRaisesRegex(ValueError, "locked"):
            db.upsert_panel_mark(self.record, {}, review_name="Review-1", enforce_live_guard=True)
        db.log_audit.assert_not_called()
        self.assertIs(self.engine.begin.return_value.__exit__.call_args.args[0], ValueError)

    def test_review_switch_blocks_save(self):
        self.context.fetchone.return_value = ("Review-2", "Review-1", "TEST", "true")
        with self.assertRaisesRegex(ValueError, "active review has changed"):
            db.upsert_panel_mark(self.record, {}, review_name="Review-1", enforce_live_guard=True)
        self.assertEqual(self.conn.execute.call_count, 1)

    def test_closed_guide_entry_blocks_save(self):
        self.context.fetchone.return_value = ("Review-1", "Review-1", "TEST", "false")
        with self.assertRaisesRegex(ValueError, "currently closed"):
            db.upsert_guide_mark(self.record, {}, enforce_live_guard=True)
        self.assertEqual(self.conn.execute.call_count, 1)

    def test_scoped_reads_filter_only_requested_registers(self):
        self.engine.connect.return_value.__enter__ = Mock(return_value=self.conn)
        self.engine.connect.return_value.__exit__ = Mock(return_value=False)
        with patch.object(db, "_resolve_compat_context", return_value=("Review-1", "TEST", "Review-1", True)), \
             patch.object(pd, "read_sql", return_value=pd.DataFrame()) as read:
            for is_guide in (False, True):
                db.read_marks(is_guide=is_guide, review_name="Review-1",
                              reg_nos=(" 25abc001 ", "25ABC001", "25abc002"))
                self.assertIn("reg_no = ANY(CAST(:regs AS text[]))", read.call_args.args[0])
                self.assertEqual(read.call_args.kwargs["params"]["regs"], ["25ABC001", "25ABC002"])
                db.read_marks(is_guide=is_guide, review_name="Review-1")
                self.assertNotIn("ANY(", read.call_args.args[0])
                self.assertNotIn("regs", read.call_args.kwargs["params"])

    def test_scoped_cache_refresh_and_index(self):
        tree = ast.parse((ROOT / "mark_report.py").read_text())
        names = {"_invalidate_saved_mark_cache", "_marks_by_register"}
        selected = ast.Module(body=[x for x in tree.body if isinstance(x, ast.FunctionDef)
                                   and x.name in names], type_ignores=[])
        namespace = {"pd": pd, "db": db, "_cached_read_marks": Mock()}
        exec(compile(selected, "mark_helpers", "exec"), namespace)
        namespace["_invalidate_saved_mark_cache"](
            is_guide=False, reg_nos=("25ABC001",), review_name="Review-1")
        calls = namespace["_cached_read_marks"].clear.call_args_list
        self.assertEqual(len(calls), 2)
        self.assertEqual(calls[0].kwargs["reg_nos"], ("25ABC001",))
        self.assertNotIn("reg_nos", calls[1].kwargs)
        lookup = namespace["_marks_by_register"](pd.DataFrame([
            {"Reg_No": "25abc001", "Total_Marks": 14}, {"Reg_No": "25abc002", "Total_Marks": "AB"}
        ]))
        self.assertEqual(lookup["25ABC001"]["Total_Marks"], 14)
        self.assertEqual(lookup["25ABC002"]["Total_Marks"], "AB")



class AllWorkspacePerformanceTests(unittest.TestCase):
    def test_run_scoped_read_reuses_single_connection(self):
        engine, conn = Mock(), Mock()
        engine.begin.return_value.__enter__ = Mock(return_value=conn)
        engine.begin.return_value.__exit__ = Mock(return_value=False)
        with patch.object(db, "_compat_ensure_schema"), patch.object(db, "get_engine", return_value=engine), \
             patch.object(db, "_resolve_compat_context", return_value=("Review-1", "RUN", "Review-1", True)) as resolve, \
             patch.object(pd, "read_sql", return_value=pd.DataFrame()) as read:
            db.read_criteria(review_name="Review-1")
        engine.begin.assert_called_once()
        engine.connect.assert_not_called()
        resolve.assert_called_once_with(conn, "Review-1")
        self.assertIs(read.call_args.args[1], conn)
        self.assertEqual(read.call_args.kwargs["params"]["r"], "RUN")

    def test_base_schema_only_once_and_retries_failure(self):
        with patch.object(db, "_BASE_SCHEMA_READY", False), patch.object(db, "_apply_base_schema") as apply:
            apply.side_effect = [RuntimeError("temporary"), None]
            with self.assertRaises(RuntimeError):
                db.ensure_schema()
            self.assertFalse(db._BASE_SCHEMA_READY)
            db.ensure_schema()
            db.ensure_schema()
            self.assertEqual(apply.call_count, 2)
            self.assertTrue(db._BASE_SCHEMA_READY)

    def test_audit_preview_limit_and_complete_export(self):
        engine, conn = Mock(), Mock()
        engine.connect.return_value.__enter__ = Mock(return_value=conn)
        engine.connect.return_value.__exit__ = Mock(return_value=False)
        with patch.object(db, "_compat_ensure_schema"), patch.object(db, "get_engine", return_value=engine), \
             patch.object(pd, "read_sql", return_value=pd.DataFrame()) as read:
            db.read_audit_log(limit=200)
            self.assertIn("LIMIT :limit", read.call_args.args[0])
            self.assertEqual(read.call_args.kwargs["params"], {"limit": 200})
            db.read_audit_log()
            self.assertNotIn("LIMIT", read.call_args.args[0])

    def test_guide_roster_is_one_joined_query(self):
        with patch.object(backend, "ensure_guide_selection_schema"), \
             patch.object(db, "_read_run_df", return_value=pd.DataFrame()) as read:
            backend.guide_evaluation_roster()
        read.assert_called_once()
        query = read.call_args.args[0]
        self.assertIn("public.guide_selections", query)
        self.assertIn("COALESCE(a.guide_erp,s.guide_erp)", query)
        self.assertIn("WHERE s.run_id=:r", query)

    def test_duplicate_guard_checks_once_after_throttle(self):
        from submission_guard import SubmissionGuard
        guard = SubmissionGuard(min_write_interval=0)
        loader = Mock(return_value=set())
        writer = Mock()
        self.assertTrue(guard.append_once("25ABC001", writer, loader))
        loader.assert_called_once()
        writer.assert_called_once()
        loader.return_value = {"25ABC001"}
        self.assertFalse(guard.append_once("25ABC001", writer, loader))
        self.assertEqual(loader.call_count, 2)
        writer.assert_called_once()

    def test_heavy_exports_are_explicit_actions(self):
        for name, callee, required in [
            ("mark_report.py", "make_backup_workbook", ("reset_btn", "adm_prepare_full_marks")),
            ("student_submission_portal.py", "submission_excel_bytes", ("adm_prepare_student_submissions",)),
        ]:
            tree = ast.parse((ROOT / name).read_text())
            parents = {child: parent for parent in ast.walk(tree) for child in ast.iter_child_nodes(parent)}
            calls = [n for n in ast.walk(tree) if isinstance(n, ast.Call) and isinstance(n.func, ast.Name)
                     and n.func.id == callee]
            self.assertTrue(calls)
            for node in calls:
                conditions = []
                while node in parents:
                    node = parents[node]
                    if isinstance(node, ast.If):
                        conditions.append(ast.unparse(node.test))
                self.assertTrue(any(key in condition for key in required for condition in conditions),
                                (name, conditions))

    def test_heavy_imports_not_at_module_level(self):
        tree = ast.parse((ROOT / "mark_report.py").read_text())
        for node in tree.body:
            if isinstance(node, (ast.Import, ast.ImportFrom)):
                self.assertNotIn("pdfplumber", ast.unparse(node))
                self.assertNotIn("scheduler_backend", ast.unparse(node))
                self.assertNotIn("genai", ast.unparse(node))

    def test_timing_logs_count_statements_without_payload(self):
        import portal_performance as perf
        with patch.dict("os.environ", {"VIT_PERF_LOG": "1"}), self.assertLogs("vit_score.performance", level="WARNING") as log:
            with perf.measure("test operation"):
                perf.record_sql(0.01)
                perf.record_sql(0.02)
        self.assertIn("SQL statements=2", log.output[0])
        self.assertIn("SQL execute=0.030s", log.output[0])



class ProgrammeDerivationTests(unittest.TestCase):
    def test_every_supported_programme(self):
        for programme in PROGRAMME_CODES:
            with self.subTest(programme=programme):
                self.assertEqual(programme_from_register(f"24{programme}0001"), programme)

    def test_normalizes_lowercase_and_spaces(self):
        self.assertEqual(programme_from_register(" 24bca0001 "), "BCA")
        self.assertEqual(programme_from_register("25 mca 001"), "MCA")

    def test_rejects_unknown_or_malformed_registers(self):
        for reg in ("24XYZ0001", "24BCA", "BCA0001", "24BCAABC", "2024BCA0001", "", None):
            with self.subTest(reg=reg), self.assertRaises(ValueError):
                programme_from_register(reg)

    def test_excel_export_uses_register_programme_without_rewriting_source(self):
        data = pd.DataFrame([{"Programme": "MCA", "Register_Number": "24BCA0001",
            "Student_Name": "Test Student", "Project_Title": "Test Project",
            "Domain": "AI", "Guide_Name": "Guide", "Project Type": "In-House",
            "Guide_ERP_ID": "ERP123"}])
        ws = load_workbook(BytesIO(submission_excel_bytes(data))).active
        self.assertEqual(tuple(c.value for c in ws[1]), SUBMISSION_COLUMNS)
        self.assertEqual(ws["A2"].value, "BCA")
        self.assertEqual(ws["B2"].value, "24BCA0001")
        self.assertEqual(data.loc[0, "Programme"], "MCA")

    def test_submission_ui_removes_manual_programme_selection(self):
        source = (ROOT / "student_submission_portal.py").read_text()
        self.assertNotIn("submission_programme_choice", source)
        self.assertIn('prog = programme_from_register(student["reg_no"])', source)
        self.assertIn('derived_programme = programme_from_register(student["reg_no"])', source)



class ReviewCommentSyncTests(unittest.TestCase):
    def test_all_review_labels_use_same_canonical_keys(self):
        for original, expected in [
            ("Review 1", "Review-1"), ("Review-1", "Review-1"), (" R1 ", "Review-1"),
            ("Review 2", "Review-2"), ("Review-2", "Review-2"),
            ("Final Review", "Final"), ("Final", "Final"), ("Review 3", "Final")
        ]:
            self.assertEqual(db.canonical_review_name(original), expected)
        with self.assertRaises(ValueError):
            db.canonical_review_name("Unknown")

    def test_context_normalizes_legacy_review_request_and_active_setting(self):
        conn = Mock()
        result = Mock()
        result.fetchone.return_value = ("Review 1", "Review-1", "TEST", "true")
        conn.execute.return_value = result
        self.assertEqual(db._resolve_compat_context(conn, "Review 1"), ("Review-1", "TEST", "Review-1", True))
        self.assertEqual(conn.execute.call_args.args[1], {"requested_review": "Review-1"})
        self.assertIn("WHEN 'review 1' THEN 'Review-1'", conn.execute.call_args.args[0])

    def test_fresh_comments_are_scoped_to_guide_and_review_and_no_scores(self):
        engine, conn = Mock(), Mock()
        engine.connect.return_value.__enter__ = Mock(return_value=conn)
        engine.connect.return_value.__exit__ = Mock(return_value=False)
        expected = pd.DataFrame([{"Review": "Review-1", "Reg_No": "24MCA0049",
                                  "Status": "PRESENT", "Remarks": "Expand literature review."}])
        with patch.object(db, "_compat_ensure_schema"), patch.object(db, "get_engine", return_value=engine), \
             patch.object(pd, "read_sql", return_value=expected) as read:
            actual = db.read_review_comments(("Review 1", "Review-1", "Final Review"),
                                             ("24mca0049", " 24MCA0049 "))
        pd.testing.assert_frame_equal(actual, expected)
        engine.connect.assert_called_once()
        sql = read.call_args.args[0]
        self.assertIn("WHEN 'review 1' THEN 'Review-1'", sql)
        self.assertIn("WHEN 'final review' THEN 'Final'", sql)
        self.assertIn("m.reg_no=ANY(CAST(:regs AS text[]))", sql)
        self.assertIn("m.remarks", sql)
        self.assertNotIn("total_marks", sql)
        self.assertNotIn("criteria_scores", sql)
        self.assertEqual(read.call_args.kwargs["params"],
                         {"reviews": ["Review-1", "Final"], "regs": ["24MCA0049"]})

    def test_empty_scope_never_reads_database(self):
        with patch.object(db, "get_engine") as engine:
            self.assertTrue(db.read_review_comments(("Review-1",), ()).empty)
            engine.assert_not_called()

    def test_saved_remarks_show_as_present_and_other_students_remain_pending(self):
        tree = ast.parse((ROOT / "mark_report.py").read_text())
        helper = ast.Module(body=[n for n in tree.body if isinstance(n, ast.FunctionDef)
                                 and n.name == "_build_guide_comment_rows"], type_ignores=[])
        ns = {"pd": pd, "db": db, "norm_panel": str, "normalize_project_type": lambda value: value,
              "TYPE_INHOUSE": "In-House", "REVIEW_LABELS": {"Review-1": "Review 1", "Review-2": "Review 2", "Final": "Final Review"}}
        exec(compile(helper, "comment_helpers", "exec"), ns)
        roster = pd.DataFrame([{"Reg_No": "24MCA0049", "Student_Name": "Test student",
                                "Panel_No": "4", "Project_Type": "In-House", "Project_Title": "Test project"},
                               {"Reg_No": "24MCA0050", "Student_Name": "Other student", "Panel_No": "4"}])
        saved = pd.DataFrame([{"Review": "Review-1", "Reg_No": "24MCA0049", "Status": "PRESENT",
                              "Remarks": "The literature review requires expansion and refinement.", "Total_Marks": 26},
                             {"Review": "Review 1", "Reg_No": "24MCA9999", "Status": "PRESENT",
                              "Remarks": "Not this guide's student", "Total_Marks": 30}])
        result = ns["_build_guide_comment_rows"](roster, saved, ("Review 1", "Review 2"))
        indexed = result.set_index(["Review", "Reg_No"])
        self.assertEqual(indexed.loc[("Review 1", "24MCA0049"), "Status"], "PRESENT")
        self.assertIn("expansion and refinement", indexed.loc[("Review 1", "24MCA0049"), "Remarks"])
        self.assertEqual(indexed.loc[("Review 2", "24MCA0049"), "Status"], "PENDING")
        self.assertEqual(indexed.loc[("Review 1", "24MCA0050"), "Status"], "PENDING")
        self.assertNotIn("24MCA9999", set(result["Reg_No"]))
        self.assertNotIn("Total_Marks", result.columns)

    def test_comment_screen_uses_fresh_query_and_refresh(self):
        source = (ROOT / "mark_report.py").read_text()
        comments = source.split("# --- SUB-TAB 2: VIEW REVIEW COMMENTS",1)[1].split("          except Exception as e:",1)[0]
        self.assertIn("db.read_review_comments(", comments)
        self.assertIn("Refresh Review Comments", comments)
        self.assertNotIn("_cached_read_marks", comments)



class AdminGuideMappingSyncTests(unittest.TestCase):
    def roster(self):
        return pd.DataFrame([
            {"Reg_No": "24MCA0001", "Student_Name": "First Student", "Programme": "MCA",
             "Panel_No": "4", "Guide_ERP": "ERP456", "Guide_Name": "New Guide"},
            {"Reg_No": "24MCA0002", "Student_Name": "Second Student", "Programme": "MCA",
             "Panel_No": "5", "Guide_ERP": "ERP456", "Guide_Name": "New Guide"},
        ])

    def helpers(self, names):
        tree = ast.parse((ROOT / "mark_report.py").read_text())
        module = ast.Module(body=[n for n in tree.body if isinstance(n, ast.FunctionDef)
                                 and n.name in names], type_ignores=[])
        import re
        ns = {"pd": pd, "db": db, "re": re}
        exec(compile(module, "admin_helpers", "exec"), ns)
        return ns

    def test_consolidated_uses_approved_guide_preserves_panel_and_saved_marks(self):
        roster = self.roster()
        panel = pd.DataFrame([{"review_name": "Review 1", "reg_no": "24MCA0001",
                              "status": "PRESENT", "total_marks": 26, "remarks": "Review comment",
                              "updated_at": "2026-12-23"}])
        guide = pd.DataFrame([{"reg_no": "24MCA0001", "guide_erp": "ERP123",
                              "status": "PRESENT", "total_marks": 12, "remarks": "Saved guide marks"}])
        with patch.object(db, "_compat_ensure_schema"), patch.object(db, "_ensure_approved_mapping_schema"), \
             patch.object(db, "get_engine", return_value=MockEngine()), \
             patch.object(pd, "read_sql", side_effect=[roster, panel, guide]) as read:
            result = db.read_consolidated_summary("TEST").set_index("Reg_No")
        self.assertEqual(read.call_args_list[0].args[0], db.CURRENT_STUDENT_ROSTER_SQL)
        self.assertEqual(read.call_args_list[0].kwargs["params"], {"r": "TEST"})
        first = result.loc["24MCA0001"]
        self.assertEqual(first["Guide_ERP"], "ERP456")
        self.assertEqual(first["Guide_Name"], "New Guide")
        self.assertEqual(first["Panel_No"], "4")
        self.assertEqual(first["Review-1_Total_Marks"], "26")
        self.assertEqual(first["Review-1_Remarks"], "Review comment")
        self.assertEqual(first["Guide_Total_Marks"], 12)
        self.assertEqual(first["Guide_Marks_Recorded_ERP"], "ERP123")
        self.assertEqual(guide.iloc[0]["guide_erp"], "ERP123")
        self.assertEqual(len(result), 2)

    def test_pending_counts_transfers_against_current_guide_not_previous_guide(self):
        ns = self.helpers({"_guide_by_register", "_guide_progress", "_pending_guide_entries",
                           "norm_erp", "extract_erp_from_guide_text"})
        guides = pd.DataFrame([{"Guide_ERP": "ERP123", "Guide_Name": "Previous Guide"},
                               {"Guide_ERP": "ERP456", "Guide_Name": "New Guide"},
                               {"Guide_ERP": "ERP789", "Guide_Name": "Unused Guide"}])
        marks = pd.DataFrame([{"Reg_No": "24MCA0001", "Guide_ERP": "ERP123"},
                              {"Reg_No": "24MCA0001", "Guide_ERP": "ERP123"},
                              {"Reg_No": "24MCA9999", "Guide_ERP": "ERP123"}])
        locks = pd.DataFrame([{"Guide_ERP": "ERP456"}])
        result = ns["_pending_guide_entries"](self.roster(), guides, marks, locks)
        self.assertEqual(list(result["Guide_ERP"]), ["ERP456"])
        self.assertEqual(result.iloc[0]["Evaluated / Total"], "1 / 2")
        self.assertEqual(result.iloc[0]["Status"], "LOCKED - Admin unlock required")
        self.assertEqual(marks.iloc[0]["Guide_ERP"], "ERP123")
        unlocked = ns["_pending_guide_entries"](self.roster(), guides, marks, pd.DataFrame())
        self.assertEqual(unlocked.iloc[0]["Status"], "PENDING")
        totals, counts, locked = ns["_guide_progress"](self.roster(), marks, locks)
        self.assertEqual((totals["ERP456"], counts["ERP456"]), (2, 1))
        self.assertIn("ERP456", locked)

    def test_completed_locked_guide_not_pending(self):
        ns = self.helpers({"_guide_by_register", "_guide_progress", "_pending_guide_entries",
                           "norm_erp", "extract_erp_from_guide_text"})
        marks = pd.DataFrame([{"Reg_No": "24MCA0001", "Guide_ERP": "ERP123"},
                              {"Reg_No": "24MCA0002", "Guide_ERP": "ERP456"}])
        guides = pd.DataFrame([{"Guide_ERP": "ERP456", "Guide_Name": "New Guide"}])
        locks = pd.DataFrame([{"Guide_ERP": "ERP456"}])
        self.assertTrue(ns["_pending_guide_entries"](self.roster(), guides, marks, locks).empty)

    def test_workbook_shows_current_assignments_and_keeps_original_roster(self):
        import io
        ns = self.helpers({"make_backup_workbook"})
        fake_db, fake_backend = Mock(), Mock()
        for name in ("read_panels", "read_guides", "read_criteria", "read_submitted_panels",
                     "read_submitted_guides", "read_consolidated_summary", "read_audit_log"):
            getattr(fake_db, name).return_value = pd.DataFrame()
        current = self.roster()
        original = current.assign(Guide_ERP="ERP123", Guide_Name="Previous Guide")
        saved = pd.DataFrame([{"Reg_No": "24MCA0001", "Guide_ERP": "ERP123", "Total_Marks": 12}])
        fake_db.read_students.return_value = original
        fake_db.read_marks.side_effect = lambda **kw: saved if kw.get("is_guide") else pd.DataFrame()
        fake_backend.guide_evaluation_roster.return_value = current
        ns.update({"io": io, "db": fake_db, "guide_db": fake_backend, "_strip_tz": display_erp_frame,
                   "REVIEW_OPTIONS": ("Review-1", "Review-2", "Final"),
                   "REVIEW_LABELS": {"Review-1": "Review 1", "Review-2": "Review 2", "Final": "Final Review"}})
        book = load_workbook(BytesIO(ns["make_backup_workbook"]()))
        for sheet, expected in [("Students", "456"), ("Original_Parsed_Students", "123"),
                                ("Guide_Marks", "123")]:
            rows = list(book[sheet].values)
            self.assertEqual(rows[1][rows[0].index("Guide_ERP")], expected)
        fake_backend.guide_evaluation_roster.assert_called_once()
        self.assertIn("All_4_Marks_Summary", book.sheetnames)

    def test_admin_progress_and_pending_use_shared_current_roster(self):
        source = (ROOT / "mark_report.py").read_text()
        admin = source.split('if mark_admin_section == "Live Progress & Export":', 1)[1].split(
            'if mark_admin_section == "Consolidated Summary":', 1)[0]
        self.assertEqual(admin.count("students_master = _cached_read_guide_roster()"), 2)
        self.assertNotIn("_cached_read_students()", admin)
        self.assertIn("_guide_progress(", admin)
        self.assertIn("_pending_guide_entries(", admin)

if __name__ == "__main__":
    unittest.main()
