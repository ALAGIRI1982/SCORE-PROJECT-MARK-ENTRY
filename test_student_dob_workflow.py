"""Offline tests for optional DOB student login (no live database required)."""
from contextlib import contextmanager
from pathlib import Path
import importlib.util
import sys
import types
import unittest
from unittest.mock import Mock, patch

ROOT = Path(__file__).resolve().parent


class FakeConnection:
    def __init__(self, row):
        self.row = row
        self.queries = []

    def execute(self, sql, params):
        self.queries.append((sql, params))
        result = Mock()
        result.mappings.return_value.first.return_value = self.row
        return result

    @contextmanager
    def connect(self):
        yield self


class OptionalDOBTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        fake_db = types.ModuleType("db")
        fake_db.norm_reg_no = lambda reg: "".join(str(reg or "").split()).upper()
        fake_gs = types.ModuleType("guide_selection_backend")
        fake_sa = types.ModuleType("sqlalchemy")
        fake_sa.text = lambda s: s
        spec = importlib.util.spec_from_file_location("_dob_submission_backend", ROOT / "submission_backend.py")
        cls.backend = importlib.util.module_from_spec(spec)
        with patch.dict(sys.modules, {"db": fake_db, "guide_selection_backend": fake_gs, "sqlalchemy": fake_sa}):
            spec.loader.exec_module(cls.backend)
        cls.backend.ensure_schema = Mock()
        cls.backend.db.get_engine = Mock()

    def setUp(self):
        self.row = {"reg_no": "24MCA0001", "student_name": "Test Student", "dob": "2004-05-17 00:00:00"}
        self.conn = FakeConnection(self.row)
        self.backend.db.get_engine.return_value = self.conn

    def test_blank_dob_is_accepted_even_when_stored(self):
        session = self.backend.authenticate_student("24mca0001", "")
        self.assertEqual(session["reg_no"], "24MCA0001")
        self.assertEqual(session["name"], "Test Student")
        self.assertNotIn("dob", session)
        self.assertEqual(set(session), {"reg_no", "name", "credential"})
        self.assertIs(self.backend._authorized_student(self.conn, session["reg_no"], session["credential"]), self.row)

    def test_blank_dob_is_accepted_when_not_stored(self):
        self.row["dob"] = ""
        session = self.backend.authenticate_student("24MCA0001")
        self.assertEqual(session["name"], "Test Student")

    def test_matching_dob_formats(self):
        for entered in ("17/05/2004", "2004-05-17", "17-05-2004", "17-May-2004"):
            with self.subTest(entered=entered):
                self.assertEqual(self.backend.authenticate_student("24MCA0001", entered)["name"], "Test Student")

    def test_incorrect_dob_rejected(self):
        with self.assertRaisesRegex(ValueError, "does not match"):
            self.backend.authenticate_student("24MCA0001", "18/05/2004")

    def test_invalid_dob_rejected(self):
        with self.assertRaisesRegex(ValueError, "Invalid DOB"):
            self.backend.authenticate_student("24MCA0001", "31/02/2004")

    def test_entered_dob_without_master_value_rejected(self):
        self.row["dob"] = ""
        with self.assertRaisesRegex(ValueError, "No DOB is stored"):
            self.backend.authenticate_student("24MCA0001", "17/05/2004")

    def test_missing_or_ineligible_student_rejected_and_eligibility_query_retained(self):
        self.conn.row = None
        with self.assertRaisesRegex(ValueError, "not found or not eligible"):
            self.backend.authenticate_student("24MCA0001", "")
        sql, params = self.conn.queries[-1]
        self.assertIn("enrollment_status='ACTIVE'", sql)
        self.assertIn("guide_selection_eligible=TRUE", sql)
        self.assertNotIn("student_project_access", sql)
        self.assertEqual(params, {"reg": "24MCA0001"})

    def test_invalid_register_number_rejected(self):
        with self.assertRaisesRegex(ValueError, "Invalid Register Number"):
            self.backend.authenticate_student("INVALID", "")

    def test_session_rejected_after_dob_change_or_ineligibility(self):
        session = self.backend.authenticate_student("24MCA0001", "")
        self.row["dob"] = "2004-05-18"
        with self.assertRaises(PermissionError):
            self.backend._authorized_student(self.conn, session["reg_no"], session["credential"])
        self.conn.row = None
        with self.assertRaises(PermissionError):
            self.backend._authorized_student(self.conn, session["reg_no"], session["credential"])

    def test_session_cannot_authorize_different_student(self):
        session = self.backend.authenticate_student("24MCA0001", "")
        self.row["reg_no"] = "24MCA0002"
        with self.assertRaises(PermissionError):
            self.backend._authorized_student(self.conn, "24MCA0002", session["credential"])

    def test_student_form_and_admin_menu_updated(self):
        source = (ROOT / "student_submission_portal.py").read_text()
        self.assertIn("Date of Birth (DOB) — Optional", source)
        self.assertIn("sb.authenticate_student(reg_no,dob)", source)
        self.assertNotIn("Student Access Code", source)
        self.assertNotIn("def _access_codes", source)
        self.assertIn("Guide Assignment Audit", source)
        self.assertIn("Import Previous Submissions", source)

    def test_session_lock_and_old_code_rejection(self):
        session = self.backend.authenticate_student("24MCA0001", "")
        self.backend._authorized_student(self.conn, "24MCA0001", session["credential"], lock=True)
        self.assertIn("FOR UPDATE OF m", self.conn.queries[-1][0])
        with self.assertRaises(PermissionError):
            self.backend._authorized_student(self.conn, "24MCA0001", "a" * 64)


if __name__ == "__main__":
    unittest.main()
