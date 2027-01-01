"""Offline regression checks for the 16-table active SCORE schema.

No Streamlit or live database is needed; schema and mark-routing checks use
the actual source plus a mocked transaction.
"""
import ast
import re
import unittest
from pathlib import Path
from unittest.mock import MagicMock, Mock

ROOT = Path(__file__).resolve().parent
ACTIVE = {
    "app_settings", "audit_log", "guide_change_requests", "guide_criteria",
    "guide_mark_details", "guide_selections", "guide_submissions", "guides",
    "master_students", "panel_criteria", "panel_mark_details",
    "panel_submissions", "panels", "project_submissions", "review_runs", "students",
}
RETIRED = {"guide_marks", "panel_marks", "selection_config", "student_intake_staging"}


def load_functions(source, names, **env):
    tree = ast.parse(source)
    nodes = [node for node in tree.body
             if isinstance(node, ast.FunctionDef) and node.name in names]
    assert len(nodes) == len(names), [node.name for node in nodes]
    exec(compile(ast.Module(body=nodes, type_ignores=[]), "<db.py>", "exec"), env)
    return env


class SchemaCleanupTests(unittest.TestCase):
    def setUp(self):
        self.db_source = (ROOT / "db.py").read_text()

    def test_current_startup_creates_exactly_16_required_tables(self):
        source = "\n".join((ROOT / path).read_text() for path in
                           ("db.py", "guide_selection_backend.py", "submission_backend.py"))
        created = set(re.findall(r"CREATE TABLE IF NOT EXISTS public\.([a-z_]+)", source))
        self.assertEqual(created, ACTIVE)
        self.assertFalse(created & RETIRED)

    def test_no_retired_table_dependency_in_active_db_or_guide_backend(self):
        source = self.db_source + "\n" + (ROOT / "guide_selection_backend.py").read_text()
        for table in RETIRED:
            with self.subTest(table=table):
                self.assertIsNone(re.search(rf"\bpublic\.{table}\b", source))
        migration = (ROOT / "guide_selection_migration.sql").read_text()
        self.assertNotIn("public.selection_config", migration)

    def test_panel_and_guide_mark_routing_preserves_review_and_guard(self):
        upsert = Mock()
        funcs = load_functions(self.db_source, {"upsert_panel_mark", "upsert_guide_mark"},
                               _compat_upsert_mark=upsert)
        record, scores = {"Reg_No": "TEST001"}, {"Presentation": 2}
        for review in ("Review-1", "Review-2", "Final"):
            funcs["upsert_panel_mark"](record, scores, review_name=review, enforce_live_guard=True)
            upsert.assert_called_with(record, scores, False, review, enforce_live_guard=True)
        funcs["upsert_guide_mark"](record, scores, enforce_live_guard=True)
        upsert.assert_called_with(record, scores, True, enforce_live_guard=True)

    def test_review_only_reset_does_not_touch_other_review_or_guide_marks(self):
        engine, conn = MagicMock(), Mock()
        engine.begin.return_value.__enter__.return_value = conn
        funcs = load_functions(self.db_source, {"clear_all_marks_and_locks"},
                               _compat_ensure_schema=Mock(), _compat_run_id=Mock(return_value="RUN"),
                               get_engine=Mock(return_value=engine), _lock_roster=Mock(),
                               _review_sql=lambda name: name, canonical_review_name=lambda name: name,
                               text=lambda query: query)
        funcs["clear_all_marks_and_locks"]("Review-2")
        self.assertEqual(conn.execute.call_count, 2)
        queries = [call.args for call in conn.execute.call_args_list]
        self.assertEqual({re.search(r"DELETE FROM public\.([a-z_]+)", sql).group(1)
                          for sql, _ in queries}, {"panel_mark_details", "panel_submissions"})
        for sql, params in queries:
            self.assertIn("review_name=:v", sql)
            self.assertEqual(params, {"r": "RUN", "v": "Review-2"})
        conn.reset_mock()
        funcs["clear_all_marks_and_locks"]()
        queries = [call.args for call in conn.execute.call_args_list]
        self.assertEqual(len(queries), 4)
        self.assertEqual({re.search(r"DELETE FROM public\.([a-z_]+)", sql).group(1)
                          for sql, _ in queries},
                         {"panel_mark_details", "guide_mark_details", "panel_submissions", "guide_submissions"})

    def test_no_automatic_drop_of_existing_data(self):
        for path in ("db.py", "guide_selection_backend.py", "guide_selection_migration.sql"):
            self.assertNotRegex((ROOT / path).read_text(), r"(?i)\bDROP\s+TABLE\b")


if __name__ == "__main__":
    unittest.main()
