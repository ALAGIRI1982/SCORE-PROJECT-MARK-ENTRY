"""Offline coverage for strict sequential review control and rubric protection."""
import ast
import unittest
from pathlib import Path
from unittest.mock import MagicMock, Mock

ROOT = Path(__file__).resolve().parent
REVIEWS = ("Review-1", "Review-2", "Final")


def extracted(names, **env):
    tree = ast.parse((ROOT / "db.py").read_text())
    defs = [node for node in tree.body if isinstance(node, ast.FunctionDef) and node.name in names]
    assert len(defs) == len(names)
    exec(compile(ast.Module(body=defs, type_ignores=[]), "db.py", "exec"), env)
    return env


class ReviewControlTests(unittest.TestCase):
    def test_completion_requires_valid_marks_and_final_submit(self):
        f = extracted({"_panel_progress_from_rows", "_canonical_project_type"}, re=__import__("re"))["_panel_progress_from_rows"]
        criteria = [{"project_type":"In-House","max_marks":10}]
        present = {"panel_id":"1","panel_no":"P01","known_panel":True,"submitted":True,
                   "project_type":"In-House","status":"PRESENT","total_marks":"8","remarks":"OK"}
        absent = dict(present, status="AB", total_marks="AB", remarks="Absent")
        self.assertTrue(f([present, absent], criteria)["is_complete"])
        progress = f([present, dict(absent, panel_id="2", panel_no="P02", submitted=False)], criteria)
        self.assertEqual(progress["valid_students"], 2)
        self.assertEqual(progress["completed_panels"], 1)
        self.assertFalse(progress["is_complete"])
        self.assertEqual(progress["pending_panels"][0]["Panel"], "P02")
        for invalid in [dict(present, total_marks="11"), dict(present, remarks=""),
                        dict(absent, total_marks="0"), dict(present, project_type="Off-Campus Internship"),
                        dict(present, panel_id="0"), dict(present, known_panel=False)]:
            self.assertFalse(f([invalid], criteria)["is_complete"])
        self.assertFalse(f([], criteria)["is_complete"])
        self.assertFalse(f([present], [])["is_complete"])

    def test_require_prior_reviews_validates_all_and_historical_mode(self):
        progress = Mock(side_effect=[{"is_complete":True},
                    {"is_complete":False,"completed_panels":80,"total_panels":84,"unassigned_students":0}])
        f = extracted({"_require_prior_reviews_complete"}, REVIEW_NAMES=REVIEWS,
                      canonical_review_name=lambda value:value,
                      _panel_review_progress=progress)["_require_prior_reviews_complete"]
        with self.assertRaisesRegex(ValueError, "Review-2 is incomplete"):
            f("CONN", "RUN", "Final", strict_review="Review-2")
        self.assertEqual(progress.call_args_list[0].kwargs, {"historical":True})
        self.assertEqual(progress.call_args_list[1].kwargs, {"historical":False})

    def test_switch_blocks_skip_run_change_and_incomplete_review(self):
        engine, conn = MagicMock(), Mock()
        engine.begin.return_value.__enter__.return_value = conn
        resolve, require, audit = Mock(), Mock(), Mock()
        f = extracted({"set_active_review"}, REVIEW_NAMES=REVIEWS,
                      canonical_review_name=lambda value:value, _compat_ensure_schema=Mock(),
                      get_engine=Mock(return_value=engine), _lock_roster=Mock(),
                      _resolve_compat_context=resolve, _require_prior_reviews_complete=require,
                      text=lambda sql:sql, _audit_in_transaction=audit)["set_active_review"]
        resolve.return_value = ("Review-1","RUN","Review-1",True)
        with self.assertRaisesRegex(ValueError, "in order"):
            f("Final")
        conn.execute.assert_not_called()
        resolve.side_effect = [("Review-1","RUN","Review-1",True),
                               ("Review-2","OTHER","Review-1",True)]
        with self.assertRaisesRegex(ValueError, "different run"):
            f("Review-2")
        conn.execute.assert_not_called()
        resolve.side_effect = [("Review-1","RUN","Review-1",True),
                               ("Review-2","RUN","Review-1",True)]
        require.side_effect = ValueError("Review-1 incomplete")
        with self.assertRaisesRegex(ValueError, "incomplete"):
            f("Review-2")
        conn.execute.assert_not_called()
        audit.assert_not_called()
        require.side_effect = None
        resolve.side_effect = [("Review-1","RUN","Review-1",True),
                               ("Review-2","RUN","Review-1",True)]
        f("Review-2", actor="admin")
        conn.execute.assert_called_once()
        require.assert_called_with(conn,"RUN","Review-2",strict_review="Review-1")
        audit.assert_called_once()
        # A backward selection is allowed for existing controlled corrections.
        conn.reset_mock()
        require.reset_mock()
        resolve.side_effect = [("Review-2","RUN","Review-2",True),
                               ("Review-1","RUN","Review-2",True)]
        f("Review-1")
        conn.execute.assert_called_once()
        require.assert_not_called()

    def test_locked_rubrics_block_before_delete_and_guide_remains_independent(self):
        import pandas as pd
        guard, locked, conn = Mock(), Mock(return_value=True), Mock()
        f = extracted({"replace_table_df"}, pd=pd,
                      canonical_review_name=lambda value:value,
                      _require_prior_reviews_complete=guard,
                      _panel_rubrics_locked=locked, text=lambda sql:sql,
                      _review_sql=lambda name:name)["replace_table_df"]
        criteria = pd.DataFrame([{"Criterion_ID":"C1","Criterion_Name":"Report",
                                  "Project_Type":"In-House","Max_Marks":10}])
        with self.assertRaisesRegex(ValueError, "rubrics are locked"):
            f("panel_criteria", criteria, "Review-1", _conn=conn, _run_id="RUN")
        conn.execute.assert_not_called()
        guard.assert_called_once_with(conn,"RUN","Review-1")
        locked.return_value=False
        guard.side_effect=ValueError("Previous review incomplete")
        with self.assertRaisesRegex(ValueError, "Previous review"):
            f("panel_criteria", criteria, "Review-2", _conn=conn, _run_id="RUN")
        conn.execute.assert_not_called()
        f("guide_criteria", criteria, "Review-2", _conn=conn, _run_id="RUN")
        self.assertEqual(conn.execute.call_count,2)

    def test_historical_progress_uses_recorded_panel_after_fat_reallocation(self):
        from types import SimpleNamespace
        conn = Mock()
        conn.execute.return_value.mappings.return_value.all.return_value=[]
        f = extracted({"_panel_review_progress"},
                      canonical_review_name=lambda value:value,
                      _panel_sql=lambda name:name, _review_sql=lambda name:name,
                      _panel_progress_from_rows=Mock(return_value={}), text=lambda sql:sql)["_panel_review_progress"]
        f(conn,"RUN","Review-1",historical=True)
        sql,params = conn.execute.call_args_list[0].args
        self.assertIn("m.panel_no ELSE r.panel_id",sql)
        self.assertIn("r.recorded_panel OR k.panel_id IS NOT NULL",sql)
        self.assertTrue(params["historical"])


if __name__ == "__main__":
    unittest.main()
