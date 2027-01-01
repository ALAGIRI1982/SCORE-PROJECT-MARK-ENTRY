"""Offline checks for UI grouping, route preservation and master-sheet adapter."""
import ast
from io import BytesIO
from pathlib import Path
import sys
import types
import unittest
from unittest.mock import MagicMock, patch

import pandas as pd
from faculty_scheduler_input import faculty_scheduler_excel, faculty_scheduler_frame
from portal_navigation import ADMIN_TASKS, MARK_TASKS, initial_admin_section, mark_tasks

ROOT = Path(__file__).parent


class SimplifiedPortalTests(unittest.TestCase):
    def test_five_sections_and_all_seven_existing_admin_workspaces(self):
        self.assertEqual(list(ADMIN_TASKS), ["Master Data", "Registration", "Scheduling", "Evaluation", "Reports"])
        self.assertEqual(set().union(*map(set, ADMIN_TASKS.values())), {
            "File Uploads", "Help Menu", "Student Submissions",
            "Review 1 & 2 Scheduler", "Final Review / FAT Scheduler",
            "Mark Evaluation", "Clear All Portal Data",
        })
        self.assertEqual(set(mark_tasks("Evaluation")) | set(mark_tasks("Reports")), set(mark_tasks(None)))
        self.assertFalse(set(mark_tasks("Evaluation")) & set(mark_tasks("Reports")))

    def test_existing_sessions_map_to_correct_section(self):
        self.assertEqual(initial_admin_section("Guide Selection"), "Registration")
        self.assertEqual(initial_admin_section("Review 1 & 2 Scheduler"), "Scheduling")
        self.assertEqual(initial_admin_section("Mark Evaluation", "Pending Entries"), "Reports")
        self.assertEqual(initial_admin_section("Mark Evaluation", "Unlock Entries"), "Evaluation")
        self.assertEqual(initial_admin_section(None), "Master Data")

    def test_four_visible_labels_and_routes(self):
        tree = ast.parse((ROOT / "app.py").read_text())
        nodes = [
            n for n in tree.body if isinstance(n, ast.Assign) and
            isinstance(n.targets[0], ast.Name) and
            n.targets[0].id in {"NAV_OPTIONS", "NAV_LABELS", "NAV_DISPLAY_ORDER"}
        ]
        env = {}
        exec(compile(ast.Module(body=nodes, type_ignores=[]), "<nav>", "exec"), env)
        labels = [env["NAV_LABELS"][key].split("  ", 1)[1] for key in env["NAV_DISPLAY_ORDER"]]
        self.assertEqual(labels, ["Student Portal", "Guide Evaluation", "Panel Evaluation", "Admin Dashboard"])
        self.assertEqual(set(env["NAV_DISPLAY_ORDER"]), set(env["NAV_OPTIONS"]))

    def faculty(self):
        return pd.DataFrame([
            {"guide_name":"Faculty One", "guide_erp":"00123", "designation":"Professor",
             "mobile_no":"0987654321", "guide_email":"one@example.org", "rank":2},
            {"guide_name":"Faculty Two", "guide_erp":"04567", "designation":"Associate Professor",
             "mobile_no":"0123456789", "guide_email":"two@example.org", "rank":4},
        ])

    def test_master_excel_preserves_ids_rank_and_headers(self):
        master = self.faculty()
        snapshot = master.copy(deep=True)
        excel = faculty_scheduler_excel(master)
        frame = pd.read_excel(BytesIO(excel), dtype={"ERP ID":str, "Mobile No":str})
        self.assertEqual(list(frame), ["Name", "ERP ID", "Designation", "Mobile No", "Email-ID", "Rank"])
        self.assertEqual(frame["ERP ID"].tolist(), ["00123", "04567"])
        self.assertEqual(frame["Mobile No"].tolist(), ["0987654321", "0123456789"])
        self.assertEqual(frame["Rank"].tolist(), [2, 4])
        pd.testing.assert_frame_equal(master, snapshot)

    def test_empty_and_missing_master_data_fail_safely(self):
        with self.assertRaisesRegex(ValueError, "No active faculty"):
            faculty_scheduler_frame(pd.DataFrame())
        with self.assertRaisesRegex(ValueError, "missing fields"):
            faculty_scheduler_frame(self.faculty().drop(columns=["rank"]))

    def test_admin_routes_with_mocked_streamlit(self):
        class State(dict):
            def __setattr__(self, key, value):
                self[key] = value
        import importlib.util
        for group, task in [
            ("Master Data", "File Uploads"), ("Master Data", "Help Menu"),
            ("Master Data", "Clear All Portal Data"),
            ("Registration", "Student Submissions"), ("Scheduling", "Review 1 & 2 Scheduler"),
            ("Scheduling", "Final Review / FAT Scheduler"),
            ("Evaluation", "Mark Evaluation"), ("Reports", "Mark Evaluation"),
        ]:
            with self.subTest(group=group, task=task):
                st = types.ModuleType("streamlit")
                st.session_state = State(admin_section_v2=group)
                st.session_state[f"admin_task_{group.lower().replace(' ', '_')}_v2"] = task
                st.columns = MagicMock(return_value=(MagicMock(), MagicMock()))
                st.columns.return_value[1].button.return_value = False
                auth = types.ModuleType("admin_auth")
                auth.is_authenticated = MagicMock(return_value=True)
                auth.actor = MagicMock(return_value="admin")
                reset = types.ModuleType("portal_reset")
                reset.render = MagicMock()
                with patch.dict(sys.modules, {"streamlit": st, "admin_auth":auth, "portal_reset":reset}), patch("runpy.run_path") as run:
                    spec = importlib.util.spec_from_file_location("_test_dashboard_v2", ROOT / "admin_dashboard.py")
                    module = importlib.util.module_from_spec(spec)
                    spec.loader.exec_module(module)
                    module.navigation_cards = MagicMock(side_effect=lambda label, options, **kwargs: st.session_state[kwargs["key"]])
                    module.render_master_uploads = MagicMock()
                    module.render_help = MagicMock()
                    module.render()
                    self.assertEqual(st.session_state["unified_admin_workspace"], task)
                    self.assertEqual(st.session_state["unified_mark_section_group"], group)
                    if task == "File Uploads":
                        module.render_master_uploads.assert_called_once()
                    elif task == "Help Menu":
                        module.render_help.assert_called_once()
                    elif task == "Clear All Portal Data":
                        reset.render.assert_called_once()
                    elif task == "Student Submissions":
                        self.assertEqual(st.session_state["vit_active_section"], "Admin Submissions")
                        self.assertTrue(run.call_args.args[0].endswith("student_submission_portal.py"))
                    else:
                        self.assertEqual(st.session_state["unified_mark_workspace"], task)
                        self.assertTrue(run.call_args.args[0].endswith("mark_report.py"))

if __name__ == "__main__":
    unittest.main()
