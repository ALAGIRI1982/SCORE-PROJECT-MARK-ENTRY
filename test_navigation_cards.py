"""Offline regression checks for the shared visual navigation."""
import ast
from contextlib import nullcontext
from pathlib import Path
import sys
import types
import unittest
from unittest.mock import Mock, patch

from portal_navigation import navigation_cards

ROOT = Path(__file__).parent


class NavigationCardsTests(unittest.TestCase):
    def mock_streamlit(self, keyed=True):
        st = types.ModuleType("streamlit")
        st.session_state = {}
        st.markdown = Mock()
        st.caption = Mock()
        st.button = Mock()
        st.columns = lambda count, **kwargs: [nullcontext() for _ in range(count)]
        if keyed:
            st.container = lambda key=None: nullcontext()
        else:
            st.container = lambda: nullcontext()
        return st

    def test_default_click_switch_and_rerender_preserve_internal_ids(self):
        st = self.mock_streamlit()
        with patch.dict(sys.modules, {"streamlit": st}):
            def render():
                return navigation_cards("Role", ["student", "admin"], key="role",
                                        format_func=str.title, label_visibility="collapsed")
            self.assertEqual(render(), "student")
            calls = st.button.call_args_list
            self.assertEqual([c.kwargs["type"] for c in calls], ["primary", "secondary"])
            self.assertEqual([c.args[0] for c in calls], ["Student", "Admin"])
            self.assertNotEqual(calls[0].kwargs["key"], calls[1].kwargs["key"])
            calls[1].kwargs["on_click"](*calls[1].kwargs["args"])
            st.button.reset_mock()
            self.assertEqual(render(), "admin")
            self.assertEqual([c.kwargs["type"] for c in st.button.call_args_list],
                             ["secondary", "primary"])
            self.assertEqual(st.button.call_args_list[1].kwargs["key"], calls[1].kwargs["key"])
            st.caption.assert_not_called()

    def test_invalid_state_and_old_version_fallback(self):
        st = self.mock_streamlit(keyed=False)
        st.session_state.update({"workspace": "obsolete", "review": "Review 2"})
        with patch.dict(sys.modules, {"streamlit": st}):
            value = navigation_cards("Workspace", ["Mark Entry", "Comments"],
                                     key="workspace", compact=True)
        self.assertEqual(value, "Mark Entry")
        self.assertEqual(st.session_state["review"], "Review 2")
        st.caption.assert_called_once_with("Workspace")
        self.assertEqual(st.button.call_count, 2)
        css = st.markdown.call_args.args[0]
        self.assertIn("min-height: 44px", css)
        self.assertIn(".st-key-score_nav_", css)
        self.assertEqual(css.count("{"), css.count("}"))
        self.assertIn("grid-template-columns", css)

    def test_all_navigation_menus_use_cards_and_form_choices_stay_radio(self):
        expected_cards = {
            "app.py": 1, "admin_dashboard.py": 2,
            "student_submission_portal.py": 2, "mark_report.py": 7,
        }
        for file, count in expected_cards.items():
            tree = ast.parse((ROOT / file).read_text())
            cards = [node for node in ast.walk(tree) if isinstance(node, ast.Call)
                     and isinstance(node.func, ast.Name)
                     and node.func.id == "navigation_cards"]
            self.assertEqual(len(cards), count, file)
            actual = [ast.literal_eval(n.args[0]) for n in ast.walk(tree)
                      if isinstance(n, ast.Call) and isinstance(n.func, ast.Attribute)
                      and isinstance(n.func.value, ast.Name) and n.func.value.id == "st"
                      and n.func.attr == "radio"]
            remaining = {"mark_report.py": ["Faculty source", "What do you want to clear?"],
                         "student_submission_portal.py": ["Project Type"]}
            self.assertCountEqual(actual, remaining.get(file, []), file)

if __name__ == "__main__":
    unittest.main()
