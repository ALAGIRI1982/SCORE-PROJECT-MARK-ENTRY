"""Offline content and integration checks for the administrator operating guide."""
from pathlib import Path
import sys
import types
import unittest
from unittest.mock import MagicMock, patch

from admin_help import TOPICS, manual_text, render_context, render_manual

ROOT = Path(__file__).resolve().parent


class AdminHelpTests(unittest.TestCase):
    def test_manual_includes_all_topics_and_key_cautions(self):
        text = manual_text()
        for label, body in TOPICS.values():
            self.assertIn(label, text)
            self.assertIn(body.strip(), text)
        for required in (
            "prepared snapshot", "decisions on existing pending requests",
            "does not overwrite the original guide fields",
            "does not yet enforce automatic panel conflicts",
            "nonexistent Panel_No", "exact register-number set",
            "CLEAR ALL PORTAL DATA", "not a full database restore",
            "No reset is performed by viewing this help",
        ):
            self.assertIn(required, text)

    def test_manual_renders_every_topic_and_offline_download(self):
        stub = types.ModuleType("streamlit")
        stub.subheader = MagicMock()
        stub.markdown = MagicMock()
        stub.download_button = MagicMock()
        stub.expander = MagicMock()
        with patch.dict(sys.modules, {"streamlit": stub}):
            render_manual()
        self.assertEqual(stub.expander.call_count, len(TOPICS))
        self.assertEqual(stub.markdown.call_count, len(TOPICS) + 1)
        kwargs = stub.download_button.call_args.kwargs
        self.assertEqual(kwargs["file_name"], "SCORE_Admin_User_Manual.txt")
        self.assertEqual(kwargs["data"].decode("utf-8"), manual_text())

    def test_context_uses_shared_content(self):
        stub = types.ModuleType("streamlit")
        stub.expander = MagicMock()
        stub.markdown = MagicMock()
        with patch.dict(sys.modules, {"streamlit": stub}):
            render_context("review2")
        stub.expander.assert_called_once_with(
            "When and How to Use — " + TOPICS["review2"][0], expanded=False)
        stub.markdown.assert_called_once_with(TOPICS["review2"][1].strip())

    def test_context_links_cover_admin_workspaces(self):
        checks = {
            "admin_dashboard.py": ['render_manual()', 'render_context("setup")'],
            "student_submission_portal.py": [
                'render_context("submissions")', 'render_context("guide_changes")',
                'render_context("legacy_import")', 'render_context("guide_audit")',
                'render_context("progress")'],
            "mark_report.py": [
                "render_context('review1' if mode == 'Review-1' else 'review2')",
                "render_context('fat')", '"Settings & Uploads": "mark_settings"',
                '"Live Progress & Export": "live"', '"Pending Entries": "pending"',
                '"Consolidated Summary": "summary"', '"Unlock Entries": "unlock"',
                '"Audit Log": "mark_audit"'],
            "portal_reset.py": ['render_context("reset")'],
        }
        for filename, items in checks.items():
            source = (ROOT / filename).read_text()
            for item in items:
                with self.subTest(filename=filename, item=item):
                    self.assertIn(item, source)


if __name__ == "__main__":
    unittest.main()
