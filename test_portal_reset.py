import base64
import io
import json
import unittest
import zipfile
from pathlib import Path
from unittest.mock import MagicMock, patch

import portal_reset as reset


class PortalResetTests(unittest.TestCase):
    def setUp(self):
        self.engine = MagicMock()
        self.conn = self.engine.begin.return_value.__enter__.return_value
        self.tables = ("app_settings", "guides", "master_students")

    def test_requires_every_confirmation_and_expires(self):
        b = {"actor": "admin", "prepared_at": 100}
        good = (b, "admin", True, True, reset.CONFIRMATION)
        self.assertTrue(reset._eligible(*good, now=105))
        for i, bad_value in enumerate((None, "other", False, False, "clear all portal data")):
            bad = list(good)
            bad[i] = bad_value
            self.assertFalse(reset._eligible(*bad, now=105))
        self.assertFalse(reset._eligible(*good, now=100+reset.BACKUP_TTL+1))

    def test_stale_backup_never_truncates(self):
        with patch.object(reset, "_lock", return_value=self.tables), \
             patch.object(reset, "_snapshot", return_value=("new", {"guides": 3})), \
             patch.object(reset, "_query") as query:
            with self.assertRaisesRegex(reset.ResetError, "changed"):
                reset._clear(self.engine, "old")
            query.assert_not_called()

    def test_reset_truncates_only_allowlisted_tables_and_seeds_switches(self):
        with patch.object(reset, "_lock", return_value=self.tables) as lock, \
             patch.object(reset, "_snapshot", return_value=("same", {"guides": 3})), \
             patch.object(reset, "_query") as query:
            query.return_value.scalar_one.return_value = 0
            self.assertEqual(reset._clear(self.engine, "same"), {"guides": 3})
            lock.assert_called_once_with(self.conn, exclusive=True)
            sql = query.call_args_list[0].args[1]
            self.assertEqual(sql, 'TRUNCATE TABLE ONLY "public"."app_settings", ONLY "public"."guides", ONLY "public"."master_students" RESTART IDENTITY RESTRICT')
            self.assertNotIn("CASCADE", sql)
            self.assertEqual([c.args[2]["key"] for c in query.call_args_list[-3:]], list(reset.CLOSED_SETTINGS))

    def test_verification_failure_aborts_transaction(self):
        with patch.object(reset, "_lock", return_value=self.tables), \
             patch.object(reset, "_snapshot", return_value=("same", {})), \
             patch.object(reset, "_query") as query:
            query.return_value.scalar_one.return_value = 1
            with self.assertRaisesRegex(reset.ResetError, "verification"):
                reset._clear(self.engine, "same")
            self.assertIs(self.engine.begin.return_value.__exit__.call_args.args[0], reset.ResetError)
            self.assertEqual(query.call_count, 2)

    def test_backup_zip_manifest_and_restore(self):
        def snapshot(conn, tables, stream):
            stream.write(b"BEGIN;\nCOMMIT;\n")
            return "digest", {"guides": 2}
        with patch.object(reset, "_lock", return_value=self.tables) as lock, \
             patch.object(reset, "_snapshot", side_effect=snapshot):
            backup = reset._make_backup(self.engine)
        lock.assert_called_once_with(self.conn, exclusive=False)
        self.assertEqual(backup["digest"], "digest")
        with zipfile.ZipFile(io.BytesIO(backup["data"])) as z:
            self.assertIsNone(z.testzip())
            self.assertEqual(json.loads(z.read("manifest.json"))["tables"], {"guides": 2})
            self.assertIn(b"COMMIT", z.read("restore.sql"))
            self.assertIn(b"CONFIDENTIAL", z.read("README.txt"))

    def test_row_encoding_and_identity_generated_columns(self):
        raw = json.dumps({"id": 5, "pdf": "\\x25504446", "note": "O'Reilly $tag$ 😃"}).encode()
        sql = reset._insert_sql("project_submissions", [
            ("id", "", "a", "bigint"), ("pdf", "", "", "bytea"),
            ("note", "", "", "text"), ("generated", "s", "", "text")], raw)
        self.assertIn("OVERRIDING SYSTEM VALUE", sql)
        self.assertIn(base64.b64encode(raw).decode(), sql)
        self.assertNotIn("O'Reilly", sql)
        self.assertNotIn('"generated"', sql)
        self.assertIn("jsonb_populate_record", sql)

    def test_snapshot_fingerprint_changes_when_row_changes_and_records_pdf(self):
        columns = {"guides": [("guide_erp", "", "", "text")],
                   "master_students": [("reg_no", "", "", "text")],
                   "app_settings": [("key", "", "", "text"), ("value", "", "", "text")]}
        mock_rows = MagicMock()
        mock_rows.__iter__.return_value = iter([('{"guide_erp":"ERP10163"}',)])
        def run(erp):
            def query(conn, sql, params=None, **kwargs):
                result = MagicMock()
                result.one.return_value = ("postgres", 4)
                result.__iter__.return_value = iter([(json.dumps({"guide_erp": erp}),)] if '"guides"' in sql else [])
                return result
            with patch.object(reset, "_metadata", return_value=(columns, {}, list(self.tables))), \
                 patch.object(reset, "_query", side_effect=query):
                out = io.BytesIO()
                digest, counts = reset._snapshot(self.conn, self.tables, out)
                return digest, counts, out.getvalue()
        first, counts, script = run("ERP10163")
        self.assertEqual(counts["guides"], 1)
        self.assertEqual(first, run("ERP10163")[0])
        self.assertNotEqual(first, run("10163")[0])
        self.assertIn(b"INSERT INTO", script)
        self.assertIn(b"Target table guides is not empty", script)

    def test_allowlist_excludes_auth_storage(self):
        self.assertIn("project_submissions", reset.PORTAL_TABLES)
        self.assertIn("panel_marks", reset.PORTAL_TABLES)
        self.assertNotIn("users", reset.PORTAL_TABLES)
        self.assertNotIn("objects", reset.PORTAL_TABLES)

    def test_inventory_rejects_wrong_schema_and_partition(self):
        with patch.object(reset, "_query") as query:
            query.return_value.all.return_value = [("guides", "r", False, False)]
            with self.assertRaises(reset.ResetError):
                reset._inventory(self.conn)
            query.return_value.all.return_value = [
                ("guides", "r", True, False), ("master_students", "r", False, False),
                ("app_settings", "r", False, False)]
            with self.assertRaises(reset.ResetError):
                reset._inventory(self.conn)

    def test_admin_route_and_previous_reset_preserved(self):
        base = Path(__file__).parent
        admin = (base / "admin_dashboard.py").read_text()
        self.assertIn('elif workspace == "Clear All Portal Data":', admin)
        self.assertIn('if not admin_auth.is_authenticated():', admin)
        self.assertIn("Clear Marks & Locks", (base / "mark_report.py").read_text())
        self.assertIn("admin_auth.require_admin()", (base / "portal_reset.py").read_text())


if __name__ == "__main__":
    unittest.main()
