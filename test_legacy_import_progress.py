"""Offline regression tests for observable, atomic legacy import."""
import ast
from contextlib import contextmanager
from hashlib import sha256
from pathlib import Path
import time
import types
import unittest
from unittest.mock import MagicMock, Mock
from urllib.parse import urlsplit

import pandas as pd
from file_contracts import SUBMISSION_COLUMNS

ROOT=Path(__file__).parent


def load_function(filename,name,env):
    tree=ast.parse((ROOT/filename).read_text())
    fn=next(n for n in tree.body if isinstance(n,ast.FunctionDef) and n.name==name)
    exec(compile(ast.Module(body=[fn],type_ignores=[]),filename,"exec"),env)
    return env[name]


class ImportBackendProgressTests(unittest.TestCase):
    def setUp(self):
        self.events=[]
        self.calls=[]
        self.committed=False
        self.rolled_back=False
        self.rows=pd.DataFrame([
            dict(zip((*SUBMISSION_COLUMNS,"Abstract_Link"),
                     ["BCA","24BCA0001","A","Title","AI","Guide","In-House","123",""])),
            dict(zip((*SUBMISSION_COLUMNS,"Abstract_Link"),
                     ["BCA","24BCA0002","B","Title","AI","Guide","In-House","123",""])),
        ])
        self.conn=MagicMock()
        self.conn.execute.side_effect=self.execute
        engine=Mock()
        engine.begin.side_effect=self.transaction
        db=Mock()
        db.get_engine.return_value=engine
        db.existing_guide_erp_keys.return_value=["123"]
        self.db=db
        self.missing=False
        self.open=False
        self.fn=load_function("submission_backend.py","import_legacy_submissions",{
            "read_master_file":lambda *_:self.rows,
            "select_columns":lambda frame,*_,**__:frame,
            "validate_rows":lambda frame,*_:frame,
            "SUBMISSION_COLUMNS":SUBMISSION_COLUMNS,
            "db":db,"ensure_schema":Mock(),"text":lambda sql:sql,"PORTAL_KEY":"IMPORT",
            "resolve_erp_key":lambda *args:"123",
            "known_programme":lambda reg:"BCA","urlsplit":urlsplit,"_audit":Mock(),
        })

    @contextmanager
    def transaction(self):
        try:
            yield self.conn
        except BaseException:
            self.rolled_back=True
            raise
        else:
            self.committed=True

    def execute(self,sql,params):
        self.calls.append((sql,params))
        value=None
        if "SELECT value" in sql:
            value=("true" if self.open else "false",)
        elif "SELECT 1 FROM public.project_submissions" in sql:
            value=(1,) if params["reg"]=="24BCA0002" and not self.missing else None
        elif "SELECT student_name" in sql:
            value=None if self.missing and params["reg"]=="24BCA0002" else ("Student",)
        elif "SELECT guide_name" in sql:
            value=("Guide",)
        result=Mock()
        result.first.return_value=value
        return result

    def progress(self,*event):
        self.assertFalse(self.committed)
        self.events.append(event)

    def test_counts_progress_until_commit(self):
        result=self.fn(b"x","sample.xlsx","admin",progress=self.progress)
        self.assertEqual(result,(1,1))
        self.assertTrue(self.committed)
        self.assertEqual(self.events,[
            ("reading",0,0,0,0),("checking",0,2,0,0),("processing",0,2,0,0),
            ("processing",1,2,1,0),("processing",2,2,1,1),("committing",2,2,1,1)])
        self.db._lock_roster.assert_called_once_with(self.conn,exclusive=True)
        self.assertEqual(sum("INSERT INTO public.project_submissions" in s for s,_ in self.calls),1)

    def test_legacy_call_without_progress_compatible(self):
        self.assertEqual(self.fn(b"x","sample.xlsx","admin"),(1,1))

    def test_later_invalid_row_rolls_back_and_never_reports_commit(self):
        self.missing=True
        with self.assertRaisesRegex(ValueError,"No changes saved"):
            self.fn(b"x","sample.xlsx","admin",progress=self.progress)
        self.assertTrue(self.rolled_back)
        self.assertFalse(self.committed)
        self.assertNotIn("committing",[e[0] for e in self.events])
        self.assertIn(("processing",1,2,1,0),self.events)

    def test_open_registration_blocks_import(self):
        self.open=True
        with self.assertRaisesRegex(ValueError,"Close new submissions"):
            self.fn(b"x","sample.xlsx","admin",progress=self.progress)
        self.assertTrue(self.rolled_back)
        self.assertFalse(any("INSERT INTO" in s for s,_ in self.calls))


class ImportUIProgressTests(unittest.TestCase):
    def setUp(self):
        self.st=MagicMock()
        self.st.session_state={}
        self.upload=types.SimpleNamespace(name="sample.xlsx",getvalue=lambda:b"excel")
        self.st.file_uploader.return_value=self.upload
        self.st.button.return_value=True
        self.status,self.bar,self.details=(MagicMock(),MagicMock(),MagicMock())
        self.st.empty.side_effect=lambda:next(self.slot_iter)
        self.sb=Mock()
        self.sb.read_portal_open.return_value=False
        self.pc=Mock()
        @contextmanager
        def measure(_):
            yield
        self.fn=load_function("student_submission_portal.py","_legacy_import",{
            "st":self.st,"render_context":Mock(),"sha256":sha256,"time":time,
            "admin_auth":Mock(),"sb":self.sb,"pc":self.pc,
            "get_submissions_df":Mock(),"measure":measure,
        })

    def render(self):
        self.slot_iter=iter((self.status,self.bar,self.details))
        self.fn()

    def test_ready_and_success_persist(self):
        self.st.button.return_value=False
        self.render()
        self.assertIn("READY",self.status.info.call_args.args[0])
        self.st.button.return_value=True
        def simulate(*args,progress):
            self.assertIn("STARTED",self.status.info.call_args.args[0])
            progress("checking",0,2,0,0)
            progress("processing",1,2,1,0)
            progress("committing",2,2,1,1)
            self.assertNotEqual(self.bar.progress.call_args.args[0],100)
            return 1,1
        self.sb.import_legacy_submissions.side_effect=simulate
        self.render()
        self.assertIn("COMPLETED",self.status.success.call_args.args[0])
        self.assertEqual(self.bar.progress.call_args.args[0],100)
        self.st.button.return_value=False
        self.render()
        self.assertIn("Imported 1",self.status.success.call_args.args[0])
        self.sb.import_legacy_submissions.assert_called_once()

    def test_failure_never_displays_success(self):
        self.sb.import_legacy_submissions.side_effect=ValueError("Missing student master")
        self.render()
        self.assertIn("STOPPED",self.status.error.call_args.args[0])
        self.assertIn("Missing student master",self.status.error.call_args.args[0])
        self.status.success.assert_not_called()
        self.assertEqual(self.st.session_state["adm_legacy_import_report"]["state"],"failed")

    def test_interrupted_state_is_not_success(self):
        self.st.button.return_value=False
        self.st.session_state["adm_legacy_import_report"]={
            "file":("sample.xlsx",sha256(b"excel").hexdigest()),"state":"running",
            "percent":50,"processed":5,"total":10,
        }
        self.render()
        self.assertIn("did not report completion",self.status.error.call_args.args[0])
        self.status.success.assert_not_called()
        self.sb.import_legacy_submissions.assert_not_called()

if __name__=="__main__":
    unittest.main()
