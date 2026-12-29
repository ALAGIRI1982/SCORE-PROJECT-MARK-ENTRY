"""Offline tests for project title preview and the authoritative save path."""
import importlib.util
from pathlib import Path
import sys
import types
import unittest
from unittest.mock import MagicMock, patch

from project_title_format import standardize_project_title as fmt

ROOT = Path(__file__).resolve().parent


class TitleFormatTests(unittest.TestCase):
    CASES = (
        ("face recognition using deep learning", "Face Recognition Using Deep Learning"),
        ("SMART ATTENDANCE SYSTEM", "Smart Attendance System"),
        ("iot-based smart farming", "IoT-Based Smart Farming"),
        ("ai based chat bot", "AI Based Chat Bot"),
        ("detection of cyber attacks using cnn", "Detection of Cyber Attacks Using CNN"),
        ("machine    learning\napplication", "Machine Learning Application"),
        ("the role of ai in the classroom", "The Role of AI in the Classroom"),
        ("iot based analysis: a study using nlp", "IoT Based Analysis: A Study Using NLP"),
        ("detection with yOloV8, r-cnn and lstm", "Detection with YOLOv8, R-CNN and LSTM"),
        ("comparison of pytorch, tensorflow and opencv", "Comparison of PyTorch, TensorFlow and OpenCV"),
        ("IMPLEMENTATION OF C++ AND .NET WITH NODE.JS", "Implementation of C++ and .NET with Node.js"),
        ("DETECTION WITH YOLOV15 AND RESNET50", "Detection with YOLOv15 and ResNet50"),
        ("ANALYSIS OF AI/ML FOR 5g AND 3d IMAGING", "Analysis of AI/ML for 5G and 3D Imaging"),
        ("Vision Transformer ViT at VIT", "Vision Transformer ViT at VIT"),
        ("analysis of student’s behavior", "Analysis of Student’s Behavior"),
        ("முகம் அடையாளம் காணுதல்", "முகம் அடையாளம் காணுதல்"),
        ("   ", ""),
        ("A Study of CustomModelX and my_data", "A Study of CustomModelX and my_data"),
    )

    def test_title_cases(self):
        for value, expected in self.CASES:
            with self.subTest(value=value):
                self.assertEqual(fmt(value), expected)

    def test_idempotence(self):
        for value, expected in self.CASES:
            with self.subTest(value=value):
                self.assertEqual(fmt(fmt(value)), expected)

    def test_no_hyphenation_or_word_rewriting(self):
        self.assertEqual(fmt("an ai based system"), "An AI Based System")
        self.assertEqual(fmt("an AI-based system"), "An AI-Based System")
        self.assertEqual(fmt("smart chat bot"), "Smart Chat Bot")
        self.assertEqual(fmt("face recognition (ai/cnn)"), "Face Recognition (AI/CNN)")

    def test_preview_and_submit_share_format_and_require_review(self):
        source = (ROOT / "student_submission_portal.py").read_text()
        self.assertIn('st.form_submit_button("Preview Title & Domain")', source)
        self.assertIn("standardized_title=standardize_project_title(title)", source)
        self.assertIn("reviewed_details==standardized_details", source)
        self.assertIn("elif not details_reviewed:", source)
        self.assertIn("sb.submit_project(reg,credential,guide.guide_erp,project_type,standardized_title,standardized_domain,pdf.getvalue())", source)
        self.assertIn("submission_title_domain_preview_", source)
        self.assertIn('key.startswith(("student_abstract_","submission_","student_identity_"))', source)

    def test_direct_backend_saves_an_identical_standardized_title(self):
        fake_db = types.ModuleType("db")
        fake_db.norm_reg_no = lambda value: str(value).strip().upper()
        fake_db._lock_roster = MagicMock()
        fake_db.resolve_guide_erp = lambda conn, value: str(value)
        fake_db.get_engine = MagicMock()
        fake_gs = types.ModuleType("guide_selection_backend")
        fake_sa = types.ModuleType("sqlalchemy")
        fake_sa.text = lambda sql: sql
        spec = importlib.util.spec_from_file_location("_title_submission_backend", ROOT / "submission_backend.py")
        backend = importlib.util.module_from_spec(spec)
        with patch.dict(sys.modules, {"db": fake_db, "guide_selection_backend": fake_gs, "sqlalchemy": fake_sa}):
            spec.loader.exec_module(backend)
        backend.ensure_schema = MagicMock()
        backend._authorized_student = MagicMock(return_value={"student_name": "Test Student"})
        backend._audit = MagicMock()
        con = fake_db.get_engine.return_value.begin.return_value.__enter__.return_value
        writes = []

        def query(sql, params):
            result = MagicMock()
            result.first.return_value = (("true",) if "SELECT value FROM public.app_settings" in sql else
                                         ("Guide Name",) if "SELECT guide_name FROM public.guides" in sql else None)
            if "INSERT INTO public.project_submissions" in sql:
                writes.append(params)
            return result

        con.execute.side_effect = query
        backend.submit_project("24MCA0001", "token", "10163", "In-House",
                               " FACE RECOGNITION USING AI AND CNN ", "ml with depp laerning", b"%PDF-test")
        self.assertEqual(len(writes), 1)
        self.assertEqual(writes[0]["title"], fmt(" FACE RECOGNITION USING AI AND CNN "))
        self.assertEqual(writes[0]["domain"], "Machine Learning with Deep Learning")


if __name__ == "__main__":
    unittest.main()
