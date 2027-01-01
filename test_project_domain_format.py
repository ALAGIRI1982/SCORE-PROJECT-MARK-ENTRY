"""Offline regression tests for free-text domain autocorrection and preview."""
from pathlib import Path
import unittest

from project_domain_format import standardize_project_domain as fmt, _DOMAIN_ALIASES

ROOT = Path(__file__).resolve().parent


class DomainFormatTests(unittest.TestCase):
    CASES = (
        ("ml", "Machine Learning"),
        ("machine laerning", "Machine Learning"),
        ("ml with depp laerning", "Machine Learning with Deep Learning"),
        ("AI AND ML", "Artificial Intelligence and Machine Learning"),
        ("cyber securty", "Cyber Security"),
        ("iot", "Internet of Things (IoT)"),
        ("computer vison", "Computer Vision"),
        ("data scince", "Data Science"),
        ("nlp", "Natural Language Processing"),
        ("web developement", "Web Development"),
        ("AI/ML/DL", "Artificial Intelligence/Machine Learning/Deep Learning"),
        ("AI, ML, dl, nlp, iot", "Artificial Intelligence, Machine Learning, Deep Learning, Natural Language Processing, Internet of Things (IoT)"),
        ("Generative AI and IoT", "Generative AI and Internet of Things (IoT)"),
        ("IIoT and Internet of Things (IoT)", "Industrial Internet of Things (IIoT) and Internet of Things (IoT)"),
        ("machine learning (ML) and NLP", "Machine Learning and Natural Language Processing"),
        ("Unfamiliar ResearchX and Visual Computing", "Unfamiliar ResearchX and Visual Computing"),
        ("quantum information theory and bio-inspired computing", "Quantum Information Theory and Bio-Inspired Computing"),
        ("Database managment system", "Database Management Systems"),
        ("LLMs and XAI", "Large Language Models and Explainable AI"),
        ("mixed reality", "Mixed Reality (MR)"),
        ("robotic process automation", "Robotic Process Automation"),
        ("ML,     DL\n and  CV", "Machine Learning, Deep Learning and CV"),
        ("  ", ""),
    )

    def test_examples_and_multiple_domains(self):
        for source, expected in self.CASES:
            with self.subTest(source=source):
                self.assertEqual(fmt(source), expected)

    def test_examples_are_idempotent(self):
        for source, expected in self.CASES:
            with self.subTest(source=source):
                self.assertEqual(fmt(fmt(source)), expected)

    def test_all_aliases_map_to_their_canonical_name(self):
        for canonical, variants in _DOMAIN_ALIASES.items():
            for alias in (canonical, *variants):
                with self.subTest(alias=alias):
                    self.assertEqual(fmt(alias), canonical)
                    self.assertEqual(fmt(alias.upper()), canonical)

    def test_unknown_inputs_are_not_reclassified_or_fuzzy_guessed(self):
        self.assertEqual(fmt("Unregistered ResearchX"), "Unregistered ResearchX")
        self.assertEqual(fmt("CV"), "CV")
        self.assertEqual(fmt("benchmarking algorithms"), "Benchmarking Algorithms")
        self.assertEqual(fmt(None), "")

    def test_form_keeps_free_text_and_requires_matching_preview(self):
        source = (ROOT / "student_submission_portal.py").read_text()
        self.assertIn('domain=st.text_input("Domain *")', source)
        self.assertIn('st.form_submit_button("Preview Title & Domain")', source)
        self.assertIn("standardized_domain=standardize_project_domain(domain)", source)
        self.assertIn("standardized_details=(standardized_title,standardized_domain)", source)
        self.assertIn("reviewed_details==standardized_details", source)
        self.assertIn("elif not details_reviewed:", source)
        self.assertIn('st.text(displayed_details[1])', source)
        self.assertIn("project_type,standardized_title,standardized_domain,pdf.getvalue()", source)


if __name__ == "__main__":
    unittest.main()
